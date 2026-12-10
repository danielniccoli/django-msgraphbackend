from __future__ import annotations

import base64
import json
import logging
import os
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass
from typing import TYPE_CHECKING

from django import VERSION as DJANGO_VERSION
from django.conf import settings
from django.core.exceptions import ImproperlyConfigured
from django.core.mail.backends.base import BaseEmailBackend
from django.utils.module_loading import import_string

if TYPE_CHECKING:
    from collections.abc import Callable, Sequence

    from django.core.mail.message import EmailMessage


logger = logging.getLogger(__name__)

CLIENT_ASSERTION_TYPE = "urn:ietf:params:oauth:client-assertion-type:jwt-bearer"


@dataclass(frozen=True)
class MSGraphToken:
    token_type: str
    expires_in: int
    ext_expires_in: int
    access_token: str
    expires_at: float = 0.0  # computed deadline
    ext_expires_at: float = 0.0  # computed deadline

    def __post_init__(self) -> None:
        expires_in = int(time.time() + self.expires_in)
        ext_expires_in = int(time.time() + self.ext_expires_in)
        object.__setattr__(self, "expires_at", expires_in)
        object.__setattr__(self, "ext_expires_at", ext_expires_in)

    @property
    def authorization_value(self) -> str:
        return f"{self.token_type} {self.access_token}"

    @property
    def is_valid(self) -> bool:
        return self.expires_at > time.time()


class MSGraphBackend(BaseEmailBackend):
    def __init__(
        self,
        tenant_id: str | None = None,
        client_id: str | None = None,
        client_secret: str | None = None,
        user_id: str | None = None,
        fail_silently: bool = False,
        client_assertion_file: str | None = None,
        client_assertion_provider: Callable[[], str] | str | None = None,
        **kwargs,
    ) -> None:
        super().__init__(fail_silently=fail_silently)
        if not tenant_id and not hasattr(settings, "MSGRAPH_TENANT_ID"):
            raise ImproperlyConfigured("The MSGRAPH_TENANT_ID setting must be set.")
        if not client_id and not hasattr(settings, "MSGRAPH_CLIENT_ID"):
            raise ImproperlyConfigured("The MSGRAPH_CLIENT_ID setting must be set.")
        self.tenant_id = tenant_id or settings.MSGRAPH_TENANT_ID
        self.client_id = client_id or settings.MSGRAPH_CLIENT_ID
        self.client_secret = client_secret or getattr(
            settings, "MSGRAPH_CLIENT_SECRET", None
        )

        # Federated credential (client assertion). Takes precedence over a secret.
        # Either a file the platform keeps refreshed (AKS workload identity,
        # Kubernetes projected token, ...) or a callable returning a JWT.
        self.client_assertion_file = (
            client_assertion_file
            or getattr(settings, "MSGRAPH_CLIENT_ASSERTION_FILE", None)
            or os.environ.get("AZURE_FEDERATED_TOKEN_FILE")
        )
        provider = client_assertion_provider or getattr(
            settings, "MSGRAPH_CLIENT_ASSERTION_PROVIDER", None
        )
        if isinstance(provider, str):
            provider = import_string(provider)
        if provider is not None and not callable(provider):
            raise ImproperlyConfigured(
                "MSGRAPH_CLIENT_ASSERTION_PROVIDER must be a callable or a dotted path to one."
            )
        self.client_assertion_provider: Callable[[], str] | None = provider

        if not (
            self.client_assertion_provider
            or self.client_assertion_file
            or self.client_secret
        ):
            raise ImproperlyConfigured(
                "Configure a credential: MSGRAPH_CLIENT_ASSERTION_FILE, "
                "MSGRAPH_CLIENT_ASSERTION_PROVIDER, or MSGRAPH_CLIENT_SECRET."
            )
        self.user_id = getattr(settings, "MSGRAPH_USER_ID", user_id)
        self._token: MSGraphToken | None = None
        self.open()

    def _credential_fields(self) -> dict[str, str]:
        """Returns the client credential part of the token request.

        A federated assertion is fetched fresh on every token request, because
        the platform rotates it (often hourly) and it is short-lived.
        """
        if self.client_assertion_provider is not None:
            assertion = self.client_assertion_provider()
        elif self.client_assertion_file:
            with open(self.client_assertion_file, encoding="utf-8") as f:
                assertion = f.read()
        else:
            assert self.client_secret is not None
            return {"client_secret": self.client_secret}
        assertion = (assertion or "").strip()
        if not assertion:
            raise ValueError("The federated client assertion is empty.")
        return {
            "client_assertion_type": CLIENT_ASSERTION_TYPE,
            "client_assertion": assertion,
        }

    def open(self) -> bool | None:
        """Gets a Microsoft Graph API token."""
        if self._token and self._token.is_valid:
            return True
        url = f"https://login.microsoftonline.com/{self.tenant_id}/oauth2/v2.0/token"
        headers = {"Content-Type": "application/x-www-form-urlencoded"}
        try:
            credential = self._credential_fields()
        except (OSError, ValueError):
            if self.fail_silently:
                logger.exception("Failed to read the federated client assertion.")
                return None
            raise
        data = urllib.parse.urlencode(
            {
                "client_id": self.client_id,
                "scope": "https://graph.microsoft.com/.default",
                **credential,
                "grant_type": "client_credentials",
            }
        ).encode("utf-8")
        request = urllib.request.Request(url, data, headers)
        try:
            response = urllib.request.urlopen(request)
        except urllib.error.URLError as err:
            if isinstance(err, urllib.error.HTTPError):
                msgraph_error = err.read().decode("utf-8", errors="replace")
                err.add_note(f"Microsoft Graph API error: {msgraph_error}")
            else:
                msgraph_error = str(err)
            if self.fail_silently:
                logger.exception(
                    "Failed to obtain Microsoft Graph API token.",
                    extra={"msgraph_error": msgraph_error},
                )
                return None
            else:
                raise
        response_body = response.read().decode("utf-8")
        self._token = MSGraphToken(**json.loads(response_body))
        return True

    def send_messages(self, email_messages: Sequence[EmailMessage]) -> int:
        """
        Send one or more EmailMessage objects and return the number of email
        messages sent.
        """
        num_sent = 0
        if not email_messages:
            return num_sent
        if self.open() is None or self._token is None:
            return num_sent
        for message in email_messages:
            sent = self._send(message)
            if sent:
                num_sent += 1
        return num_sent

    def _send(self, email_message: EmailMessage) -> bool:
        """A helper method that does the actual sending."""
        if not email_message.recipients():
            return False
        # open() is called by send_messages() and sets self._token on success.
        # Assert documents that runtime invariant and narrows Optional for type checkers.
        assert self._token is not None
        user_id = self.user_id or self._get_user(email_message.from_email)
        if user_id is None:
            return False
        url = f"https://graph.microsoft.com/v1.0/users/{user_id}/sendMail"
        if DJANGO_VERSION >= (6, 0):
            from email.policy import SMTPUTF8

            message = base64.b64encode(
                email_message.message(policy=SMTPUTF8).as_bytes()  # pyrefly: ignore
            )
        else:
            message = base64.b64encode(email_message.message().as_bytes())
        headers = {
            "Content-Type": "text/plain",
            "Authorization": self._token.authorization_value,
        }
        request = urllib.request.Request(url, data=message, headers=headers)
        try:
            urllib.request.urlopen(request)
        except urllib.error.URLError as err:
            if isinstance(err, urllib.error.HTTPError):
                msgraph_error = err.read().decode("utf-8", errors="replace")
                err.add_note(f"Microsoft Graph API error: {msgraph_error}")
            else:
                msgraph_error = str(err)
            if self.fail_silently:
                logger.exception(
                    "Failed to send email via Microsoft Graph API.",
                    extra={"msgraph_error": msgraph_error},
                )
                return False
            else:
                raise
        return True

    def _get_user(self, from_address: str) -> str | None:
        """Gets the user id who is assigned the from_address and returns the user id."""
        # _get_user() is only reached from _send() after token acquisition.
        # Keep this assert so Optional is narrowed at this access site too.
        assert self._token is not None
        # Escape the quote (') -> ('') so input can't break out of the OData literal, then url-encode.
        proxy_address = "smtp:" + from_address.replace("'", "''")
        filter_expr = f"proxyAddresses/any(x:x eq '{proxy_address}')"
        query = urllib.parse.urlencode({"$filter": filter_expr, "$select": "id"})
        url = f"https://graph.microsoft.com/v1.0/users?{query}"
        headers = {
            "Authorization": f"{self._token.authorization_value}",
        }
        request = urllib.request.Request(url, headers=headers)
        try:
            response = urllib.request.urlopen(request)
        except urllib.error.URLError as err:
            if isinstance(err, urllib.error.HTTPError):
                msgraph_error = err.read().decode("utf-8", errors="replace")
                err.add_note(f"Microsoft Graph API error: {msgraph_error}")
            else:
                msgraph_error = str(err)
            if self.fail_silently:
                logger.exception(
                    "Failed to query for Microsoft Entra ID user.",
                    extra={"msgraph_error": msgraph_error},
                )
                return
            else:
                raise
        response_body = response.read().decode("utf-8")
        users = json.loads(response_body)
        if len(users["value"]) == 0:
            if self.fail_silently:
                logger.error(
                    "No user found in Microsoft Entra ID with the smtp address '%s'.",
                    from_address,
                )
                return
            else:
                raise ValueError(
                    f"No user found in Microsoft Entra ID with the smtp address '{from_address}'."
                )
        return users["value"][0]["id"]
