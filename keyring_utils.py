"""
keyring_utils.py
~~~~~~~~~~~~~~~~~

Utility functions for storing and retrieving Amazon Flex credentials via
the ``keyring`` library.  Abstracting these helpers into a separate
module keeps the GUI logic clean and allows for different storage
backends in the future.

``keyring`` uses your operating system’s secure credential storage
mechanism (Keychain on macOS, Credential Manager on Windows, etc.).
"""

from __future__ import annotations

import keyring

SERVICE_NAME = "amazon_flex_app"
EMAIL_KEY = "email"
PASSWORD_KEY = "password"


def save_credentials(email: str, password: str) -> None:
    """Save the provided credentials to the system keyring.

    Parameters
    ----------
    email : str
        The Amazon Flex account email address.
    password : str
        The Amazon Flex account password.
    """
    keyring.set_password(SERVICE_NAME, EMAIL_KEY, email)
    keyring.set_password(SERVICE_NAME, PASSWORD_KEY, password)


def load_credentials() -> tuple[str, str] | None:
    """Retrieve credentials from the system keyring.

    Returns
    -------
    tuple or None
        A tuple of (email, password) if both values are present in
        the keyring, otherwise ``None``.
    """
    email = keyring.get_password(SERVICE_NAME, EMAIL_KEY)
    password = keyring.get_password(SERVICE_NAME, PASSWORD_KEY)
    if email and password:
        return email, password
    return None


def clear_credentials() -> None:
    """Delete stored credentials from the keyring."""
    keyring.delete_password(SERVICE_NAME, EMAIL_KEY)
    keyring.delete_password(SERVICE_NAME, PASSWORD_KEY)