"""Small fail-closed shared-password gate for the public-code pilot."""
import hashlib
import hmac


def is_configured(password: str) -> bool:
    return isinstance(password, str) and len(password) >= 12 and bool(password.strip())


def verify_password(entered: str, configured: str) -> bool:
    if not is_configured(configured) or not isinstance(entered, str):
        return False
    return hmac.compare_digest(entered.encode("utf-8"), configured.encode("utf-8"))


def access_version(configured: str) -> str:
    # Stored only in session state, so changing the server secret invalidates
    # already-authorized sessions when they rerun.
    return hashlib.sha256(configured.encode("utf-8")).hexdigest()
