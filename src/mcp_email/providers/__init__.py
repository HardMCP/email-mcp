"""EmailClient provider registry."""
from __future__ import annotations
from hardmcp.config import ProviderConfig
from mcp_email.client import EmailClient

REGISTRY: dict[str, type[EmailClient]] = {}

_client: EmailClient | None = None


def _ensure_registry() -> dict[str, type[EmailClient]]:
    if not REGISTRY:
        from mcp_email.providers.imap_smtp import ImapSmtpClient
        from mcp_email.providers.gmail import GmailClient
        from mcp_email.providers.outlook_com import OutlookComClient
        REGISTRY["imap_smtp"] = ImapSmtpClient
        REGISTRY["gmail"] = GmailClient
        REGISTRY["outlook_com"] = OutlookComClient
    return REGISTRY


def create_client(config: ProviderConfig) -> EmailClient:
    """Create a provider client from config."""
    registry = _ensure_registry()
    ptype = config.provider_type.lower() or "gmail"
    cls = registry.get(ptype)
    if cls is None:
        raise ValueError(
            f"Unknown mcp-email provider type '{ptype}'. Supported: {', '.join(registry)}"
        )
    global _client
    _client = cls(config)
    return _client


def get_client() -> EmailClient:
    """Get the singleton client. Must call create_client() first."""
    if _client is None:
        raise RuntimeError("No mcp-email client initialized. Call create_client() first.")
    return _client
