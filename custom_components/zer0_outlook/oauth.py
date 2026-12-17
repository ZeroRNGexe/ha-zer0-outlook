"""OAuth2 gegen einen eigenen Microsoft-Entra-Tenant.

Die App-Registrierung (Client-ID/-Schlüssel) gehört dem Benutzer. Weil die
Endpunkte vom Tenant abhängen, wird pro Eintrag eine eigene Implementierung
registriert statt Application Credentials zu verwenden.
"""

from __future__ import annotations

from typing import Any

from homeassistant.core import HomeAssistant
from homeassistant.helpers import config_entry_oauth2_flow

from .const import DOMAIN, SCOPES, authorize_url, token_url


class TenantOAuth2Implementation(config_entry_oauth2_flow.LocalOAuth2Implementation):
    """Lokale OAuth2-Implementierung für einen Entra-Tenant."""

    def __init__(
        self, hass: HomeAssistant, tenant_id: str, client_id: str, client_secret: str
    ) -> None:
        super().__init__(
            hass,
            implementation_domain(client_id),
            client_id,
            client_secret,
            authorize_url(tenant_id),
            token_url(tenant_id),
        )
        self.tenant_id = tenant_id

    @property
    def name(self) -> str:
        return "Microsoft 365"

    @property
    def extra_authorize_data(self) -> dict[str, Any]:
        return {"scope": " ".join(SCOPES), "prompt": "select_account"}

    async def _token_request(self, data: dict) -> dict:
        # Microsoft erwartet den Scope auch beim Code-Tausch und beim Erneuern
        data.setdefault("scope", " ".join(SCOPES))
        return await super()._token_request(data)


def implementation_domain(client_id: str) -> str:
    """Eindeutiger Schlüssel der Implementierung (pro App-Registrierung)."""
    return f"{DOMAIN}_{client_id}"


def register_implementation(
    hass: HomeAssistant, tenant_id: str, client_id: str, client_secret: str
) -> TenantOAuth2Implementation:
    """Implementierung anlegen und bei Home Assistant registrieren."""
    impl = TenantOAuth2Implementation(hass, tenant_id, client_id, client_secret)
    config_entry_oauth2_flow.async_register_implementation(hass, DOMAIN, impl)
    return impl
