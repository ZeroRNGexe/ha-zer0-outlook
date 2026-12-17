"""Zer0 Outlook – Outlook-/Microsoft-365-Kalender über Microsoft Graph."""

from __future__ import annotations

from dataclasses import dataclass, field

from aiohttp import ClientResponseError

from homeassistant.config_entries import ConfigEntry
from homeassistant.const import CONF_CLIENT_ID, CONF_CLIENT_SECRET, Platform
from homeassistant.core import HomeAssistant
from homeassistant.exceptions import ConfigEntryAuthFailed, ConfigEntryNotReady
from homeassistant.helpers import config_entry_oauth2_flow
from homeassistant.helpers.aiohttp_client import async_get_clientsession

from .api import GraphAuthError, GraphCalendarApi, GraphError
from .const import CONF_TENANT_ID
from .oauth import register_implementation

PLATFORMS = [Platform.CALENDAR]


@dataclass
class OutlookData:
    """Laufzeitdaten eines Eintrags."""

    api: GraphCalendarApi
    calendars: list[dict] = field(default_factory=list)
    me: dict = field(default_factory=dict)


type OutlookConfigEntry = ConfigEntry[OutlookData]


async def async_setup_entry(hass: HomeAssistant, entry: OutlookConfigEntry) -> bool:
    """Eintrag einrichten."""
    register_implementation(
        hass,
        entry.data[CONF_TENANT_ID],
        entry.data[CONF_CLIENT_ID],
        entry.data[CONF_CLIENT_SECRET],
    )
    implementation = await config_entry_oauth2_flow.async_get_config_entry_implementation(hass, entry)
    session = config_entry_oauth2_flow.OAuth2Session(hass, entry, implementation)

    try:
        await session.async_ensure_token_valid()
    except ClientResponseError as err:
        if 400 <= err.status < 500:
            raise ConfigEntryAuthFailed("Anmeldung bei Microsoft abgelaufen") from err
        raise ConfigEntryNotReady from err

    async def get_token() -> str:
        await session.async_ensure_token_valid()
        return session.token["access_token"]

    api = GraphCalendarApi(async_get_clientsession(hass), get_token)
    try:
        me = await api.me()
        calendars = await api.calendars()
    except GraphAuthError as err:
        raise ConfigEntryAuthFailed(str(err)) from err
    except GraphError as err:
        raise ConfigEntryNotReady(str(err)) from err

    entry.runtime_data = OutlookData(api=api, calendars=calendars, me=me)
    entry.async_on_unload(entry.add_update_listener(_async_reload))
    await hass.config_entries.async_forward_entry_setups(entry, PLATFORMS)
    return True


async def _async_reload(hass: HomeAssistant, entry: OutlookConfigEntry) -> None:
    await hass.config_entries.async_reload(entry.entry_id)


async def async_unload_entry(hass: HomeAssistant, entry: OutlookConfigEntry) -> bool:
    """Eintrag entladen."""
    return await hass.config_entries.async_unload_platforms(entry, PLATFORMS)
