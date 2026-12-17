"""Einrichtung: App-Registrierung eingeben, bei Microsoft anmelden, Kalender wählen."""

from __future__ import annotations

from collections.abc import Mapping
import logging
from typing import Any

import voluptuous as vol

from homeassistant.config_entries import SOURCE_REAUTH, ConfigFlowResult, OptionsFlow
from homeassistant.const import CONF_CLIENT_ID, CONF_CLIENT_SECRET
from homeassistant.core import callback
from homeassistant.helpers import config_entry_oauth2_flow
from homeassistant.helpers.aiohttp_client import async_get_clientsession
from homeassistant.helpers.selector import (
    NumberSelector,
    NumberSelectorConfig,
    NumberSelectorMode,
    SelectOptionDict,
    SelectSelector,
    SelectSelectorConfig,
    TextSelector,
    TextSelectorConfig,
    TextSelectorType,
)

from .api import GraphCalendarApi, GraphError
from .const import (
    CONF_CALENDARS,
    CONF_SCAN_MINUTES,
    CONF_TENANT_ID,
    DEFAULT_SCAN_MINUTES,
    DOMAIN,
    MAX_SCAN_MINUTES,
    MIN_SCAN_MINUTES,
    SCOPES,
)
from .oauth import register_implementation

_LOGGER = logging.getLogger(__name__)


class OutlookFlowHandler(config_entry_oauth2_flow.AbstractOAuth2FlowHandler, domain=DOMAIN):
    """Config-Flow mit eigener App-Registrierung."""

    DOMAIN = DOMAIN
    VERSION = 1

    def __init__(self) -> None:
        super().__init__()
        self._creds: dict[str, str] = {}

    @property
    def logger(self) -> logging.Logger:
        return _LOGGER

    @property
    def extra_authorize_data(self) -> dict[str, Any]:
        return {"scope": " ".join(SCOPES), "prompt": "select_account"}

    @staticmethod
    @callback
    def async_get_options_flow(config_entry) -> OptionsFlow:
        return OutlookOptionsFlow()

    def _creds_schema(self, defaults: Mapping[str, Any]) -> vol.Schema:
        return vol.Schema(
            {
                vol.Required(CONF_TENANT_ID, default=defaults.get(CONF_TENANT_ID, "")): str,
                vol.Required(CONF_CLIENT_ID, default=defaults.get(CONF_CLIENT_ID, "")): str,
                vol.Required(CONF_CLIENT_SECRET): TextSelector(
                    TextSelectorConfig(type=TextSelectorType.PASSWORD)
                ),
            }
        )

    async def async_step_user(self, user_input: dict[str, Any] | None = None) -> ConfigFlowResult:
        """Schritt 1: Tenant-ID, Client-ID und Schlüssel der App-Registrierung."""
        if user_input is not None:
            self._creds = {k: user_input[k].strip() for k in (CONF_TENANT_ID, CONF_CLIENT_ID, CONF_CLIENT_SECRET)}
            return await self._start_oauth()
        return self.async_show_form(step_id="user", data_schema=self._creds_schema({}))

    async def _start_oauth(self) -> ConfigFlowResult:
        impl = register_implementation(
            self.hass, self._creds[CONF_TENANT_ID], self._creds[CONF_CLIENT_ID], self._creds[CONF_CLIENT_SECRET]
        )
        return await self.async_step_pick_implementation({"implementation": impl.domain})

    async def async_step_reauth(self, entry_data: Mapping[str, Any]) -> ConfigFlowResult:
        """Erneut anmelden (z. B. nach abgelaufenem Schlüssel)."""
        self._creds = {
            CONF_TENANT_ID: entry_data[CONF_TENANT_ID],
            CONF_CLIENT_ID: entry_data[CONF_CLIENT_ID],
            CONF_CLIENT_SECRET: entry_data[CONF_CLIENT_SECRET],
        }
        return await self.async_step_reauth_confirm()

    async def async_step_reauth_confirm(self, user_input: dict[str, Any] | None = None) -> ConfigFlowResult:
        if user_input is not None:
            self._creds = {k: user_input[k].strip() for k in (CONF_TENANT_ID, CONF_CLIENT_ID, CONF_CLIENT_SECRET)}
            return await self._start_oauth()
        return self.async_show_form(step_id="reauth_confirm", data_schema=self._creds_schema(self._creds))

    async def async_oauth_create_entry(self, data: dict[str, Any]) -> ConfigFlowResult:
        """Nach erfolgreicher Anmeldung: Konto lesen und Eintrag anlegen."""
        token = data["token"]["access_token"]

        async def get_token() -> str:
            return token

        api = GraphCalendarApi(async_get_clientsession(self.hass), get_token)
        try:
            me = await api.me()
        except GraphError as err:
            _LOGGER.error("Konto konnte nicht gelesen werden: %s", err)
            return self.async_abort(reason="cannot_connect")

        await self.async_set_unique_id(me["id"])
        data = {**data, **self._creds}
        if self.source == SOURCE_REAUTH:
            self._abort_if_unique_id_mismatch(reason="wrong_account")
            return self.async_update_reload_and_abort(self._get_reauth_entry(), data=data)
        self._abort_if_unique_id_configured()
        title = me.get("mail") or me.get("userPrincipalName") or me.get("displayName") or "Outlook"
        return self.async_create_entry(title=title, data=data)


class OutlookOptionsFlow(OptionsFlow):
    """Kalender auswählen und Abfrage-Intervall setzen."""

    async def async_step_init(self, user_input: dict[str, Any] | None = None) -> ConfigFlowResult:
        if user_input is not None:
            user_input[CONF_SCAN_MINUTES] = int(user_input[CONF_SCAN_MINUTES])
            return self.async_create_entry(data=user_input)

        calendars = self.config_entry.runtime_data.calendars
        options = [SelectOptionDict(value=c["id"], label=c["name"]) for c in calendars]
        default_ids = self.config_entry.options.get(CONF_CALENDARS) or [
            c["id"] for c in calendars if c.get("isDefaultCalendar")
        ]
        schema = vol.Schema(
            {
                vol.Required(CONF_CALENDARS, default=default_ids): SelectSelector(
                    SelectSelectorConfig(options=options, multiple=True)
                ),
                vol.Required(
                    CONF_SCAN_MINUTES,
                    default=self.config_entry.options.get(CONF_SCAN_MINUTES, DEFAULT_SCAN_MINUTES),
                ): NumberSelector(
                    NumberSelectorConfig(
                        min=MIN_SCAN_MINUTES, max=MAX_SCAN_MINUTES, step=1,
                        mode=NumberSelectorMode.BOX, unit_of_measurement="min",
                    )
                ),
            }
        )
        return self.async_show_form(step_id="init", data_schema=schema)
