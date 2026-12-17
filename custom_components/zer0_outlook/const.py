"""Konstanten für Zer0 Outlook."""

from __future__ import annotations

from datetime import timedelta

DOMAIN = "zer0_outlook"

CONF_TENANT_ID = "tenant_id"
CONF_CALENDARS = "calendars"
CONF_SCAN_MINUTES = "scan_minutes"

DEFAULT_SCAN_MINUTES = 5
MIN_SCAN_MINUTES = 1
MAX_SCAN_MINUTES = 60

# Zeitfenster, das der Koordinator für den Status (aktueller/nächster Termin) lädt
LOOKBEHIND = timedelta(days=1)
LOOKAHEAD = timedelta(days=14)

GRAPH_URL = "https://graph.microsoft.com/v1.0"
LOGIN_URL = "https://login.microsoftonline.com"
SCOPES = ["offline_access", "User.Read", "Calendars.ReadWrite"]

EVENT_FIELDS = (
    "id,subject,start,end,isAllDay,location,bodyPreview,isCancelled,"
    "seriesMasterId,type,showAs,webLink,originalStart"
)


def authorize_url(tenant_id: str) -> str:
    """Autorisierungs-Endpunkt des Tenants."""
    return f"{LOGIN_URL}/{tenant_id}/oauth2/v2.0/authorize"


def token_url(tenant_id: str) -> str:
    """Token-Endpunkt des Tenants."""
    return f"{LOGIN_URL}/{tenant_id}/oauth2/v2.0/token"
