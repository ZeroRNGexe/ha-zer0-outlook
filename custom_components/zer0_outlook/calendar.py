"""Kalender-Entitäten für Outlook-Kalender."""

from __future__ import annotations

from datetime import date, datetime, timedelta
import logging
from typing import Any

from homeassistant.components.calendar import (
    EVENT_DESCRIPTION,
    EVENT_END,
    EVENT_LOCATION,
    EVENT_RRULE,
    EVENT_START,
    EVENT_SUMMARY,
    CalendarEntity,
    CalendarEntityFeature,
    CalendarEvent,
)
from homeassistant.core import HomeAssistant
from homeassistant.exceptions import ConfigEntryAuthFailed, HomeAssistantError
from homeassistant.helpers.device_registry import DeviceEntryType, DeviceInfo
from homeassistant.helpers.entity_platform import AddConfigEntryEntitiesCallback
from homeassistant.helpers.update_coordinator import (
    CoordinatorEntity,
    DataUpdateCoordinator,
    UpdateFailed,
)
from homeassistant.util import dt as dt_util

from . import OutlookConfigEntry
from .api import GraphAuthError, GraphCalendarApi, GraphError
from .const import (
    CONF_CALENDARS,
    CONF_SCAN_MINUTES,
    DEFAULT_SCAN_MINUTES,
    DOMAIN,
    LOOKAHEAD,
    LOOKBEHIND,
)

_LOGGER = logging.getLogger(__name__)
PARALLEL_UPDATES = 0


def _parse_graph_time(value: dict, all_day: bool) -> date | datetime:
    """Graph-Zeit (mit Prefer UTC) in date bzw. lokale datetime umwandeln."""
    raw = value["dateTime"][:19]  # Graph liefert 7 Nachkommastellen
    if all_day:
        return date.fromisoformat(raw[:10])
    parsed = datetime.fromisoformat(raw)
    tz = value.get("timeZone", "UTC")
    if tz in ("UTC", "tzone://Microsoft/Utc"):
        parsed = parsed.replace(tzinfo=dt_util.UTC)
    else:
        parsed = parsed.replace(tzinfo=dt_util.get_time_zone(tz) or dt_util.UTC)
    return dt_util.as_local(parsed)


def graph_to_event(item: dict) -> CalendarEvent | None:
    """Graph-Termin in CalendarEvent umwandeln (abgesagte werden übersprungen)."""
    if item.get("isCancelled"):
        return None
    all_day = bool(item.get("isAllDay"))
    start = _parse_graph_time(item["start"], all_day)
    end = _parse_graph_time(item["end"], all_day)
    if all_day and end <= start:
        end = start + timedelta(days=1)
    location = (item.get("location") or {}).get("displayName") or None
    recurrence_id = None
    if item.get("type") == "occurrence" and item.get("originalStart"):
        recurrence_id = item["originalStart"]
    return CalendarEvent(
        start=start,
        end=end,
        summary=item.get("subject") or "(ohne Titel)",
        description=item.get("bodyPreview") or None,
        location=location,
        uid=item["id"],
        recurrence_id=recurrence_id,
    )


def event_to_graph(hass: HomeAssistant, data: dict[str, Any]) -> dict:
    """Felder aus calendar.create_event/update in einen Graph-Body umwandeln."""
    if data.get(EVENT_RRULE):
        raise HomeAssistantError("Wiederkehrende Termine bitte direkt in Outlook anlegen")
    start, end = data[EVENT_START], data[EVENT_END]
    body: dict[str, Any] = {"subject": data[EVENT_SUMMARY]}
    if isinstance(start, datetime):
        body["isAllDay"] = False
        body["start"] = {"dateTime": dt_util.as_utc(start).replace(tzinfo=None).isoformat(), "timeZone": "UTC"}
        body["end"] = {"dateTime": dt_util.as_utc(end).replace(tzinfo=None).isoformat(), "timeZone": "UTC"}
    else:
        tz = hass.config.time_zone
        body["isAllDay"] = True
        body["start"] = {"dateTime": f"{start.isoformat()}T00:00:00", "timeZone": tz}
        body["end"] = {"dateTime": f"{end.isoformat()}T00:00:00", "timeZone": tz}
    if data.get(EVENT_DESCRIPTION):
        body["body"] = {"contentType": "text", "content": data[EVENT_DESCRIPTION]}
    if data.get(EVENT_LOCATION):
        body["location"] = {"displayName": data[EVENT_LOCATION]}
    return body


class OutlookCoordinator(DataUpdateCoordinator[list[CalendarEvent]]):
    """Lädt das Statusfenster eines Kalenders regelmässig."""

    def __init__(self, hass: HomeAssistant, entry: OutlookConfigEntry, api: GraphCalendarApi, calendar: dict) -> None:
        minutes = entry.options.get(CONF_SCAN_MINUTES, DEFAULT_SCAN_MINUTES)
        super().__init__(
            hass, _LOGGER, config_entry=entry,
            name=f"{DOMAIN} {calendar['name']}", update_interval=timedelta(minutes=minutes),
        )
        self.api = api
        self.calendar = calendar

    async def fetch(self, start: datetime, end: datetime) -> list[CalendarEvent]:
        items = await self.api.calendar_view(self.calendar["id"], dt_util.as_utc(start), dt_util.as_utc(end))
        events = [ev for item in items if (ev := graph_to_event(item))]
        events.sort(key=lambda e: e.start_datetime_local)
        return events

    async def _async_update_data(self) -> list[CalendarEvent]:
        now = dt_util.now()
        try:
            return await self.fetch(now - LOOKBEHIND, now + LOOKAHEAD)
        except GraphAuthError as err:
            raise ConfigEntryAuthFailed(str(err)) from err
        except GraphError as err:
            raise UpdateFailed(str(err)) from err


async def async_setup_entry(
    hass: HomeAssistant, entry: OutlookConfigEntry, async_add_entities: AddConfigEntryEntitiesCallback
) -> None:
    """Eine Entität pro ausgewähltem Kalender (Standard: Hauptkalender)."""
    data = entry.runtime_data
    selected = entry.options.get(CONF_CALENDARS) or [
        c["id"] for c in data.calendars if c.get("isDefaultCalendar")
    ]
    entities = []
    for cal in data.calendars:
        if cal["id"] not in selected:
            continue
        coordinator = OutlookCoordinator(hass, entry, data.api, cal)
        await coordinator.async_config_entry_first_refresh()
        entities.append(OutlookCalendarEntity(entry, coordinator))
    async_add_entities(entities)


class OutlookCalendarEntity(CoordinatorEntity[OutlookCoordinator], CalendarEntity):
    """Ein Outlook-Kalender."""

    _attr_has_entity_name = True

    def __init__(self, entry: OutlookConfigEntry, coordinator: OutlookCoordinator) -> None:
        super().__init__(coordinator)
        cal = coordinator.calendar
        self._attr_unique_id = f"{entry.unique_id}_{cal['id']}"
        self._attr_name = "Kalender" if cal.get("isDefaultCalendar") else cal["name"]
        if cal.get("canEdit"):
            self._attr_supported_features = (
                CalendarEntityFeature.CREATE_EVENT
                | CalendarEntityFeature.UPDATE_EVENT
                | CalendarEntityFeature.DELETE_EVENT
            )
        self._attr_device_info = DeviceInfo(
            identifiers={(DOMAIN, entry.unique_id)},
            name=entry.title,
            manufacturer="Microsoft",
            model="Outlook / Microsoft 365",
            entry_type=DeviceEntryType.SERVICE,
        )

    @property
    def event(self) -> CalendarEvent | None:
        """Aktueller oder nächster Termin."""
        now = dt_util.now()
        for ev in self.coordinator.data or []:
            if ev.end_datetime_local > now:
                return ev
        return None

    async def async_get_events(self, hass: HomeAssistant, start_date: datetime, end_date: datetime) -> list[CalendarEvent]:
        try:
            return await self.coordinator.fetch(start_date, end_date)
        except GraphError as err:
            raise HomeAssistantError(f"Outlook-Termine konnten nicht geladen werden: {err}") from err

    async def async_create_event(self, **kwargs: Any) -> None:
        body = event_to_graph(self.hass, kwargs)
        try:
            await self.coordinator.api.create_event(self.coordinator.calendar["id"], body)
        except GraphError as err:
            raise HomeAssistantError(f"Termin konnte nicht angelegt werden: {err}") from err
        await self.coordinator.async_request_refresh()

    async def async_update_event(
        self, uid: str, event: dict[str, Any], recurrence_id: str | None = None, recurrence_range: str | None = None
    ) -> None:
        body = event_to_graph(self.hass, event)
        try:
            await self.coordinator.api.update_event(uid, body)
        except GraphError as err:
            raise HomeAssistantError(f"Termin konnte nicht geändert werden: {err}") from err
        await self.coordinator.async_request_refresh()

    async def async_delete_event(
        self, uid: str, recurrence_id: str | None = None, recurrence_range: str | None = None
    ) -> None:
        # Bei Serien-Vorkommen löscht die Vorkommen-ID nur diesen einen Termin
        try:
            await self.coordinator.api.delete_event(uid)
        except GraphError as err:
            raise HomeAssistantError(f"Termin konnte nicht gelöscht werden: {err}") from err
        await self.coordinator.async_request_refresh()
