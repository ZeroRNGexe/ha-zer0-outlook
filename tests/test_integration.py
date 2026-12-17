"""Ende-zu-Ende-Tests mit nachgebildetem Microsoft Graph."""
from datetime import timedelta
from http import HTTPStatus
import time
from urllib.parse import parse_qs, urlparse

from freezegun.api import FrozenDateTimeFactory
import pytest
from pytest_homeassistant_custom_component.common import MockConfigEntry

from homeassistant import config_entries
from homeassistant.core import HomeAssistant
from homeassistant.data_entry_flow import FlowResultType
from homeassistant.helpers import config_entry_oauth2_flow
from homeassistant.util import dt as dt_util

from custom_components.zer0_outlook.const import DOMAIN, GRAPH_URL

TENANT = "11111111-2222-3333-4444-555555555555"
CLIENT = "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee"
TOKEN_URL = f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0/token"
ME = {"id": "user-1", "displayName": "Zer0", "mail": "zer0@example.com"}
CALS = {"value": [
    {"id": "cal-main", "name": "Kalender", "canEdit": True, "isDefaultCalendar": True},
    {"id": "cal-fam", "name": "Familie", "canEdit": False, "isDefaultCalendar": False},
]}


def graph_events(now):
    def t(d):
        return {"dateTime": dt_util.as_utc(d).strftime("%Y-%m-%dT%H:%M:%S.0000000"), "timeZone": "UTC"}
    day = (now + timedelta(days=1)).date().isoformat()
    return {"value": [
        {"id": "ev-1", "subject": "Zahnarzt", "start": t(now + timedelta(hours=1)), "end": t(now + timedelta(hours=2)),
         "isAllDay": False, "location": {"displayName": "Bahnhofstrasse 12"}, "bodyPreview": "Kontrolle"},
        {"id": "ev-2", "subject": "Ferien", "isAllDay": True,
         "start": {"dateTime": f"{day}T00:00:00.0000000", "timeZone": "UTC"},
         "end": {"dateTime": f"{(now + timedelta(days=2)).date().isoformat()}T00:00:00.0000000", "timeZone": "UTC"}},
        {"id": "ev-3", "subject": "Abgesagt", "isCancelled": True, "isAllDay": False,
         "start": t(now + timedelta(hours=3)), "end": t(now + timedelta(hours=4))},
    ]}


def mock_graph(aioclient_mock, now):
    aioclient_mock.get(f"{GRAPH_URL}/me", json=ME)
    aioclient_mock.get(f"{GRAPH_URL}/me/calendars", json=CALS)
    aioclient_mock.get(f"{GRAPH_URL}/me/calendars/cal-main/calendarView", json=graph_events(now))
    aioclient_mock.get(f"{GRAPH_URL}/me/calendars/cal-fam/calendarView", json={"value": []})


async def test_full_config_flow(hass: HomeAssistant, setup_http, hass_client_no_auth, aioclient_mock, current_request_with_host):
    result = await hass.config_entries.flow.async_init(DOMAIN, context={"source": config_entries.SOURCE_USER})
    assert result["type"] is FlowResultType.FORM and result["step_id"] == "user"

    result = await hass.config_entries.flow.async_configure(
        result["flow_id"], {"tenant_id": TENANT, "client_id": CLIENT, "client_secret": "geheim"})
    assert result["type"] is FlowResultType.EXTERNAL_STEP
    url = urlparse(result["url"])
    q = parse_qs(url.query)
    assert url.netloc == "login.microsoftonline.com" and TENANT in url.path
    assert q["client_id"] == [CLIENT]
    assert q["scope"] == ["offline_access User.Read Calendars.ReadWrite"]
    state = q["state"][0]

    client = await hass_client_no_auth()
    resp = await client.get(f"/auth/external/callback?code=abcd&state={state}")
    assert resp.status == HTTPStatus.OK

    aioclient_mock.post(TOKEN_URL, json={"access_token": "at", "refresh_token": "rt", "expires_in": 3600, "token_type": "Bearer"})
    mock_graph(aioclient_mock, dt_util.now())

    result = await hass.config_entries.flow.async_configure(result["flow_id"])
    assert result["type"] is FlowResultType.CREATE_ENTRY, result
    assert result["title"] == "zer0@example.com"
    assert result["data"]["tenant_id"] == TENANT
    assert result["result"].unique_id == "user-1"
    # Token-Anfrage enthält Scope und Client-Schlüssel
    token_call = [c for c in aioclient_mock.mock_calls if str(c[1]) == TOKEN_URL][0]
    assert token_call[2]["scope"] == "offline_access User.Read Calendars.ReadWrite"
    assert token_call[2]["client_secret"] == "geheim"
    await hass.async_block_till_done()
    assert hass.states.get("calendar.zer0_example_com_kalender") is not None


def make_entry(hass, options=None):
    entry = MockConfigEntry(
        domain=DOMAIN, unique_id="user-1", title="zer0@example.com",
        data={"auth_implementation": f"{DOMAIN}_{CLIENT}", "tenant_id": TENANT, "client_id": CLIENT,
              "client_secret": "geheim",
              "token": {"access_token": "at", "refresh_token": "rt", "expires_at": time.time() + 3600, "token_type": "Bearer"}},
        options=options or {},
    )
    entry.add_to_hass(hass)
    return entry


async def test_calendar_entity_and_events(hass: HomeAssistant, setup_http, aioclient_mock):
    now = dt_util.now()
    mock_graph(aioclient_mock, now)
    entry = make_entry(hass)
    assert await hass.config_entries.async_setup(entry.entry_id)
    await hass.async_block_till_done()

    states = hass.states.async_entity_ids("calendar")
    assert states == ["calendar.zer0_example_com_kalender"]  # nur Hauptkalender als Standard
    st = hass.states.get("calendar.zer0_example_com_kalender")
    assert st.state == "off"
    assert st.attributes["message"] == "Zahnarzt"
    assert st.attributes["location"] == "Bahnhofstrasse 12"

    res = await hass.services.async_call(
        "calendar", "get_events",
        {"entity_id": "calendar.zer0_example_com_kalender", "start_date_time": now - timedelta(hours=1), "duration": {"days": 3}},
        blocking=True, return_response=True)
    evs = res["calendar.zer0_example_com_kalender"]["events"]
    assert [e["summary"] for e in evs] == ["Zahnarzt", "Ferien"]  # Abgesagter Termin fehlt
    assert evs[1]["start"] == (now + timedelta(days=1)).date().isoformat()


async def test_create_event(hass: HomeAssistant, setup_http, aioclient_mock):
    now = dt_util.now()
    mock_graph(aioclient_mock, now)
    aioclient_mock.post(f"{GRAPH_URL}/me/calendars/cal-main/events", json={"id": "neu"})
    entry = make_entry(hass)
    assert await hass.config_entries.async_setup(entry.entry_id)
    await hass.async_block_till_done()

    start = now.replace(microsecond=0) + timedelta(days=3)
    await hass.services.async_call("calendar", "create_event", {
        "entity_id": "calendar.zer0_example_com_kalender", "summary": "Padel",
        "start_date_time": start, "end_date_time": start + timedelta(hours=1), "location": "Halle"}, blocking=True)
    call = [c for c in aioclient_mock.mock_calls if c[0] == "POST" and str(c[1]).endswith("/events")][0]
    body = call[2]
    assert body["subject"] == "Padel" and body["isAllDay"] is False
    assert body["start"]["timeZone"] == "UTC"
    assert body["start"]["dateTime"] == dt_util.as_utc(start).replace(tzinfo=None).isoformat()
    assert body["location"] == {"displayName": "Halle"}

    await hass.services.async_call("calendar", "create_event", {
        "entity_id": "calendar.zer0_example_com_kalender", "summary": "Ferien",
        "start_date": "2027-01-04", "end_date": "2027-01-05"}, blocking=True)
    body = [c for c in aioclient_mock.mock_calls if c[0] == "POST" and str(c[1]).endswith("/events")][1][2]
    assert body["isAllDay"] is True and body["start"]["dateTime"] == "2027-01-04T00:00:00"


async def test_options_select_calendars(hass: HomeAssistant, setup_http, aioclient_mock):
    mock_graph(aioclient_mock, dt_util.now())
    entry = make_entry(hass)
    assert await hass.config_entries.async_setup(entry.entry_id)
    await hass.async_block_till_done()
    result = await hass.config_entries.options.async_init(entry.entry_id)
    assert result["type"] is FlowResultType.FORM
    result = await hass.config_entries.options.async_configure(
        result["flow_id"], {"calendars": ["cal-main", "cal-fam"], "scan_minutes": 10})
    assert result["type"] is FlowResultType.CREATE_ENTRY
    await hass.async_block_till_done()
    assert sorted(hass.states.async_entity_ids("calendar")) == [
        "calendar.zer0_example_com_familie", "calendar.zer0_example_com_kalender"]


async def test_auth_error_starts_reauth(hass: HomeAssistant, setup_http, aioclient_mock):
    aioclient_mock.get(f"{GRAPH_URL}/me", status=401)
    entry = make_entry(hass)
    assert not await hass.config_entries.async_setup(entry.entry_id)
    await hass.async_block_till_done()
    assert entry.state is config_entries.ConfigEntryState.SETUP_ERROR
    flows = hass.config_entries.flow.async_progress()
    assert flows and flows[0]["context"]["source"] == "reauth"
