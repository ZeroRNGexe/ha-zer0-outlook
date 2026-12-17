"""Schlanker Microsoft-Graph-Client für Kalender."""

from __future__ import annotations

from collections.abc import Awaitable, Callable
from datetime import datetime
from http import HTTPStatus
from typing import Any

from aiohttp import ClientError, ClientResponse, ClientSession

from .const import EVENT_FIELDS, GRAPH_URL


class GraphError(Exception):
    """Graph-Aufruf fehlgeschlagen."""


class GraphAuthError(GraphError):
    """Token ungültig oder Berechtigung fehlt."""


TokenGetter = Callable[[], Awaitable[str]]


class GraphCalendarApi:
    """Kalender-Zugriff über Microsoft Graph (delegiert, /me)."""

    def __init__(self, websession: ClientSession, get_token: TokenGetter) -> None:
        self._session = websession
        self._get_token = get_token

    async def _request(
        self, method: str, url: str, *, params: dict | None = None,
        json: dict | None = None, headers: dict | None = None,
    ) -> Any:
        if not url.startswith("https://"):
            url = f"{GRAPH_URL}{url}"
        token = await self._get_token()
        hdrs = {"Authorization": f"Bearer {token}", **(headers or {})}
        try:
            resp: ClientResponse = await self._session.request(
                method, url, params=params, json=json, headers=hdrs
            )
        except (ClientError, TimeoutError) as err:
            raise GraphError(f"Graph nicht erreichbar: {err}") from err
        async with resp:
            if resp.status in (HTTPStatus.UNAUTHORIZED, HTTPStatus.FORBIDDEN):
                raise GraphAuthError(f"Graph {resp.status}: {await resp.text()}")
            if resp.status >= 400:
                raise GraphError(f"Graph {resp.status}: {await resp.text()}")
            if resp.status == HTTPStatus.NO_CONTENT:
                return None
            return await resp.json()

    async def _get_all(self, url: str, params: dict | None = None, headers: dict | None = None) -> list[dict]:
        items: list[dict] = []
        next_url: str | None = url
        # Sicherheitsgrenze gegen Endlosschleifen
        for _ in range(50):
            if not next_url:
                break
            data = await self._request("GET", next_url, params=params, headers=headers)
            items.extend(data.get("value", []))
            next_url = data.get("@odata.nextLink")
            params = None  # nextLink enthält die Parameter bereits
        return items

    async def me(self) -> dict:
        return await self._request("GET", "/me", params={"$select": "id,displayName,mail,userPrincipalName"})

    async def calendars(self) -> list[dict]:
        return await self._get_all(
            "/me/calendars",
            params={"$select": "id,name,canEdit,isDefaultCalendar,hexColor,owner", "$top": "100"},
        )

    async def calendar_view(self, calendar_id: str, start: datetime, end: datetime) -> list[dict]:
        """Termine (inkl. Serien-Vorkommen) im Zeitraum, Zeiten in UTC."""
        return await self._get_all(
            f"/me/calendars/{calendar_id}/calendarView",
            params={
                "startDateTime": start.isoformat(),
                "endDateTime": end.isoformat(),
                "$select": EVENT_FIELDS,
                "$orderby": "start/dateTime",
                "$top": "200",
            },
            headers={"Prefer": 'outlook.timezone="UTC"'},
        )

    async def create_event(self, calendar_id: str, body: dict) -> dict:
        return await self._request("POST", f"/me/calendars/{calendar_id}/events", json=body)

    async def update_event(self, event_id: str, body: dict) -> dict:
        return await self._request("PATCH", f"/me/events/{event_id}", json=body)

    async def delete_event(self, event_id: str) -> None:
        await self._request("DELETE", f"/me/events/{event_id}")
