"""Fixtures für Zer0 Outlook."""
import pytest

from homeassistant.setup import async_setup_component


@pytest.fixture(autouse=True)
def auto_enable_custom_integrations(enable_custom_integrations):
    yield


@pytest.fixture
async def setup_http(hass):
    if "my" in hass.config.components:
        hass.config.components.remove("my")
    assert await async_setup_component(hass, "http", {})
    assert await async_setup_component(hass, "auth", {})
