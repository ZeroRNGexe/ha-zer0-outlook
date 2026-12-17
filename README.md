# Zer0 Outlook Kalender

Eigene Home-Assistant-Integration für Outlook-/Microsoft-365-Kalender im **eigenen Entra-Tenant**
(Microsoft Graph, delegierte Anmeldung). Jeder ausgewählte Kalender wird eine `calendar.*`-Entität:
Termine lesen, anlegen, ändern und löschen (wenn der Kalender beschreibbar ist).

## 1. App im Entra-Tenant registrieren

1. <https://entra.microsoft.com> → **Anwendungen → App-Registrierungen → Neue Registrierung**
2. Name z. B. `Home Assistant`, Kontotyp **Nur Konten in diesem Organisationsverzeichnis** (Single-Tenant).
3. Umleitungs-URI, Plattform **Web**:
   - `https://my.home-assistant.io/redirect/oauth` (Standard, wenn „My Home Assistant“ aktiv ist)
   - optional zusätzlich `https://<deine-externe-url>/auth/external/callback`
4. **API-Berechtigungen → Berechtigung hinzufügen → Microsoft Graph → Delegiert**:
   `Calendars.ReadWrite`, `offline_access`, `User.Read` → danach **Administratorzustimmung erteilen**.
5. **Zertifikate & Geheimnisse → Neuer geheimer Clientschlüssel** – den *Wert* kopieren
   (wird nur einmal angezeigt). Ablaufdatum notieren.
6. Von der Übersicht brauchst du **Verzeichnis-ID (Tenant)** und **Anwendungs-ID (Client)**.

## 2. Installation

Marketplace in Home Assistant → **⋮ → Aus Link hinzufügen** → URL dieses Repos, Typ *Integration* →
installieren → Home Assistant neu starten.

Manuell: Ordner `custom_components/zer0_outlook` nach `/config/custom_components/` kopieren.

## 3. Einrichten

**Einstellungen → Geräte & Dienste → Integration hinzufügen → „Zer0 Outlook Kalender“**,
Tenant-ID, Client-ID und Geheimnis eintragen, bei Microsoft anmelden.
Unter **Konfigurieren** wählst du die Kalender und das Abfrageintervall (Standard 5 Minuten).

Läuft das Geheimnis ab oder wird die Anmeldung ungültig, meldet Home Assistant eine
**Neu-Authentifizierung** – dort kannst du auch ein neues Geheimnis eintragen.

## Hinweise

- Wiederkehrende Termine werden angezeigt; neue Serien kann man (noch) nicht aus HA anlegen.
- Abgesagte Termine werden ausgeblendet.
- Zugangsdaten bleiben in deiner Home-Assistant-Instanz, nichts geht an Dritte außer Microsoft.

## Entwicklung

```bash
pip install pytest-homeassistant-custom-component
pytest
```
