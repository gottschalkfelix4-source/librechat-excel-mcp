# Excel MCP für LibreChat v0.8.9

Der Assistent erstellt, liest und ändert echte XLSX-Dateien. Der React-Editor läuft als MCP App im Chat. Der Server stellt `POST /mcp` und `GET /health` auf Port 3300 bereit. Der Editor benötigt weder CDN noch externe Schriftarten.

![Editor im Sandbox-Test mit Beispieldaten](docs/editor.png)

## Installation mit Docker Compose

Vorausgesetzt sind ein laufendes LibreChat v0.8.9 im Netzwerk `librechat-stack_default` und ein Reverse Proxy. In den Beispielen heißen die drei HTTPS-Hosts `chat.example.org`, `sandbox.example.org` und `download.example.org`. Setze dort deine eigenen DNS-Namen ein.

```sh
git clone https://github.com/gottschalkfelix4-source/librechat-excel-mcp.git
cd librechat-excel-mcp
docker network inspect librechat-stack_default
echo 'DOWNLOAD_ORIGIN=https://download.example.org' > .env
docker compose up -d --build
docker compose ps
docker compose exec excel-mcp node -e "fetch('http://127.0.0.1:3300/health').then(r=>r.text()).then(console.log)"
```

Compose öffnet keine Host-Ports. Es startet eine Instanz als Benutzer `node`, verlangt eine Benutzer-ID und speichert die Dateien im Volume `workbooks`. Der Proxy muss `excel-mcp` im gemeinsamen Netz erreichen.

### LibreChat

Folgende Einträge mit der bestehenden `librechat.yaml` zusammenführen. Bereits vorhandene MCP-Server und Freigaben behalten. Bei einer bestehenden `allowedDomains`-Liste auch `excel-mcp` ergänzen.

```yaml
mcpSettings:
  apps: true
  allowedAddresses:
    - 'excel-mcp:3300'

mcpAppSandbox:
  url: https://sandbox.example.org/api/mcp/sandbox

mcpServers:
  excel-editor:
    type: streamable-http
    url: http://excel-mcp:3300/mcp
    timeout: 60000
    headers:
      X-User-ID: '{{LIBRECHAT_USER_ID}}'
```

Die Sandbox braucht eine vom Chat getrennte Origin. Auf dem Sandbox-Host nur `/api/mcp/sandbox` einschließlich Query-String an die LibreChat-API weiterleiten. In der Umgebung des LibreChat-API-Containers `MCP_SANDBOX_FRAME_ANCESTORS=https://chat.example.org` setzen. LibreChat mit der aktualisierten Umgebung neu erstellen und die Chat-Seite neu laden.

### Download

LibreChat v0.8.9 erlaubt im Iframe kein `allow-downloads`. Der Editor ruft `export_xlsx_base64` auf und öffnet über `app.openLink` einen einmal gültigen Link zur gespeicherten Dateiversion. Dieser verfällt nach 90 Sekunden oder bei einer Änderung der Mappe. Nur die in `DOWNLOAD_ORIGIN` konfigurierte Origin wird in der Ressource freigegeben. Dort genügt folgende Nginx-Route im HTTPS-Serverblock.

```nginx
location ~ ^/excel-download/[A-Za-z0-9_-]+$ {
    limit_except GET { deny all; }
    access_log off;
    proxy_pass http://excel-mcp:3300;
    proxy_set_header Cookie "";
    proxy_set_header Authorization "";
    proxy_cache off;
}
location / { return 404; }
```

Die URL ist für kurze Zeit ein Zugangsschlüssel. Auch in vorgeschalteten Proxys keine Download-Pfade protokollieren. `/mcp` bleibt intern. Ohne Download-Origin funktioniert in LibreChat die Bearbeitung, der Download benötigt diese Route. Andere Hosts mit erlaubten Iframe-Downloads können die Base64-Daten direkt als Blob speichern.

## Bedienung

`excel-editor` im Chat aktivieren und beispielsweise „Erstelle eine Bestellliste mit Menge, Einzelpreis und einer Formel für den Gesamtpreis“ eingeben. Am Tool-Ergebnis **App öffnen** wählen und den Lesezugriff freigeben. [LibreChat v0.8.9](https://github.com/danny-avila/LibreChat/blob/v0.8.9/docs/mcp-apps.md) verlangt die Bestätigung jedes Aufrufs aus der App. Vor dem Schließen speichern. Bei abgewiesenen Aktionen kann ein erneutes Öffnen nötig sein.

- Pfeiltasten, Tab und Enter bewegen die Auswahl. Doppelklick oder F2 bearbeitet direkt. Strg/Cmd+S speichert. Zum Einfügen mehrerer Zellen tabgetrennten Text verwenden.
- `=SUM(B2:B8)` ist eine Formel. Ein vorangestelltes Apostroph erzwingt Text. ExcelJS berechnet keine Formeln. Das Grid zeigt die Formel, Excel berechnet sie beim Öffnen neu.
- `create_workbook` und `open_workbook` öffnen die App. `open_workbook` liefert dem Modell auch eine Vorschau mit frei wählbarem Blatt, `rowOffset` und `rowLimit`. `list_workbooks`, `write_cells`, `add_sheet` und `delete_sheet` sind für Modell und App verfügbar.
- `read_sheet`, `save_cells` und `export_xlsx_base64` sind App-intern. Für Änderungen im Editor ist die gelesene `revision` Pflicht. Bei einem Konflikt eigene Eingaben kopieren, neu laden und abgleichen.

Beispielargumente für `create_workbook`

```json
{
  "name": "Bestellung",
  "sheets": [{
    "name": "Einkauf",
    "columns": [{"header": "Artikel", "width": 24}, "Menge", "Preis", "Gesamt"],
    "rows": [["Kaffee", 2, 12.5, {"formula": "B2*C2"}]],
    "formulas": {"D3": "SUM(D2:D2)"},
    "cells": [{"address": "D3", "style": {"bold": true, "numberFormat": "0.00"}}],
    "freezeFirstRow": true
  }]
}
```

## Betrieb und Grenzen

- Ein Serverprozess je Datenvolume. Schreibvorgänge laufen nacheinander über eine temporäre Datei und atomare Umbenennung. Volume regelmäßig sichern. Nur vertrauenswürdige Dienste ins Netz aufnehmen. `X-User-ID` trennt Verzeichnisse, der Server vertraut dem Absender des Headers. Für jeden Nutzer wird ein eigener SHA-256-Verzeichnisname gebildet.
- Verwaltet die per Tool erzeugten Dateien als `UUID--Name.xlsx` unter `DATA_DIR` (Standard `/data/workbooks`). Kein automatischer Import von Chat-Anhängen. Nur bekannte und vertrauenswürdige Formeln öffnen. Externe Verweise und einige Netzwerkfunktionen sind eingeschränkt.
- Bis 32 Blätter, 100.000 Zeilen und 256 Spalten je Blatt, 250.000 Zellen, 8 Millionen Zeichen und 16 MiB je Mappe. ExcelJS lädt die Mappe in den Speicher. Die App liest standardmäßig 200 Zeilen und rendert den sichtbaren Ausschnitt. Bei großen Inhalten sinkt die tatsächliche Seitengröße. Exporte über 2 MiB liefern `nextOffset` für den nächsten einzeln zu dekodierenden Base64-Abschnitt.
- Pro HTTP-Anfrage maximal 2 MiB. Bei der App-Freigabe gelten 16.384 Zeichen für das JSON-Argument. Umfangreiche Änderungen in mehreren Schritten speichern. Das Löschen von Blättern passt Formelbezüge nicht automatisch an.

## Entwicklung und Tests

Node.js ab 22.12, ESM und npm. Außerhalb von Compose ist `REQUIRE_USER_ID` standardmäßig aus. Nur im geschützten Netz starten.

```sh
npm ci
npm test
npx playwright install chromium --only-shell
npm run test:browser
DATA_DIR=./data npm start
```

`npm run build` erstellt `dist/server`, `dist/shared` und die einzelne Datei `dist/ui/editor.html`. Die Tests verwenden einen echten MCP-Client, ExcelJS sowie einen [SDK-AppBridge](https://github.com/modelcontextprotocol/ext-apps/tree/v1.7.5)-Testhost mit Sandbox und CSP. Die CI prüft zusätzlich das fertige Docker-Image. Für die Abnahme im eigenen Chat eine Mappe erzeugen, ändern, erneut öffnen und die XLSX herunterladen.

## Projektstruktur

```text
.github/workflows/ci.yml
docs/editor.png
server/
  downloads.ts  excel.ts  http.ts  index.ts  mcp.ts  schema.ts  store.ts
shared/
  grid.ts
ui/
  editor.html  main.tsx  Icon.tsx  bridge.ts  style.css
tests/
  docker-smoke.mjs  editor.spec.mjs  fixture.mjs  host.mjs  server.test.mjs
.dockerignore  .gitattributes  .gitignore
Dockerfile  docker-compose.yml  README.md
package.json  package-lock.json  playwright.config.mjs
tsconfig.json  tsconfig.server.json  vite.config.ts
```
