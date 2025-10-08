# Allegro Excel Exporter (Office Web Add-in)

Exports the active Excel sheet to JSON and POSTs it to your Allegro API.

- **Ribbon button:** `Home → Allegro Sync → Update NG Scheduling`  
- **Tech:** Office.js (Excel), WebView2, webpack dev server (HTTPS), manifest sideload

---

## Prerequisites

- **Windows** with Excel (Microsoft 365) or **Excel on the web**
- **Node.js LTS** (includes npm)
- Trust the localhost dev cert (first run only):
  ```powershell
  npx office-addin-dev-certs install
  
## Quick Start (Dev)

```bash
# install deps
npm install

# launch dev experience:
# - starts webpack dev server on https://localhost:3000
# - sideloads manifest.xml and launches Excel (desktop)
npm start

```
When app launches, manually open "testData.xlsx", use Home → Allegro Sync → Update NG Scheduling for

npm start = runs the HTTPS dev server on https://localhost:3000
 and auto-sideloads the add-in so the button shows up.

API Endpoint (AllegroBridgeApi)

In src/commands/commands.js (line 4), the API URL is configured as:

const API_URL = "https://localhost:7054/allegro/ng-actuals";


Ensure AllegroBridgeApi is running at that hostname/port.

### Manually Add the Add-in (without auto-launch)

Excel on the web

```bash
npm start
```

or

```bash
npm run dev-server
```

In Excel: Insert → My Add-ins → Upload My Add-in → choose manifest.xml.
Excel remembers this sideload; next time you open Excel, the button is there as long as the dev server is running.
