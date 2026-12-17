<<<<<<< HEAD
# ETL_Tool
ETL Generation and Validation tool
=======
# ETL Generation and Validation Tool

Browser-based tool that turns MRI Boston Post and RealPage source reports into Voyager ETL workbooks (ETL Generation)
and checks those results against Voyager reports (ETL Validation).

Everything runs in the browser: uploaded files are read and processed on the user's machine and downloads are created
locally. There is no backend, database or API, so hosting only needs a static web server.

## Repository layout

```
ETL Tool/
├── etl-generation-tool/        Angular 21 application (the product)
│   ├── src/                    application source (app/, styles.scss, index.html, main.ts)
│   ├── public/assets/          static files shipped with the app (logo, validation workbook templates)
│   ├── deploy/                 production hosting files
│   │   ├── web.config          IIS: routing / refresh support (copied into the build output)
│   │   └── serve.mjs           alternative zero-dependency Node web server
│   ├── angular.json            build configuration (development / production)
│   └── package.json            dependencies and npm scripts
├── docs/                       workbook analysis, rules and technical design notes
└── _analysis/                  developer scripts and extracted VBA used to port the Excel macros
```

## Prerequisites

- Node.js 20.19+, 22.12+ or 24+ (LTS recommended) with npm
- Only on the VM if you use IIS: IIS with the [URL Rewrite](https://www.iis.net/downloads/microsoft/url-rewrite) module

## Development

```powershell
cd etl-generation-tool
npm ci              # install exact dependency versions from package-lock.json
npm start           # dev server with live reload at http://localhost:4200
npm test            # unit tests (Vitest)
```

Some integration tests read real client sample files from local OneDrive paths (Lockwood / Boston Post / RealPage).
They are skipped or fail when those files are not present; they are not needed for building or running the app.

`npm run gen:templates` regenerates `src/app/core/etl/etl-templates.generated.ts` from the macro workbook
(`Aff Implementation Tool - MRI Boston Post.xlsm`, placed in this folder; needs Python with `openpyxl`). Only needed
when the ETL templates in the workbook change.

## Production build

```powershell
cd etl-generation-tool
npm ci
npm run build:prod
```

Output: `etl-generation-tool/dist/etl-generation-tool/browser/`. This folder is the complete website (minified,
hashed file names, no source maps). It does not depend on `node_modules` or the source code.

The development configuration (`ng serve`, `npm run watch`) keeps source maps and no optimisation; it is never used
by `build:prod`.

## Hosting on the Windows VM

The app uses `<base href="/">`, so host it at the root of a site/port: `http://<vm-ip>:<port>/`.
Every URL inside the app is relative; there are no hardcoded hosts, so it works with any IP address, host name or port.

### Option A: IIS (recommended; runs as a Windows service)

1. Install IIS and the URL Rewrite module on the VM.
2. Copy the contents of `dist/etl-generation-tool/browser/` to a folder, for example `C:\inetpub\etl-tool`.
   The build already contains `web.config`.
3. IIS Manager → Sites → Add Website:
   - Physical path: `C:\inetpub\etl-tool`
   - Binding: `http`, IP address `All Unassigned` (or the VM IP), port e.g. `8080`
4. Allow the port through the firewall (PowerShell as administrator):
   ```powershell
   New-NetFirewallRule -DisplayName "ETL Tool 8080" -Direction Inbound -Protocol TCP -LocalPort 8080 -Action Allow
   ```
5. Open `http://<vm-ip>:8080/`. Refreshing any page (for example `/validation` or `/modules/...`) must reload that
   page; that is handled by the rewrite rule in `web.config`.

### Option B: Node.js server (no IIS)

```powershell
cd etl-generation-tool
npm run build:prod
$env:PORT = 8080          # optional, default 8080
npm run serve:prod        # listens on all interfaces: http://<vm-ip>:8080/
```

`serve.mjs` needs only Node.js (no packages). Environment variables: `PORT`, `HOST` (default `0.0.0.0`),
`APP_DIR` (folder to serve; default is the build output). Open the firewall port as in Option A.
To keep it running after sign-out, start it from Task Scheduler ("At startup", run whether the user is logged on
or not) or wrap it as a service with a tool such as NSSM.

## Updating the application on the VM

1. Get the latest code (`git pull`) on the build machine or the VM.
2. `cd etl-generation-tool`, then `npm ci` and `npm run build:prod`.
3. IIS: replace the contents of the site folder with the new `dist/etl-generation-tool/browser/` contents
   (keep `web.config`; the build includes it). No IIS restart is needed.
   Node: stop the server, then run `npm run serve:prod` again.
4. Users get the new version on their next page load (`index.html` is not cached; other files have content hashes).

## Notes

- The UI loads the Inter font from Google Fonts. Without internet access on user machines the browser falls back to
  the system font; the app keeps working.
- Release notes and version dates shown in Help → Release Updates are in
  `src/app/layout/app-version.ts` and `src/app/layout/help-content.ts`.
>>>>>>> 5347784 (ETL Generation and Validation Tool: Angular app, docs, and Windows VM deployment files)
