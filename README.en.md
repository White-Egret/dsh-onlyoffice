# dsh-OnlyOffice

Turns the OnlyOffice capability bridge shipped inside DSH-Desktop into a standalone DSH plugin: six `office_*` AI tools, a local document service, a right-sidebar Documents page, and one-click install/uninstall of the OnlyOffice Document Server. No DSH-Desktop required.

中文版本：[README.md](./README.md)

Changelog: [CHANGELOG.md](./CHANGELOG.md)

> **Provenance**: this plugin was originally the OnlyOffice capability bridge shipped inside [White-Egret/DSH-Desktop](https://github.com/White-Egret/DSH-Desktop) (the Host/Client halves in `src-tauri/resources/office-bridge-bundle` plus the install/uninstall/probe backend in `src-tauri/src/office.rs`). It is now standalone: the installer responsibilities that lived in the desktop app's "Install/Uninstall" dialog (Document Server probing, install, uninstall, cleanup, local.json merge, installer cache) are carried by the plugin itself. The bridge Host/Client and the install flow are adapted from upstream, with thanks.

## Features

Six tools: `office_status`, `office_open`, `office_convert`, `office_read_text`, `office_forcesave`, `office_generate`.

- **office_status** — whether the Document Server is reachable, its port, the documents folder, registered document count;
- **office_open** — open a local Office document (docx/xlsx/pptx etc.) with OnlyOffice, returns a browser-openable edit link; edits are written back to the original file on save;
- **office_convert** — convert between 25+ formats (docx/xlsx/pptx → pdf/txt/csv/odt…);
- **office_read_text** — convert an Office document to plain text and read it back (texts over 20 000 chars are written to a file, returning path + preview);
- **office_forcesave** — force-save (forcesave) a document currently open in OnlyOffice;
- **office_generate** — headlessly generate docx/xlsx/pptx with the OnlyOffice document builder.

There is also a **local document service** (127.0.0.1:3310, port configurable): `/file/<token>` for the Document Server to fetch files, `/editor/<token>` the editor host page, `/callback/<docId>` the save callback, plus `/docs`, `/upload`, `/status`, `/browse`. A right-sidebar "Documents (OnlyOffice)" page and an "Edit with OnlyOffice" file-preview action are registered too (Client half).

## Installation

```sh
dsh plugin --profile <name> add <dir|tarball|package-name>
```

### From GitHub (recommended)

```sh
# pin a commit (recommended: reproducible)
dsh plugin --profile <name> add github:White-Egret/dsh-OnlyOffice#<commit>

# or the latest of the branch
dsh plugin --profile <name> add github:White-Egret/dsh-OnlyOffice
```

### From a tarball

```sh
dsh plugin --profile <name> add ./dsh-onlyoffice-1.0.3.tgz
```

### From a local directory (development)

```sh
dsh plugin --profile <name> add D:\path\to\dsh-OnlyOffice
```

> **npm**: not published yet; the package name is `dsh-onlyoffice` (all-lowercase, valid on npm, currently unclaimed). Once published, install it with `dsh plugin --profile <name> add dsh-onlyoffice`.

## First use: install the OnlyOffice Document Server

After installing the plugin, open **Settings → OnlyOffice Document Service**:

1. (Optional) fill in the "Install location" (empty = official default `C:\Program Files\ONLYOFFICE\DocumentServer`; another drive such as D: works too; or click "Browse…" for a system folder dialog). Invalid values (system directories / Program Files root / drive root / UNC) are refused at save time.
2. Click **"Install OnlyOffice (Document Server + AI bridge)"**: downloads the official `onlyoffice-documentserver.exe` (~874 MB) → size + SHA-256 + Authenticode verification → elevated silent install (one UAC prompt) → merges `local.json` (JWT secret + private-IP allowance) and restarts the service (a second UAC prompt) → health check → writes this plugin's settings (jwtSecret / docserverUrl / docPort / workspaceDir) → six `office_*` tools become available.
3. Every step scrolls in the "Task" card (download / verify / install / config).

**Installer cache**: a verified installer is stored under **`dsh-office\` inside the npm cache directory** (same family as `dsh-python-office-tools`' `dsh-python\`), so the next install reuses it without downloading again (hit criterion = file size + SHA-256). Override with `installerCacheDir`.

> The install is machine-wide (four Windows services) and shows two UAC prompts: one when the install starts, and one near the end when `local.json` is merged and the service restarted. **Your documents are untouched.**

**The plugin works without OnlyOffice**: with no jwtSecret configured the plugin quietly registers no tools — it never blocks DSH startup.

## How to uninstall

- **Uninstall OnlyOffice**: click **"Uninstall OnlyOffice…"** on the settings page — runs the official uninstaller (silent, one UAC prompt) and clears this plugin's settings. The official uninstaller leaves ~33 MB of static files and `%ProgramData%\ONLYOFFICE` runtime data; click **"Clean leftovers"** afterwards to remove them.
- **Remove the plugin (takes OnlyOffice with it)**: just click the red "Uninstall" button on the plugin detail page. Once the plugin is gone from the profile it runs the official uninstaller, cleans up the leftovers, and then deletes its own settings directory (`<DSH_HOME>\dsh-onlyoffice`).
  - ⚠ **"Uninstalled" on the plugin page only means the plugin itself is deregistered** — the OnlyOffice uninstall itself happens afterwards in a background process and shows **two UAC prompts** (one for the uninstaller, one for the cleanup). The plugin sends system notifications: a warning that two UAC prompts are coming, and a completion notice **only after both elevations have finished** — trust that notice, not the plugin page state, for whether OnlyOffice is gone.
  - The decision comes from the real profile manifests: the host removes a plugin in the order "drop it from `dsh.profile.bundles` → unload its runtime contributions → run `pnpm remove`". This plugin **polls `dependencies` every 2 s (up to 120 s)** and starts the uninstall the moment `pnpm remove` lands (the first UAC typically appears within seconds of removal); if the dependency is still listed when the poll times out, this was a disable/reload and **nothing is touched** — disabling the plugin never deletes OnlyOffice.
  - **Only an OnlyOffice this plugin installed is removed**: the install pipeline records `installedByPlugin` on success. Without that marker (you installed OnlyOffice yourself, or the desktop app did), removing the plugin deletes only its own settings directory and leaves OnlyOffice alone.
  - The elevated steps (uninstaller + cleanup, one UAC each) run in a **detached process outside DSH**, so closing DSH right after removing the plugin does not interrupt them; the outcome is written to `<DSH_HOME>\dsh-onlyoffice\plugin.log` (on success that directory — log included — is deleted, and the system notification is the final receipt).
  - Want to keep an installed OnlyOffice and drop only the plugin? **Disable** it with `dsh plugin` instead of removing it, or reinstall within 120 seconds of removal (before the poll gives up).

## Where to configure

**Settings → OnlyOffice Document Service** (a top-level settings page, after the built-in pages). Everything is there: status, install location, install / uninstall / clean, task progress.
The plugin detail page (Plugins → this plugin) keeps a one-line summary pointing at the settings page.

## Configuration (cordis.patch.yml row config)

| Field | Default | Meaning |
|---|---|---|
| `docserverUrl` | empty = `http://127.0.0.1:8080` from `docserverPort` | Document Server URL |
| `jwtSecret` | empty = settings file (written at install) → then Document Server's `local.json` | JWT secret |
| `docPort` | `3310` | local document service port (bumps 3310..3319 when taken) |
| `workspaceDir` | `%USERPROFILE%\Documents\DSH-Office` | documents folder |
| `docserverPort` | `8080` | Document Server port |
| `installerCacheDir` | empty = `<npm cache root>\dsh-office\` | OnlyOffice installer cache |
| `settingsDir` | `<DSH_HOME>\dsh-onlyoffice` | plugin settings dir (plugin-settings.json / plugin.log) |
| `failOnStartupError` | `false` | startup failure never affects DSH |

## Relation to the DSH-Desktop bridge plugin

It registers the **same six tools** as the desktop-shipped `@local/dsh-desktop-office-bridge` and they cannot coexist — disable/remove the old bridge before migrating.

Known limitations: targets the Web GUI (`webServer` injection, not loaded in headless profiles); downloading the 874 MB installer needs the network (use `installerCacheDir` for a cached copy, or download manually from the [official install page](https://helpcenter.onlyoffice.com/docs/installation/docs-community-install-windows.aspx)).

## License

MIT (same as upstream [White-Egret/DSH-Desktop](https://github.com/White-Egret/DSH-Desktop), see [LICENSE](./LICENSE)).
