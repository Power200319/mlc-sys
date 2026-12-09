# MLCIS Gradebook Desktop App

The Electron app serves the React build locally and starts a private Django
backend on `127.0.0.1`. API traffic and downloads stay on the same computer.
The backend stores temporary jobs under Electron's user data directory.

## Run on this development computer

Install the desktop backend dependencies once:

```sh
cd backend
python3 -m venv .venv
. .venv/bin/activate
pip install -r requirements-desktop.txt
cd ../frontend
npm install
npm run desktop:dev
```

On Windows, activate the virtual environment with
`.venv\\Scripts\\activate` instead.

## Build an installer

Build the backend sidecar on the target operating system:

```sh
cd backend
. .venv/bin/activate
python build_desktop.py
```

Then build the Electron installer:

```sh
cd ../frontend
npm run desktop:package
```

Installers are written to `frontend/release`. Build each platform on that
platform: macOS creates a `.dmg`, Windows creates an `.exe` installer, and
Linux creates an AppImage. macOS distribution outside the development
computer requires Apple signing and notarization for a clean install flow.

On Windows, run `build-windows-desktop.ps1` from the project root in PowerShell.
To build it in GitHub instead, push the project and run **Build Windows desktop
installer** from the repository's Actions page; the `.exe` will be available as
the `mlcis-gradebook-windows` workflow artifact.

## Publish and receive Windows updates

Windows apps check the public GitHub Releases page when they start. When a new
release is found, the app asks whether to download it, then asks whether to
restart and install it. To publish a release, update `frontend/package.json`
to a new version (for example `1.0.2`), commit and push it, then push the
matching tag (`v1.0.2`). The **Release Windows desktop app** workflow builds
the installer and publishes the release assets and update metadata. The first
auto-update-enabled release is `1.0.1`. Because the `1.0.1` release metadata
uses an incorrect installer URL, users on `1.0.0` or `1.0.1` should install
`1.0.2` manually once. Later versions can be installed inside the app after it
detects a release. While downloading, a progress window shows percentage,
transfer speed, and approximate time remaining.

The macOS build does not auto-update because the app is not Apple-signed yet.

The app uses locally installed fonts and office conversion tools when a report
workflow needs them. The Mac build can use macOS Khmer fonts; Windows builds
need a Khmer font such as Khmer UI installed. Legacy Early Years `.xls`
conversion still needs LibreOffice Calc installed.
