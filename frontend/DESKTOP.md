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

The app uses locally installed fonts and office conversion tools when a report
workflow needs them. The Mac build can use macOS Khmer fonts; Windows builds
need a Khmer font such as Khmer UI installed. Legacy Early Years `.xls`
conversion still needs LibreOffice Calc installed.
