const { app, BrowserWindow, dialog } = require('electron')
const { spawn } = require('node:child_process')
const fs = require('node:fs')
const http = require('node:http')
const path = require('node:path')
const net = require('node:net')

let backendProcess
let localServer
let windowRef
let backendPort
let quitting = false
let updatePromptOpen = false
let updateProgressWindow
let updateProgressState

const singleInstance = app.requestSingleInstanceLock()
if (!singleInstance) app.quit()

function listenOnFreePort(server) {
  return new Promise((resolve, reject) => {
    server.once('error', reject)
    server.listen(0, '127.0.0.1', () => {
      server.removeListener('error', reject)
      resolve(server.address().port)
    })
  })
}

function chooseBackendPort() {
  return new Promise((resolve, reject) => {
    const probe = net.createServer()
    probe.once('error', reject)
    probe.listen(0, '127.0.0.1', () => {
      const { port } = probe.address()
      probe.close((error) => error ? reject(error) : resolve(port))
    })
  })
}

function launchBackend() {
  const projectRoot = path.resolve(__dirname, '../..')
  const backendRoot = path.join(projectRoot, 'backend')
  const dataDirectory = app.getPath('userData')
  const environment = {
    ...process.env,
    PORT: String(backendPort),
    DEBUG: 'False',
    MLCIS_DESKTOP_MODE: '1',
    MLCIS_DESKTOP_DATA_DIR: dataDirectory,
    ALLOWED_HOSTS: '127.0.0.1,localhost',
    DATABASE_URL: '',
    SECRET_KEY: `mlcis-desktop-${app.getVersion()}-${process.pid}`,
  }

  if (app.isPackaged) {
    const executableName = process.platform === 'win32' ? 'mlcis-backend.exe' : 'mlcis-backend'
    const executable = path.join(process.resourcesPath, 'backend', executableName)
    if (!fs.existsSync(executable)) {
      throw new Error(`Desktop backend is missing: ${executable}`)
    }
    backendProcess = spawn(executable, [], { cwd: path.dirname(executable), env: environment, windowsHide: true })
  } else {
    const pythonCandidates = process.platform === 'win32'
      ? [path.join(backendRoot, '.venv', 'Scripts', 'python.exe'), 'python']
      : [path.join(backendRoot, '.venv', 'bin', 'python'), 'python3']
    const python = pythonCandidates.find((candidate) => candidate.includes(path.sep) ? fs.existsSync(candidate) : true)
    if (!python) throw new Error('Python 3 is required to run the desktop app in development.')
    backendProcess = spawn(python, [path.join(backendRoot, 'desktop_backend.py')], {
      cwd: backendRoot,
      env: environment,
      windowsHide: true,
    })
  }

  const logPath = path.join(dataDirectory, 'desktop-backend.log')
  const log = fs.createWriteStream(logPath, { flags: 'a' })
  backendProcess.stdout?.pipe(log)
  backendProcess.stderr?.pipe(log)
  backendProcess.on('error', (error) => log.write(`\nBackend process error: ${error.message}\n`))
  backendProcess.on('exit', (code) => {
    log.write(`\nBackend exited with code ${code}\n`)
    if (!quitting && windowRef) {
      windowRef.webContents.send('backend-stopped')
    }
  })
}

function startLocalWebServer() {
  const staticRoot = path.join(app.getAppPath(), 'dist')
  const contentTypes = {
    '.css': 'text/css; charset=utf-8',
    '.html': 'text/html; charset=utf-8',
    '.ico': 'image/x-icon',
    '.jpg': 'image/jpeg',
    '.jpeg': 'image/jpeg',
    '.js': 'text/javascript; charset=utf-8',
    '.json': 'application/json; charset=utf-8',
    '.png': 'image/png',
    '.svg': 'image/svg+xml',
    '.webmanifest': 'application/manifest+json',
    '.woff2': 'font/woff2',
  }

  localServer = http.createServer((request, response) => {
    const requestUrl = new URL(request.url || '/', 'http://127.0.0.1')
    if (requestUrl.pathname === '/api' || requestUrl.pathname.startsWith('/api/')) {
      const proxyRequest = http.request({
        hostname: '127.0.0.1',
        port: backendPort,
        path: requestUrl.pathname + requestUrl.search,
        method: request.method,
        headers: { ...request.headers, host: `127.0.0.1:${backendPort}` },
      }, (proxyResponse) => {
        response.writeHead(proxyResponse.statusCode || 502, proxyResponse.headers)
        proxyResponse.pipe(response)
      })
      proxyRequest.on('error', () => {
        if (!response.headersSent) response.writeHead(502, { 'content-type': 'application/json' })
        response.end(JSON.stringify({ error: 'មិនអាចភ្ជាប់ទៅ backend ក្នុងកុំព្យូទ័រនេះបានទេ។ សូមបិទ និងបើកកម្មវិធីឡើងវិញ។' }))
      })
      request.pipe(proxyRequest)
      return
    }

    if (request.method !== 'GET' && request.method !== 'HEAD') {
      response.writeHead(405).end()
      return
    }

    let pathname
    try {
      pathname = decodeURIComponent(requestUrl.pathname)
    } catch {
      response.writeHead(400).end()
      return
    }
    let filePath = pathname === '/'
      ? path.resolve(staticRoot, 'index.html')
      : path.resolve(staticRoot, `.${pathname}`)
    if (!filePath.startsWith(`${path.resolve(staticRoot)}${path.sep}`) && filePath !== path.resolve(staticRoot, 'index.html')) {
      response.writeHead(403).end()
      return
    }
    if (!fs.existsSync(filePath) || !fs.statSync(filePath).isFile()) filePath = path.join(staticRoot, 'index.html')
    response.writeHead(200, {
      'content-type': contentTypes[path.extname(filePath).toLowerCase()] || 'application/octet-stream',
      'x-content-type-options': 'nosniff',
      'cache-control': path.basename(filePath) === 'index.html' ? 'no-cache' : 'public, max-age=31536000, immutable',
    })
    if (request.method === 'HEAD') response.end()
    else fs.createReadStream(filePath).pipe(response)
  })

  return listenOnFreePort(localServer)
}

async function waitForBackend() {
  const healthUrl = `http://127.0.0.1:${backendPort}/api/health/`
  const deadline = Date.now() + 60_000
  while (Date.now() < deadline) {
    if (backendProcess?.exitCode !== null && backendProcess?.exitCode !== undefined) {
      throw new Error('The local backend stopped while starting. See desktop-backend.log in the app data folder.')
    }
    try {
      const response = await fetch(healthUrl, { signal: AbortSignal.timeout(1500) })
      if (response.ok) return
    } catch {}
    await new Promise((resolve) => setTimeout(resolve, 400))
  }
  throw new Error('The local backend did not start within 60 seconds. See desktop-backend.log in the app data folder.')
}

async function createWindow() {
  backendPort = await chooseBackendPort()
  launchBackend()
  await waitForBackend()
  const webPort = await startLocalWebServer()
  windowRef = new BrowserWindow({
    width: 1440,
    height: 960,
    minWidth: 1024,
    minHeight: 720,
    show: false,
    backgroundColor: '#f3f5f9',
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  windowRef.once('ready-to-show', () => windowRef.show())
  windowRef.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
  await windowRef.loadURL(`http://127.0.0.1:${webPort}/`)
}

function renderUpdateProgress() {
  if (!updateProgressWindow || updateProgressWindow.isDestroyed() || !updateProgressState) return
  const payload = JSON.stringify(updateProgressState)
  updateProgressWindow.webContents.executeJavaScript(`window.setUpdateProgress(${payload})`).catch(() => {})
}

function showUpdateProgress(version) {
  updateProgressState = { version, percent: 0, transferred: 0, total: 0, bytesPerSecond: 0 }
  updateProgressWindow = new BrowserWindow({
    width: 520,
    height: 300,
    parent: windowRef,
    show: false,
    resizable: false,
    minimizable: false,
    maximizable: false,
    autoHideMenuBar: true,
    title: 'កំពុងទាញយកកំណែថ្មី',
    backgroundColor: '#f3f5f9',
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  updateProgressWindow.once('ready-to-show', () => updateProgressWindow?.show())
  updateProgressWindow.webContents.once('did-finish-load', renderUpdateProgress)
  updateProgressWindow.loadFile(path.join(__dirname, 'update-progress.html')).catch((error) => {
    fs.appendFile(path.join(app.getPath('userData'), 'desktop-updates.log'), `Update progress window failed: ${error.message}\n`, () => {})
  })
}

function closeUpdateProgress() {
  if (updateProgressWindow && !updateProgressWindow.isDestroyed()) updateProgressWindow.close()
  updateProgressWindow = undefined
  updateProgressState = undefined
  if (windowRef && !windowRef.isDestroyed()) windowRef.setProgressBar(-1)
}

function setupWindowsAutoUpdater() {
  if (!app.isPackaged || process.platform !== 'win32') return

  const { autoUpdater } = require('electron-updater')
  autoUpdater.autoDownload = false
  autoUpdater.autoInstallOnAppQuit = true
  // Releases are public, so do not forward any headers across GitHub/CDN redirects.
  autoUpdater.crossOriginHeaders = () => []

  const logPath = path.join(app.getPath('userData'), 'desktop-updates.log')
  const log = (message) => fs.appendFile(logPath, `${new Date().toISOString()} ${message}\n`, () => {})

  autoUpdater.on('error', (error) => {
    log(`Update check failed: ${error.message}`)
    if (updateProgressWindow) {
      closeUpdateProgress()
      if (windowRef && !windowRef.isDestroyed()) {
        dialog.showMessageBox(windowRef, {
          type: 'error',
          title: 'ទាញយកកំណែថ្មីមិនបាន',
          message: 'ទាញយកកំណែថ្មីមិនបានសម្រេច។',
          detail: 'សូមពិនិត្យអ៊ីនធឺណិត ហើយសាកល្បងម្ដងទៀតនៅពេលក្រោយ។',
          buttons: ['យល់ព្រម'],
        })
      }
    }
  })
  autoUpdater.on('download-progress', (progress) => {
    updateProgressState = {
      version: updateProgressState?.version || app.getVersion(),
      percent: Math.max(0, Math.min(100, progress.percent || 0)),
      transferred: progress.transferred || 0,
      total: progress.total || 0,
      bytesPerSecond: progress.bytesPerSecond || 0,
    }
    windowRef?.setProgressBar(updateProgressState.percent / 100)
    renderUpdateProgress()
  })
  autoUpdater.on('update-available', async (info) => {
    if (updatePromptOpen || !windowRef || windowRef.isDestroyed()) return
    updatePromptOpen = true
    try {
      const choice = await dialog.showMessageBox(windowRef, {
        type: 'info',
        title: 'មានកំណែថ្មី',
        message: `មាន MLCIS Gradebook កំណែ ${info.version}។`,
        detail: 'តើអ្នកចង់ទាញយកកំណែថ្មីឥឡូវនេះទេ? កម្មវិធីនឹងនៅតែអាចប្រើបានពេលកំពុងទាញយក។',
        buttons: ['ទាញយក', 'ពេលក្រោយ'],
        defaultId: 0,
        cancelId: 1,
      })
      if (choice.response === 0) {
        showUpdateProgress(info.version)
        await autoUpdater.downloadUpdate()
      }
    } catch (error) {
      log(`Could not start update download: ${error instanceof Error ? error.message : String(error)}`)
      if (updateProgressWindow) closeUpdateProgress()
    } finally {
      updatePromptOpen = false
    }
  })

  autoUpdater.on('update-downloaded', async (info) => {
    closeUpdateProgress()
    if (!windowRef || windowRef.isDestroyed()) return
    const choice = await dialog.showMessageBox(windowRef, {
      type: 'info',
      title: 'កំណែថ្មីរួចរាល់',
      message: `បានទាញយក MLCIS Gradebook កំណែ ${info.version} រួចហើយ។`,
      detail: 'ចុច Restart now ដើម្បីបិទ បញ្ចូលកំណែថ្មី ហើយបើកកម្មវិធីឡើងវិញ។ អ្នកក៏អាចបិទកម្មវិធីពេលក្រោយបានដែរ។',
      buttons: ['Restart now', 'ពេលក្រោយ'],
      defaultId: 0,
      cancelId: 1,
    })
    if (choice.response === 0) autoUpdater.quitAndInstall()
  })

  setTimeout(() => {
    autoUpdater.checkForUpdates().catch((error) => log(`Update check failed: ${error.message}`))
  }, 5000)
}

app.whenReady().then(async () => {
  try {
    await createWindow()
    setupWindowsAutoUpdater()
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error)
    dialog.showErrorBox('MLCIS Gradebook could not start', message)
    app.quit()
  }
})

app.on('second-instance', () => windowRef?.focus())
app.on('before-quit', () => {
  quitting = true
  if (backendProcess && backendProcess.exitCode === null) backendProcess.kill('SIGTERM')
  if (localServer?.listening) localServer.close()
})

app.on('window-all-closed', () => app.quit())
