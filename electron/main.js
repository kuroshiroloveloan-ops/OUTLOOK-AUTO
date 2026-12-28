'use strict';

const { app, BrowserWindow, dialog, Menu, nativeImage, screen, shell, Tray } = require('electron');
const { spawn } = require('node:child_process');
const crypto = require('node:crypto');
const fs = require('node:fs');
const http = require('node:http');
const net = require('node:net');
const path = require('node:path');

const APP_TITLE = 'Outlook Work Assistant — Trợ Lý Mail & Nhắc Việc';
const APP_ID = 'com.vonmax.outlookworkassistant';

app.setAppUserModelId(APP_ID);
Menu.setApplicationMenu(null);

function parseCliFlagValue(flagName) {
  const idx = process.argv.indexOf(flagName);
  if (idx >= 0 && idx + 1 < process.argv.length) {
    return process.argv[idx + 1];
  }
  const pref = `${flagName}=`;
  const hit = process.argv.find((a) => a.startsWith(pref));
  return hit ? hit.slice(pref.length) : '';
}

const isSmokeTest = process.argv.includes('--electron-smoke-test');
const customDataDir = parseCliFlagValue('--data-dir');

if (!isSmokeTest) {
  const gotLock = app.requestSingleInstanceLock();
  if (!gotLock) {
    app.quit();
    process.exit(0);
  }
}

let mainWindow = null;
let popupWindow = null;
let tray = null;
let backendProcess = null;
let bridgeServer = null;
let backendPort = 0;
let isQuitting = false;
let minimizeToTray = true;

function resolveIconPath() {
  const candidates = app.isPackaged
    ? [
        path.join(process.resourcesPath, 'outlook-ai-logo.ico'),
        path.join(process.resourcesPath, 'backend', 'outlook-ai-logo.ico'),
      ]
    : [
        path.join(__dirname, '..', 'assets', 'outlook-ai-logo.ico'),
        path.join(__dirname, '..', 'dist', 'OutlookWorkAssistant', 'outlook-ai-logo.ico'),
      ];
  for (const p of candidates) {
    if (fs.existsSync(p)) return p;
  }
  return undefined;
}

function resolveBackendExecutable() {
  const candidates = app.isPackaged
    ? [
        path.join(process.resourcesPath, 'backend', 'OutlookWorkAssistant.exe'),
      ]
    : [
        path.join(__dirname, '..', 'dist', 'OutlookWorkAssistant', 'OutlookWorkAssistant.exe'),
      ];
  for (const p of candidates) {
    if (fs.existsSync(p)) return p;
  }
  throw new Error(`Không tìm thấy bộ xử lý Backend nhúng tại: ${candidates.join(' | ')}`);
}

function findAvailablePort(preferredPort = 8788) {
  return new Promise((resolve, reject) => {
    const tryBind = (portToTry) => {
      const srv = net.createServer();
      srv.unref();
      srv.on('error', () => {
        if (portToTry !== 0) {
          tryBind(0);
        } else {
          reject(new Error('Không thể cấp phát cổng cục bộ 127.0.0.1'));
        }
      });
      srv.listen(portToTry, '127.0.0.1', () => {
        const chosen = srv.address().port;
        srv.close(() => resolve(chosen));
      });
    };
    tryBind(preferredPort);
  });
}

function httpJsonRequest(method, urlStr, bodyObj = null, timeoutMs = 4000) {
  return new Promise((resolve, reject) => {
    const u = new URL(urlStr);
    const payload = bodyObj !== null ? Buffer.from(JSON.stringify(bodyObj), 'utf8') : null;
    const req = http.request(
      {
        hostname: '127.0.0.1',
        port: Number(u.port),
        path: u.pathname + u.search,
        method,
        timeout: timeoutMs,
        headers: payload
          ? {
              'Content-Type': 'application/json',
              'Content-Length': payload.length,
            }
          : {},
      },
      (res) => {
        const chunks = [];
        res.on('data', (c) => chunks.push(c));
        res.on('end', () => {
          const raw = Buffer.concat(chunks).toString('utf8');
          try {
            resolve({ status: res.statusCode || 0, data: raw ? JSON.parse(raw) : {} });
          } catch {
            resolve({ status: res.statusCode || 0, data: {} });
          }
        });
      }
    );
    req.on('timeout', () => req.destroy(new Error('Request timeout')));
    req.on('error', reject);
    if (payload) req.write(payload);
    req.end();
  });
}

function showAndFocusMainWindow(ensureMaximized = false) {
  if (!mainWindow || mainWindow.isDestroyed()) return;
  const wasHidden = !mainWindow.isVisible();
  if (mainWindow.isMinimized()) {
    mainWindow.restore();
  }
  if (wasHidden || ensureMaximized) {
    mainWindow.maximize();
  }
  if (!mainWindow.isVisible()) {
    mainWindow.show();
  }
  mainWindow.focus();
}

function openOrFocusReminderPopup() {
  if (isSmokeTest || backendPort <= 0) return;
  if (popupWindow && !popupWindow.isDestroyed()) {
    popupWindow.show();
    popupWindow.focus();
    return;
  }
  const display = screen.getPrimaryDisplay();
  const workArea = display ? display.workArea : { x: 0, y: 0, width: 1440, height: 860 };
  const w = 435;
  const h = 345;
  const x = Math.max(workArea.x + 16, workArea.x + workArea.width - w - 20);
  const y = Math.max(workArea.y + 16, workArea.y + workArea.height - h - 20);

  popupWindow = new BrowserWindow({
    title: '⏰ Nhắc Việc & Lịch Hẹn Outlook',
    width: w,
    height: h,
    x,
    y,
    alwaysOnTop: true,
    resizable: true,
    autoHideMenuBar: true,
    icon: resolveIconPath(),
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });

  popupWindow.on('close', (ev) => {
    if (!isQuitting && popupWindow && !popupWindow.isDestroyed()) {
      ev.preventDefault();
      popupWindow.hide();
    }
  });
  popupWindow.on('closed', () => {
    popupWindow = null;
  });
  popupWindow
    .loadURL(`http://127.0.0.1:${backendPort}/popup?t=${Date.now()}`, {
      extraHeaders: 'pragma: no-cache\nCache-Control: no-cache\n',
    })
    .catch(() => {});
}

function startLocalElectronBridge() {
  const token = crypto.randomBytes(24).toString('hex');
  return new Promise((resolve, reject) => {
    const srv = http.createServer((req, res) => {
      if (req.method !== 'POST' || req.headers['x-bridge-token'] !== token) {
        res.writeHead(403, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ ok: false }));
        return;
      }
      const chunks = [];
      req.on('data', (c) => chunks.push(c));
      req.on('end', async () => {
        let body = {};
        try {
          body = JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}');
        } catch {
          body = {};
        }

        let out = { ok: true };
        try {
          if (req.url === '/pick-folder') {
            showAndFocusMainWindow();
            const pick = await dialog.showOpenDialog(mainWindow, {
              title: 'Chọn thư mục lưu file / đọc kho mail',
              defaultPath: body.default_dir || undefined,
              properties: ['openDirectory', 'createDirectory'],
            });
            out = {
              ok: !pick.canceled && pick.filePaths.length > 0,
              path: !pick.canceled && pick.filePaths[0] ? pick.filePaths[0] : '',
            };
          } else if (req.url === '/pick-pst') {
            showAndFocusMainWindow();
            const pick = await dialog.showOpenDialog(mainWindow, {
              title: 'Chọn tệp dữ liệu Outlook (.PST)',
              defaultPath: body.default_dir || undefined,
              properties: ['openFile'],
              filters: [
                { name: 'Outlook Data Files (*.pst)', extensions: ['pst'] },
                { name: 'All Files (*.*)', extensions: ['*'] },
              ],
            });
            out = {
              ok: !pick.canceled && pick.filePaths.length > 0,
              path: !pick.canceled && pick.filePaths[0] ? pick.filePaths[0] : '',
            };
          } else if (req.url === '/show-popup') {
            openOrFocusReminderPopup();
          } else if (req.url === '/focus-main') {
            showAndFocusMainWindow(true);
          } else if (req.url === '/quit-for-update') {
            isQuitting = true;
            setTimeout(() => {
              stopBackendAndBridge();
              app.quit();
            }, 250);
          }
        } catch (err) {
          out = { ok: false, error: String(err && err.message ? err.message : err) };
        }

        const buf = Buffer.from(JSON.stringify(out), 'utf8');
        res.writeHead(200, {
          'Content-Type': 'application/json; charset=utf-8',
          'Content-Length': buf.length,
        });
        res.end(buf);
      });
    });

    srv.on('error', reject);
    srv.listen(0, '127.0.0.1', () => {
      bridgeServer = srv;
      resolve({ port: srv.address().port, token });
    });
  });
}

function buildLoadingSplashDataUrl() {
  const html = `<!doctype html><html lang="vi"><head><meta charset="utf-8"><title>${APP_TITLE}</title>
  <style>
    body{margin:0;height:100vh;display:flex;flex-direction:column;align-items:center;justify-content:center;
      background:#f8fafc;color:#0f172a;font-family:'Segoe UI',system-ui,sans-serif;gap:12px;}
    .spin{width:34px;height:34px;border:3px solid #cbd5e1;border-top-color:#0d9488;border-radius:50%;
      animation:r .75s linear infinite;}
    @keyframes r{to{transform:rotate(360deg)}}
    .t{font-size:16px;font-weight:700;color:#0f172a;}
    .s{font-size:13px;color:#64748b;}
  </style></head><body>
    <div class="spin"></div>
    <div class="t">Trợ Lý Outlook AI</div>
    <div class="s">Đang khởi tạo hộp thư...</div>
  </body></html>`;
  return `data:text/html;charset=utf-8,${encodeURIComponent(html)}`;
}

async function waitForBackendHealth(port, timeoutMs = 30000) {
  const deadline = Date.now() + timeoutMs;
  let lastErr = null;
  while (Date.now() < deadline) {
    if (backendProcess && backendProcess.exitCode !== null) {
      throw new Error(`Bộ xử lý Backend đã dừng sớm (mã ${backendProcess.exitCode}).`);
    }
    try {
      const res = await httpJsonRequest('GET', `http://127.0.0.1:${port}/api/health`, null, 1800);
      if (res.status === 200 && res.data && res.data.ok) {
        if (res.data.settings && typeof res.data.settings.minimize_to_tray_on_close === 'boolean') {
          minimizeToTray = res.data.settings.minimize_to_tray_on_close;
        }
        return res.data;
      }
    } catch (err) {
      lastErr = err;
    }
    await new Promise((r) => setTimeout(r, 120));
  }
  throw new Error(`Quá thời gian chờ khởi động Backend tại cổng ${port}: ${lastErr ? lastErr.message : ''}`);
}

function setupSystemTray() {
  if (isSmokeTest || tray) return;
  const icoPath = resolveIconPath();
  if (!icoPath) return;
  try {
    const img = nativeImage.createFromPath(icoPath);
    tray = new Tray(img);
    tray.setToolTip('Outlook Work Assistant — Đang canh mail & nhắc hẹn');
    const contextMenu = Menu.buildFromTemplate([
      {
        label: 'Mở Trợ Lý Outlook AI',
        click: () => showAndFocusMainWindow(true),
      },
      {
        label: 'Quét mail mới ngay',
        click: () => {
          if (backendPort > 0) {
            httpJsonRequest('POST', `http://127.0.0.1:${backendPort}/api/sync/run`, { async_run: true }).catch(() => {});
          }
        },
      },
      {
        label: 'Hiện cửa sổ Nhắc hẹn',
        click: () => {
          if (backendPort > 0) {
            httpJsonRequest('POST', `http://127.0.0.1:${backendPort}/api/reminders/test-popup`, {}).catch(() => {});
          }
        },
      },
      {
        label: 'Kiểm tra & Cập nhật bản mới...',
        click: () => {
          showAndFocusMainWindow();
          if (mainWindow && !mainWindow.isDestroyed()) {
            mainWindow.webContents.executeJavaScript(
              "document.getElementById('btnCheckAppUpdate') && document.getElementById('btnCheckAppUpdate').click();"
            ).catch(() => {});
          }
        },
      },
      { type: 'separator' },
      {
        label: 'Thoát hẳn phần mềm',
        click: () => {
          isQuitting = true;
          app.quit();
        },
      },
    ]);
    tray.setContextMenu(contextMenu);
    tray.on('click', () => showAndFocusMainWindow(true));
    tray.on('double-click', () => showAndFocusMainWindow(true));
  } catch {
    tray = null;
  }
}

function stopBackendAndBridge() {
  if (bridgeServer) {
    try {
      bridgeServer.close();
    } catch {}
    bridgeServer = null;
  }
  if (backendProcess && backendProcess.exitCode === null) {
    try {
      backendProcess.kill();
    } catch {}
  }
  backendProcess = null;
}

app.on('second-instance', () => {
  showAndFocusMainWindow(true);
});

app.on('before-quit', () => {
  isQuitting = true;
  stopBackendAndBridge();
});

app.whenReady().then(async () => {
  const icoPath = resolveIconPath();
  mainWindow = new BrowserWindow({
    title: APP_TITLE,
    width: 1440,
    height: 900,
    minWidth: 1020,
    minHeight: 650,
    show: false,
    autoHideMenuBar: true,
    backgroundColor: '#f8fafc',
    icon: icoPath,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });

  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    if (url.startsWith(`http://127.0.0.1:${backendPort}`)) {
      return { action: 'allow' };
    }
    if (/^https?:\/\//i.test(url)) {
      shell.openExternal(url).catch(() => {});
    }
    return { action: 'deny' };
  });

  mainWindow.on('close', async (ev) => {
    if (isQuitting || isSmokeTest) return;
    try {
      const h = await httpJsonRequest('GET', `http://127.0.0.1:${backendPort}/api/health`, null, 800);
      if (h.status === 200 && h.data && h.data.settings) {
        minimizeToTray = Boolean(h.data.settings.minimize_to_tray_on_close);
      }
    } catch {}
    if (minimizeToTray && tray) {
      ev.preventDefault();
      mainWindow.hide();
    } else {
      isQuitting = true;
    }
  });

  if (!isSmokeTest) {
    mainWindow.maximize();
    if (!mainWindow.isVisible()) {
      mainWindow.show();
    }
    mainWindow.loadURL(buildLoadingSplashDataUrl()).catch(() => {});
  }

  try {
    const bridge = await startLocalElectronBridge();
    backendPort = await findAvailablePort(isSmokeTest ? 0 : 8788);
    const backendExe = resolveBackendExecutable();

    const backendArgs = [
      '--backend-server',
      '--port',
      String(backendPort),
      '--parent-pid',
      String(process.pid),
      '--electron-bridge-port',
      String(bridge.port),
      '--electron-bridge-token',
      bridge.token,
    ];
    if (customDataDir) {
      backendArgs.push('--data-dir', customDataDir);
    }
    if (isSmokeTest) {
      backendArgs.push('--smoke-test');
    }

    const outerHostExe = process.env.PORTABLE_EXECUTABLE_FILE || process.execPath;
    const isPortableRun = Boolean(process.env.PORTABLE_EXECUTABLE_FILE);
    backendProcess = spawn(backendExe, backendArgs, {
      cwd: path.dirname(backendExe),
      windowsHide: true,
      stdio: 'ignore',
      env: {
        ...process.env,
        OWA_HOST_EXE: outerHostExe,
        OWA_IS_PORTABLE: isPortableRun ? '1' : '0',
      },
    });

    const health = await waitForBackendHealth(backendPort, 35000);
    setupSystemTray();
    await mainWindow.webContents.session.clearCache().catch(() => {});
    const verParam = encodeURIComponent((health && health.app_version) || String(Date.now()));
    await mainWindow.loadURL(`http://127.0.0.1:${backendPort}/?v=${verParam}`, {
      extraHeaders: 'pragma: no-cache\nCache-Control: no-cache\n',
    });

    if (isSmokeTest) {
      mainWindow.setContentSize(1366, 740);
      await new Promise((r) => setTimeout(r, 900));
      const domVerify = await mainWindow.webContents.executeJavaScript(`(() => {
        const tb = document.querySelector('.topbar');
        const sb = document.querySelector('.search-box');
        return {
          title: document.title,
          hasSyncBtn: Boolean(document.getElementById('btnSyncNow')),
          hasMoreActionsBtn: Boolean(document.getElementById('btnToggleDetailMoreActions')),
          hasCompactReaderBtn: Boolean(document.getElementById('btnToggleCompactReader')),
          hasUpdateBtn: Boolean(document.getElementById('btnCheckAppUpdate')),
          topbarClientW: tb ? tb.clientWidth : 0,
          topbarScrollW: tb ? tb.scrollWidth : 0,
          topbarFits1366: tb ? tb.scrollWidth <= tb.clientWidth + 1 : false,
          searchBoxW: sb ? Math.round(sb.getBoundingClientRect().width) : 0,
          isElectronFlag: Boolean(window.electronDesktop && window.electronDesktop.isElectron),
          electronVersion: (window.electronDesktop && window.electronDesktop.versions && window.electronDesktop.versions.electron) || ''
        };
      })()`);
      const outDir = customDataDir || app.getPath('temp');
      fs.mkdirSync(outDir, { recursive: true });
      fs.writeFileSync(
        path.join(outDir, 'electron_smoke_ok.json'),
        JSON.stringify({ ok: true, backendPort, health, domVerify }, null, 2),
        'utf8'
      );
      isQuitting = true;
      stopBackendAndBridge();
      app.exit(0);
    }
  } catch (err) {
    const msg = String(err && err.message ? err.message : err);
    if (isSmokeTest) {
      console.error('ELECTRON_SMOKE_FAILED:', msg);
      isQuitting = true;
      stopBackendAndBridge();
      app.exit(1);
      return;
    }
    dialog.showErrorBox('Không thể khởi động Trợ Lý Outlook AI', msg);
    isQuitting = true;
    stopBackendAndBridge();
    app.quit();
  }
});
