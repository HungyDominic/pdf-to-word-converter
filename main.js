// DocuA11y: the desktop app around the same page that runs in the browser.
// The page's files are served from app://local/ so workers, wasm and modules behave as on the web; nothing is loaded from the internet.
const {app, BrowserWindow, protocol, net, shell, Menu, ipcMain, dialog, nativeTheme} = require('electron');
// The app was called "PDF to Word Converter" before 1.0.7. Keep using that data folder so saved work, shortcuts and settings carry over.
app.setPath('userData', require('path').join(app.getPath('appData'), 'PDF to Word Converter'));
ipcMain.on('app-version', e => { e.returnValue = app.getVersion(); });
ipcMain.handle('capture', async e => { const w = BrowserWindow.fromWebContents(e.sender); return (await w.webContents.capturePage()).toPNG(); });
ipcMain.on('theme', (e, t) => { nativeTheme.themeSource = ['light', 'dark', 'system'].includes(t) ? t : 'system'; });
const path = require('path'), url = require('url'), fs = require('fs');
// files given on the command line, e.g. when a PDF, PowerPoint or picture is opened from Explorer with DocuA11y
const OPENABLE = /\.(pdf|pptx|png|jpe?g|jfif|gif|webp|bmp|tiff?)$/i;
const fileArgs = argv => argv.slice(1).filter(a => OPENABLE.test(a) && !a.startsWith('--') && fs.existsSync(a)).map(a => path.resolve(a));
let pending = fileArgs(process.argv), pageReady = false;
const sendFiles = list => { if (!list.length || !win) return; if (!pageReady) { pending.push(...list); return; }
  win.webContents.executeJavaScript(`window.openPaths && window.openPaths(${JSON.stringify(list)})`).catch(() => {}); };
// the window opens where it was last closed, at the same size
const STATE = () => path.join(app.getPath('userData'), 'window.json');
function loadBounds(){
  try { const b = JSON.parse(fs.readFileSync(STATE(), 'utf8')); const {screen} = require('electron');
    const area = screen.getDisplayMatching({x: b.x, y: b.y, width: b.width, height: b.height}).workArea;
    const onScreen = b.x < area.x + area.width - 80 && b.x + b.width > area.x + 80 && b.y >= area.y - 10 && b.y < area.y + area.height - 80;
    return onScreen ? b : {width: b.width, height: b.height, max: b.max}; } catch { return {}; }
}
function saveBounds(){ try { if (!win || win.isMinimized()) return; const b = win.getNormalBounds(); fs.writeFileSync(STATE(), JSON.stringify({...b, max: win.isMaximized()})); } catch {} }
const WEB = path.join(__dirname, 'web');

protocol.registerSchemesAsPrivileged([{scheme: 'app', privileges: {standard: true, secure: true, supportFetchAPI: true, corsEnabled: true, stream: true}}]);
if (!app.requestSingleInstanceLock()) app.quit();

let win = null;
function createWindow(){
  const b = loadBounds();
  win = new BrowserWindow({width: b.width || 1400, height: b.height || 920, ...(b.x != null ? {x: b.x, y: b.y} : {}), minWidth: 900, minHeight: 600, title: 'DocuA11y', backgroundColor: '#f4f6fb', show: false,
    icon: path.join(__dirname, 'build', 'icon.png'),
    webPreferences: {preload: path.join(__dirname, 'preload.js'), contextIsolation: false, nodeIntegration: false, sandbox: false, spellcheck: true}});
  win.once('ready-to-show', () => { if (b.max) win.maximize(); win.show(); });
  win.on('close', saveBounds);
  win.webContents.on('did-finish-load', () => { pageReady = true; const l = pending; pending = []; sendFiles(l); });
  win.webContents.on('did-start-loading', () => { pageReady = false; });
  // links to web pages open in the normal browser; the app window only ever shows the tool
  win.webContents.setWindowOpenHandler(({url: u}) => { if (/^https?:|^mailto:/.test(u)) shell.openExternal(u); return {action: 'deny'}; });
  win.webContents.on('will-navigate', (e, u) => { if (!u.startsWith('app://local/')) { e.preventDefault(); if (/^https?:/.test(u)) shell.openExternal(u); } });
  // a browser-style download (when saving straight to a folder is turned off) asks where to save
  win.webContents.session.on('will-download', (e, item) => { item.setSaveDialogOptions({defaultPath: path.join(app.getPath('downloads'), item.getFilename())}); });
  win.loadURL('app://local/index.html');
}

// Help menu items open the page's own manual, shortcut list and Settings
const pageCall = fn => win && win.webContents.executeJavaScript(`window.${fn} && window.${fn}()`).catch(() => {});
const template = [
  {label: 'File', submenu: [{label: 'Open file…', accelerator: 'CmdOrCtrl+O', registerAccelerator: false, click: () => pageCall('openFileDialog')}, {type: 'separator'}, {role: 'quit', label: 'Exit'}]},
  {label: 'Edit', submenu: [{role: 'cut'}, {role: 'copy'}, {role: 'paste'}, {role: 'selectAll'}]},
  {label: 'View', submenu: [{role: 'reload'}, {role: 'resetZoom'}, {role: 'zoomIn'}, {role: 'zoomOut'}, {type: 'separator'}, {role: 'togglefullscreen'}, {role: 'toggleDevTools'}]},
  {label: 'Help', submenu: [{label: 'User manual', click: () => pageCall('openManual')}, {label: 'Keyboard shortcuts', click: () => pageCall('showKeys')}, {label: 'Settings', click: () => pageCall('openSettings')}, {label: 'Welcome tour', click: () => pageCall('startTour')}, {label: 'Report a problem…', click: () => pageCall('openReport')}, {type: 'separator'}, {label: 'Check for updates', click: () => checkUpdates(true)}, {label: 'About', click: () => dialog.showMessageBox(win, {title: 'About', message: 'DocuA11y', detail: 'Version ' + app.getVersion() + '\nEverything runs on this computer. Nothing is uploaded.'})}]}
];

// release notes come from GitHub as HTML or Markdown; show them as plain text in the update box
function notesText(n){
  if (Array.isArray(n)) n = n.map(x => x && x.note || '').join('\n');
  if (!n) return '';
  const t = String(n).replace(/<\/(p|li|h\d)>/gi, '\n').replace(/<li[^>]*>/gi, '• ').replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, '')
    .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'")
    .replace(/^#+\s*/gm, '').replace(/^\s*[-*]\s+/gm, '• ').replace(/\*\*/g, '').replace(/\n{3,}/g, '\n\n').trim();
  return t ? t.slice(0, 1200) + '\n\n' : '';
}
// updates: on start the app looks for a newer version, downloads it in the background and offers to restart
let updater = null;
function checkUpdates(byHand){
  try { updater = updater || require('electron-updater').autoUpdater; } catch { return; }
  if (!app.isPackaged) { if (byHand) dialog.showMessageBox(win, {message: 'Updates are only checked in the installed app.'}); return; }
  updater.autoDownload = true;
  updater.autoInstallOnAppQuit = true; // "Later" installs quietly the next time the app is closed
  if (!updater._wired) { updater._wired = true;
    updater.on('update-downloaded', info => dialog.showMessageBox(win, {type: 'info', buttons: ['Restart to update', 'Later'], defaultId: 0, cancelId: 1, title: 'Update ready',
      message: `Version ${info.version} is ready.`, detail: notesText(info.releaseNotes) + 'Restart the app to finish updating. Save your work first: your blocks are kept, as always.'}).then(r => { if (r.response === 0) updater.quitAndInstall(true, true); }));
    updater.on('error', err => { if (updater._byHand) dialog.showMessageBox(win, {type: 'warning', message: 'Could not check for updates.', detail: String(err && err.message || err).slice(0, 300)}); });
    updater.on('update-not-available', () => { if (updater._byHand) dialog.showMessageBox(win, {message: 'You have the latest version (' + app.getVersion() + ').'}); });
  }
  updater._byHand = byHand;
  updater.checkForUpdates().catch(() => {});
}

app.whenReady().then(() => {
  protocol.handle('app', req => {
    const u = new URL(req.url); let p = decodeURIComponent(u.pathname); if (p === '/' || !p) p = '/index.html';
    const file = path.normalize(path.join(WEB, p));
    if (!file.startsWith(WEB)) return new Response('Not found', {status: 404});
    return net.fetch(url.pathToFileURL(file).toString());
  });
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
  createWindow();
  setTimeout(() => checkUpdates(false), 4000);
});
app.on('second-instance', (e, argv) => { if (win) { if (win.isMinimized()) win.restore(); win.focus(); sendFiles(fileArgs(argv)); } });
app.on('window-all-closed', () => app.quit());
