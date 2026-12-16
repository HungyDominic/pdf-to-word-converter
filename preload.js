// Gives the page the same "desktop" helpers it uses when installed from Claude: save files to a folder, read installed fonts,
// open a saved file or its folder. Only the tool's own page (app://local) runs here.
const fs = require('fs'), fsp = fs.promises, os = require('os'), path = require('path'), {shell, ipcRenderer, webUtils} = require('electron');
// the page's Appearance setting also sets the window frame and menus to light or dark
window.__setNativeTheme = t => ipcRenderer.send('theme', t);
const full = p => path.resolve(String(p).replace(/^~(?=$|[\\/])/, os.homedir()));
const desktop = {
  Menu: {}, app: {dock: {setIcon: async () => {}}, version: ipcRenderer.sendSync('app-version')},
  os: {platform: async () => process.platform, release: `Windows ${os.release()}`},
  // Report a problem: a picture of the app window, as PNG bytes
  captureWindow: async () => new Uint8Array(await ipcRenderer.invoke('capture')),
  fs: {
    exists: async p => { try { await fsp.access(full(p)); return true; } catch { return false; } },
    mkdir: async (p, o) => { await fsp.mkdir(full(p), o); },
    writeFile: async (p, data) => { await fsp.writeFile(full(p), Buffer.from(data)); },
    readFile: async p => new Uint8Array(await fsp.readFile(full(p))),
    realpath: async p => fsp.realpath(full(p)),
    stat: async p => { const s = await fsp.stat(full(p)); return {isFile: s.isFile(), isDirectory: s.isDirectory(), size: s.size}; },
    readdir: async p => (await fsp.readdir(full(p), {withFileTypes: true})).map(e => ({name: e.name, isFile: e.isFile(), isDirectory: e.isDirectory()}))
  },
  // the full path of a file the person picked or dropped, so Recent files can reopen it later
  pathFor: f => { try { return webUtils.getPathForFile(f) || ''; } catch { return ''; } },
  shell: {openPath: async p => { const e = await shell.openPath(full(p)); if (e) throw new Error(e); }, showItemInFolder: async p => shell.showItemInFolder(full(p))}
};
window.claude = {use: async name => name === 'desktop' ? desktop : null};
window.__desktopApp = true;
