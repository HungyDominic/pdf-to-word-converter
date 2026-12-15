// Building the Windows installer on Linux: electron-builder normally runs the installer in Wine to get the uninstaller out of it.
// Wine does not run in this build machine, so use electron-builder's own reader that pulls the uninstaller out of the file instead.
const fs = require('fs'), f = require.resolve('app-builder-lib/out/targets/nsis/NsisTarget.js');
const s = fs.readFileSync(f, 'utf8'), t = s.replace('if ((0, macosVersion_1.isMacOsCatalina)()) {', 'if (true) {');
if (s !== t) { fs.writeFileSync(f, t); console.log('patched'); } else console.log(s.includes('if (true) {') ? 'already patched' : 'pattern not found');
