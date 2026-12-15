// Without Wine, electron-builder cannot set the .exe's icon and version details on Linux; resedit (plain JavaScript) does it here.
const fs = require('fs'), path = require('path'), ResEdit = require('resedit');
exports.default = async ctx => {
  if (ctx.electronPlatformName !== 'win32') return;
  const exe = path.join(ctx.appOutDir, ctx.packager.appInfo.productFilename + '.exe');
  const res = ResEdit.NtExecutableResource.from(ResEdit.NtExecutable.from(fs.readFileSync(exe), {ignoreCert: true}));
  const ico = ResEdit.Data.IconFile.from(fs.readFileSync(path.join(__dirname, 'build', 'icon.ico')));
  const groups = ResEdit.Resource.IconGroupEntry.fromEntries(res.entries);
  const id = groups.length ? groups[0].id : 1, lang = groups.length ? groups[0].lang : 1033;
  ResEdit.Resource.IconGroupEntry.replaceIconsForResource(res.entries, id, lang, ico.icons.map(i => i.data));
  const vi = ResEdit.Resource.VersionInfo.fromEntries(res.entries)[0];
  const v = ctx.packager.appInfo.version.split('.').map(Number);
  vi.setFileVersion(v[0], v[1], v[2], 0, 1033); vi.setProductVersion(v[0], v[1], v[2], 0, 1033);
  vi.setStringValues({lang: 1033, codepage: 1200}, {FileDescription: 'PDF to Word Converter', ProductName: 'PDF to Word Converter', CompanyName: 'Dom', OriginalFilename: 'PDF to Word Converter.exe', InternalName: 'PDF to Word Converter', LegalCopyright: '© 2026 Dom'});
  vi.outputToResourceEntries(res.entries);
  const out = ResEdit.NtExecutable.from(fs.readFileSync(exe), {ignoreCert: true}); res.outputResource(out);
  fs.writeFileSync(exe, Buffer.from(out.generate()));
};
