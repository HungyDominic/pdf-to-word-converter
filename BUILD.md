# Building the Windows installer

1. Put the tool's current files in `web/` (index.html, app.js, tagpdf.js, ocr.js, pptx.js, imgpdf.js, sample.pdf, sample-pptx.txt, lib/).
2. Raise `version` in package.json (for example 1.0.1). The updater only offers a higher version.
3. `npm ci`, then `node fix-builder.js` (only needed when building on Linux or macOS).
4. Linux: install `nsis` and run `USE_SYSTEM_MAKENSIS=true npx electron-builder --win --x64 --publish never`. On Windows, run `npx electron-builder --win --x64 --publish never`.
5. Upload these three files from `dist/` to a new GitHub release tagged `v<version>` in HungyDominic/pdf-to-word-converter: `PDF-to-Word-Converter-Setup-<version>.exe`, its `.blockmap` and `latest.yml`.
