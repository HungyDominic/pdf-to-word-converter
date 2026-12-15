# DocuA11y

DocuA11y (formerly PDF to Word Converter) is a Windows app that turns PDFs, PowerPoint files and scanned pictures into accessible Word documents and tagged PDFs. Everything runs on your computer; nothing is uploaded.

## Install

Download the latest `DocuA11y-Setup-x.y.z.exe` from [Releases](../../releases/latest) and run it. Windows may show "Windows protected your PC": choose **More info**, then **Run anyway**.

After that, the app updates itself. When a new version is out it downloads quietly and offers **Restart to update**. You can also use **Help → Check for updates**.

## Releasing a new version

1. Put the changes in `web/` (the tool) or the app files.
2. Write what's new in `build/release-notes.md` and add it to `CHANGELOG.md`.
3. Raise `version` in `package.json` and push to `main`.

GitHub Actions then builds the installer and publishes the release with those notes. See [CHANGELOG.md](CHANGELOG.md) for past changes.
