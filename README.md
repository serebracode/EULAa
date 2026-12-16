# EULAa

[Русский](README.ru.md) · **English**

By Denis Serebryakov · [SerebroCode](https://serebryakov.com)

EULAa is a local Word add-in for marking DOCX templates, choosing rights blocks, and assembling the contract, invoice, and acceptance certificate into **one DOCX file**. The helper opens the finished document in Word.

The current interface is an Office.js task pane for Word on macOS. VBA/DOTM remains a separate fallback. Electron, Vercel, and a mandatory online service are not used.

## Verified

- Word for Mac 16.115.3 completed template marking, rights selection, one-file assembly, and automatic opening.
- The output contains contract pages 1–8, invoice page 9, and acceptance certificate page 10, separated by page breaks.
- Amounts, amount-in-words, field checks, rights dependencies, numbering, and Word PDF export were checked.
- Automated pane tests pass in Russian and English at 320 and 480 px, in light and dark themes.

Windows, Pages, and Google Docs integrations are not implemented yet.

## Quick start on macOS

1. Build or open `release/word-panel/EULAa.pkg`.
2. Install it by double-clicking the package.
3. Restart Word with documents saved, then open a DOCX template. The installer has already prepared the local service and Word manifest.
4. Mark fields and the Article 3 insertion point in the Template tab. Save the template to the local library.
5. In the Licence tab, select the rights blocks, fill the fields, choose **Check**, and then **Build one DOCX**.
6. The helper saves and opens `Contract <number>.docx` in the library `output` folder. The single file contains contract, invoice, and acceptance certificate.

The pane supports RU and EN. **Auto** follows Word’s display language, with English as the fallback. The choice is stored locally. Short explanations are available through the `?` buttons.

See [docs/quick-start.md](docs/quick-start.md), [docs/word-installer.md](docs/word-installer.md), and [docs/troubleshooting.md](docs/troubleshooting.md).

### Uninstall on macOS

The package installs two items in `/Applications`: `EULAa Helper.app` and `EULAa Uninstall.command`. To remove EULAa before a clean reinstall, double-click `EULAa Uninstall.command` next to the app. It removes only the helper, background agent, Word manifest, and local certificate; the document library and Keychain tokens remain. Developers can run `bash word-panel/uninstall-eulaa.command` from the source tree instead.

Add-in source: [Word manifest](word-panel/manifest.xml) · [local macOS package build](word-panel/build-pkg.sh) · [GitHub repository](https://github.com/serebracode/EULAa).

## Build locally

```bash
LB_SDK_OFFLINE=1 word-panel/build.sh
LB_SDK_OFFLINE=1 word-panel/build-pkg.sh
tests/run_all.sh
python3 -I -B tests/word_smoke.py --app --keep
```

The build uses the pinned local Office.js SDK cache and creates the macOS app and package under `release/word-panel/`. It does not publish anything.

## Templates and rights

Contract, invoice, and acceptance certificate are editable DOCX files. Article 3 is assembled from DOCX rights blocks stored in the local library. The form shows active blocks from that library, so the owner can add, archive, or replace rights without changing the program.

Named fields are marked in the document. Repeated occurrences can be linked to one value. The program does not rewrite or legally evaluate the text. Legal wording remains the responsibility of the template owner.

## Local work and sync

The local library works offline. Optional GitHub sync targets the separate `ST-Licenses-Archive` repository. The token is stored in macOS Keychain and conflicts require an explicit choice. Vercel is not required. Google Docs sync is not implemented.

Do not publish client documents, credentials, personal data, tokens, or private metadata in this code repository.

## Troubleshooting

| Symptom | Check |
| --- | --- |
| Pane does not load | Restart Word. If it still does not load, open EULAa Helper from Applications once and use its repair/connect action. |
| Add-in loading error | Open EULAa Helper from Applications, use its repair/connect action, then choose **Retry** in the pane. |
| Fields are missing | Select text in Word and choose **Read**. VBA bookmarks are not pane fields. |
| No rights appear | Add DOCX blocks in the Rights library, give them unique codes, and activate them. |
| Build is blocked | Complete required fields and resolve dependency or incompatibility messages. |
| Output did not open | Check the helper and open the library `output` folder manually. |
| GitHub sync fails | Check repository, data branch, Keychain token, network, and unresolved conflicts. |
| Invoice or certificate layout is wrong | Check the source DOCX in Word, body text size 11 pt, table widths, and page breaks. |

## Release limits

The helper listens on localhost. The package is currently unsigned and not notarized, so macOS can show a security warning. Windows runtime and clean-machine installation still need separate acceptance.

Architecture and release checks are documented in [docs/architecture.md](docs/architecture.md) and [docs/release-checklist.md](docs/release-checklist.md).

## License

Original project code is available under the [MIT License](LICENSE). Third-party components, Office.js, bundled documents, fonts, trademarks, and sample data retain their own terms in [NOTICE.md](NOTICE.md).

Russian documentation: [README.ru.md](README.ru.md).

Project site: [serebryakov.com](https://serebryakov.com).
