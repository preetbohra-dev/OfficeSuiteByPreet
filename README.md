# Workdeck

A free, open-source desktop productivity suite for Windows and macOS: word processor, spreadsheet and presentations with a familiar ribbon UI and high-fidelity support for `.docx`, `.xlsx` and `.pptx` files. Works offline with local files only — no account, no cloud.

Status: planning. See [docs/PLAN.md](docs/PLAN.md) for the product and engineering plan.

## Features (planned)

- **Writer, Sheets and Slides**: open, edit and save Word, Excel and PowerPoint files with high fidelity, so you can keep exchanging files with Office users.
- **Familiar UI**: ribbon with tabs, Quick Access Toolbar, File/backstage view, status bar and the same keyboard shortcuts as Office.
- **Installable desktop app**: `.exe` installer on Windows, `.dmg` on macOS. Not a web app.
- **Local files only**: no cloud, no sync, no sign-in. Works fully offline.
- **PDF editing** built in: view, annotate, fill and sign forms, reorder pages, edit text.
- **Optional AI assistant**, off by default: bring your own API key or use a local model.
- **Universal local search** across your documents, and **automatic version history** for local files.

## Download

Download the latest installer from the [GitHub releases page](https://github.com/preetbohra-dev/OfficeSuiteByPreet/releases): the `.exe` for Windows, the `.dmg` for macOS.

Workdeck releases are not code-signed, so your system warns you the first time you open the app:

- **Windows**: if SmartScreen shows "Windows protected your PC", click **More info**, then **Run anyway**.
- **macOS**: open the app once (it will be blocked), then go to **System Settings > Privacy & Security**, scroll down to the message about Workdeck and click **Open Anyway**.

You only need to do this once per install.

> **Windows 11 with Smart App Control on:** Smart App Control blocks unsigned apps completely, with no **Run anyway** button, so Workdeck cannot run on those PCs. It is on by default on some new Windows 11 installs; check under **Windows Security > App & browser control > Smart App Control settings**. Turning it off lets Workdeck run, but Windows cannot turn Smart App Control back on without resetting or reinstalling Windows, so only do this if you accept that trade-off.

## Build from source

You need [Node.js 24](https://nodejs.org/) and Git.

```sh
git clone https://github.com/preetbohra-dev/OfficeSuiteByPreet.git
cd OfficeSuiteByPreet
npm install
npm run check
```

Once the desktop app lands, start it with `npm run dev -w @workdeck/desktop`. See [CONTRIBUTING.md](CONTRIBUTING.md) for details.

## Contributing

Contributions are welcome. All changes go through pull requests with passing CI on Windows and macOS.

- [CONTRIBUTING.md](CONTRIBUTING.md): setup, repo layout, coding conventions and PR rules
- [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md): Contributor Covenant 2.1
- [SECURITY.md](SECURITY.md): how to report a vulnerability privately

## License

Apache-2.0. See [LICENSE](LICENSE). Contributions are accepted under the same licence.
