# RakuPrints (らーく印刷)

<img src="assets/icon.png" width="80">

A Windows app for printing a lot of files at once.

A folder with PDFs, Excel sheets, Word documents and PowerPoint decks mixed together
does not have to be opened one file at a time. Drag the whole lot in and press print.

It **switches printers automatically per file type**, and turns a wide Excel table to
landscape when portrait would split its columns onto separate pages. A preview shows the first page
of the files you select, up to eight at a time, so a wrong file is noticed before it reaches paper.

> **Impact —** Built to replace a manual Adobe Acrobat workflow at a vehicle inspection
> shop: ~170 documents a day taking 50+ minutes, now about 5 minutes. In daily
> production use.

日本語版: [README.ja.md](README.ja.md)

## What it does

- Batch printing across PDF, Excel, Word and PowerPoint
- Automatic printer selection per file type; copies, paper size and duplex (PDF)
- Wide Excel tables in landscape when portrait would split their columns (can be switched off)
- Preview of the first page, to catch a wrong file before paper is used
- Progress and result display, with error logging
- Drag and drop, dark and light themes, UI in Japanese, English, Korean and Chinese

## Using it

Download `RakuPrint_Setup_x.x.x.exe` from
[Releases](https://github.com/sukun-inu/RakuPrints/releases) and run it.

1. Start the app
2. Drag in the files you want printed
3. Adjust printer or duplex settings if you need to
4. Press print

**Microsoft Office is required to print Excel, Word and PowerPoint files.** PDF-only use
does not need it. It runs on 64-bit Windows 10 (1809 or later) and 11.

Windows may say "unknown publisher" or "Windows protected your PC", because this one-person
project has no code-signing certificate. If the file came from the page above, choose
"More info" and then "Run anyway".

**The app tells you when there is a new version**, and can update itself from behind a company
proxy with the settings Windows already has. If you look after the PCs or the network of a
company, see [docs/COMPANY.ja.md](docs/COMPANY.ja.md).

## Documentation

| | |
|---|---|
| [docs/USAGE.ja.md](docs/USAGE.ja.md) | Worked examples and FAQ |
| [docs/COMPANY.ja.md](docs/COMPANY.ja.md) | Use at a company: what to allow, proxies, installing on many PCs |
| [docs/ARCHITECTURE.ja.md](docs/ARCHITECTURE.ja.md) | Feature overview, architecture, how updates work |
| [docs/DEVELOPMENT.ja.md](docs/DEVELOPMENT.ja.md) | Building and running, config files |
| [docs/CI.ja.md](docs/CI.ja.md) | The automatic checks, and what to do when one fails |
| [docs/RELEASE.ja.md](docs/RELEASE.ja.md) | Publishing a version, the signing keys |
| [CONTRIBUTING.md](CONTRIBUTING.md) | Reporting bugs, sending fixes |
| [SECURITY.md](SECURITY.md) | Reporting a vulnerability |

Detailed documentation is Japanese-only for now.

## Licence

The app as it is distributed (the installer) is licensed as a whole under the
[GNU AGPL 3.0](licenses/AGPL-3.0.txt), because the part that handles PDF files (PyMuPDF) is.
**Anyone may use it free of charge, at work too.** You may also change it and pass it on under the
AGPL. There is no warranty.

The code in this repository is under the [MIT License](LICENSE). Copyright (c) 2026 Hibiki Suzuki

The parts inside the app, their licences and where to get their source code are listed in
[licenses/parts.toml](licenses/parts.toml), and in the app under Help → About → Licenses.

**If you distribute a fork**

The licences require you to:

- keep the copyright notice and the text of the MIT License ([LICENSE](LICENSE))
- distribute the whole app under the AGPL-3.0 if it contains PyMuPDF, and let the people who
  receive it get the source code, including your changes

Please also do this, so that users can tell the two apart:

- use another name (not らーく印刷 or RakuPrint) and another icon; "based on RakuPrint" is welcome
- put your own company and product name into the exe, and use your own update address and signing key
