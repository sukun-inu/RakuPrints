# Contributing

[← Back to README.md](README.md)　日本語: [CONTRIBUTING.ja.md](CONTRIBUTING.ja.md)

Bug reports and fixes are welcome, in English or Japanese.

## Bugs and wishes

Please open an [issue](https://github.com/sukun-inu/RakuPrints/issues) and include:

- the version of the app (Help → About), of Windows and of Office
- what you did and what happened, with a screenshot if you can
- the log (`%LOCALAPPDATA%\RakuPrint\logging\app.log`). **It contains names of files and printers**, so remove what
  should not be public

For security problems use [SECURITY.md](SECURITY.md), not an issue.

## Code

1. Fork the repository and branch off `main`
2. Make the change, with **a test that fails when the change is broken**
3. Open a pull request against `main`

How to run the app and the tests is in [docs/DEVELOPMENT.ja.md](docs/DEVELOPMENT.ja.md), what to do when a check fails is
in [docs/CI.ja.md](docs/CI.ja.md) (both Japanese only; the commands are the same in every language).

- Formatting is black, linting is ruff (120 characters per line)
- Tests use `unittest`. They open no windows and touch no real printer, Office or network (there are fakes in `tests/`)
- Texts on the screen go into `app/i18n.py`, in Japanese, English, Korean and Chinese
- Comments say why something is done, not what is done. They are in Japanese; if you write English ones, I will translate
- Do not change the version in `app/version.py` (only release branches do that)
- Your contribution is distributed under the same [MIT License](LICENSE)
