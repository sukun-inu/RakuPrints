# 手伝ってくださる方へ

[← README.ja.md に戻る](README.ja.md)　English: [CONTRIBUTING.md](CONTRIBUTING.md)

不具合の報告も、直しも、歓迎します。

## 不具合・要望

[Issues](https://github.com/sukun-inu/RakuPrints/issues) に書いてください。次のことが分かると、早く直せます。

- アプリの版（「ヘルプ」→「このアプリについて」）、Windows の版、Office の版
- 何をしたら、どうなったか。画面の写し
- 記録（`%LOCALAPPDATA%\RakuPrint\logging\app.log`）。**ファイルやプリンターの名前が入っている** ので、伏せてから

安全に関わるものは、Issue ではなく [SECURITY.md](SECURITY.md) のやり方で送ってください。

## コードを直す

1. fork して、`main` からブランチを作る
2. 直して、**それが壊れたら落ちるテスト** を付ける
3. `main` へのプルリクエストを出す

動かし方は [docs/DEVELOPMENT.ja.md](docs/DEVELOPMENT.ja.md)、検査が落ちたときは [docs/CI.ja.md](docs/CI.ja.md)。

**決まりごと**

- 整形は black、lint は ruff（1 行 120 文字まで）
- テストは `unittest`。画面を出さず、本物のプリンター・Office・ネットワークに触らない（偽物が `tests/` にある）
- 画面の文は `app/i18n.py` に、日本語・英語・韓国語・中国語の 4 つを足す
- 説明の注は、「何をしているか」ではなく「なぜそうしたか」を書く
- `app/version.py` の版は変えない（変えるのはリリースブランチだけ）
- 送ってくださったものは、このリポジトリと同じ [MIT License](LICENSE) で配ります
