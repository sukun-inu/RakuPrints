# 開発・ビルド

[← README.ja.md に戻る](../README.ja.md)

---

## 用意するもの

- Windows 10（1809 以降）か 11 の 64 ビット版
- Python 3.13
- PowerShell 7（pwsh）。Windows にはじめから入っている Windows PowerShell では、「スクリプトの実行が無効」と出て動かない
- Excel・Word・PowerPoint の印刷を試すなら Microsoft Office
- インストーラーを作るなら [Inno Setup 7](https://jrsoftware.org/isdl.php)（使う版は
  [scripts/ci/install-inno-setup.ps1](../scripts/ci/install-inno-setup.ps1) に書いてある）

---

## 動かす

```powershell
# はじめの 1 回
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt

# アプリを起動
python -m app.main
```

main を取り込んで `requirements.txt` の版が上がっていたら、`.venv` を消して、はじめの 1 回からやり直す。上書きで入れると、PySide6 の
共通のファイルが消えて、「DLL load failed while importing QtCore」と出て動かなくなることがある（6.11 から 6.12 で実際に起きた）。

## テスト

```powershell
python -m unittest discover -s tests -t .
```

CI と同じ検査を手元で回す方法は [CI.ja.md の 3.](CI.ja.md#3-手元で同じ検査を回す)。

## exe とインストーラーを作る

```powershell
.\scripts\build.ps1
```

`dist/RakuPrint/` に exe、`installer_output/` にインストーラーができる。**配るのは、CI が作ったものだけ**
（[RELEASE.ja.md](RELEASE.ja.md)）。

作ったインストーラーを自分のパソコンで試すと、入っている本物に上書きしてしまう。並べて入れる方法は
[scripts/smoke-test.ps1](../scripts/smoke-test.ps1) の先頭にある。

アプリの中からの更新を、手元で最後まで試すとき（使い捨ての版を 2 つ作り、会社のプロキシの模型を通して更新する。窓が
2 分ほど出る）:

```powershell
python -m e2e.trial "$env:TEMP\rakuprint-trial" --trust-unknown-ca
$env:RAKUPRINT_TRIAL = "$env:TEMP\rakuprint-trial"
python -m unittest e2e.test_in_app_update -v
```

## 部品を足すとき

配るアプリは、全体で AGPL-3.0（PyMuPDF が AGPL のため）。入れるものは、1 つ残らず `licenses/parts.toml` に書く。書いていない
ものが混ざると、`build.ps1` が止まる。依存を足したときのほか、PySide6 などの新しい版が、知らないうちに連れてくることもある。

1. 使わないものなら、`RakuPrint.spec` で外す
2. 使うものなら、ライセンスを調べる。AGPL-3.0 と合わないもの（GPL の 2 だけのもの、仕事では使えないものなど）は入れられない
3. 合うなら、`licenses/parts.toml` に足して、ライセンスの文を `licenses/` に置く。AGPL・LGPL・GPL のものは、その版のソースの
   場所も書く

MuPDF と Qt は、中にさらに小さな部品（FreeType など）を持っている。その文は `licenses/MuPDF.txt` と `licenses/Qt.txt` に
まとめてある。2 番目の数字（6.12.1 の 12）が上がると、`tests/test_licenses.py` が落ちて知らせるので、見直す。

1. その版のソースを開く。場所は `licenses/parts.toml` の `source`
2. MuPDF は `thirdparty/` と `resources/` を、Qt は `qtbase` と `qtimageformats` の `qt_attribution.json` を見る。アプリに入る
   ものだけでよい（Linux や Mac のもの、Qt6Network などの外したものは要らない）
3. 増えたもの、消えたもの、文の変わったものを直して、はじめに書いてある版を新しくする

---

## ファイルの置き場

| | ソースから動かしたとき | インストールしたもの |
|---|---|---|
| 設定（プリンター、部数、両面、テーマ、言語） | `app/config/user_settings.json` | `%LOCALAPPDATA%\RakuPrint\config\user_settings.json` |
| 拡張子ごとのプリンターの決まり | `app/config/rules.json` | `%LOCALAPPDATA%\RakuPrint\config\rules.json` |
| 記録 | `app/logging/app.log` | `%LOCALAPPDATA%\RakuPrint\logging\app.log` |

どれも、無ければアプリが作る。プリンターやファイルの名前が入るので、リポジトリには入れない（`.gitignore`）。

---

## 次に読むもの

| | |
|---|---|
| [ARCHITECTURE.ja.md](ARCHITECTURE.ja.md) | 中の作り |
| [CI.ja.md](CI.ja.md) | 自動の検査。落ちたときにすること |
| [RELEASE.ja.md](RELEASE.ja.md) | 新しい版の出し方。署名の鍵 |
| [CONTRIBUTING.ja.md](../CONTRIBUTING.ja.md) | 直しを送ってくださる方へ |
