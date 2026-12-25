# らーく印刷 (RakuPrints)

<img src="assets/icon.png" width="80">

たくさんのファイルをまとめて印刷するための Windows アプリです。

PDF・Excel・Word・PowerPoint が混ざっていても、1つずつ開いて印刷する必要はありません。
ファイルをまとめてドラッグ＆ドロップすれば、あとは印刷開始を押すだけです。

ファイルの種類ごとに**使うプリンターを自動で切り替え**、Excel の横長の表は、
縦向きだと右の列が別の紙に分かれるときに、横向きへ変えます。印刷する前に、選んだファイルの 1 ページ目を
並べて見て（一度に 8 件まで）、違うファイルが混ざっていないかを確かめられます。

> **導入実績 —** 自動車整備店の車検証等の印刷業務に導入。Adobe Acrobat による手作業
> （約170枚/日・50分以上）を**約5分**に短縮し、日次運用中。

English: [README.md](README.md)

## できること

- PDF・Excel・Word・PowerPoint の一括印刷
- ファイル種別ごとのプリンター自動切替、部数・用紙・両面印刷（PDF）の設定
- Excel の横長の表を、列が別の紙に分かれないように、横向きで印刷（変えないこともできます）
- 1 ページ目のプレビュー（違うファイルを刷ってしまわないように）
- 印刷の進捗・結果の表示、エラーのログ出力
- ドラッグ＆ドロップ操作、ダーク／ライトテーマ、日本語・英語・韓国語・中国語の画面

## 使うには

[Releases](https://github.com/sukun-inu/RakuPrints/releases) から
`RakuPrint_Setup_x.x.x.exe` をダウンロードして実行してください。

1. アプリを起動する
2. 印刷したいファイルをドラッグ＆ドロップする
3. 必要ならプリンターや両面印刷を設定する
4. 「印刷開始」を押す

**Excel・Word・PowerPoint の印刷には Microsoft Office が必要です。**
PDF だけなら Office は要りません。Windows 10（1809 以降）か 11 の 64 ビット版で動きます。

ダウンロードのときに「一般的にダウンロードされていません」（Edge）、開くときに「WindowsによってPCが
保護されました」と出ることがあります。個人で作っていて、発行元の証明書を付けていないためです。
上のページから落としたものなら、Edge は「…」→「保存」→「保持する」、Windows は「詳細情報」→「実行」で
進めます。

**新しい版が出ると、アプリが知らせます。** 会社のプロキシの中からも、Windows の設定のまま更新できます。
会社のパソコンやネットワークを見ている方は、[docs/COMPANY.ja.md](docs/COMPANY.ja.md) をご覧ください。

## ドキュメント

| | |
|---|---|
| [docs/USAGE.ja.md](docs/USAGE.ja.md) | 操作例、FAQ |
| [docs/COMPANY.ja.md](docs/COMPANY.ja.md) | 会社で使うとき（許可する通信、プロキシ、まとめて入れる方法） |
| [docs/ARCHITECTURE.ja.md](docs/ARCHITECTURE.ja.md) | 機能概要、アーキテクチャ、更新のしくみ |
| [docs/DEVELOPMENT.ja.md](docs/DEVELOPMENT.ja.md) | ビルド・実行方法、設定ファイル |
| [docs/CI.ja.md](docs/CI.ja.md) | 自動の検査。落ちたときにすること |
| [docs/RELEASE.ja.md](docs/RELEASE.ja.md) | 新しい版の出し方、署名の鍵 |
| [CONTRIBUTING.ja.md](CONTRIBUTING.ja.md) | 不具合の報告、直しの送り方 |
| [SECURITY.md](SECURITY.md) | 脆弱性の報告 |

## ライセンス

MIT License. Copyright (c) 2026 Hibiki Suzuki
詳しくは [LICENSE](LICENSE) を参照してください。
