# 会社のパソコンやネットワークを見ている方へ

[← README.ja.md に戻る](../README.ja.md)

「らーく印刷」を会社で使うときに、許可や設定が要るところをまとめました。ふつうは、**1. の 2 つの行き先を許可するだけ**で、
インストールも更新も動きます。

**v0.3.3 までの版を使っているときは、はじめの 1 回だけ、3. の方法で、いちばん新しい版を入れてください。** 前の版は、会社のプロキシの中からは
更新できないことがあり、下の 4. と 6. に書いてあることも、まだできません。

---

## 1. 許可してほしい通信

アプリが外へ出るのは、**新しい版があるかを確かめて、落とすとき** だけです。印刷したファイルの中身や、使っている人の情報は、
どこへも送りません。

| 行き先 | 何のため |
|---|---|
| `https://github.com`（443） | 新しい版があるかを確かめる |
| `https://release-assets.githubusercontent.com`（443） | 上の続き（GitHub が、ここへ回します）。新しい版の情報と、インストーラー（`.exe`、約 35 MB）を落とす |

- 確かめるのは、アプリを開いたときと、開いたままなら 1 日に 1 回
- 名乗り（User-Agent）は `RakuPrint/版の番号`
- 使うのは読み取り（GET）だけ
- v0.3.3 までの版は、確かめるのに `https://api.github.com` も使います

**止められやすいところ**

- `.exe` のダウンロードを止めている → `release-assets.githubusercontent.com` からの `.exe` を許可してください
- 大きなファイルを、全部調べ終わってから渡す → そのままで動きます（10 分まで待ちます）

---

## 2. プロキシ

**ふつうは、設定は要りません。** Windows の設定（手動、自動構成スクリプト（PAC）、自動検出（WPAD））を、そのまま使います。

ログインの要るプロキシにも対応しています。

- ドメインに参加しているパソコンは、サインインしている人のままで通ります（Kerberos・NTLM）
- それで通らないときは、「Windows セキュリティ」の画面でユーザー名とパスワードを聞きます。「記憶する」を選ぶと、Windows の
  資格情報マネージャーに保存します

Edge や Chrome にだけプロキシを設定しているときは、アプリには伝わりません。下の 4. の `Proxy` で教えてください。

**通信の中身を検査（SSL インスペクション）しているとき**は、会社の証明書（ルート証明書）が、**パソコン** の「信頼されたルート
証明機関」に入っていれば動きます。検査から外す必要はありません。更新の情報には別に署名が付いているので、途中で書き換えられた
ものは入りません。

---

## 3. インストール

インストーラーは [Releases](https://github.com/sukun-inu/RakuPrints/releases) にあります。Windows 10（1809 以降）と
Windows 11 の 64 ビット版で動きます。

**使う人が、自分で入れたものがあるパソコンでは、先に、下のどちらかをしてください。** 手で入れたものは、ふつう、その人だけの
ところ（`%LOCALAPPDATA%\Programs\RakuPrint`）にあります。会社が `/ALLUSERS` で入れても、それは残り、今までのアイコンからは、
古い版が開き続けます。

- その人が、新しいインストーラーをダブルクリックして、画面のとおりに進める。同じところに上書きされるので、会社が入れ直さなくても
  かまいません（管理者の権限は要りません）
- らーく印刷を閉じて、**使っている人のまま** 次を実行して消す（設定は残ります）。そのあと、会社がまとめて入れる

```powershell
& "$env:LOCALAPPDATA\Programs\RakuPrint\unins000.exe" /VERYSILENT /SUPPRESSMSGBOXES
```

たくさんのパソコンに、画面を出さずに入れるとき（管理者で実行します）:

```powershell
# うしろの | Out-Null は、入れ終わるまで待つため。次の行で、終了コードが出る
.\RakuPrint_Setup_0.4.1.exe /ALLUSERS /VERYSILENT /SUPPRESSMSGBOXES /NORESTART /LOG="C:\Windows\Temp\rakuprint-setup.log" | Out-Null
$LASTEXITCODE
```

- 終了コードが 0 なら、入りました。それ以外は、`/LOG` のファイルのおわりに理由があります
- 配布ソフトには、`| Out-Null` の手前までを書きます
- `/ALLUSERS` は、このパソコンを使う全員のため。付けずに実行すると、その人だけのところに入ります
- 入る場所は `C:\Program Files (x86)\RakuPrint`。上書きしても、設定はそのまま残ります
- アプリが開いていると、閉じてから入れます。並べてある一覧は消え、入れ終わっても、アプリはひとりでには開きません
- 印刷の途中か、印刷できなかったことを知らせる窓が開いたままなら、何も変えずに終わります（終了コードは 0 になりません）。
  印刷は、そのまま続きます。時間をおいて、もう一度入れてください
- ほかの人の画面で開いているとき（配布ソフトが裏で入れるときも）は、閉じずに入れます。開いていたものは、閉じるまで前の版の
  まま動きます
- **v0.3.3 までの版の上に入れるのは、使う人のいない時間に。** 開いたままだったものは、開き直すまで印刷できないことがあります
- もっと新しい版が入っていると、何もせずに終わります

消すときも、使う人のいない時間に、次を実行します。アプリが開いていると、何もせずに終わりますが、ほかの人の画面で開いている
もの（配布ソフトで消すときは、どれも）には気づきません。v0.3.3 までの版は、開いていても消し始めて、使用中のファイルが残ります。

```powershell
& "C:\Program Files (x86)\RakuPrint\unins000.exe" /VERYSILENT /SUPPRESSMSGBOXES
```

**「発行元不明」と出ます。** インストーラーには、発行元の署名（コードサイニング証明書）が付いていません。中身が配布元のものと
同じかは、次のどちらかで確かめられます。

```powershell
# 同じページにある SHA256SUMS.txt と見比べる
Get-FileHash .\RakuPrint_Setup_0.4.1.exe -Algorithm SHA256

# 公開されているソースから、GitHub の上で自動で作られたものか確かめる（GitHub CLI が要ります。v0.4.0 から）
gh attestation verify .\RakuPrint_Setup_0.4.1.exe --repo sukun-inu/RakuPrints
```

**AppLocker などで、許可したプログラムだけを動かしているとき**は、管理者が `/ALLUSERS` で入れてください。その人だけのところに
入れると、止められます。更新も、下の 5. のように、会社で配るほうが確かです。

---

## 4. 会社で決めておけること

次の値を、パソコンのレジストリに書いておくと、アプリが従います。書けるのは管理者だけで、グループポリシーでも配れます。どれも、
書かなければ、ふつうの動きです。効くのは v0.4.0 からです（v0.3.3 までの版は、`UpdateCheck` を `0` にしても、新しい版を知らせます）。

場所: `HKEY_LOCAL_MACHINE\Software\Policies\RakuPrint`

| 名前 | 値 | どうなるか |
|---|---|---|
| `Proxy` | `proxy.example.co.jp:8080` の形 | このアプリだけが使うプロキシ。はじめに試します |
| `UpdateSource` | 下の 3 つの形のどれか | GitHub の代わりに、社内の置き場から更新します |
| `UpdateCheck` | `0` | 新しい版を確かめず、知らせも出しません |

```powershell
reg add "HKLM\Software\Policies\RakuPrint" /v Proxy /t REG_SZ /d "proxy.example.co.jp:8080" /f /reg:64

reg add "HKLM\Software\Policies\RakuPrint" /v UpdateSource /t REG_SZ /d "\\server\share\rakuprint" /f /reg:64

reg add "HKLM\Software\Policies\RakuPrint" /v UpdateCheck /t REG_DWORD /d 0 /f /reg:64
```

`UpdateSource` に書ける形:

- `https://server.example.co.jp/rakuprint`（`http://` と、IP アドレスで書いたものは使えません）
- `\\server\share\rakuprint`
- `D:\rakuprint`

---

## 5. 更新のしかたを選ぶ

| やり方 | 向いている会社 | すること |
|---|---|---|
| アプリに任せる | 使う人が、自分で更新してよい | 1. の行き先を許可する |
| 社内の置き場から | 外へ出られない、同じものを何台も落としたくない | `UpdateSource` を決めて、新しい版が出たら 2 つのファイルを入れ替える |
| 会社が配る | 使う人に管理者の権限が無い、入れるものを会社で決めている | `UpdateCheck` を `0` にして、3. の方法で配る |

**会社が配るときは、使う人が自分で入れたものを、先に消してください**（上の 3.）。残っていると、今までのアイコンからは、そちらが
開き、会社が配った版は使われません。

**社内の置き場** には、[Releases](https://github.com/sukun-inu/RakuPrints/releases) にある次の 2 つを、名前を変えずに並べて
置きます。

- `update.json`
- `RakuPrint_Setup_版の番号.exe`

置いたものは、アプリが署名で確かめます。置き場が書き換えられても、偽物は入りません。置いてある版が、出てから 180 日より古く
なると、アプリの下のところに、そう出ます。

**みんな用（`/ALLUSERS`）に入れたものを、アプリから更新するとき** は、Windows が管理者の許可（UAC）を聞きます。アプリが管理者の
パスワードを聞くことはありません。

---

## 6. つながらないとき

（v0.4.0 から。v0.3.3 までの版には、「詳細」も、下の調べ方もありません）

アプリの「ヘルプ」→「更新を確認」で出る画面の「詳細」に、どの道で、どこまで届いたかが書いてあります。

画面を出さずに調べるには、**そのパソコンを使っている人のまま**（管理者や SYSTEM では、プロキシの設定が違います）、次を
実行します。

```powershell
& "C:\Program Files (x86)\RakuPrint\RakuPrint.exe" --check-update "$env:TEMP\rakuprint-check.json" --download
```

少し待つと、結果のファイルができます。インストーラーを最後まで落として確かめますが、入れません。その人だけのところに入れた
もの（上の 3.）なら、`C:\Program Files (x86)` を `$env:LOCALAPPDATA\Programs` に替えて実行します。

| 書いてあること | 意味 |
|---|---|
| `"ok": true` | 最後まで届きました |
| `problem` | だめだったときの種類 |
| `detail`・`journal` | 試した道（プロキシ）と、そこで返ってきたもの。`Proxy` の値が読めないときも、ここに出ます |
| `policy` | 4. で決めた値のうち、効いているもの（パスワードは出しません） |

`problem` ごとの、よくある原因:

| 種類 | 見るところ |
|---|---|
| `offline`・`interrupted` | 1. の行き先が、名前か番地で止められている |
| `proxy_unreachable` | プロキシの番地が違う、社内のネットワークの外にいる |
| `proxy_login` | プロキシがログインを求めている（画面のあるアプリから 1 回「更新を確認」をして、「記憶する」を選ぶ） |
| `proxy_refused`・`blocked_page` | プロキシやフィルターの決まりで断られた。行き先と `.exe` を許可する |
| `certificate` | 通信を検査しているのに、会社の証明書がパソコンに入っていない |
| `clock` | パソコンの日付が違う |
| `timeout` | 検査に時間がかかりすぎている、途中の機器が返事をしない |
| `source` | `UpdateSource` の書き方が違う（`detail` に、書ける形が出ます）、置き場を読めない |
| `blocked_here` | セキュリティソフトや AppLocker が、インストーラーを止めた |
| `untrusted`・`damaged` | 届いたものが、配布元のものと違う。途中で書き換えられているか、社内の置き場へのコピーが途中で終わっている |

---

## 7. 置いてあるもの

| 場所 | 中身 |
|---|---|
| `C:\Program Files (x86)\RakuPrint`（みんな用） | アプリ |
| `%LOCALAPPDATA%\Programs\RakuPrint`（自分用） | アプリ |
| `%LOCALAPPDATA%\RakuPrint\config` | 使う人ごとの設定 |
| `%LOCALAPPDATA%\RakuPrint\logging` | 記録（`app.log`、更新を入れたときの `setup.log`） |
| `%LOCALAPPDATA%\RakuPrint\updates` | 落としたインストーラー。更新が終わると消えます |

困ったときは、[Issues](https://github.com/sukun-inu/RakuPrints/issues) に、上の結果のファイルを添えて書いてください。社内の
サーバーの名前や利用者の名前が入っていることがあるので、伏せてから。

---

## 8. ライセンス

配っているアプリは、全体で [GNU AGPL 3.0](../licenses/AGPL-3.0.txt) です。PDF を扱う部品（PyMuPDF）が、この条件で配られているため
です。

- **会社の中で使うことと、社内のパソコンに配ることには、条件がありません。** 費用も届け出も要りません。印刷した書類や、ほかの
  ソフトには、何も及びません
- 社外の人に渡すときは、AGPL の条件に従ってください。手を加えていないものなら、
  [配布のページ](https://github.com/sukun-inu/RakuPrints/releases) の場所を伝えるのが、いちばん簡単です

入っている部品と、それぞれのライセンスは [licenses/parts.toml](../licenses/parts.toml) に、版ごとの一覧（SBOM）は、配布のページの
`RakuPrint_版の番号.sbom.cdx.json` にあります。
