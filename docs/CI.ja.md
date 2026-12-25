# 自動の検査（CI）

[← README.ja.md に戻る](../README.ja.md)

GitHub に push すると、自動で検査が回る。**見るのは `Merge gate` の 1 つだけでよい。** 緑なら main に入れてよく、赤なら
下の「落ちたら」を引く。

版の出し方は [RELEASE.ja.md](RELEASE.ja.md)。

---

## 1. 何が回るか

入口は `ci.yml` の 1 つで、ほかの workflow はここから呼ばれる。

```
push / プルリクエスト / タグ
  │
  ├─ Version        版・ブランチの名前・リリースノートの決まり
  ├─ Format         整形とロック。差分があれば、直しをブランチに積む（Autofix）
  ├─ Tests          lint・テスト全部（Windows 2 種）・変異テスト
  ├─ Build          インストーラーを作り、入れて・動かして・印刷して・更新して・消す
  └─ Supply chain   依存の脆弱性・workflow 自体の検査
        │
        ▼
   Merge gate       上が全部通ったか
        │  （main とタグだけ）
        ▼
   Release          まだ公開していない版なら、持ち主の承認を待って公開する
```

| ファイル | いつ | 何をするか |
|---|---|---|
| `ci.yml` | main・`release/**`・タグへの push、プルリクエスト、毎週月曜（`watch.yml` から）、手で | 入口。下の 5 つを呼び、`Merge gate` を出す |
| `format.yml` | `ci.yml` から | 整形（black）とロックを作り直し、差分が出たら落ちる。直しは自分で積む |
| `tests.yml` | `ci.yml` から | lint、テスト全部と実行率、変異テスト全部 |
| `build.yml` | `ci.yml` から | インストーラーを作って、使う人と同じように使う |
| `supply-chain.yml` | `ci.yml` から | 依存の既知の脆弱性、workflow の書き間違いと権限 |
| `release.yml` | `ci.yml` から（main とタグだけ） | 署名して、GitHub Release に置く |
| `codeql.yml` | main・`release/**`、プルリクエスト、毎週月曜（`watch.yml` から） | コードの静的解析（CodeQL）。**Merge gate には入れていない** |
| `watch.yml` | 毎日 7:17 | 誰も触っていない日に壊れるものを見張り、Issue を立てる。月曜は、上の 2 つも始める |

**変異テスト** は、コードをわざと 1 か所ずつ壊して、テストが気づくかを見る検査。テストがあっても、何も確かめていない
ことがあるため。壊し方の一覧は `tools/mutate/lists/`。

**Build** の中身:

| ジョブ | 何を確かめるか |
|---|---|
| `installer` | 作れるか。できたものは、run の画面の下の Artifacts（`installer`）から落として試せる |
| `smoke` | 新しく入れる・ひとつ前の版に上書きする・最初の版（v0.1.0）に上書きする、の 3 通りを Windows 2 種で。上書きは、古い版を開いたまま、ダブルクリックと同じく、だれ用に入れるかを言わずに（画面は出さない。片方の Windows では、ひとつ前の版を「すべてのユーザー」に入れておく）。設定が残るか、2 つ目が横に入らないか、余計なファイルが残らないか、実際に印刷できるか、消せるか |
| `update` | アプリの「今すぐ更新」を押して、新しい版が開くまで。会社のプロキシ越しに、自分用とみんな用の両方で。窓を開いたまま入れ替わっても、前の版で印刷の用意ができること、やめた更新が入らないことも。会社が裏で配ったときに、開いている窓は閉じて新しくなり、印刷の途中なら何もしないことも |

**CI では確かめられないもの**: Word・Excel・PowerPoint の本当の印刷（CI のパソコンに Office が無い）と、インストーラーの
画面（開いているアプリを閉じるかを聞くところなど）と、UAC の画面と、パソコンを切るときの動き。公開の前に、実機で見る
（[RELEASE.ja.md の 3.](RELEASE.ja.md#3-公開の前に実機で見るもの)）。

---

## 2. 落ちたら

run の画面で、赤いジョブを開く。いちばん下に出ている英語の文が理由。

| 落ちたところ | よくある理由 | すること |
|---|---|---|
| `Version` | 版とブランチの名前が違う、リリースノートが無い・`TODO` が残っている、公開済みの版に入れようとした | 出ている文のとおりに直す。決まりは [RELEASE.ja.md の 1.](RELEASE.ja.md#1-版の決まり) |
| `Format` | 整形していない、`requirements.txt` だけ直した | **待つ。** CI が直しを積んで、もう一度回す（下の 4.）。main には積まれないので、新しいブランチで整形とロックをやり直して（下の 3. と 4.）、プルリクエストにする |
| `lint` | 使っていない変数、構文の誤り、長すぎる行 | `python -m ruff check .` |
| `unit` | テストが落ちた、実行率が下がった | `python -m unittest テストの名前` で、手元で同じものを動かす |
| `unit`（`the small parts inside` と出ている） | MuPDF か Qt の版が、大きく上がった | [DEVELOPMENT.ja.md の「部品を足すとき」](DEVELOPMENT.ja.md#部品を足すとき) の後ろの 3 つ |
| `mutation` | 壊したのにテストが気づかない（`SURVIVED`）、壊す場所が見つからない（コードが変わった） | テストを足す。コードのほうを変えたなら、一覧の書き方を合わせる |
| `installer` | 依存の入れ忘れ、Inno Setup の版 | `.\scripts\build.ps1` を手元で |
| `installer`（`licenses/parts.toml` と出ている） | 知らない部品が混ざった、部品のソースの置き場が変わった | [DEVELOPMENT.ja.md の「部品を足すとき」](DEVELOPMENT.ja.md#部品を足すとき) |
| `smoke`・`update` | 入れたものが動かない・上書きできない | ログの `==` の行が、どこまで進んだか |
| `known vulnerabilities` | 依存に脆弱性が見つかった | 下の 5. |
| `workflows` | workflow の書き間違い、権限の付けすぎ | 出ている行を直す |
| `plan`・`sign`・`publish` | 公開の途中 | [RELEASE.ja.md の 6.](RELEASE.ja.md#6-うまくいかないとき) |

**自分のせいではなさそうなとき**（通信の失敗、GitHub の不調）は、run の画面の「Re-run failed jobs」を押す。

push したのに検査が始まらないときは、手で始める。

```powershell
gh workflow run ci.yml --ref ブランチの名前
```

---

## 3. 手元で同じ検査を回す

PowerShell 7（pwsh）で:

```powershell
.venv\Scripts\Activate.ps1
pip install -r requirements.txt -r tools/requirements.txt

python -m black .                                  # 整形
python -m ruff check .                             # lint
python -m unittest discover -s tests -t .          # テスト全部
python -m tools.mutate.run                         # 変異テスト全部（長い）
python -m tools.mutate.run rules_engine            # 1 つだけ
python -m tools.audit                              # 依存の脆弱性
```

テストは画面を出さず、印刷もしない（Office とプリンターは偽物）。ネットワークのテストは、自分のパソコンの中に小さな
プロキシとサーバーを立てて行い、外へは出ない。

手元でインストーラーを試すときは、**入っている本物を消さないように**、目印を変えて作る。

```powershell
.\scripts\build.ps1 -AppId "{{RakuPrint-Local-Test}"
```

**できたものを、ダブルクリックしない。** 目印を変えても、入る場所は本物と同じなので、上書きしてしまう。別の場所に入れて試す
[scripts/smoke-test.ps1](../scripts/smoke-test.ps1) を使う（書き方は、そのファイルの先頭）。

---

## 4. 整形・ロックの直し（Autofix と Dependabot）

`Format` が落ちたとき、CI は直しを 1 つの commit（`ci(autofix): …`）にしてブランチに積み、検査を回し直す。手元には、
次に作業する前に取り込む。

```powershell
git pull
```

積んだあと、プルリクエストに「Approve workflows to run」と出ることがある。ふつうは押さなくてよい（検査は別に回っていて、結果は
`Merge gate` に出る）。`Merge gate` が緑なのに main に入れられないときだけ、押す。main に入れたあと、押さなかった分が赤い run
として残るが、気にしなくてよい。公開の承認とは、別のもの。

**Dependabot のプルリクエスト**（依存の更新）のうち、`requirements.txt` を直すものは、はじめは必ず赤い。Dependabot は、
ロック（`requirements.lock`）を直さないため。安全のため、Dependabot の run には書き込みの権限が無いので、人が 1 回だけ回す。

```powershell
gh workflow run ci.yml --ref プルリクエストのブランチの名前
```

すると Autofix がロックを積み、もう一度検査する。緑になったら、変わった版の説明を読んでから入れる。**入れても、使う人には
まだ届かない**（次の版を出したときに届く）。承認を待っている版があるときは、公開が済んでから入れる。

2 つ以上あるときは、**1 つずつ。** 1 つ入れると、残りは Dependabot が作り直すので、そのあとで、また上の 1 行を打つ。

**ほかの人の fork からのプルリクエスト** には、積めない。書いてくれた人に、`python -m black .` と、依存を変えたなら
`python tools/lock.py` を頼む。はじめての人のものは、「Approve workflows to run」を押すまで、検査が始まらない。`.github/`・
`tools/`・`scripts/` に、おかしな変更が無いか読んでから押す。

依存を自分で足す・上げるとき:

```powershell
# requirements.txt を直してから
python tools/lock.py

# 間接の依存も、いちばん新しいものへ
python tools/lock.py --upgrade
```

---

## 5. 脆弱性が見つかったら

見張りは 4 つあり、見るところが違う。

| 見張り | 何を | どこに出る |
|---|---|---|
| `known vulnerabilities`（CI） | いまのロック。push のたび | 赤い検査 |
| `watch.yml` | main と、**公開中の版**。毎日 | Issue |
| Dependabot alerts | main の依存。見つかりしだい | リポジトリの Security、メール |
| CodeQL | このリポジトリのコード | リポジトリの Security → Code scanning |

**直し方**

1. 直った版があれば上げる。直接の依存なら `requirements.txt` を直して `python tools/lock.py`、間接の依存なら
   `python tools/lock.py --upgrade`
2. **使う人に届けるには、次の版を出す**（main で直しただけでは届かない）
3. 直った版がまだ無く、このアプリでは踏まないと分かっているときだけ、`tools/audit_ignore.toml` に、番号・理由・期限を
   書く。期限が来ると、また落ちる

**見えないもの。** 調べているのは、Python の部品として登録された脆弱性。Qt・MuPDF・Python 本体の中だけの脆弱性は、登録が
無ければ出ない。PySide6 と PyMuPDF は、Dependabot が知らせてきたら、早めに上げる。Python 本体は、版を作るたびに、3.13 の
いちばん新しい修正版が入る。

PyMuPDF は、`pymupdf-lite` という名前の部品で入れている（わけは `requirements.txt`）。その脆弱性は、元の `pymupdf` の名前で
登録される。CI と毎日の見張りは両方の名前で調べるが、**Dependabot alerts には、元の名前だけのものは出ない**。

CodeQL が見つけたものは、間違いのこともある。関係がなければ、Code scanning の画面で理由を選んで閉じる。

---

## 6. 毎日の見張り（watch.yml）

毎朝 7 時すぎに、次を調べる（GitHub が混んでいると、遅れる）。何かあれば `watch` の札の付いた Issue が立ち、直ると自動で
閉じる。

- main と、公開中の版の依存に、新しい脆弱性が無いか
- 公開中のアプリを入れて、いまも更新を最後まで取ってこられるか。いちばん新しい版に「最新」の印が付いているか
- インストーラーを作る道具（Inno Setup）に、新しい版が出ていないか
- リリースの説明に書いた、部品のソースの場所が、いまも開けるか（AGPL と LGPL の部品は、配っているあいだ、ソースも手に入る
  ようにしておく決まり）

月曜には、main の CI と CodeQL も始める。誰も触っていないあいだに、GitHub の側が変わって、作れなくなっていないかを見るため
（公開はしない）。落ちたら、次の日に、これも Issue になる。

**60 日のあいだ、リポジトリに動きが無いと、GitHub がこの見張りを止める。** メールが来るので、Actions の画面で Watch を開いて
「Enable workflow」を押す。止まっているあいだも、push したときの検査と、Dependabot alerts は動く。

---

## 7. GitHub の設定（はじめの 1 回）

ファイルだけでは効かない設定がある（main を守る決まり、脆弱性の知らせ、公開の承認など）。持ち主が 1 回、**PowerShell 7
（pwsh）** で流す。Windows にはじめから入っている Windows PowerShell では、「スクリプトの実行が無効」と出て動かない。

```powershell
# いまの設定との違いを見るだけ
.\scripts\setup-github.ps1

# 変える
.\scripts\setup-github.ps1 -Apply
```

何を変えるかは、[scripts/setup-github.ps1](../scripts/setup-github.ps1) の先頭にある。そのあと、更新の署名の鍵を作る
（[RELEASE.ja.md の「署名の鍵」](RELEASE.ja.md#7-署名の鍵)）。

---

## 8. 検査を足すとき

- ジョブは、`ci.yml` か、そこから呼ばれる workflow に足す。`ci.yml` に足したら、`gate` の `needs` にも書く（書き忘れると
  `tests/test_workflows.py` が落ちる）
- 外の action は、版のタグではなく commit の番号で書く（タグは、あとから別の中身に付け替えられる）
- 書き込みの権限を持つジョブでは、外から取ってきた部品を入れない
- 決まった時刻に回すもの（`schedule`）は `watch.yml` にだけ書く（60 日で止められるとき、push の検査を巻き込まないため）
- `ci.yml` と workflow のファイルの名前は、このページにも書く
