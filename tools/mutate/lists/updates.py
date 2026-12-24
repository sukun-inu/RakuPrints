"""更新を探し、本物だと確かめて、手元に置くまで。"""

FILE = "app/updates.py"
OPEN = "open_sealed(source.manifest(client), PUBLIC_KEYS)"
CHECK = "if part.stat().st_size != update.size or sha256_file(part) != update.sha256:"

TESTS = ["tests.test_updates"]
MUTS = [
    # ---- 会社が決めておくこと ----
    ("利用者の権限で、更新の置き場を変えられる", FILE, "winreg.HKEY_LOCAL_MACHINE", "winreg.HKEY_CURRENT_USER"),
    ("会社が決めたことを、別の場所に見に行く", FILE, r'r"Software\Policies\RakuPrint"', r'r"Software\RakuPrint"'),
    ("32 ビットの側だけに書いたものを読む", FILE, "winreg.KEY_WOW64_64KEY", "winreg.KEY_WOW64_32KEY"),
    (
        "会社が何も決めていないパソコンで落ちる",
        FILE,
        "        contextlib.suppress(OSError),\n        winreg.OpenKey(",
        "        contextlib.nullcontext(),\n        winreg.OpenKey(",
    ),
    (
        "1 つ書いていないだけで、ほかの決まりも読まない",
        FILE,
        "            with contextlib.suppress(OSError):\n                # 数で",
        "            with contextlib.nullcontext():\n                # 数で",
    ),
    (
        "前後の空白で、置き場が読めない",
        FILE,
        "winreg.QueryValueEx(key, name)[0]).strip()",
        "winreg.QueryValueEx(key, name)[0])",
    ),
    (
        "数で書いた 0 が効かない",
        FILE,
        "str(winreg.QueryValueEx(key, name)[0]).strip()",
        "winreg.QueryValueEx(key, name)[0]",
    ),
    ("会社が止めても、確かめてしまう", FILE, 'values.get("UpdateCheck") != "0"', "True"),
    (
        "会社が何も決めていないと、確かめない",
        FILE,
        'values.get("UpdateCheck") != "0"',
        'values.get("UpdateCheck") == "1"',
    ),
    ("会社のプロキシを使わない", FILE, 'values.get("Proxy", ""))', '"")'),
    (
        "会社の置き場を見ずに、GitHub へ行く",
        FILE,
        "return source_at(place) if place else GitHubSource()",
        "return GitHubSource()",
    ),
    # ---- 置き場 ----
    (
        "暗号化していない置き場を受け付ける",
        FILE,
        'place.lower().startswith("https://")',
        'place.lower().startswith("http")',
    ),
    ("大文字の HTTPS:// が読めない", FILE, 'place.lower().startswith("https://")', 'place.startswith("https://")'),
    ("共有フォルダーを置き場にできない", FILE, r'r"\\\\[^\\]|[A-Za-z]:\\"', r'r"[A-Za-z]:\\"'),
    ("ドライブのフォルダーを置き場にできない", FILE, r'r"\\\\[^\\]|[A-Za-z]:\\"', r'r"\\\\[^\\]"'),
    ("書き間違いを、置き場として受け取る", FILE, r'r"\\\\[^\\]|[A-Za-z]:\\"', r'r"\\|[A-Za-z]:"'),
    (
        "書き間違いを、回線のせいにする",
        FILE,
        'raise UpdateProblem("source", what, host=place)',
        'raise UpdateProblem("offline", what, host=place)',
    ),
    ("置き場の番地に / が重なる", FILE, 'self.place = address.rstrip("/")', "self.place = address"),
    ("別のリポジトリへ取りに行く", FILE, "github.com/sukun-inu/RakuPrints", "github.com/sukun-inu/RakuPrint"),
    (
        "ほかの版の、本物の情報を読む",
        FILE,
        "/releases/latest/download/{MANIFEST_NAME}",
        "/releases/download/v0.3.3/{MANIFEST_NAME}",
    ),
    (
        "次の版が出たとたんに、落とせなくなる",
        FILE,
        "/releases/download/v{update.version}/{update.installer}",
        "/releases/latest/download/{update.installer}",
    ),
    (
        "GitHub の、終わりの無い情報を読み続ける",
        FILE,
        'releases/latest/download/{MANIFEST_NAME}", MANIFEST_LIMIT)',
        'releases/latest/download/{MANIFEST_NAME}", 2**40)',
    ),
    (
        "社内のサーバーの、終わりの無い情報を読み続ける",
        FILE,
        'self.place}/{MANIFEST_NAME}", MANIFEST_LIMIT)',
        'self.place}/{MANIFEST_NAME}", 2**40)',
    ),
    ("共有フォルダーの、終わりの無い情報を読み続ける", FILE, "file.read(MANIFEST_LIMIT + 1)", "file.read()"),
    (
        "共有フォルダーから写すのを、中止できない",
        FILE,
        "                client.stop_if_cancelled()\n                # 書くほう",
        "                # 書くほう",
    ),
    ("終わりの無いファイルで、ディスクがいっぱいになる", FILE, "if done > update.size:", "if False:"),
    (
        "共有フォルダーが途中で消えたのを、このパソコンのせいにする",
        FILE,
        "                with self._reading():\n",
        "                if True:\n",
    ),
    (
        "読めない共有フォルダーで落ちる",
        FILE,
        '        except OSError as error:\n            raise UpdateProblem("source"',
        '        except ValueError as error:\n            raise UpdateProblem("source"',
    ),
    (
        "読めない置き場の名前を見せない",
        FILE,
        'raise UpdateProblem("source", str(error), host=self.place)',
        'raise UpdateProblem("source", str(error))',
    ),
    ("写しているあいだ、進み具合が動かない", FILE, "progress(done)", "progress(update.size)"),
    (
        "会社の置き場の入れ替え忘れを知らせない",
        FILE,
        '    """社内の共有フォルダー。中身の並びは WebSource と同じ。"""\n\n    kept_by_company = True',
        '    """社内の共有フォルダー。中身の並びは WebSource と同じ。"""\n\n    kept_by_company = False',
    ),
    # ---- 更新の情報 ----
    (
        "更新の情報の署名を確かめない",
        FILE,
        OPEN,
        '__import__("base64").b64decode(__import__("json").loads(source.manifest(client))["payload"])',
    ),
    (
        "署名を確かめる前に、中身を読む",
        FILE,
        f"        update = read_manifest({OPEN})\n",
        "        sealed = source.manifest(client)\n"
        '        update = read_manifest(__import__("base64").b64decode(__import__("json").loads(sealed)["payload"]))\n'
        "        open_sealed(sealed, PUBLIC_KEYS)\n",
    ),
    (
        "鍵を 1 本しか使わず、予備の鍵で署名した更新が届かない",
        FILE,
        OPEN,
        "open_sealed(source.manifest(client), PUBLIC_KEYS[1:])",
    ),
    ("偽物を、ただの不具合と言う", FILE, '"untrusted", ', '"unexpected", '),
    (
        "偽物だと分かると、アプリが落ちる",
        FILE,
        "    except SignatureProblem as error:\n",
        "    except KeyError as error:\n",
    ),
    (
        "おかしな情報で、アプリが落ちる",
        FILE,
        "    except ManifestProblem as error:\n",
        "    except KeyError as error:\n",
    ),
    (
        "偽物が、どの道を通ってきたかを残さない",
        FILE,
        '"untrusted", "\\n".join([*client.journal, f"{MANIFEST_NAME}: {error}"])',
        '"untrusted", f"{MANIFEST_NAME}: {error}"',
    ),
    ("古い情報を見せられ続けても、気づかない", FILE, "    if is_newer(seen, update.version):\n", "    if False:\n"),
    (
        "いま使っている版の情報を断り、「最新です」と言えない",
        FILE,
        "if is_newer(seen, update.version):",
        "if not is_newer(update.version, seen):",
    ),
    ("何も覚えていないパソコンが、古い情報を信じる", FILE, "seen: str = __version__", 'seen: str = "0.0.0"'),
    (
        "古い情報を持っていた置き場の名前を見せない",
        FILE,
        "[*client.journal, what]), host=source.place)",
        "[*client.journal, what]))",
    ),
    # ---- 落として確かめる ----
    (
        "前に置いたファイルを、確かめずに使う",
        FILE,
        "        if sha256_file(target) == update.sha256:\n",
        "        if target.exists():\n",
    ),
    (
        "落としてあるのに、もう一度落とす",
        FILE,
        "        if sha256_file(target) == update.sha256:\n",
        "        if False:\n",
    ),
    ("落としてあったとき、進み具合が 0 のまま", FILE, "            progress(update.size)\n", ""),
    ("断った版のインストーラーが、溜まっていく", FILE, "return target\n    clear(folder)\n", "return target\n"),
    ("落としている途中のものを、始められる", FILE, "part = target.with_name(", "part = target or target.with_name("),
    ("ディスクの空きを見ない", FILE, "if free < update.size + SPARE_BYTES:", "if False:"),
    ("Windows が動ける分の空きを残さない", FILE, "if free < update.size + SPARE_BYTES:", "if free < update.size:"),
    (
        "空きが足りないと、理由を言わずに落ちる",
        FILE,
        'raise UpdateProblem("disk", f"{free}',
        'raise MemoryError(f"{free}',
    ),
    ("壊れた控えを返されたら、あきらめる", FILE, "for _attempt in range(2):", "for _attempt in range(1):"),
    ("壊れたものを、何度も落とし続ける", FILE, "for _attempt in range(2):", "for _attempt in range(9):"),
    (
        "合わなくても、置いたことにする",
        FILE,
        "            if _put_in_place(part, target, update, client):\n",
        "            _put_in_place(part, target, update, client)\n            if True:\n",
    ),
    (
        "中身が違ったことを、記録に残さない",
        FILE,
        '            client.journal.append(f"{update.installer}: the content does not match the signed information")\n',
        "",
    ),
    (
        "合わなかったものを、置いたままにする",
        FILE,
        '    clear(folder)\n    raise UpdateProblem("damaged"',
        '    raise UpdateProblem("damaged"',
    ),
    (
        "途中でいっぱいになったディスクを、会社の設定のせいにする",
        FILE,
        "error.errno == errno.ENOSPC or error.winerror in _DISK_FULL",
        "False",
    ),
    ("割り当てを使い切ったことに気づかない", FILE, "_DISK_FULL = (39, 112, 1295)", "_DISK_FULL = (39, 112)"),
    ("ウイルス対策に止められたのを、空きのせいにする", FILE, '"disk" if full else "blocked_here"', '"disk"'),
    ("大きさが、署名された情報と違っても通す", FILE, CHECK, "if sha256_file(part) != update.sha256:"),
    ("中身が、署名された情報と違っても通す", FILE, CHECK, "if part.stat().st_size != update.size:"),
    ("ファイルを、まったく確かめない", FILE, CHECK, "if False:"),
    (
        "確かめる前に、始められる名前を付ける",
        FILE,
        f"            {CHECK}\n                return False\n            os.replace(part, target)\n            return True\n",
        "            os.replace(part, target)\n"
        "            return target.stat().st_size == update.size and sha256_file(target) == update.sha256\n",
    ),
    (
        "ウイルス対策が調べているあいだに、あきらめる",
        FILE,
        "        except PermissionError:\n",
        "        except KeyError:\n",
    ),
    (
        "開けないファイルを、いつまでも待つ",
        FILE,
        "            if time.monotonic() > deadline:\n",
        "            if False:\n",
    ),
    ("検査を、ほとんど待たない", FILE, "SCAN_SECONDS = 10.0", "SCAN_SECONDS = 1.0"),
    (
        "検査を待っているあいだ、中止できない",
        FILE,
        "        client.stop_if_cancelled()\n        time.sleep(0.1)\n",
        "        time.sleep(0.1)\n",
    ),
    (
        "使用中のファイルが 1 つあるだけで、更新が止まる",
        FILE,
        "shutil.rmtree(folder, ignore_errors=True)",
        "shutil.rmtree(folder)",
    ),
    # ---- ブラウザーで開くページ ----
    (
        "ダウンロードのページが、別のところを開く",
        FILE,
        'DOWNLOAD_PAGE = f"{REPOSITORY}/releases/latest"',
        'DOWNLOAD_PAGE = f"{REPOSITORY}/latest"',
    ),
    ("版のページが開かない", FILE, "/releases/tag/v{version}", "/releases/tag/{version}"),
]
