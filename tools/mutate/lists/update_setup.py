"""更新のインストーラーを始めて、アプリを閉じてよいところまで見届ける。"""

FILE = "app/update_setup.py"

TESTS = ["tests.test_update_setup"]
MUTS = [
    # だれ用に入れてあるか
    (
        "自分用をみんな用と取り違える",
        FILE,
        "(winreg.HKEY_CURRENT_USER, FOR_ME)",
        "(winreg.HKEY_CURRENT_USER, FOR_EVERYONE)",
    ),
    ("みんな用の登録を見ない", FILE, ", (winreg.HKEY_LOCAL_MACHINE, FOR_EVERYONE)):", ",):"),
    ("登録を 64 ビットの置き場で探す", FILE, "winreg.KEY_WOW64_32KEY", "winreg.KEY_WOW64_64KEY"),
    (
        "別の場所に入っているものを自分だと思う",
        FILE,
        '"InstallLocation")[0]).resolve() == here:',
        '"InstallLocation")[0]):',
    ),
    ("登録の名前を間違える", FILE, r"{APP_ID}_is1", r"{APP_ID}"),
    ("別のアプリの目印を探す", FILE, 'APP_ID = "{A1B2C3D4', 'APP_ID = "{B1B2C3D4'),
    # 目印
    (
        "管理者の権限で動くインストーラーに気づかない",
        FILE,
        "        return error.winerror == winerror.ERROR_ACCESS_DENIED\n",
        "        return False\n",
    ),
    (
        "無い目印を、あると思う",
        FILE,
        "        return error.winerror == winerror.ERROR_ACCESS_DENIED\n",
        "        return True\n",
    ),
    ("インストーラーと違う名前の目印を立てる", FILE, 'APP_MUTEX = "RakuPrintApp"', 'APP_MUTEX = "RakuPrint"'),
    ("インストーラーと違う名前の目印を待つ", FILE, 'SETUP_MUTEX = "RakuPrintSetup"', 'SETUP_MUTEX = "RakuPrint"'),
    ("更新のあとだと伝わらない", FILE, 'AFTER_UPDATE = "--after-update"', 'AFTER_UPDATE = "--updated"'),
    # 始める前
    (
        "開いているインストーラーに 2 つ目を重ねる",
        FILE,
        "    if is_running(SETUP_MUTEX):\n        raise",
        "    if False:\n        raise",
    ),
    ("空きを見ない", FILE, "        if free < ROOM_BYTES:\n", "        if False:\n"),
    ("ちょうど足りるのに断る", FILE, "if free < ROOM_BYTES:", "if free <= ROOM_BYTES:"),
    (
        "書き換えられたインストーラーを始める",
        FILE,
        'if not same or hashlib.file_digest(file, "sha256").hexdigest() != update.sha256:',
        "if not same:",
    ),
    ("前の回の記録を残す", FILE, "            log.unlink(missing_ok=True)\n", ""),
    ("記録を置くフォルダーを作らない", FILE, "            log.parent.mkdir(parents=True, exist_ok=True)\n", ""),
    # 見届ける
    (
        "用意ができる前に閉じてよいと言う",
        FILE,
        "                if is_running(SETUP_MUTEX):\n",
        "                if True:\n",
    ),
    ("やめると言われても続ける", FILE, "                    stop_if_cancelled()\n", "                    pass\n"),
    (
        "やめたあとのインストーラーを放っておく",
        FILE,
        "with contextlib.closing(hold(SETUP_MUTEX)):",
        "with contextlib.nullcontext():",
    ),
    (
        "本体が気づく前に、目印を下ろす",
        FILE,
        "                        process.wait()\n",
        "                        pass\n",
    ),
    ("断られたのを失敗と言う", FILE, "_REFUSED = 2", "_REFUSED = 3"),
    ("失敗を断られたと思う", FILE, "    if process.returncode == _REFUSED:\n", "    if process.returncode:\n"),
    ("止められた理由を捨てる", FILE, 'UpdateProblem("blocked_here", str(error))', 'UpdateProblem("blocked_here", "")'),
    (
        "止められたのを、思わぬ失敗と言う",
        FILE,
        'UpdateProblem("blocked_here", str(error))',
        'UpdateProblem("unexpected", str(error))',
    ),
    ("失敗の記録を見せない", FILE, "{process.returncode}\\n{last_lines(log)}", "{process.returncode}"),
    ("終了コードを見せない", FILE, "exit code {process.returncode}", "exit code"),
    # 伝えること
    ("どの画面も出さない", FILE, '        "/SILENT",\n', '        "/VERYSILENT",\n'),
    ("途中で聞かれる", FILE, '        "/SUPPRESSMSGBOXES",\n', ""),
    ("途中でやめられる", FILE, '        "/NOCANCEL",\n', ""),
    ("勝手に Windows を再起動する", FILE, '        "/NORESTART",\n', ""),
    ("だれ用かを言わない", FILE, "        who,\n", ""),
    ("アプリの中からだと言わない", FILE, '        "/InAppUpdate=1",\n', ""),
    ("記録を残さない", FILE, '        f"/LOG={log}",\n', ""),
    ("近道の先の書類が読めなくなる", FILE, '        switches.append("/NOREDIRECTIONGUARD")\n', "        pass\n"),
    ("みんな用でも守りを外す", FILE, "    if who == FOR_ME:\n", "    if True:\n"),
    # 確かめたものを、そのまま
    (
        "始まる前に中身を書き換えられる",
        FILE,
        "win32con.FILE_SHARE_READ,",
        "win32con.FILE_SHARE_READ | win32con.FILE_SHARE_WRITE,",
    ),
    (
        "始まる前に差し替えられる",
        FILE,
        "win32con.FILE_SHARE_READ,",
        "win32con.FILE_SHARE_READ | win32con.FILE_SHARE_DELETE,",
    ),
    (
        "近道の行き先を変えられる",
        FILE,
        "        with _locked(installer) as (file, path):\n",
        "        with _locked(installer) as (file, _path):\n            path = str(installer)\n",
    ),
    ("社内のサーバーの場所を読み違える", FILE, '.replace("\\\\\\\\?\\\\UNC\\\\", "\\\\\\\\")', ""),
    ("開けない理由を捨てる", FILE, "error.strerror, str(path), error.winerror)", "error.strerror, str(path))"),
    # 前の版のために足したもの
    ("前の版の居場所を教える", FILE, 'if not name.startswith("_PYI_")', "if name"),
    ("前の版の画面の部品を教える", FILE, '        environment.pop("QT_PLUGIN_PATH", None)\n', ""),
    ("前の版の QML を教える", FILE, '        environment.pop("QML2_IMPORT_PATH", None)\n', ""),
    (
        "前の版の PATH を教える",
        FILE,
        "folder for folder in folders if not folder.startswith(ours)",
        "folder for folder in folders",
    ),
    (
        "PATH をすべて捨てる",
        FILE,
        "folder for folder in folders if not folder.startswith(ours)",
        'folder for folder in ""',
    ),
    ("前の版の部品を探しに行かせる", FILE, "    kernel32.SetDllDirectoryW(None)\n", ""),
    (
        "断られたあと、自分の部品が見つからない",
        FILE,
        "        kernel32.SetDllDirectoryW(before.value or None)\n",
        "        pass\n",
    ),
    # 記録の終わり
    ("記録を全部見せる", FILE, ".splitlines()[-25:]", ".splitlines()"),
    ("記録の頭に、読めない文字が付く", FILE, '"utf-8-sig"', '"utf-8"'),
    (
        "記録が無いと落ちる",
        FILE,
        "    except OSError as error:\n        return f",
        "    except KeyError as error:\n        return f",
    ),
    (
        "インストーラーと違う場所を約束する",
        "installer.iss",
        '#define AppMutexName "RakuPrintApp"',
        '#define AppMutexName "RakuPrint"',
    ),
    (
        "exe を先に入れ替える",
        "installer.iss",
        'Source: "dist\\RakuPrint\\{#MyAppContents}\\*"',
        'Source: "dist\\RakuPrint\\{#MyAppExeName}"; DestDir: "{app}"\nSource: "dist\\RakuPrint\\{#MyAppContents}\\*"',
    ),
    (
        "更新のあと、管理者のまま開く",
        "installer.iss",
        "Flags: nowait runasoriginaluser; Check: IsInAppUpdate",
        "Flags: nowait; Check: IsInAppUpdate",
    ),
    ("新しい版が前の版を上書きする", "RakuPrint.spec", "    contents_directory=f'app-{VERSION}',\n", ""),
    ("開いたままの窓が、新しい exe から部品を読む", "RakuPrint.spec", "noarchive=True", "noarchive=False"),
    (
        "インストーラーが、アプリが終わるのを待ち切れない",
        "installer.iss",
        "for I := 1 to 120 do",
        "for I := 1 to 60 do",
    ),
    (
        "韓国語の Windows で、インストーラーが英語になる",
        "installer.iss",
        'Name: "korean"; MessagesFile: "compiler:Languages\\Korean.isl"\n',
        "",
    ),
    (
        "古い版を入れようとしたときの問いに、中国語が無い",
        "installer.iss",
        "chinese.NewerInstalled=",
        "; ",
    ),
]
