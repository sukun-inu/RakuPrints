"""会社のプロキシのパスワード。ここが緩むと、偽のプロキシに渡る・メモリーに残る・会社のアカウントがロックされる。"""

FILE = "app/net/proxy_login.py"

TESTS = ["tests.test_proxy_login"]
MUTS = [
    # ---- 誰に渡すか
    (
        "同じ名前を名乗る偽のプロキシに、覚えたパスワードを渡す",
        FILE,
        "return login if before == asked[:_LONGEST_COMMENT] else None",
        "return login",
    ),
    (
        "聞き方の、はじめの数文字だけを見比べる",
        FILE,
        "return login if before == asked[:_LONGEST_COMMENT] else None",
        "return login if before[:5] == asked[:5] else None",
    ),
    (
        "通ったときの聞き方を覚えない（毎回、入れ直しになる）",
        FILE,
        "_accepted[proxy] = login, asked[:_LONGEST_COMMENT]",
        '_accepted[proxy] = login, ""',
    ),
    (
        "保存したものに、聞き方を書かない（アプリを開き直すたびに、入れ直しになる）",
        FILE,
        '        "Comment": asked[:_LONGEST_COMMENT],\n',
        '        "Comment": "",\n',
    ),
    (
        "名乗りの長いプロキシでは、毎回、入れ直しになる",
        FILE,
        "if before == asked[:_LONGEST_COMMENT] else None",
        "if before == asked else None",
    ),
    (
        "会社のドメインに入っていないのに、入っているとみなす",
        FILE,
        "NetGetJoinInformation()[1] == _JOINED_TO_DOMAIN",
        "NetGetJoinInformation()[1] >= 2",
    ),
    (
        "会社のドメインに入っていても、入っていないとみなす",
        FILE,
        "NetGetJoinInformation()[1] == _JOINED_TO_DOMAIN",
        "NetGetJoinInformation()[1] > _JOINED_TO_DOMAIN",
    ),
    (
        "ドメインを調べられないと、更新が止まる",
        FILE,
        "    except pywintypes.error:\n        return False\n",
        "    except ZeroDivisionError:\n        return False\n",
    ),
    # ---- 覚える
    ("選んでいないのに、パスワードを保存する", FILE, "    if not save:\n        return\n", ""),
    (
        "通ったかどうかを見ずに、打ち間違いも保存する",
        FILE,
        "    _typed[proxy] = login, save\n",
        "    _typed[proxy] = login, save\n    accept(proxy, 'NTLM', login)\n",
    ),
    (
        "通ったあとも「まだ試していないもの」のままにする",
        FILE,
        "_login, save = _typed.pop(proxy, (login, False))",
        "_login, save = _typed.get(proxy, (login, False))",
    ),
    (
        "入れたばかりのものより、前に保存したものを使う",
        FILE,
        "login, before = _accepted.get(proxy) or _saved(proxy)",
        "login, before = max(_saved(proxy), _accepted.get(proxy, (None, '')), key=lambda one: one[0] is not None)",
    ),
    (
        "保存を禁じている会社で、更新が止まる",
        FILE,
        "    except pywintypes.error:\n        # 会社の決まりで、",
        "    except ZeroDivisionError:\n        # 会社の決まりで、",
    ),
    (
        "保存したものが、ログオフすると消える",
        FILE,
        "win32cred.CRED_PERSIST_LOCAL_MACHINE",
        "win32cred.CRED_PERSIST_SESSION",
    ),
    (
        "何のためのものか分からない名前で、保存する",
        FILE,
        '_TARGET = "RakuPrint:proxy:{proxy}"',
        '_TARGET = "{proxy}"',
    ),
    (
        "どのプロキシのものかを区別せずに、保存する",
        FILE,
        '_TARGET = "RakuPrint:proxy:{proxy}"',
        '_TARGET = "RakuPrint:proxy"',
    ),
    (
        "保存してある、日本語のパスワードが化ける",
        FILE,
        '.decode("utf-16-le", "replace")',
        '.decode("utf-8", "replace")',
    ),
    (
        "コントロール パネルで中身を消されると、更新が止まる",
        FILE,
        'bytes(entry["CredentialBlob"] or b"")',
        'bytes(entry["CredentialBlob"])',
    ),
    # ---- 断られたら
    ("断られたことを覚えない（同じものを、また送る）", FILE, "    _refused.add((proxy, asked, login))\n", ""),
    (
        "通るようになっても、断られたままにする",
        FILE,
        "    _refused.discard((proxy, asked, login))\n",
        "",
    ),
    ("断られた、入れたばかりのものを、また送る", FILE, "        del _typed[proxy]\n", "        pass\n"),
    (
        "断られたのとは別の、入れてもらったばかりのものまで消す",
        FILE,
        "    if typed(proxy) == login:\n",
        "    if typed(proxy):\n",
    ),
    (
        "変えたあとの古いパスワードを、アプリを閉じるまで送り続ける",
        FILE,
        "        del _accepted[proxy]\n",
        "        pass\n",
    ),
    (
        "断られたのとは別の、通っていたものまで忘れる",
        FILE,
        'if _accepted.get(proxy, (None, ""))[0] == login:',
        "if proxy in _accepted:",
    ),
    (
        "変えたあとの古いパスワードを、保存したままにする（次の日も送る）",
        FILE,
        "        win32cred.CredDelete(_TARGET.format(proxy=proxy), win32cred.CRED_TYPE_GENERIC, 0)\n",
        "        pass\n",
    ),
    (
        "断られたのとは別の、保存してあるものまで消す",
        FILE,
        "    if _saved(proxy)[0] == login:\n",
        "    if _saved(proxy)[0]:\n",
    ),
    (
        "ほかのプロキシで断られたものまで、断られたとみなす",
        FILE,
        "return (proxy, asked, login) in _refused",
        "return any(login == one[2] for one in _refused)",
    ),
    # ---- 記録とメモリーに残さない
    ("ログにパスワードが出る", FILE, 'return f"Login(user={self.user!r})"', "return tuple.__repr__(self)"),
    (
        "読むために写したパスワードを、メモリーに残す",
        FILE,
        "        ctypes.memset(password, 0, ctypes.sizeof(password))\n",
        "        pass\n",
    ),
    (
        "Windows から受け取ったパスワードを、消さずに返す",
        FILE,
        "        ctypes.memset(address, 0, size.value)\n",
        "",
    ),
    ("Windows から受け取ったメモリーを、返し忘れる", FILE, "        _free(address)\n", ""),
    # ---- 聞く画面
    ("「記憶する」を選べない", FILE, "_GENERIC | _CHECKBOX,", "_GENERIC,"),
    ("「記憶する」を選んでも、保存しない", FILE, "bool(save.value)\n", "False\n"),
    ("会社のアカウントしか入れられない画面を出す", FILE, "_GENERIC | _CHECKBOX,", "_CHECKBOX,"),
    ("断られたことを、画面で伝えない", FILE, "_ERROR_LOGON_FAILURE if refused else 0", "0"),
    ("断られたあと、名前から入れ直しになる", FILE, "_packed(refused.user) if refused else None", "None"),
    (
        "画面が、アプリの後ろに隠れる",
        FILE,
        "_UiInfo(ctypes.sizeof(_UiInfo), window,",
        "_UiInfo(ctypes.sizeof(_UiInfo), None,",
    ),
    (
        "画面を閉じただけで、エラーになる",
        FILE,
        "    if result == _ERROR_CANCELLED:\n        return None\n",
        "",
    ),
    ("画面を出せなかったのに、入力されたとみなす", FILE, "        raise ctypes.WinError(result)\n", "        pass\n"),
    (
        "読めなかったのに、空のパスワードを送る",
        FILE,
        "            raise ctypes.WinError(ctypes.get_last_error())\n        return Login",
        "            pass\n        return Login",
    ),
    ("会社の長いアカウント名を入れられない", FILE, "_LONGEST_NAME = 514", "_LONGEST_NAME = 65"),
    ("長いパスワードを入れられない", FILE, "_LONGEST_PASSWORD = 257", "_LONGEST_PASSWORD = 65"),
    ("名前の前後に付いた空白のせいで、断られる", FILE, "user.value.strip()", "user.value"),
    (
        "パスワードの前後の空白を、勝手に取る",
        FILE,
        "password.value)\n    finally",
        "password.value.strip())\n    finally",
    ),
    (
        "保存したパスワードを読む部品が、exe に入らない（保存した人だけ、更新が必ず失敗する）",
        FILE,
        "import win32timezone  # type: ignore  # noqa: F401\n",
        "",
    ),
    (
        "名前を入れておけないとき、でたらめな文字の入った画面を出す",
        FILE,
        '    if not _pack(_PACK_GENERIC, user, "", buffer, size):\n        raise ctypes.WinError(ctypes.get_last_error())\n',
        '    _pack(_PACK_GENERIC, user, "", buffer, size)\n',
    ),
]
