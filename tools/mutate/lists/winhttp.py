"""WinHTTP の呼び方。ここが緩むと、中身を読まれる・ログオン情報が漏れる・会社のプロキシを通れない・閉じるときに落ちる。

壊しても、外から見えるものが変わらないので、入れていないもの（どれも実測）:

- _OPTION_RECEIVE_RESPONSE_TIMEOUT を決めるところ。WinHttpSetTimeouts が、同じ長さまで延ばしている
- winhttp.dll のほかの DLL の winmode=0x800。どれも、この行より先に、ほかのものが読み込んでいる（credui.dll は pywin32 の
  win32cred が読み込む。隣に置かれた偽物も拾うので、この行では防げていない）
"""

FILE = "app/net/winhttp.py"

# 速いものから。大きなファイルと「中止」は、待つ長さと打ち切り方を壊したものだけが、ここまで来る。
TESTS = [
    "tests.test_winhttp",
    "tests.test_net_client.ThroughTheProxyTest",
    "tests.test_net_client.LoginTest",
    "tests.test_net_client.BlockedTest",
    "tests.test_net_client.CertificateTest",
    "tests.test_net_client.StoppingTest",
    "tests.test_net_client.OtherWaysTest",
    "tests.test_net_client.BigFileTest",
]
MUTS = [
    # ---- 誰にも読ませない・すり替えさせない
    (
        "http（暗号化なし）の URL へも頼みに行く",
        FILE,
        'if parts.scheme != "https" or not parts.hostname:',
        "if not parts.hostname:",
    ),
    ("暗号化しないで送る", FILE, "None, None, None, _FLAG_SECURE | _FLAG_REFRESH", "None, None, None, _FLAG_REFRESH"),
    ("破られている古い暗号化（TLS 1.0）も許す", FILE, "return _TLS_1_2 | (", "return 0x80 | _TLS_1_2 | ("),
    (
        "暗号化の版を Windows 任せにする（古い Windows では、破られているものも使う）",
        FILE,
        "        _set_number(self.handle, _OPTION_SECURE_PROTOCOLS, _tls_versions(sys.getwindowsversion().build))\n",
        "",
    ),
    ("Windows 10 に、できない TLS 1.3 を頼む", FILE, "if build >= 20348 else 0", "if build >= 10240 else 0"),
    ("新しい Windows でも TLS 1.3 を使わない", FILE, "if build >= 20348 else 0", "if build >= 99999 else 0"),
    (
        "アプリの隣に置かれた、偽物の winhttp.dll を読み込む",
        FILE,
        'ctypes.WinDLL("winhttp.dll", use_last_error=True, winmode=0x800)',
        'ctypes.WinDLL("winhttp.dll", use_last_error=True)',
    ),
    (
        "証明書を確かめずにつなぐ",
        FILE,
        "            _set_number(self._handle, _OPTION_REDIRECT_POLICY, _REDIRECT_NEVER)\n",
        "            _set_number(self._handle, _OPTION_REDIRECT_POLICY, _REDIRECT_NEVER)\n"
        "            _set_number(self._handle, 31, 0x3300)\n",
    ),
    (
        "転送先を確かめずに、WinHTTP が勝手について行く",
        FILE,
        "            _set_number(self._handle, _OPTION_REDIRECT_POLICY, _REDIRECT_NEVER)\n",
        "",
    ),
    (
        "途中のプロキシが持っている、古い控えや壊れた控えを受け取る",
        FILE,
        "_FLAG_SECURE | _FLAG_REFRESH",
        "_FLAG_SECURE",
    ),
    # ---- ログオン情報とパスワード
    (
        "求められただけで、Windows のログオン情報を渡す",
        FILE,
        "            _set_number(self._handle, _OPTION_AUTOLOGON_POLICY, _AUTOLOGON_HIGH)\n",
        "",
    ),
    ("はじめから「社内」には Windows のログオン情報を渡す", FILE, "_AUTOLOGON_HIGH = 2", "_AUTOLOGON_HIGH = 0"),
    (
        "プロキシに通してもらったあと、サーバーにも Windows のログオン情報を渡す",
        FILE,
        "_AUTOLOGON_PROXY_ONLY = 3",
        "_AUTOLOGON_PROXY_ONLY = 1",
    ),
    (
        "少し前の Windows 10 では、サーバーにも Windows のログオン情報を渡す",
        FILE,
        "_AUTOLOGON_MEDIUM = 0",
        "_AUTOLOGON_MEDIUM = 1",
    ),
    (
        "サーバーのふりをした 407 に、パスワードを渡す",
        FILE,
        "return self.status == 407 and self.answered_by_proxy()",
        "return self.status == 407",
    ),
    ("どの返事も、プロキシのものだとみなす", FILE, "return bool(number.value)", "return True"),
    (
        "入力してもらったものを、プロキシではなくサーバーへ渡す",
        FILE,
        "_set_credentials(self._handle, WINHTTP_AUTH_TARGET_PROXY, scheme, user, password, None)",
        "_set_credentials(self._handle, 0, scheme, user, password, None)",
    ),
    (
        "Windows のログオン情報を、プロキシではなくサーバーへ渡す",
        FILE,
        "_set_credentials(self._handle, WINHTTP_AUTH_TARGET_PROXY, scheme, None, None, None)",
        "_set_credentials(self._handle, 0, scheme, None, None, None)",
    ),
    (
        "少し前の Windows 10 で、プロキシを通れない",
        FILE,
        "        except WinHttpError:\n            # PROXY_ONLY を知らない Windows 10。",
        "        except ZeroDivisionError:\n            # PROXY_ONLY を知らない Windows 10。",
    ),
    (
        "ドメインの無い名前を、プロキシの機械だけのアカウントとして送る",
        FILE,
        '            user = f"\\\\{user}"\n',
        "            pass\n",
    ),
    ("taro@kaisha の前にも \\ を付ける", FILE, 're.search(r"[\\\\@]", user)', 're.search(r"[\\\\]", user)'),
    (
        "Basic の名前にも \\ を付ける",
        FILE,
        "if scheme in (WINHTTP_AUTH_SCHEME_NEGOTIATE, WINHTTP_AUTH_SCHEME_NTLM) and not re",
        "if not re",
    ),
    (
        "何往復かかかる認証を、途中でやめる",
        FILE,
        "                if error.code != ERROR_WINHTTP_RESEND_REQUEST:\n                    error.sent",
        "                if True:\n                    error.sent",
    ),
    ("終わらない認証に、いつまでも付き合う", FILE, "for _attempt in range(10):", "for _attempt in range(10**9):"),
    (
        "ドメインを書かないと、Negotiate では正しいパスワードでも断られる",
        FILE,
        "if scheme in (WINHTTP_AUTH_SCHEME_NEGOTIATE, WINHTTP_AUTH_SCHEME_NTLM) and",
        "if scheme in (WINHTTP_AUTH_SCHEME_NTLM,) and",
    ),
    # ---- プロキシの返事
    (
        "プロキシが断った理由のページを読めない",
        FILE,
        "            _set_number(self._handle, _OPTION_RECEIVE_PROXY_CONNECT_RESPONSE, 1)\n",
        "",
    ),
    (
        "プロキシが受け付ける認証の、最初の行だけを見る",
        FILE,
        "            values.append(buffer.value)\n",
        "            return [buffer.value]\n",
    ),
    ("プロキシが受け付ける認証が分からない", FILE, "return supported.value", "return 0"),
    ("会社の置き場の番号（:8443 など）を無視する", FILE, "parts.port or 443", "443"),
    ("URL の ? から後ろ（署名）を落とす", FILE, ' + (f"?{parts.query}" if parts.query else "")', ""),
    (
        "調べながら少しずつ渡してくるプロキシを、黙り込んだとみなす",
        FILE,
        "min(size or _READ_SIZE, _READ_SIZE)",
        "_READ_SIZE",
    ),
    ("届いた分より多く返す（ファイルが壊れる）", FILE, "self._buffer.raw[:size]", "self._buffer.raw[: size + 1]"),
    (
        "最後の / を省いた行き先で、例外になる",
        FILE,
        'target = (parts.path or "/") +',
        "target = (parts.path or None) +",
    ),
    # ---- どこで失敗したか
    (
        "通ったプロキシの名前を、書いたとおりの大文字で持つ（設定と見比べられない）",
        FILE,
        'self.contacted.append(detail.lower().strip("[]"))',
        'self.contacted.append(detail.strip("[]"))',
    ),
    (
        "IPv6 の番地で書いたプロキシを、設定と見比べられない",
        FILE,
        'self.contacted.append(detail.lower().strip("[]"))',
        "self.contacted.append(detail.lower())",
    ),
    (
        "つながったあとで切られても、「つながらない」と言う",
        FILE,
        "            elif status == _STATUS_CONNECTED:\n                self.connected = True\n",
        "",
    ),
    (
        "使い回した接続での失敗を、「プロキシにつながらない」と言う",
        FILE,
        "self.sent = self.connected = True",
        "self.sent = True",
    ),
    (
        "届いたのかどうかを覚えない（別の道で頼み直して、また 10 分待つ）",
        FILE,
        "self.sent = self.connected = True",
        "self.connected = True",
    ),
    ("証明書のどこが悪いかを捨てる", FILE, "self._certificate |= detail", "pass"),
    (
        "証明書のどこが悪いかを、読み違える",
        FILE,
        "detail = ctypes.cast(information, ctypes.POINTER(wintypes.DWORD)).contents.value",
        "detail = 0",
    ),
    (
        "どのプロキシへ行ったかを、名前で言えない",
        FILE,
        'detail = ctypes.wstring_at(information) if information else ""',
        'detail = ""',
    ),
    (
        "読めなかったヘッダーを、「無い」とみなす（見当違いの説明になる）",
        FILE,
        "                    return values\n                raise\n",
        "                    return values\n                return values\n",
    ),
    (
        "証明書を発行したところではなく、持ち主を「発行したところ」と言う",
        FILE,
        "for flag in (0, _CERT_NAME_ISSUER_FLAG):",
        "for flag in (0, 0):",
    ),
    (
        "証明書に書いてある長い文字で、説明の画面が埋まる",
        FILE,
        "ctypes.create_unicode_buffer(100)",
        "ctypes.create_unicode_buffer(10000)",
    ),
    (
        "証明書の、悪くないところまで「悪い」と書く",
        FILE,
        "[name for bit, name in CERTIFICATE_PROBLEMS.items() if certificate & bit]",
        "[*CERTIFICATE_PROBLEMS.values()]",
    ),
    ("証明書の期限が切れていることを、記録に書かない", FILE, '    0x20: "CERT_DATE_INVALID",\n', ""),
    ("証明書の話ではないのに、証明書のことを書く", FILE, "if owner or issuer:", "if True:"),
    (
        "切れただけの失敗に、証明書のことを書き添える",
        FILE,
        "self._whose_certificate() if self._certificate else ()",
        "self._whose_certificate()",
    ),
    # ---- 待つ長さ
    (
        "届いたあとで黙っているプロキシ（ウイルス検査）を、「届かない」とみなす",
        FILE,
        "self._wait(_STATUS_REQUEST_SENT | _STATUS_SENDREQUEST_COMPLETE, reach_seconds)",
        "self._wait(_STATUS_SENDREQUEST_COMPLETE, reach_seconds)",
    ),
    (
        "つながらないプロキシを、返事を待つ長さ（10 分）まで待つ",
        FILE,
        "self._wait(_STATUS_REQUEST_SENT | _STATUS_SENDREQUEST_COMPLETE, reach_seconds)",
        "self._wait(_STATUS_REQUEST_SENT | _STATUS_SENDREQUEST_COMPLETE, answer_seconds)",
    ),
    (
        "1 つ目の番地に時間を使い切って、予備のプロキシを試せない",
        FILE,
        "_milliseconds(min(reach_seconds, _CONNECT_SECONDS))",
        "_milliseconds(reach_seconds)",
    ),
    (
        "ウイルス検査を、つなぐときの 10 秒で打ち切る",
        FILE,
        "_set_timeouts(self._handle, connect, connect, answer, answer)",
        "_set_timeouts(self._handle, connect, connect, connect, connect)",
    ),
    (
        "送り終わる前に、返事を取りに行く",
        FILE,
        "                    self._wait(_STATUS_SENDREQUEST_COMPLETE, answer_seconds)\n",
        "                    pass\n",
    ),
    # ---- 中止と後始末
    (
        "「中止」を押しても、待ち終わるまで止まらない",
        FILE,
        "            if self._cancelled():\n                raise Cancelled()\n            remaining",
        "            remaining",
    ),
    ("「中止」が効くまで 20 秒かかる", FILE, "_POLL_SECONDS = 0.1", "_POLL_SECONDS = 20.0"),
    (
        "WinHTTP が手を離すのを待たない（アプリを閉じるときに落ちる）",
        FILE,
        "        while self._number in _alive:\n",
        "        while False:\n",
    ),
    (
        "WinHTTP が手を離さないと、いつまでも閉じない",
        FILE,
        "            except queue.Empty:\n                break\n",
        "            except queue.Empty:\n                continue\n",
    ),
    (
        "まだ書き込まれるかもしれないものを、先に捨てる",
        FILE,
        "            except queue.Empty:\n                break\n",
        "            except queue.Empty:\n                _alive.pop(self._number)\n",
    ),
    ("閉じたという知らせを、覚えたままにする", FILE, "        _alive.pop(number, None)\n", "        pass\n"),
    (
        "閉じたあとの知らせで、例外を出す",
        FILE,
        "    if request is None:\n        return\n    detail: Any = None\n",
        "    detail: Any = None\n",
    ),
    (
        "知らせを受け取れない Request を持ち続ける",
        FILE,
        "                _alive.pop(self._number, None)\n",
        "",
    ),
    ("接続を閉じ忘れる", FILE, 'for name in ("_handle", "_connection"):', 'for name in ("_handle",):'),
    (
        "道を閉じ忘れる",
        FILE,
        "            handle, self.handle = self.handle, None\n            _close_handle(handle)\n",
        "            self.handle = None\n",
    ),
    (
        "閉じたつもりの道（Session）が残る",
        FILE,
        "    def __exit__(self, *_error: object) -> None:\n        self.close()\n\n    def close(self) -> None:\n        if self.handle",
        "    def __exit__(self, *_error: object) -> None:\n        pass\n\n    def close(self) -> None:\n        if self.handle",
    ),
    (
        "作りかけで失敗した頼みごとを、片付けない",
        FILE,
        "        except BaseException:\n            self.close()\n            raise\n",
        "        except BaseException:\n            raise\n",
    ),
    (
        "作りかけで失敗したことを、言わない",
        FILE,
        "        except BaseException:\n            self.close()\n            raise\n",
        "        except BaseException:\n            self.close()\n",
    ),
    ("作りかけで失敗した理由が、別の例外で隠れる", FILE, "        self._handle: int | None = None\n", ""),
    (
        "離してもらえないものがあると、閉じるところで例外になる",
        FILE,
        "            except queue.Empty:\n                break\n",
        "            except ZeroDivisionError:\n                break\n",
    ),
    (
        "待つ時間が過ぎていると、閉じるところで例外になる",
        FILE,
        "max(deadline - time.monotonic(), 0.001)",
        "deadline - time.monotonic()",
    ),
    ("調べるために借りた証明書を返さない", FILE, "        _free_certificate(certificate)\n", ""),
    # ---- 古い Windows と、設定
    (
        "IPv6 の設定を知らない Windows 10 で、まったくつながらない",
        FILE,
        "        except WinHttpError:\n            # 古い Windows 10 には無い。",
        "        except ZeroDivisionError:\n            # 古い Windows 10 には無い。",
    ),
    ("設定を読むたびに、メモリーを返し忘れる", FILE, "        _global_free(pointer)\n", "        pass\n"),
    (
        "Windows の設定の、自動構成スクリプトを見ない",
        FILE,
        "bool(config.auto_detect), _take_text(config.pac_url),",
        'bool(config.auto_detect), _take_text(config.pac_url) and "",',
    ),
    (
        "Windows の設定の、プロキシを通さない相手を見ない",
        FILE,
        "_take_text(config.bypass)\n",
        '_take_text(config.bypass) and ""\n',
    ),
    (
        "パソコン全体の設定の、プロキシを通さない相手を見ない",
        FILE,
        'ProxySettings(False, "", _take_text(info.proxy), _take_text(info.bypass))',
        'ProxySettings(False, "", _take_text(info.proxy), _take_text(info.bypass) and "")',
    ),
    (
        "止めてあるサービスに、自動構成スクリプトを動かすように頼む",
        FILE,
        "flags=0x00000002 | 0x00010000",
        "flags=0x00000002",
    ),
    (
        "自動構成スクリプトの答えの「プロキシを通さない相手」を返し忘れる",
        FILE,
        "    _take_text(info.bypass)\n    return _take_text(info.proxy)\n",
        "    return _take_text(info.proxy)\n",
    ),
    # ---- 見つけて直したところ
    (
        "こちらの証明書も見たがる機器を、通れない",
        FILE,
        "            _set_option(self._handle, _OPTION_CLIENT_CERT_CONTEXT, None, 0)\n",
        "",
    ),
    (
        "ログインのあとで黙ったプロキシを、置いていかない",
        FILE,
        "            self.sent = False\n            try:\n",
        "            try:\n",
    ),
    ("長い返事（64 KB まで）を読めない", FILE, "size = wintypes.DWORD(2 * 64 * 1024)", "size = wintypes.DWORD(8192)"),
    ("Server 2022 で、新しい暗号化を使わない", FILE, "build >= 20348", "build > 20348"),
]
