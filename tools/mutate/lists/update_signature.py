"""更新の情報の署名。ここの 1 つでも捕まらなければ、偽物の更新を入れられる。"""

FILE = "app/update_signature.py"
CHECK = "    if not any(is_signed_by(key, message, signature) for key in public_keys for signature in signatures):\n"
CAUGHT = "except (ValueError, KeyError, TypeError, RecursionError) as error:"

TESTS = [
    "tests.test_update_signature.FormatTest",
    "tests.test_update_signature.OpenSealedTest",
    "tests.test_update_signature.IsSignedByTest",
]
MUTS = [
    # ---- 署名を確かめるところ ----
    ("署名を確かめない", FILE, CHECK, "    if False:\n"),
    ("署名が付いてさえいれば、誰のものでも通す", FILE, CHECK, "    if not signatures:\n"),
    (
        "鍵の無いアプリが、何でも通す",
        FILE,
        CHECK,
        "    keys = list(public_keys)\n"
        "    if keys and not any(is_signed_by(key, message, one) for key in keys for one in signatures):\n",
    ),
    ("知っている鍵の全部で署名してあるものしか通さない", FILE, "if not any(is_signed_by", "if not all(is_signed_by"),
    ("予備の鍵で署名した更新が届かない", FILE, "for key in public_keys for", "for key in tuple(public_keys)[:1] for"),
    ("並べて置いた署名の、1 つ目しか見ない", FILE, "for signature in signatures)", "for signature in signatures[:1])"),
    ("ほかの用途のものを通す", FILE, "    if kind != PAYLOAD_TYPE:\n", "    if False:\n"),
    (
        "署名したものとは別の中身を返す",
        FILE,
        "    return payload\n",
        '    return payload.replace(b"9.9.9", b"9.9.8")\n',
    ),
    (
        "署名を確かめたのとは別の、並べて書いてある中身を返す",
        FILE,
        "    return payload\n",
        '    return base64.b64decode(dict(reversed(json.loads(data, object_pairs_hook=list)))["payload"])\n',
    ),
    ("うしろに何か付いたファイルを通す", FILE, "json.loads(data)", "json.JSONDecoder().raw_decode(data.decode())[0]"),
    # ---- 署名の対象 ----
    (
        "種類を署名に含めない",
        FILE,
        'return b"DSSEv1 %d %b %d %b" % (len(kind), kind, len(payload), payload)',
        "return payload",
    ),
    (
        "長さを署名に含めない",
        FILE,
        'b"DSSEv1 %d %b %d %b" % (len(kind), kind, len(payload), payload)',
        'b"DSSEv1 %b %b" % (kind, payload)',
    ),
    ("種類の名前が変わり、前の版が更新できない", FILE, "vnd.rakuprint.update+json", "vnd.rakuprints.update+json"),
    # ---- 1 つの署名の計算 ----
    (
        "ハッシュの値だけを見て、詰め物を見ない（2006 年の偽造がそのまま通る）",
        FILE,
        'return pow(number, _EXPONENT, modulus) == int.from_bytes(expected, "big")',
        'return pow(number, _EXPONENT, modulus).to_bytes(size, "big").endswith(tail)',
    ),
    (
        "詰め物のうしろのごみを見逃す",
        FILE,
        'return pow(number, _EXPONENT, modulus) == int.from_bytes(expected, "big")',
        'return tail in pow(number, _EXPONENT, modulus).to_bytes(size, "big")',
    ),
    (
        "詰め物の始まりが違い、本物の署名を断る",
        FILE,
        'expected = b"\\x00\\x01" + b"\\xff"',
        'expected = b"\\x00\\x02" + b"\\xff"',
    ),
    (
        "詰め物の種類を 2 とおり通す",
        FILE,
        'return pow(number, _EXPONENT, modulus) == int.from_bytes(expected, "big")',
        'found = pow(number, _EXPONENT, modulus).to_bytes(size, "big")\n    return found[2:] == expected[2:]',
    ),
    (
        "ハッシュの種類の名前を入れ忘れ、本物の署名を断る",
        FILE,
        'tail = b"\\x00" + _SHA256_PREFIX + ',
        'tail = b"\\x00" + ',
    ),
    (
        "ハッシュの種類の名前が違う署名を通す",
        FILE,
        'return pow(number, _EXPONENT, modulus) == int.from_bytes(expected, "big")',
        'found = pow(number, _EXPONENT, modulus).to_bytes(size, "big")\n'
        "    return found[: size - 51] == expected[: size - 51] and found[-32:] == expected[-32:]",
    ),
    ("長さの違う署名を通す", FILE, "if len(signature) != size or number >= modulus:", "if number >= modulus:"),
    (
        "1 つの署名の、別の書き方を通す",
        FILE,
        "if len(signature) != size or number >= modulus:",
        "if len(signature) != size:",
    ),
    ("合わない署名を合っていると言う", FILE, "        return False\n    tail", "        return True\n    tail"),
    ("指数が違い、本物の署名を断る", FILE, "_EXPONENT = 65537", "_EXPONENT = 3"),
    ("本番の大きさの鍵を使えない", FILE, "size = (modulus.bit_length() + 7) // 8", "size = 256"),
    # ---- 署名つきのファイルではないものが届いたとき ----
    ("お知らせのページが届くと落ちる", FILE, CAUGHT, "except (KeyError, TypeError, RecursionError) as error:"),
    ("署名の無いファイルが届くと落ちる", FILE, CAUGHT, "except (ValueError, TypeError, RecursionError) as error:"),
    ("形の違うファイルが届くと落ちる", FILE, CAUGHT, "except (ValueError, KeyError, RecursionError) as error:"),
    ("深く入れ子にしたファイルで落ちる", FILE, CAUGHT, "except (ValueError, KeyError, TypeError) as error:"),
    # ---- 書く側（リリースの workflow）----
    (
        "リリースが、署名をほかの名前で書く",
        FILE,
        '"signatures": [{"sig": base64',
        '"signatures": [{"signature": base64',
    ),
    ("リリースが、中身をほかの名前で書く", FILE, '"payload": base64', '"content": base64'),
    ("リリースが、種類を書かない", FILE, '        "payloadType": PAYLOAD_TYPE,\n', ""),
]
