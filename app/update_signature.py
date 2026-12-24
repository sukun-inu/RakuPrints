"""更新の情報に付いた署名を確かめる。

**何から守るか。** 更新の情報（update.json）とインストーラーは、GitHub・配信網・会社のプロキシ・社内の共有フォルダーを
通ってくる。そのどこかで中身を差し替えられても、利用者のパソコンで動かないようにする。署名を作れるのは、リリースの
workflow だけが使える秘密の鍵か、持ち主が別の場所にしまってある予備の鍵（docs/RELEASE.ja.md の「署名の鍵」）だけ。
HTTPS だけに頼らないのは、通信を中継して検査するプロキシ（会社ではふつうにある）が、中身を書き換えられる立場にいるから。

入れ物の形は DSSE（https://github.com/secure-systems-lab/dsse）、署名は RSA（PKCS#1 v1.5・SHA-256）。確かめる側は、
Python の標準ライブラリだけで書ける。暗号の部品を足さないのは、アプリに入る部品が増えるほど、脆弱性の直しを配る回数も
増えるため。

標準ライブラリだけで動くこと（リリースの workflow が、PySide6 の無い runner で読み込む）。
"""

from __future__ import annotations

import base64
import hashlib
import json
from typing import Iterable

PAYLOAD_TYPE = "application/vnd.rakuprint.update+json"
_EXPONENT = 65537
# 「この後ろの 32 バイトは SHA-256 の値」という決まった前置き（RFC 8017 の 9.2）。
_SHA256_PREFIX = bytes.fromhex("3031300d060960864801650304020105000420")


class SignatureProblem(Exception):
    """署名を確かめられなかった。理由が何であっても、更新してはいけない。"""


def signed_bytes(payload: bytes) -> bytes:
    """署名の対象。中身だけでなく種類も含めて署名する（別の用途の署名を、更新の情報として使い回せないように）。"""
    kind = PAYLOAD_TYPE.encode("ascii")
    return b"DSSEv1 %d %b %d %b" % (len(kind), kind, len(payload), payload)


def is_signed_by(modulus: int, message: bytes, signature: bytes) -> bool:
    """`modulus` の公開鍵で、`message` の署名が合っているか。

    署名から読み取った中身を調べるのではなく、「正しい署名なら必ずこうなる」という値を丸ごと作って比べる。詰め物の
    読み方の甘さを突く偽造（Bleichenbacher, 2006）の入り込む隙がない。
    """
    size = (modulus.bit_length() + 7) // 8
    number = int.from_bytes(signature, "big")
    if len(signature) != size or number >= modulus:
        return False
    tail = b"\x00" + _SHA256_PREFIX + hashlib.sha256(message).digest()
    expected = b"\x00\x01" + b"\xff" * (size - 2 - len(tail)) + tail
    return pow(number, _EXPONENT, modulus) == int.from_bytes(expected, "big")


def seal(payload: bytes, signature: bytes) -> bytes:
    """署名と中身を、1 つのファイルにまとめる。"""
    envelope = {
        "payloadType": PAYLOAD_TYPE,
        "payload": base64.b64encode(payload).decode("ascii"),
        "signatures": [{"sig": base64.b64encode(signature).decode("ascii")}],
    }
    return json.dumps(envelope, indent=1).encode("ascii") + b"\n"


def open_sealed(data: bytes, public_keys: Iterable[int]) -> bytes:
    """署名を確かめて、中身を返す。どれか 1 つの鍵で合っていればよい。合わなければ SignatureProblem。"""
    try:
        envelope = json.loads(data)
        kind = envelope["payloadType"]
        payload = base64.b64decode(envelope["payload"], validate=True)
        signatures = [base64.b64decode(item["sig"], validate=True) for item in envelope["signatures"]]
    except (ValueError, KeyError, TypeError, RecursionError) as error:
        raise SignatureProblem(f"not a signed file ({type(error).__name__})") from error
    if kind != PAYLOAD_TYPE:
        raise SignatureProblem(f"signed for another purpose ({kind!r})")
    message = signed_bytes(payload)
    if not any(is_signed_by(key, message, signature) for key in public_keys for signature in signatures):
        raise SignatureProblem("not signed with a key this app knows")
    return payload
