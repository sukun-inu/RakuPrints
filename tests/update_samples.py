"""更新のテストに使う、その場限りの鍵と、署名つきの更新の情報。

本物の署名は openssl が作る（tools/release.py の sign）。ここでは、openssl の無い PC でも動くように Python だけで作る。
"""

from __future__ import annotations

import functools
import hashlib
import math
import random
from typing import NamedTuple

from app.update_assets import Update, write_manifest
from app.update_signature import seal, signed_bytes

# 配った先のアプリが読む形の、見本。本物の openssl で 1 度だけ署名した（鍵は、その場で捨てた）。これを読めなくしたり、
# リリースを作る側がこの形で書かなくなったりすると、もう配ってしまった版は、二度と更新できない。
OLD_PAYLOAD = """{
 "schema": 1,
 "product": "RakuPrint",
 "version": "0.4.0",
 "published_at": "2027-01-08T00:00:00+00:00",
 "commit": "0000000000000000000000000000000000000005",
 "notes": "## 直したこと\\n\\n- 印刷",
 "installer": {
  "name": "RakuPrint_Setup_0.4.0.exe",
  "size": 48560623,
  "sha256": "abababababababababababababababababababababababababababababababab"
 }
}""".encode()
OLD_UPDATE = Update("0.4.0", "2027-01-08T00:00:00+00:00", "## 直したこと\n\n- 印刷", 48_560_623, "ab" * 32)
OLD_SIGNATURE = (
    "GCwoVIhqy6Sl8GdKfe9/S6pMWdwgGJmYUE5qmjrNX7u7BaIH5Hksv7skoZTC/1IbBQSYeqTVbeDt6V7Y5PLpQtk4/ObJ0TmR"
    "hEp0c8tt/2hTxDRNV/UmBMfPi+NoYljdHljyhC11Dr48FtcIR1iwN2hoj6Oc/SOI7mqbjFlMQ1FyOFPKEBYX0SUWjtnGsy6k"
    "KfdQlGDW3vx84pGRxcB53J0DJJaEPCSZuj6YaP/KAMghl4592KuzgSIyL5MhatTR1B5cEhJCyxP0roH//Drpz+uSaIBUk6jY"
    "YmKr5lv+4rfRvuxydGGEKveNrPPHmi6a+EqrGL+n+jjlgcy5lwv4gg=="
)
OLD_KEY = int(
    "cae43976ead2970d8c2de912d464485b898287ecd3872234b7978c18aca6a80c9139eb49dc1fbcce42b34a060b5c3c08"
    "cfd3982f8afa9c5d8c1d3d84cb4068a45573abc9f47cbc0ebb83255b30e6b0c4c55174e2191b7719a1bd199053ec6644"
    "246a77d619fd7f9d33ee7ddeb4da2b6fd29b8bf23823537ca16957d4f87fdefe414ddd2728ab047dea75400fdc4cd9d1"
    "fa510861889a340476940b0539c3838edf0167d817ec54b0ef90eaa2ff739190f92acb9115362a91156bd3a03fb9b0b7"
    "837e93524c055da7bad1864bd109f752fc9a08d815f04d9275625602a4abf8d17c7ee00a56aafcafce39fa5d46a86a78"
    "1c4eb9fa537727419ba5fee8f406eccd",
    16,
)

_SMALL_PRIMES = [n for n in range(3, 2000, 2) if all(n % d for d in range(3, int(n**0.5) + 1, 2))]


def _prime(bits: int, source: random.Random) -> int:
    while True:
        # 上の 8 ビットを 1 にしておくと、何個掛けても、鍵の長さがちょうどになる。
        number = source.getrandbits(bits) | (0xFF << (bits - 8)) | 1
        if any(number % small == 0 for small in _SMALL_PRIMES):
            continue
        # 65537 が使えること（number - 1 と互いに素）と、フェルマーのテスト。テスト用の鍵には、これで足りる。
        if (number - 1) % 65537 and pow(2, number - 1, number) == 1:
            return number


class Key(NamedTuple):
    public: int
    private: int

    def sign(self, message: bytes) -> bytes:
        """RSA（PKCS#1 v1.5・SHA-256）の署名。"""
        size = (self.public.bit_length() + 7) // 8
        tail = bytes.fromhex("003031300d060960864801650304020105000420") + hashlib.sha256(message).digest()
        padded = b"\x00\x01" + b"\xff" * (size - 2 - len(tail)) + tail
        return pow(int.from_bytes(padded, "big"), self.private, self.public).to_bytes(size, "big")


@functools.cache
def make_key(name: str = "test", bits: int = 2048) -> Key:
    """名前が同じなら、いつも同じ鍵。

    素数は、2 個ではなく、512 ビットずつを何個か掛ける（2 個だと、4096 ビットの鍵を作るのに 10 秒かかる）。確かめる側
    から見た形は、ふつうの鍵と同じ。
    """
    source = random.Random(name)
    count = math.ceil(bits / 512)
    primes = [_prime(bits // count, source) for _ in range(count)]
    return Key(math.prod(primes), pow(65537, -1, math.prod(prime - 1 for prime in primes)))


def make_update(installer: bytes, version: str = "9.9.9", notes: str = "## 直したこと\n\n- 印刷") -> Update:
    digest = hashlib.sha256(installer).hexdigest()
    return Update(version, "2027-01-08T00:00:00+00:00", notes, len(installer), digest)


def make_manifest(update: Update, key: Key | None = None) -> bytes:
    """署名つきの update.json。"""
    payload = write_manifest(update, "0" * 40)
    return seal(payload, (key or make_key()).sign(signed_bytes(payload)))
