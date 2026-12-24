"""更新の情報の署名（app/update_signature.py）。本物だけを通し、少しでも違えば、必ず断る。

ここが甘いと、通信の途中や社内の共有フォルダーに割り込める人が、全員のパソコンに好きなプログラムを入れられる。
"""

import base64
import hashlib
import json
import unittest

from app import update_keys
from app.update_signature import PAYLOAD_TYPE, SignatureProblem, is_signed_by, open_sealed, seal, signed_bytes
from tests.update_samples import OLD_KEY, OLD_PAYLOAD, OLD_SIGNATURE, make_key

PAYLOAD = '{"version": "9.9.9", "notes": "印刷"}'.encode()
EVIL = PAYLOAD.replace(b"9.9.9", b"9.9.8")
KEY = make_key()
SEALED = seal(PAYLOAD, KEY.sign(signed_bytes(PAYLOAD)))


def text_of(data: bytes) -> str:
    return base64.b64encode(data).decode("ascii")


def changed(**fields) -> bytes:
    return json.dumps({**json.loads(SEALED), **fields}).encode()


class FormatTest(unittest.TestCase):
    """配った先のアプリと申し合わせた形。変えると、もう配ってしまった版は、二度と更新できない。"""

    ENVELOPE = {
        "payloadType": "application/vnd.rakuprint.update+json",
        "payload": text_of(OLD_PAYLOAD),
        "signatures": [{"sig": OLD_SIGNATURE}],
    }

    def test_a_file_signed_by_openssl_long_ago_is_still_accepted(self):
        self.assertEqual(open_sealed(json.dumps(self.ENVELOPE).encode(), [OLD_KEY]), OLD_PAYLOAD)

    def test_the_release_still_writes_the_same_form(self):
        self.assertEqual(json.loads(seal(OLD_PAYLOAD, base64.b64decode(OLD_SIGNATURE))), self.ENVELOPE)

    def test_what_is_signed_is_the_purpose_and_the_content_with_their_lengths(self):
        """長さが無いと、種類と中身の境目をずらして、同じ署名のまま、別の意味に読ませられる。"""
        self.assertEqual(signed_bytes("印".encode()), b"DSSEv1 37 application/vnd.rakuprint.update+json 3 \xe5\x8d\xb0")


class OpenSealedTest(unittest.TestCase):
    def refused(self, data: bytes, keys=(KEY.public,)):
        with self.assertRaises(SignatureProblem):
            open_sealed(data, keys)

    def refused_or_unchanged(self, data: bytes, what: object):
        """断るか、署名したとおりの中身を返すかの、どちらか。ほかの例外で落ちてもいけない。"""
        try:
            content = open_sealed(data, [KEY.public])
        except SignatureProblem:
            return
        self.assertEqual(content, PAYLOAD, what)

    def test_a_genuine_file_gives_its_content(self):
        self.assertEqual(open_sealed(SEALED, [KEY.public]), PAYLOAD)

    def test_any_of_the_known_keys_is_enough(self):
        """いつもの鍵が漏れたときは、予備の鍵で署名した版で、配った先のアプリを救い出す。"""
        self.assertEqual(open_sealed(SEALED, [make_key("other").public, KEY.public]), PAYLOAD)
        both = [{"sig": text_of(make_key(name).sign(signed_bytes(PAYLOAD)))} for name in ("a", "b")]
        for name in ("a", "b"):
            self.assertEqual(open_sealed(changed(signatures=both), [make_key(name).public]), PAYLOAD)

    def test_signatures_this_app_does_not_understand_do_not_matter(self):
        """新しい種類の署名を並べて置いても、古い版のアプリが、自分の分かるものを見つけられること。"""
        right = {"sig": text_of(KEY.sign(signed_bytes(PAYLOAD))), "keyid": "new"}
        others = [{"sig": text_of(b"short")}, {"sig": text_of(bytes(512))}]
        self.assertEqual(open_sealed(changed(signatures=[*others, right], extra=1), [KEY.public]), PAYLOAD)
        self.refused(changed(signatures=others))

    def test_a_stranger_cannot_sign(self):
        self.refused(seal(PAYLOAD, make_key("stranger").sign(signed_bytes(PAYLOAD))))
        self.refused(changed(signatures=[]))

    def test_an_app_without_keys_trusts_nothing(self):
        self.refused(SEALED, ())

    def test_a_changed_content_is_refused(self):
        self.refused(changed(payload=text_of(EVIL)))

    def test_the_purpose_is_signed_too(self):
        """別の用途の署名を、更新の情報として使い回せない。"""
        self.refused(changed(payloadType="application/x-other"))
        kind = "application/x-other"
        other = b"DSSEv1 %d %b %d %b" % (len(kind), kind.encode(), len(PAYLOAD), PAYLOAD)
        self.refused(seal(PAYLOAD, KEY.sign(other)))
        self.refused(seal(PAYLOAD, KEY.sign(PAYLOAD)))

    def test_a_field_written_twice_only_gives_what_was_signed(self):
        """本物の署名に、偽の中身を並べて書いても、確かめたものとは別のものが返ることはない。"""
        genuine, evil = f'"payload": "{text_of(PAYLOAD)}"'.encode(), f'"payload": "{text_of(EVIL)}"'.encode()
        self.assertEqual(SEALED.count(genuine), 1)
        self.assertEqual(open_sealed(SEALED.replace(genuine, evil + b", " + genuine), [KEY.public]), PAYLOAD)
        self.refused(SEALED.replace(genuine, genuine + b", " + evil))

    def test_no_byte_can_be_changed_unnoticed(self):
        """どこを変えても・抜いても・足しても、別の中身は出てこない。"""
        for position in range(len(SEALED)):
            before, byte, after = SEALED[:position], SEALED[position], SEALED[position + 1 :]
            for other in (b"", bytes([byte ^ 1]), bytes([byte ^ 0x20]), bytes([byte, byte]), b'"', b"\x00"):
                self.refused_or_unchanged(before + other + after, (position, other))

    def test_only_the_whole_file_counts(self):
        """途中で切れたものも、うしろに何か付いたもの（お知らせのページを足してくるプロキシがある）も、使わない。"""
        whole = SEALED.rstrip()
        for length in range(len(whole)):
            self.refused(whole[:length])
        for more in (b"<html></html>", b"\x00", SEALED):
            self.refused(SEALED + more)

    def test_what_a_proxy_sends_instead_is_refused_not_crashed_on(self):
        for label, data in {
            "nothing": b"",
            "a page": b"<!DOCTYPE html><html><body>blocked</body></html>",
            "a list": b"[]",
            "a number": b"1",
            "null": b"null",
            "not text": b"\xff\xfe\x00",
            "nested too deep": b"[" * 100_000,
            "no signature": json.dumps({"payloadType": PAYLOAD_TYPE, "payload": ""}).encode(),
            "payload is a number": changed(payload=5),
            "payload is not base64": changed(payload="***"),
            "payload is not even ascii": changed(payload="印刷"),
            "signatures is text": changed(signatures="abc"),
            "a signature is a list": changed(signatures=[[]]),
            "a signature is empty": changed(signatures=[{"sig": ""}]),
        }.items():
            with self.subTest(label):
                self.refused(data)


class IsSignedByTest(unittest.TestCase):
    MESSAGE = b"message"

    def forged(self, block: bytes) -> bool:
        """詰め物を好きな形にした署名（鍵を持っている人が、わざと崩したもの）。"""
        number = pow(int.from_bytes(block, "big"), KEY.private, KEY.public)
        return is_signed_by(KEY.public, self.MESSAGE, number.to_bytes(256, "big"))

    def test_only_the_exact_padding_is_accepted(self):
        """詰め物の読み方が甘いと、鍵が無くても署名を作れてしまう（Bleichenbacher, 2006）。"""
        prefix = bytes.fromhex("3031300d060960864801650304020105000420")
        digest = hashlib.sha256(self.MESSAGE).digest()
        right = b"\x00\x01" + b"\xff" * (256 - 3 - 51) + b"\x00" + prefix + digest
        self.assertTrue(self.forged(right))
        for label, block in {
            "short padding, garbage at the end": (b"\x00\x01" + b"\xff" * 8 + b"\x00" + prefix + digest).ljust(
                256, b"\x55"
            ),
            "garbage in the padding": b"\x00\x01" + b"\xfe" + right[3:],
            "garbage in the middle": right[:100] + b"\x55" * 50 + right[150:],
            "another kind of block": b"\x00\x02" + right[2:],
            "no hash name": b"\x00\x01" + b"\xff" * (256 - 3 - 32) + b"\x00" + digest,
            "another hash name": right.replace(prefix, bytes.fromhex("3031300d060960864801650304020205000420")),
            "another message": right[:-32] + hashlib.sha256(b"other").digest(),
        }.items():
            with self.subTest(label):
                self.assertEqual(len(block), 256)
                self.assertFalse(self.forged(block))

    def test_every_odd_size_is_refused(self):
        good = KEY.sign(self.MESSAGE)
        self.assertTrue(is_signed_by(KEY.public, self.MESSAGE, good))
        for label, signature in {
            "empty": b"",
            "one byte short": good[1:],
            "a zero in front": b"\x00" + good,
            "zero": bytes(256),
            "one": bytes(255) + b"\x01",
            "larger than the modulus": b"\xff" * 256,
        }.items():
            with self.subTest(label):
                self.assertFalse(is_signed_by(KEY.public, self.MESSAGE, signature))

    def test_a_signature_has_only_one_form(self):
        """鍵の数を足しても、計算の答えは同じになる。それも別の署名として通すと、本物を見分ける決まりが緩む。"""
        message, genuine = signed_bytes(OLD_PAYLOAD), base64.b64decode(OLD_SIGNATURE)
        self.assertTrue(is_signed_by(OLD_KEY, message, genuine))
        self.assertFalse(
            is_signed_by(OLD_KEY, message, (int.from_bytes(genuine, "big") + OLD_KEY).to_bytes(256, "big"))
        )

    def test_a_key_of_another_size_works(self):
        """本番の鍵は 4096 ビット。大きさを決め打ちにしていないこと。"""
        for bits in (3072, 4096):
            with self.subTest(bits=bits):
                key = make_key(f"size {bits}", bits)
                self.assertEqual(key.public.bit_length(), bits)
                self.assertTrue(is_signed_by(key.public, self.MESSAGE, key.sign(self.MESSAGE)))


class PublicKeysTest(unittest.TestCase):
    def test_the_keys_of_the_app_are_strong_and_not_for_tests(self):
        """scripts/setup-signing.ps1 が書いた形のまま（いつもの鍵と予備の鍵の 2 本。鍵を作る前は 0 本）。"""
        keys = update_keys.PUBLIC_KEYS
        self.assertIn(len(keys), (0, 2))
        self.assertEqual(len(set(keys)), len(keys))
        for key in keys:
            self.assertEqual((key.bit_length(), key % 2), (4096, 1))


if __name__ == "__main__":
    unittest.main()
