"""更新を通しで試すための、使い捨ての版（e2e/trial.py）。CI の update のジョブが使う。"""

import re
import shutil
import tempfile
import unittest
from pathlib import Path

from e2e import trial
from tests.support import ROOT
from tests.update_samples import make_key

CHANGED = ("app/__init__.py", "app/version.py", "app/update_keys.py", "app/update_setup.py", "installer.iss")


def keys_of_the_owner() -> str:
    """scripts/setup-signing.ps1 が app/update_keys.py に書く形。"""
    script = (ROOT / "scripts/setup-signing.ps1").read_text(encoding="utf-8-sig")
    lines = re.search(r"\$lines = @\((.*?)\n\)", script, re.DOTALL)[1]
    written = "\n".join(re.findall(r'^ +"(.*)"$', lines, re.MULTILINE))
    return written.replace("$usualPublic", "0xAB").replace("$sparePublic", "0xCD")


class TrialTest(unittest.TestCase):
    def source(self) -> Path:
        """写したばかりのソース（変えるところだけ）。"""
        folder = Path(self.enterContext(tempfile.TemporaryDirectory()))
        for name in ("app", "RELEASE_NOTES"):
            Path(folder, name).mkdir()
        for name in CHANGED:
            shutil.copyfile(ROOT / name, Path(folder, name))
        return folder

    def test_it_can_be_made_before_and_after_the_owner_creates_the_keys(self):
        """鍵を入れたとたんに、更新を通しで試すジョブが全部落ちて、次の版を出せなくなる。"""
        key, folder = make_key("trial"), self.source()
        file = folder / "app/update_keys.py"
        head = file.read_text(encoding="utf-8").partition("PUBLIC_KEYS: ")[0]
        for keys, known in (("PUBLIC_KEYS: tuple[int, ...] = ()\n", ()), (keys_of_the_owner(), (0xAB, 0xCD))):
            with self.subTest(known=known):
                file.write_text(head + keys, encoding="utf-8")
                self.assertEqual(self.keys_in(file), known)
                trial.make_trial(folder, trial.OLD, key, False)
                self.assertEqual(self.keys_in(file), (key.public,))

    def test_the_parts_of_the_two_versions_do_not_lie_at_the_same_places(self):
        """同じだと、開いたままの前の版が、新しい exe から部品を読んでしまっても、たまたま動いて、テストが通る。"""
        sizes = set()
        for version in (trial.OLD, trial.NEW):
            folder = self.source()
            trial.make_trial(folder, version, make_key("trial"), False)
            sizes.add((folder / "app/__init__.py").stat().st_size)
        self.assertEqual(len(sizes), 2)

    @staticmethod
    def keys_in(file: Path) -> tuple[int, ...]:
        names: dict = {}
        exec(file.read_text(encoding="utf-8"), names)
        return names["PUBLIC_KEYS"]


if __name__ == "__main__":
    unittest.main()
