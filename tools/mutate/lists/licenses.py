"""部品の表と、ライセンスの文。間違えると、文を付けずに配ったり、違う版のソースを案内したりする。"""

FILE = "app/licenses.py"
TABLE = "licenses/parts.toml"
OWN_TEXT = "licenses/RakuPrints.txt"
QT_TEXT = "licenses/Qt.txt"
SPEC = "RakuPrint.spec"

TESTS = ["tests.test_licenses"]
MUTS = [
    ("exe に、ライセンスの文を入れ忘れる", SPEC, "        ('licenses', 'licenses'),\n", ""),
    (
        "exe に、Python のライセンスの文を入れ忘れる",
        SPEC,
        "        (str(Path(sys.base_prefix, 'LICENSE.txt')), 'licenses/Python'),\n",
        "",
    ),
    ("入れた文ではなく、そのパソコンの Python の文を見せる", FILE, " and not path.exists():", ":"),
    ("ソースから動かすと、Python の文が読めない", FILE, "    if name == PYTHON_TEXT and", "    if False and"),
    ("版の数字の、はじめの桁しか読まない", FILE, r'r"\d+(\.\d+)+"', r'r"\d+"'),
    ("6.12.1 のソースを、6 のフォルダーに探しに行く", FILE, 'version.rpartition(".")', 'version.partition(".")'),
    (
        "その版のソースではなく、もとの場所を案内する",
        FILE,
        "(self.source or self.project)",
        "(self.project or self.source)",
    ),
    (
        "MuPDF のソースとして、PyMuPDF の版のものを案内する",
        TABLE,
        'version_from = "pymupdf:VersionFitz"',
        'version_from = "pymupdf:VersionBind"',
    ),
    (
        "LGPL の Qt の、ソースの場所を書かない",
        TABLE,
        'source = "https://download.qt.io/archive/qt/{minor}/{version}/submodules/"',
        'project = "https://www.qt.io/"',
    ),
    ("ライセンスの文を付け忘れる", TABLE, 'texts = ["pywin32.txt"]', "texts = []"),
    ("MuPDF の中の、小さな部品の文を付け忘れる", TABLE, '"AGPL-3.0.txt", "MuPDF.txt", ', '"AGPL-3.0.txt", '),
    (
        "Qt の中の小さな部品を、古い版のまま案内する",
        QT_TEXT,
        "Qt の中の小さな部品（",
        "Qt の中の小さな部品（6.0.0 と、",
    ),
    ("FreeType を使っていることを書かない", QT_TEXT, "\nPortions of this software are copyright ©", "\n©"),
    (
        "自分のコードの、MIT の文が欠ける",
        OWN_TEXT,
        "The above copyright notice and this permission notice",
        "This notice",
    ),
]
