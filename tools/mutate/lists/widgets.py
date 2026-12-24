"""いくつもの窓で使う部品。"""

P = "app/ui/widgets.py"
TESTS = ["tests.test_widgets"]
MUTS = [
    # --- 吹き出し ---
    ("名前の <かっこ> の中が、吹き出しから消える", P, "html.escape(text)", "text"),
    ("吹き出しの 2 行目が、1 行目に続いてしまう", P, ".replace(chr(10), '<br>')", ""),
    ("何も無いのに、空の吹き出しが出る", P, """</qt>" if text else \"\"""", """</qt>\""""),
    # --- ボタン ---
    ("ほかのボタンを押すと、[OK] の色が抜ける", P, '    button.setObjectName("mainButton")\n', "    pass\n"),
    ("窓を開いて Enter を押すと、違うボタンが押される", P, "    button.setDefault(True)\n", "    pass\n"),
    ("ボタンの間隔が、場所によって違う", P, "    row.setSpacing(6)\n", "    row.setSpacing(12)\n"),
    # --- キーボードの位置 ---
    (
        "矢印キーで動かしても、どこにいるのか見えない",
        P,
        "            painter.drawRect(option.rect.adjusted(1, 1, -1, -1))\n",
        "",
    ),
    (
        "マウスで押した升目に、枠が付く",
        P,
        "if option.state & Style.State_HasFocus and option.widget.by_keyboard:",
        "if option.state & Style.State_HasFocus:",
    ),
    (
        "矢印キーを押しても、枠が出ない",
        P,
        "        if event.key() in self._MOVES + self._JUMPS:\n",
        "        if False:\n",
    ),
    ("PageDown や End のあとは、枠が出ない", P, "in self._MOVES + self._JUMPS:", "in self._MOVES:"),
    (
        "Tab キーで一覧に入っても、どこにいるのか見えない",
        P,
        "        if came_by_tab and self.window().testAttribute(QtCore.Qt.WA_KeyboardFocusChange):\n",
        "        if False:\n",
    ),
    (
        "窓を開いただけで、枠が付く",
        P,
        "        if came_by_tab and self.window().testAttribute(QtCore.Qt.WA_KeyboardFocusChange):\n",
        "        if came_by_tab:\n",
    ),
    ("マウスに持ち替えても、枠が残る", P, "        self.leave_keyboard()\n", "        pass\n"),
    (
        "チェックに Tab で来ても、どこにいるのか見えない",
        P,
        "            painter.drawRect(20, 1, self.fontMetrics().horizontalAdvance(self.text()) + 8, self.height() - 2)\n",
        "",
    ),
    (
        "チェックをマウスで押しただけで、枠が付く",
        P,
        "        if self.hasFocus() and self.window().testAttribute(QtCore.Qt.WA_KeyboardFocusChange):\n",
        "        if self.hasFocus():\n",
    ),
    (
        "ほかへ移っても、チェックの枠が残る",
        P,
        "        if self.hasFocus() and self.window().testAttribute(QtCore.Qt.WA_KeyboardFocusChange):\n",
        "        if self.window().testAttribute(QtCore.Qt.WA_KeyboardFocusChange):\n",
    ),
    # --- 表 ---
    (
        "長い理由が、途中で切れる",
        P,
        "        self.verticalHeader().setSectionResizeMode(QtWidgets.QHeaderView.ResizeToContents)\n",
        "",
    ),
    ("文の表に、意味の無い行の番号が出る", P, "        self.verticalHeader().setVisible(False)\n", ""),
    (
        "文の表の右が、空いたままになる",
        P,
        "                header.setSectionResizeMode(column, width)\n",
        "                pass\n",
    ),
    (
        "文の表の、はじめの列の幅が効かない",
        P,
        "                self.setColumnWidth(column, width)\n",
        "                pass\n",
    ),
    ("文の表の字が、線に付きそうに詰まる", P, '        self.setObjectName("textTable")', "        pass"),
    ("印の四角が、左端に寄る", P, "        center_check(option)\n", "        pass\n"),
    ("「…」になった名前を、全部読む方法が無い", P, 'tip(index.data() or "") if cut else ""', '""'),
    ("読めている名前にも、同じ吹き出しを出す", P, 'tip(index.data() or "") if cut else ""', "tip(index.data())"),
    # --- 一覧 ---
    ("プリンターの名前が、重なって読めない", P, "        self.ensurePolished()\n", "        pass\n"),
    (
        "似た名前のプリンターの、後ろの番号が読めない",
        P,
        "        self.setTextElideMode(QtCore.Qt.ElideMiddle)\n",
        "        pass\n",
    ),
    (
        "長い名前が、一覧の右端で切れる",
        P,
        "return QtCore.QSize(0, super().sizeHint(option, index).height())",
        "return super().sizeHint(option, index)",
    ),
    # --- 選ぶ欄 ---
    (
        "欄に入らない名前が、「…」も無しに切れる",
        P,
        "option.fontMetrics.elidedText(option.currentText, QtCore.Qt.ElideRight, field.width())",
        "option.currentText",
    ),
    (
        "長い名前が 1 つあるだけで、選ぶ欄が広がる",
        P,
        "min(size.width(), 12 * self.fontMetrics().height())",
        "size.width()",
    ),
    (
        "開いた一覧でも、名前が途中で切れる",
        P,
        "        view.setMinimumWidth(min(view.sizeHintForColumn(0) + room, self.screen().availableSize().width() // 2))\n",
        "",
    ),
    # --- 名前の文字 ---
    ("長い名前の後ろ（番号）が読めない", P, "self.text(), QtCore.Qt.ElideMiddle", "self.text(), QtCore.Qt.ElideRight"),
    (
        "長い名前が、右端で字の途中から切れる",
        P,
        "            self.shown_text(),\n            self.foregroundRole(),\n",
        "            self.text(),\n            self.foregroundRole(),\n",
    ),
    ("短くした名前を、全部読む方法が無い", P, 'tip(self.text()) if hidden else ""', '""'),
    ("読めている名前にも、同じ吹き出しを出す", P, 'tip(self.text()) if hidden else ""', "tip(self.text())"),
    ("名前の中の記号を、書式と取り違える", P, "        self.setTextFormat(QtCore.Qt.PlainText)\n", "        pass\n"),
    (
        "長い名前が 1 つあるだけで、窓が広がる",
        P,
        "min(size.width(), 6 * self.fontMetrics().height())",
        "size.width()",
    ),
    ("Tab が表から出られず、窓のボタンに着かない", P, "        self.setTabKeyNavigation(False)", "        #"),
]
