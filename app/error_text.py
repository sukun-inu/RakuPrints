"""利用者に見せる、失敗の理由。"""

from app.i18n import t

_NOT_INSTALLED = (-2147221005, -2147221164)  # CO_E_CLASSSTRING, REGDB_E_CLASSNOTREG


def error_text(exc: Exception) -> str:
    """Windows と Office のエラーは、そのままだと番号とかっこの列になるので、中にある文を取り出す。

    （ファイルを読めないとき（OSError）の文には、ファイルの名前も入っているので、そのまま見せる。）
    """
    if isinstance(exc, OSError) or not hasattr(exc, "strerror"):
        return str(exc) or t("error_unexpected")
    if getattr(exc, "hresult", None) in _NOT_INSTALLED:
        return t("error_office_missing")
    details = getattr(exc, "excepinfo", None)
    return ((details and details[2]) or exc.strerror or str(exc)).strip()
