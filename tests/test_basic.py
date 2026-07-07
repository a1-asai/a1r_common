"""
最低限のスモークテスト。

common クラスの __init__ は a1r_config.ini の読み込みを前提としているため、
実際の設定ファイルなしでは実行時にインスタンス化できません。
ここでは import が壊れていないこと、および設定ファイルに依存しない
Cmn_getFullPath のパス解決ロジックのみを検証します。
"""
import os

from a1r_common import common, Cmn_SpreadIO, Cmn_QjinSpreadIO


def test_import():
    assert common is not None
    assert Cmn_SpreadIO is not None
    assert Cmn_QjinSpreadIO is not None


def test_get_full_path_logic():
    # __init__ を経由せずにインスタンスを作り、
    # 設定ファイル非依存のメソッドだけを検証する
    obj = common.__new__(common)
    result = obj.Cmn_getFullPath("a1r_wk/a1r_config.ini")
    assert result.endswith(os.path.join("a1r_wk", "a1r_config.ini"))
