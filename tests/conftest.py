"""
a1r_common は import 時に `a1r_config.Cfg` を必要とするが、
これは a1r_common パッケージには含まれず、利用側プロジェクトが
別途提供する前提のモジュールである。

テスト実行時のみ、ダミーの a1r_config スタブを sys.modules に
注入して import エラーを回避する。実運用では利用側プロジェクトの
本物の a1r_config.py が使われる。
"""
import sys
import types


def _make_stub():
    stub = types.ModuleType("a1r_config")

    class Cfg:
        work_tmpdl_path = "tmpDownload"
        work_tmpdl_gamen_path = "tmpDownload/gamen"
        path_kick_ini = "./../ini/kick.ini"
        spread_json_shiko = "a1r_wk/dummy_shiko.json"
        spread_json_test = "a1r_wk/dummy_test.json"
        spread_ss_test = "dummy_ss_test"
        spread_ss_shiko = "dummy_ss_shiko"
        sheet_name_uketsuke = "受付一覧★"
        sheet_name_mail_joken = "動作条件"
        sheet_name_taiohyo = "対応表"
        sheet_name_dra = "所属課変換"
        sheet_name_eigyobi = "営業日"
        sheet_name_idpw = "IDPW"
        qjin_spreadsheet_name = "求人媒体更新管理表"
        qjin_sheet_baitai_kanri = "媒体管理表"
        qjin_sheet_msg = "MSG"
        qjin_sheet_mst = "※"

    stub.Cfg = Cfg
    return stub


sys.modules.setdefault("a1r_config", _make_stub())
