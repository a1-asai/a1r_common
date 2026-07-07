# a1r_common

採用管理・求人媒体更新まわりの共通処理をまとめたライブラリです。

## インストール

```bash
pip install a1r_common
```

## 必須の外部モジュール: `a1r_config`

このパッケージは `import` された時点で `from a1r_config import Cfg` を実行します。
`a1r_config` は **このパッケージには含まれず**、利用するプロジェクト側が
別途用意する前提のモジュールです。`a1r_config.py` を自分のプロジェクトの
`sys.path` が通る場所（実行スクリプトと同じディレクトリなど）に置いてください。

`Cfg` には最低限、以下の属性が必要です（コード内での参照箇所）:

- `work_tmpdl_path`, `work_tmpdl_gamen_path`
- `path_kick_ini`
- `spread_json_shiko`, `spread_json_test`
- `spread_ss_test`, `spread_ss_shiko`
- `sheet_name_uketsuke`, `sheet_name_mail_joken`, `sheet_name_taiohyo`,
  `sheet_name_dra`, `sheet_name_eigyobi`, `sheet_name_idpw`
- `qjin_spreadsheet_name`, `qjin_sheet_baitai_kanri`, `qjin_sheet_msg`, `qjin_sheet_mst`

> ⚠️ `a1r_config` が見つからない環境で `import a1r_common` すると
> `ModuleNotFoundError: No module named 'a1r_config'` になります。
> PyPI公開後も、この依存はpipの依存関係としては解決されません
> （PyPI上に存在しない自作モジュールのため）。利用者への周知が必要です。

## 前提となるディレクトリ構成

このパッケージは、以下のような特定のディレクトリ構成を前提としています。
パス解決 (`Cmn_getFullPath`) はモジュール自身の場所を基準にした相対パスで
`a1r_wk/` や `ini/` フォルダを探すため、単独の汎用ライブラリとしてではなく、
既存プロジェクトの一部として組み込む形での利用を想定しています。

```
project_root/
├── a1r_wk/
│   └── a1r_config.ini
├── ini/
│   ├── renzoku.ini
│   ├── kick.ini
│   └── date.ini
└── (このパッケージを呼び出すスクリプト等)
```

> ⚠️ `pip install` で site-packages 配下にインストールした場合、
> `__file__` の位置が変わるため、上記の相対パス解決が意図通りに動作しない
> 可能性があります。既存プロジェクト構成をそのまま維持する運用の場合は、
> 実際の配置場所での動作確認を必ず行ってください。

## 使い方

```python
from a1r_common import common, Cmn_SpreadIO, Cmn_QjinSpreadIO

cmn = common()
date = cmn.Cmn_getDate(zenjitsuFlg=False)
```

## 依存ライブラリ

- gspread
- openpyxl
- oauth2client

## ライセンス

MIT
