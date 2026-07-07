"""
自前の簡易パッケージインデックス(PEP 503準拠の最小実装)を生成するスクリプト。

GitHub Actions から呼び出され、以下を行う:
1. dist/ にビルドされた wheel / sdist を public/packages/ にコピー
   (この処理自体はワークフロー側のcpコマンドで実施済み、
   ここでは public/packages/ の中身を元にHTMLを生成するだけ)
2. public/simple/a1r-common/index.html
   (a1r_common の全パッケージファイルへのリンク一覧)
3. public/simple/index.html
   (登録済みプロジェクト一覧。今はa1r_commonのみ)

PEP 503 (Simple Repository API) では、プロジェクト名はURL上で
正規化(小文字化 + '-_.' の連続を単一の '-' に置換)される必要があるため、
ディレクトリ名は "a1r-common" にしている
(pipが "a1r_common" というインストール要求を自動的に "a1r-common" へ
正規化してこのパスを探しに来る)。
"""
import pathlib

PACKAGES_DIR = pathlib.Path("public/packages")
PROJECT_NORMALIZED_NAME = "a1r-common"
SIMPLE_DIR = pathlib.Path("public/simple") / PROJECT_NORMALIZED_NAME

SIMPLE_DIR.mkdir(parents=True, exist_ok=True)
PACKAGES_DIR.mkdir(parents=True, exist_ok=True)

# a1r_common のファイル(wheel/sdist)だけを対象にする
files = sorted(
    f for f in PACKAGES_DIR.glob("a1r_common-*")
    if f.suffix in (".whl", ".gz")
)

links_html = "\n".join(
    f'    <a href="../../packages/{f.name}">{f.name}</a><br>'
    for f in files
)

project_index_html = f"""<!DOCTYPE html>
<html>
  <head><meta charset="UTF-8"><title>Links for a1r-common</title></head>
  <body>
    <h1>Links for a1r-common</h1>
{links_html}
  </body>
</html>
"""
(SIMPLE_DIR / "index.html").write_text(project_index_html, encoding="utf-8")

root_index_html = f"""<!DOCTYPE html>
<html>
  <head><meta charset="UTF-8"><title>Simple index</title></head>
  <body>
    <a href="{PROJECT_NORMALIZED_NAME}/">{PROJECT_NORMALIZED_NAME}</a><br>
  </body>
</html>
"""
(pathlib.Path("public/simple") / "index.html").write_text(root_index_html, encoding="utf-8")

print(f"Generated index for {len(files)} file(s):")
for f in files:
    print(f"  - {f.name}")
