# xls2xlsx

旧形式の Excel ブック（.xls）を、値と書式を保ったまま .xlsx に変換します。
.xls の読み込みには xlrd を、.xlsx の書き出しには openpyxl を使います。

## 使い方

```console
$ uv run xls2xlsx input.xls              # input.xlsx に保存
$ uv run xls2xlsx input.xls output.xlsx
$ uv run xls2xlsx input.xls -f           # 既存の出力ファイルを上書き
```

Python からは次のように呼び出します。

```python
from xls2xlsx import convert, xls_to_workbook

convert("input.xls", "output.xlsx")
workbook = xls_to_workbook("input.xls")  # 保存前の openpyxl Workbook
```

## 引き継ぐもの

- 値：文字列、数値、真偽値、エラー値、日付・時刻・経過時間（`datetime` または `timedelta` に変換）
- セルの書式：フォント、塗りつぶし、罫線、配置、保護、表示形式
- リッチテキスト（セル内で一部だけ異なるフォント）
- 結合セル（結合範囲内の各セルの罫線も含む）
- 行の高さと列の幅、非表示の行と列、アウトラインのレベル、行と列の書式
- ハイパーリンク、コメント
- ウィンドウ枠の固定、倍率、枠線の表示、改ページ、シートの表示状態、アクティブなシート
- 既定のフォント（openpyxl の Normal スタイルに設定し、列幅の基準を元のブックと揃える）

ロケールに依存する組み込みの表示形式（和暦など）は、表示形式の ID のまま引き継ぎます。
そのため、Excel で開くと元の .xls と同じように表示されます。

変換時の注意点は次のとおりです。

- 日付は、変換すると値が変わる場合（1900 年 2 月 29 日、1 ミリ秒未満の端数、範囲外）は数値のまま残し、表示形式だけを引き継ぎます。
- XML で表せない制御文字は、Excel と同じ `_xHHHH_` 形式でエスケープします。
- フォントの太字は、太さ（weight）が 600 以上かどうかで判定します。

## 引き継がないもの

xlrd が読み取れない情報と、openpyxl で書き出せない情報は変換できません。

- 数式（保存されている計算結果の値だけを引き継ぐ）
- 名前の定義、印刷範囲、ページ設定
- 条件付き書式、入力規則、シートの保護
- 図形、画像、グラフ
- 結合セルのうち、左上以外のセルに付いたコメントとハイパーリンク
- 表示形式の文字列を持たない組み込みの表示形式（ID は引き継ぐが、openpyxl 上では `General` と見える）

## 開発

```console
$ uv sync
$ uv run pytest
```

テストでは xlwt で .xls を生成し、変換結果を openpyxl で読み直して確かめます。
