# SeqAnalyzer サンプル一覧

* `Valid_Integrated_Line.csv`: `DBAddIn` ＋ `VisionAddIn` 連携の正常シーケンスサンプル（Error `0` 件・仕様書自動生成確認用）
* `Invalid_Lint_Demo.csv`: 未定義コマンド（`SEQ-E001`）および必須引数不足（`SEQ-E003`）を意図的に含む Lint 診断確認用サンプル

## CLI 実行例
```powershell
SeqAnalyzer.exe lint .\Valid_Integrated_Line.csv
SeqAnalyzer.exe export .\Valid_Integrated_Line.csv --out .\out --lang ja+en
```