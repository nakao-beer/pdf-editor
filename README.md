# PDFテキスト追加＆編集ツール（pdf-editor）

Windows 向けに作成した、初心者でも直感的に使える Python 製 PDF 編集デスクトップアプリです。

Repository: https://github.com/nakao-beer/pdf-editor

## 主な機能
- テキスト枠の追加・編集（縦揃え：上・中央・下、横揃え、フォント・サイズ・文字色・枠線・背景色）
- 図形（四角形・楕円）・Excel風矢印の追加、線の色・太さ変更
- 印鑑（丸印）＆日付印（部署名・日付・名前、透過PNG出力）
- 範囲選択による切り取り・コピー・貼り付け（白塗り消し対応）
- ツールバーの「元に戻す」「やり直す」ボタン（`Ctrl+Z` / `Ctrl+Y`・履歴なし時は自動グレーアウト）
- 2つのPDFウィンドウを左右に並べて表示し、ページをドラッグ＆ドロップで結合（結合プレビュー＆確定ダイアログ付き）
- ページのサムネイル一覧・回転・削除・並べ替え・PDF結合ダイアログ
- 上書き保存（`Ctrl+S`）・名前を付けて保存（`Ctrl+Shift+S`）・未保存確認・印刷（`Ctrl+P`）・パスワード付きPDF対応

## 動作環境・セットアップ
Python 3.10 以上を推奨します。

```bash
pip install -r requirements.txt
python pdf_text_adder.py
```

## テストの実行
```bash
QT_QPA_PLATFORM=offscreen python tests/test_window_drag_merge.py
QT_QPA_PLATFORM=offscreen python tests/test_undo_redo_buttons.py
QT_QPA_PLATFORM=offscreen python tests/test_v8_save.py
QT_QPA_PLATFORM=offscreen python tests/test_qa_fixes.py
```

## ファイル構成
- `pdf_text_adder.py` — アプリ本体（1ファイル完結・6,387行）
- `requirements.txt` — 依存ライブラリ（`PySide6`, `PyMuPDF`）
- `README.md` — 使い方・セットアップ説明
- `CLAUDE.md` — Claude Code 向け開発ガイド
- `.gitignore` — Git 除外設定
- `tests/` — 自動テスト一式（4スイート・計222項目）
