# CLAUDE.md

## Project Overview
Single-file PySide6 + PyMuPDF (`fitz`) desktop PDF editor (`pdf_text_adder.py`).

## Running & Testing
- Install deps: `pip install -r requirements.txt`
- Run app: `python pdf_text_adder.py`
- Run headless tests:
  - `QT_QPA_PLATFORM=offscreen python tests/test_window_drag_merge.py`
  - `QT_QPA_PLATFORM=offscreen python tests/test_undo_redo_buttons.py`
  - `QT_QPA_PLATFORM=offscreen python tests/test_v8_save.py`
  - `QT_QPA_PLATFORM=offscreen python tests/test_qa_fixes.py`

## Key Conventions
- Keep UI labels and status messages friendly and easy to understand in Japanese.
- Preserve existing features (save/save-as, dirty `*` indicator, Undo/Redo toolbar buttons & shortcuts, 2-window side-by-side drag-and-drop merge with preview, stamps, arrows, printing, PDF merge).
