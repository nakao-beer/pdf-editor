import os, sys, shutil, tempfile, copy
os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import fitz
from PySide6.QtWidgets import QApplication, QMessageBox, QFileDialog, QColorDialog, QToolBar, QToolButton
from PySide6.QtCore import QPointF, Qt, QEvent
from PySide6.QtGui import QKeyEvent, QMouseEvent, QColor, QCloseEvent
import pdf_text_adder as m

app = QApplication.instance() or QApplication(sys.argv)
TMP = tempfile.mkdtemp(prefix='undoredo_ui_')
results = []

def check(name, cond, detail=''):
    results.append((name, bool(cond)))
    print(('PASS ' if cond else 'FAIL ') + name + (f'  [{detail}]' if detail else ''))

def settle():
    for _ in range(5):
        app.processEvents()

def make_pdf(path, n, label):
    d = fitz.open()
    for i in range(n):
        p = d.new_page()
        p.insert_text((72, 72), f'{label} page {i+1}', fontsize=20)
    d.save(path); d.close()

class MsgStub:
    Yes = QMessageBox.Yes; No = QMessageBox.No
    @staticmethod
    def information(*a, **k): return QMessageBox.Ok
    @staticmethod
    def warning(*a, **k): return QMessageBox.Ok
    @staticmethod
    def critical(*a, **k): return QMessageBox.Ok
    @staticmethod
    def question(*a, **k): return QMessageBox.Yes
m.QMessageBox = MsgStub

save_target = {'path': None}
def fake_save_dialog(*a, **k):
    return (save_target['path'], 'PDF (*.pdf)')
QFileDialog.getSaveFileName = staticmethod(fake_save_dialog)
QColorDialog.getColor = staticmethod(lambda *a, **k: QColor('#00aa00'))

def state(w):
    """全ページのアイテム内容（比較用）。"""
    raw = w.collect_all_pages_items()
    out = {}
    for p, items in raw.items():
        lst = []
        for d in items:
            dd = {k: (v.hex() if isinstance(v, (bytes, bytearray)) else (v.name() if isinstance(v, QColor) else v)) for k, v in d.items()}
            lst.append(repr(sorted(dd.items(), key=lambda kv: kv[0])))
        out[p] = sorted(lst)
    return out

def count_items(w):
    return sum(len(v) for v in w.collect_all_pages_items().values())

def btn(w):
    return (w.btn_undo.isEnabled(), w.btn_redo.isEnabled())

def click_on_page(w, page, x, y):
    sp = w.page_local_to_scene(page, QPointF(x, y))
    vp = QPointF(w.view.mapFromScene(sp))
    ev = QMouseEvent(QEvent.MouseButtonPress, vp, vp, Qt.LeftButton, Qt.LeftButton, Qt.NoModifier)
    ok = w.handle_view_click(ev)
    settle()
    return ok

def key(w, k, mods=Qt.ControlModifier):
    w.view.setFocus(); settle()
    app.sendEvent(w.view, QKeyEvent(QEvent.KeyPress, k, mods)); settle()

A = os.path.join(TMP, 'A.pdf'); B = os.path.join(TMP, 'B.pdf')
make_pdf(A, 2, 'A'); make_pdf(B, 1, 'B')

w = m.PDFTextAdder()
w.show(); settle()

# ---- 1. 起動直後 ----
check('起動直後: btn_undo / btn_redo が存在する',
      isinstance(getattr(w, 'btn_undo', None), QToolButton) and isinstance(getattr(w, 'btn_redo', None), QToolButton))
check('起動直後: ボタン名が「元に戻す」「やり直す」（横幅節約のためアイコン表示＋ツールチップで名前を表示）',
      w.btn_undo.text() == '元に戻す' and w.btn_redo.text() == 'やり直す'
      and w.btn_undo.toolTip().startswith('元に戻す') and w.btn_redo.toolTip().startswith('やり直す'))
check('起動直後: アイコンが付いている', not w.btn_undo.icon().isNull() and not w.btn_redo.icon().isNull())
check('起動直後: ツールチップに Ctrl+Z / Ctrl+Y', 'Ctrl+Z' in w.btn_undo.toolTip() and 'Ctrl+Y' in w.btn_redo.toolTip())
check('起動直後: 両方グレー（無効）', btn(w) == (False, False), str(btn(w)))
tbs = w.findChildren(QToolBar)
row1 = tbs[0]
acts_texts = [a.text() for a in row1.actions()]
widgets = [row1.widgetForAction(a) for a in row1.actions()]
check('1段目ツールバーに配置されている', w.btn_undo in widgets and w.btn_redo in widgets, str(acts_texts))
i_print = acts_texts.index('印刷'); i_box = acts_texts.index('テキスト枠')
iu = widgets.index(w.btn_undo); ir = widgets.index(w.btn_redo)
check('配置: 印刷の右・テキスト枠の左（保存ボタンのすぐ近く）', i_print < iu < ir < i_box, f'print={i_print} undo={iu} redo={ir} box={i_box}')
check('ボタンはフォーカスを奪わない（選択状態が外れない）', w.btn_undo.focusPolicy() == Qt.NoFocus and w.btn_redo.focusPolicy() == Qt.NoFocus)

# PDFなしでボタンを押しても落ちない
w.btn_undo.click(); w.btn_redo.click(); settle()
check('PDFなしでボタンを押してもエラーなし・無効のまま', btn(w) == (False, False))

# ---- 2. PDFを開いた直後 ----
w.load_pdf_file(A); settle()
check('PDFを開いた直後: 両方無効', btn(w) == (False, False), str(btn(w)))

# ---- 3. テキストボックス追加 ----
w.start_add_box(); click_on_page(w, 0, 120, 200)
check('テキスト枠を置く: 1個配置された', count_items(w) == 1, str(count_items(w)))
check('テキスト枠を置く: 元に戻すが有効・やり直すは無効', btn(w) == (True, False), str(btn(w)))
s_after_box = state(w)

# ---- 4. ボタンで元に戻す == Ctrl+Z ----
w2 = None
w.btn_undo.click(); settle()
s_btn_undo = state(w)
check('「元に戻す」ボタン: テキスト枠が消える', count_items(w) == 0, str(count_items(w)))
check('「元に戻す」ボタン後: 元に戻すは無効・やり直すが有効', btn(w) == (False, True), str(btn(w)))

w.btn_redo.click(); settle()
check('「やり直す」ボタン: テキスト枠が戻る（同じ内容）', state(w) == s_after_box)
check('「やり直す」ボタン後: 元に戻すが有効・やり直すは無効', btn(w) == (True, False), str(btn(w)))

key(w, Qt.Key_Z)
check('Ctrl+Z: ボタンと同じ結果', state(w) == s_btn_undo and btn(w) == (False, True), str(btn(w)))
key(w, Qt.Key_Y)
check('Ctrl+Y: ボタンと同じ結果', state(w) == s_after_box and btn(w) == (True, False), str(btn(w)))

# ---- 5. 矢印追加 ----
w.start_add_arrow()
st = w.page_local_to_scene(0, QPointF(100, 350))
w.finish_arrow_placement(st, None); settle()
check('矢印を置く: 元に戻すが有効・やり直すは無効', btn(w) == (True, False) and count_items(w) == 2, str(btn(w)))
s_after_arrow = state(w)

# ---- 6. 線の太さ変更 ----
arrows = [it for it in w.scene.items() if isinstance(it, m.ArrowItem)]
w.scene.clearSelection(); arrows[0].setSelected(True); settle()
w.change_line_thickness(6.0); settle()
check('線の太さ変更: 元に戻すが有効', btn(w) == (True, False), str(btn(w)))
s_after_thick = state(w)
w.btn_undo.click(); settle()
check('太さ変更を「元に戻す」ボタンで戻せる', state(w) == s_after_arrow and btn(w) == (True, True), str(btn(w)))

# ---- 7. 線の色変更 ----
arrows = [it for it in w.scene.items() if isinstance(it, m.ArrowItem)]
w.scene.clearSelection(); arrows[0].setSelected(True); settle()
w.change_stroke_color(); settle()
check('線の色変更: やり直す履歴が消えて やり直す が無効', btn(w) == (True, False) and len(w._redo_stack) == 0, str(btn(w)))

# ---- 8. 削除 ----
arrows = [it for it in w.scene.items() if isinstance(it, m.ArrowItem)]
w.scene.clearSelection(); arrows[0].setSelected(True); settle()
w.delete_selected(); settle()
check('削除: 元に戻すが有効・やり直すは無効', btn(w) == (True, False) and count_items(w) == 1, f'{btn(w)} items={count_items(w)}')
w.btn_undo.click(); settle()
check('削除を「元に戻す」ボタンで復元', count_items(w) == 2 and btn(w) == (True, True), f'{btn(w)} items={count_items(w)}')

# ---- 9. 元に戻しきると無効 ----
n = 0
while w.btn_undo.isEnabled() and n < 50:
    w.btn_undo.click(); settle(); n += 1
check('「元に戻す」を押し続けると最初の状態（アイテム0個）に戻り、ボタンが無効になる',
      count_items(w) == 0 and btn(w) == (False, True), f'clicks={n} items={count_items(w)} btn={btn(w)}')
w.btn_undo.click(); settle()
check('無効状態でさらに元に戻しても変化なし', count_items(w) == 0 and btn(w) == (False, True))

# ※ 取り消しループ前には「削除を元に戻した」やり直し履歴が1つ残っていたので、
#    最後までやり直すと「矢印を削除した状態（1個）」まで進むのが正しい動作
redo_states = []
n = 0
while w.btn_redo.isEnabled() and n < 50:
    w.btn_redo.click(); settle(); n += 1
    redo_states.append(count_items(w))
check('「やり直す」を押し続けるとやり直す履歴が尽きてボタンが無効になり、削除直後の状態（1個）まで進む',
      redo_states == [1, 2, 2, 1] and btn(w) == (True, False), f'clicks={n} states={redo_states} btn={btn(w)}')
w.btn_undo.click(); settle()
check('「やり直す」で進んだ削除を「元に戻す」で戻せる（2個）', count_items(w) == 2, str(count_items(w)))

# ---- 10. 元に戻した後に新しい編集 → やり直すが無効 ----
w.btn_undo.click(); settle()
check('準備: 元に戻して やり直す が有効', btn(w)[1] is True, str(btn(w)))
w.start_add_box(); click_on_page(w, 1, 150, 250)
check('元に戻した後に新しい編集: やり直すが無効・元に戻すが有効', btn(w) == (True, False) and len(w._redo_stack) == 0, str(btn(w)))

# ---- 11. 上書き保存 ----
w.save_overwrite(); settle()
check('上書き保存後: 両方無効', btn(w) == (False, False) and not w._undo_stack and not w._redo_stack, str(btn(w)))
key(w, Qt.Key_Z)
check('上書き保存後の Ctrl+Z: 何も復活せず両方無効のまま', btn(w) == (False, False), str(btn(w)))

# ---- 12. 名前を付けて保存（別名） ----
w.start_add_box(); click_on_page(w, 0, 300, 500)
check('準備: 保存前は元に戻すが有効', btn(w) == (True, False), str(btn(w)))
save_target['path'] = os.path.join(TMP, 'A_別名.pdf')
w.save_pdf(); settle()
check('名前を付けて保存（別名）後: 両方無効', btn(w) == (False, False) and not w._undo_stack and not w._redo_stack, str(btn(w)))
check('名前を付けて保存後: 編集中ファイルが別名に切り替わる', os.path.basename(w.source_path) == 'A_別名.pdf', str(w.source_path))

# 名前を付けて保存で同じファイルを指定した場合
w.start_add_box(); click_on_page(w, 0, 100, 600)
save_target['path'] = w.source_path
w.save_pdf(); settle()
check('名前を付けて保存（同じファイル）後: 両方無効', btn(w) == (False, False), str(btn(w)))

# ---- 13. 別のPDFを開く ----
w.start_add_box(); click_on_page(w, 0, 100, 650)
w.btn_undo.click(); settle()
check('準備: 元に戻し済みで やり直す が有効', btn(w) == (False, True), str(btn(w)))
w.load_pdf_file(B); settle()
check('別のPDFを開いた後: 両方無効', btn(w) == (False, False), str(btn(w)))

# ---- 14. 印鑑 ----
png = m.render_hanko_png('中尾', QColor(m.DEFAULT_STAMP_COLOR), 16.0) if hasattr(m, 'render_hanko_png') else None
w.start_add_box(); click_on_page(w, 0, 200, 300)
check('別PDFで編集: 元に戻すが有効', btn(w) == (True, False), str(btn(w)))

# ---- 15. スクリーンショット ----
settle()
shot_win = os.path.join(HERE, 'window_undo_redo_enabled.png')
w.grab().save(shot_win)
tb_img = row1.grab().toImage()
tb_img.save(os.path.join(HERE, 'toolbar_undo_redo_enabled.png'))
# ボタン周辺の切り抜き（元に戻す・やり直す＋前後）
r_u = w.btn_undo.geometry(); r_r = w.btn_redo.geometry()
crop = row1.grab().copy(max(0, r_u.left() - 160), 0, (r_r.right() - r_u.left()) + 260, row1.height())
crop.save(os.path.join(HERE, 'toolbar_undo_redo_crop_enabled.png'))
w.btn_undo.click(); settle()
row1.grab().save(os.path.join(HERE, 'toolbar_undo_redo_after_undo.png'))
while w.btn_undo.isEnabled():
    w.btn_undo.click(); settle()
row1.grab().save(os.path.join(HERE, 'toolbar_undo_redo_after_undo_all.png'))
# 両方無効の状態（＝PDFを開いた直後と同じ）を保存し直して作る
w.save_overwrite(); settle()
row1.grab().save(os.path.join(HERE, 'toolbar_undo_redo.png'))
check('スクショ時点（保存直後）: 両方無効', btn(w) == (False, False), str(btn(w)))

# 無効時の見た目がグレーか（ボタン領域の彩度を確認）
from PySide6.QtWidgets import QToolBar as _TB
img = row1.grab().toImage().copy(w.btn_undo.geometry())
sat = []
for y in range(img.height()):
    for x in range(img.width()):
        c = img.pixelColor(x, y)
        sat.append(max(c.red(), c.green(), c.blue()) - min(c.red(), c.green(), c.blue()))
check('無効時の「元に戻す」ボタンに青い色が残っていない（グレー表示）', max(sat) < 40, f'max_saturation={max(sat)}')

# ---- 16. 閉じる ----
w.is_dirty = False
w.close(); settle()
check('ウィンドウを閉じた後: 両方無効', btn(w) == (False, False), str(btn(w)))

passed = sum(1 for _, ok in results if ok)
print(f'\n==== {passed}/{len(results)} passed ====')
shutil.rmtree(TMP, ignore_errors=True)
sys.exit(0 if passed == len(results) else 1)
