import os, sys, shutil, tempfile, hashlib
os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import fitz
from PySide6.QtWidgets import QApplication, QMessageBox, QDoubleSpinBox, QInputDialog, QLineEdit
from PySide6.QtCore import QPointF, Qt, QEvent
from PySide6.QtGui import QKeyEvent, QCloseEvent, QColor
import pdf_text_adder as m

app = QApplication.instance() or QApplication(sys.argv)
TMP = tempfile.mkdtemp(prefix='qafix_')
results = []
def check(name, cond, detail=''):
    results.append((name, bool(cond)))
    print(('PASS ' if cond else 'FAIL ') + name + (f'  [{detail}]' if detail else ''))
def settle(n=6):
    for _ in range(n):
        app.processEvents()
def make_pdf(path, n=1, label='P'):
    d = fitz.open()
    for i in range(n):
        d.new_page().insert_text((72, 72), f'{label}{i+1}', fontsize=20)
    d.save(path); d.close()
def sha(p):
    return hashlib.sha256(open(p, 'rb').read()).hexdigest()
def boxes(w):
    return [i for i in w.scene.items() if isinstance(i, m.TextBoxGroup)]
def add_box(w, text, x=80, y=150, page=0):
    w._push_undo_state()
    b = m.TextBoxGroup(text, 180, 50, owner=w)
    b.setPos(w.page_local_to_scene(page, QPointF(x, y)))
    w.scene.addItem(b); settle()
    return b
def page_text(path, i=0):
    d = fitz.open(path); t = d[i].get_text(); d.close(); return t

warnings = []
infos = []
class MB:
    Question = QMessageBox.Question; AcceptRole = QMessageBox.AcceptRole
    DestructiveRole = QMessageBox.DestructiveRole; RejectRole = QMessageBox.RejectRole
    Yes = QMessageBox.Yes; No = QMessageBox.No
    def __init__(self, *a, **k): self._b = []
    def setIcon(self, *a): pass
    def setWindowTitle(self, *a): pass
    def setText(self, *a): pass
    def setInformativeText(self, *a): pass
    def addButton(self, t, r): self._b.append(t); return t
    def setDefaultButton(self, *a): pass
    def setEscapeButton(self, *a): pass
    def exec(self): return 0
    def clickedButton(self): return self._b[1] if len(self._b) > 1 else None  # 保存しない
    @staticmethod
    def information(*a, **k): infos.append(a[1:3]); return 0
    @staticmethod
    def warning(*a, **k): warnings.append(a[1:3]); return 0
    @staticmethod
    def critical(*a, **k): warnings.append(('CRIT',) + a[1:3]); print('  critical:', a[1:3]); return 0
m.QMessageBox = MB

# ============ Fix 1: Ctrl+S -> Ctrl+Z -> Ctrl+S double bake ============
p1 = os.path.join(TMP, 'fix1.pdf'); make_pdf(p1)
w = m.PDFTextAdder(); w.show(); w.load_pdf_file(p1); settle()
add_box(w, 'BOX_ALPHA', y=150)
add_box(w, 'BOX_BETA', y=300)
w.save_overwrite(); settle()
check('fix1: 上書き保存後に undo/redo スタックが空', len(w._undo_stack) == 0 and len(w._redo_stack) == 0,
      f'undo={len(w._undo_stack)}, redo={len(w._redo_stack)}')
check('fix1: 上書き保存後に画面の編集アイテムが消える（焼き込み済み）', len(boxes(w)) == 0)
w.undo(); settle()
check('fix1: Ctrl+S 後の Ctrl+Z でアイテムが復活しない', len(boxes(w)) == 0, f'boxes={len(boxes(w))}')
w.save_overwrite(); settle()
t = page_text(p1)
check('fix1: 2回目の保存でも二重焼き込みなし', t.count('BOX_ALPHA') == 1 and t.count('BOX_BETA') == 1,
      f'alpha={t.count("BOX_ALPHA")}, beta={t.count("BOX_BETA")}')
d = fitz.open(p1)
n_draw = sum(1 for dr in d[0].get_drawings())
d.close()
w.close()

# ============ Fix 2: Save As ============
a = os.path.join(TMP, 'A.pdf'); b = os.path.join(TMP, 'B.pdf'); make_pdf(a, label='A')
sha_a0 = sha(a)
w = m.PDFTextAdder(); w.show(); w.load_pdf_file(a); settle()
add_box(w, 'SAVEAS_ONE')
m.QFileDialog.getSaveFileName = staticmethod(lambda *a_, **k: (b, 'PDF (*.pdf)'))
ok = w.save_pdf(); settle()
check('fix2: 名前を付けて保存が成功', ok and os.path.exists(b))
check('fix2: 保存後 self.pdf_doc が B.pdf を開いている', os.path.abspath(w.pdf_doc.name) == os.path.abspath(b), w.pdf_doc.name)
check('fix2: 保存後 self.source_path が B.pdf', os.path.abspath(w.source_path) == os.path.abspath(b), w.source_path)
check('fix2: 元の A.pdf は変更されていない', sha(a) == sha_a0)
check('fix2: 保存後は画面アイテム・page_texts・Undo/Redo が空（上書き保存と同じ状態）',
      len(boxes(w)) == 0 and not any(w.page_texts.values()) and not w._undo_stack and not w._redo_stack,
      f'boxes={len(boxes(w))}, undo={len(w._undo_stack)}')
check('fix2: 保存後は未保存マーク * が消える', not w.is_dirty and '*' not in w.windowTitle(), w.windowTitle())
check('fix2: タイトルに B.pdf が表示される', 'B.pdf' in w.windowTitle(), w.windowTitle())
check('fix2: B.pdf に編集内容が入っている', page_text(b).count('SAVEAS_ONE') == 1)
# 元ファイルのロック解放：Linux では別名で置き換え→削除で確認（Windows ではロックされていれば失敗する操作）
try:
    os.remove(a); removed = not os.path.exists(a)
except Exception as e:
    removed = False
check('fix2: 元の A.pdf を削除できる（ロックが残っていない）', removed)
make_pdf(a, label='A')
# 保存後の編集 → Ctrl+S は B に上書き
add_box(w, 'AFTER_SAVEAS', y=320)
check('fix2: 保存後に編集すると * が付く', w.is_dirty)
w.undo(); settle()
check('fix2: 別名保存後の Ctrl+Z は別名保存後の編集だけを戻す（保存済みアイテムは復活しない）', len(boxes(w)) == 0)
w.redo(); settle()
w.save_overwrite(); settle()
tb = page_text(b)
check('fix2: 別名保存後の Ctrl+S は B.pdf に上書きされ、二重焼き込みなし',
      tb.count('SAVEAS_ONE') == 1 and tb.count('AFTER_SAVEAS') == 1 and sha(a) == sha(a),
      f'one={tb.count("SAVEAS_ONE")}, after={tb.count("AFTER_SAVEAS")}')
# B を開いた状態で A に別名保存し直す（以前はロックで失敗し得た経路）
add_box(w, 'BACK_TO_A', y=420)
m.QFileDialog.getSaveFileName = staticmethod(lambda *a_, **k: (a, 'PDF (*.pdf)'))
ok2 = w.save_pdf(); settle()
check('fix2: B→A への別名保存も成功し、A を開き直す', ok2 and os.path.abspath(w.pdf_doc.name) == os.path.abspath(a)
      and page_text(a).count('BACK_TO_A') == 1, w.pdf_doc.name)
# 同じファイルへ別名保存
add_box(w, 'SAME_NAME', y=520)
ok3 = w.save_pdf(); settle()
ta = page_text(a)
check('fix2: 同じファイル名への別名保存も成功し二重にならない',
      ok3 and ta.count('BACK_TO_A') == 1 and ta.count('SAME_NAME') == 1 and len(boxes(w)) == 0
      and os.path.abspath(w.pdf_doc.name) == os.path.abspath(a))
w.close()

# ============ Fix 3: QDoubleSpinBox focus ============
w = m.PDFTextAdder(); w.show(); c = os.path.join(TMP, 'C.pdf'); make_pdf(c, 2); w.load_pdf_file(c); settle()
sp = w.line_width_spin
check('fix3: _is_spinbox_focus(line_width_spin)', w._is_spinbox_focus(sp))
check('fix3: _is_spinbox_focus(line_width_spin.lineEdit())', w._is_spinbox_focus(sp.lineEdit()))
check('fix3: _is_spinbox_focus(page_spin) 維持', w._is_spinbox_focus(w.page_spin))
bx = add_box(w, 'DELME'); w.scene.clearSelection(); bx.setSelected(True); settle()
ev_del = QKeyEvent(QEvent.KeyPress, Qt.Key_Delete, Qt.NoModifier)
ev_bs = QKeyEvent(QEvent.KeyPress, Qt.Key_Backspace, Qt.NoModifier)
ev_ca = QKeyEvent(QEvent.KeyPress, Qt.Key_A, Qt.ControlModifier)
check('fix3: 太さ欄フォーカス中の Delete を奪わない', not w._should_intercept_key(ev_del, sp))
check('fix3: 太さ欄の入力部分フォーカス中の Backspace を奪わない', not w._should_intercept_key(ev_bs, sp.lineEdit()))
check('fix3: 太さ欄フォーカス中の Ctrl+A を奪わない', not w._should_intercept_key(ev_ca, sp)
      and not w._should_intercept_key(ev_ca, sp.lineEdit()))
check('fix3: PDF画面フォーカス中の Delete は従来どおり拾う', w._should_intercept_key(ev_del, w.view))

# ============ Fix 6: line thickness undo ============
w.scene.clearSelection()
rect = m.ShapeItem('rect', 120, 80) if True else None
rect.setPos(w.page_local_to_scene(0, QPointF(300, 300)))
w.scene.addItem(rect); settle()
w.scene.clearSelection(); rect.setSelected(True); settle()
before_w = rect.line_width
u0 = len(w._undo_stack)
w.line_width_spin.setValue(7.0); settle()
check('fix6: 線の太さ変更で Undo スタックに積まれる', len(w._undo_stack) == u0 + 1 and abs(rect.line_width - 7.0) < 1e-6,
      f'before={u0}, after={len(w._undo_stack)}, width={rect.line_width}')
w.undo(); settle()
rects = [i for i in w.scene.items() if isinstance(i, m.ShapeItem)]
check('fix6: Ctrl+Z で変更前の太さに戻る', len(rects) == 1 and abs(rects[0].line_width - before_w) < 1e-6,
      f'width={rects[0].line_width if rects else None}, expected={before_w}')
w.redo(); settle()
rects = [i for i in w.scene.items() if isinstance(i, m.ShapeItem)]
check('fix6: Ctrl+Y で変更後の太さに戻る', len(rects) == 1 and abs(rects[0].line_width - 7.0) < 1e-6)
u1 = len(w._undo_stack)
w.scene.clearSelection(); settle()
w.line_width_spin.setValue(3.0); settle()
check('fix6: 何も選択していないときの太さ変更は Undo に積まれない', len(w._undo_stack) == u1)
check('fix6: 矢印の太さ属性', hasattr(m.ArrowItem, 'set_thickness'))

# ============ Fix 7: normalized box rect ============
neg = {'type': 'box', 'text': 'NEGBOX', 'x': 300, 'y': 300, 'width': -150, 'height': -60,
       'font_size': 12, 'color': QColor(0, 0, 0)}
class FakeW:
    pass
# write_items を直接検証：負の幅・高さでも例外なく描画される
try:
    w.page_texts = {}
    bx2 = m.TextBoxGroup('NEGBOX', 150, 60, owner=w)
    bx2.setPos(w.page_local_to_scene(0, QPointF(200, 200)))
    w.scene.addItem(bx2); settle()
    data = w._serialize_item(bx2, page_idx=0)
    data['width'] = -abs(data.get('width', 150)); data['height'] = -abs(data.get('height', 60))
    out = fitz.open(); out.insert_pdf(w.pdf_doc)
    saved_pt = w.page_texts
    w.page_texts = {0: [data], 1: []}
    w.write_items(out)
    w.page_texts = saved_pt
    drawings = out[0].get_drawings()
    okdraw = any(dr['rect'].width > 1 and dr['rect'].height > 1 for dr in drawings)
    check('fix7: 負の幅・高さのテキスト枠でも正規化されて枠が描画される', okdraw, f'drawings={len(drawings)}')
    out.close()
except Exception as e:
    check('fix7: 負の幅・高さのテキスト枠でも正規化されて枠が描画される', False, repr(e))
import inspect
src = inspect.getsource(m.PDFTextAdder.write_items)
seg = src[src.find('if data.get("type") == "box":'):]
seg = seg[:seg.find('page.draw_rect(')]
check('fix7: box 分岐で draw_rect の前に rect.normalize() がある', 'rect.normalize()' in seg)
w.mark_clean()

# ============ Fix 5: encrypted PDF ============
enc = os.path.join(TMP, 'enc.pdf')
d = fitz.open(); d.new_page().insert_text((72, 72), 'SECRET'); d.save(enc, encryption=fitz.PDF_ENCRYPT_AES_256, user_pw='pass123', owner_pw='own'); d.close()
sha_enc = sha(enc)
prev_doc = w.pdf_doc; prev_src = w.source_path
prompt = {'ret': ('', False), 'calls': 0, 'echo': None}
def fake_get_text(parent, title, label, echo=QLineEdit.Normal, *a, **k):
    prompt['calls'] += 1; prompt['echo'] = echo
    return prompt['ret']
m.QInputDialog.getText = staticmethod(fake_get_text)
warnings.clear()
r = w.load_pdf_file(enc); settle()
check('fix5: パスワード入力ダイアログが表示される（伏せ字入力）', prompt['calls'] == 1 and prompt['echo'] == QLineEdit.Password)
check('fix5: キャンセルしても元のPDFがそのまま開いている', w.pdf_doc is prev_doc and not prev_doc.is_closed
      and w.source_path == prev_src and len(w.pdf_doc) == 2, f'r={r}')
check('fix5: キャンセル時に日本語の案内が出る', any('キャンセル' in str(x) for ww in warnings for x in ww), str(warnings))
prompt['ret'] = ('wrong', True); warnings.clear()
w.load_pdf_file(enc); settle()
check('fix5: パスワード間違いでも元のPDFがそのまま開いている', w.pdf_doc is prev_doc and not prev_doc.is_closed and len(w.pdf_doc) == 2)
check('fix5: 間違い時に日本語の警告が出る', any('正しくない' in str(x) for ww in warnings for x in ww), str(warnings))
prompt['ret'] = ('pass123', True)
w.load_pdf_file(enc); settle()

check('fix5: 正しいパスワードで開ける', os.path.abspath(w.source_path) == os.path.abspath(enc)
      and len(w.pdf_doc) == 1 and 'SECRET' in w.pdf_doc[0].get_text())
check('fix5: 暗号化PDFファイル自体は変更されない', sha(enc) == sha_enc)
# 何も開いていない状態でキャンセル
w2 = m.PDFTextAdder(); w2.show(); settle()
prompt['ret'] = ('', False)
w2.load_pdf_file(enc); settle()
check('fix5: 何も開いていない状態でキャンセルしても壊れない', w2.pdf_doc is None)
w2.close()

# ============ Fix 4: closeEvent ============
w.close(); settle()
check('fix4: closeEvent 後に self.pdf_doc が None', w.pdf_doc is None, repr(w.pdf_doc))
try:
    w._on_scene_changed_for_dirty([]); w.scene.addRect(0, 0, 10, 10); settle(); w.refresh_dirty_state()
    err = None
except Exception as e:
    err = e
check('fix4: 閉じた後にシーン変更が来ても例外が出ない', err is None, repr(err))
w3 = m.PDFTextAdder(); w3.show(); w3.load_pdf_file(c); settle()
ev = QCloseEvent(); w3.closeEvent(ev); settle()
check('fix4: closeEvent 直接呼び出しでも pdf_doc=None', w3.pdf_doc is None)

passed = sum(1 for _, ok in results if ok)
print(f'\n==== {passed}/{len(results)} passed ====')
shutil.rmtree(TMP, ignore_errors=True)
sys.exit(0 if passed == len(results) else 1)
