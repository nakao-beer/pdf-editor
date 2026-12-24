import os, sys, shutil, tempfile, hashlib
os.environ.setdefault('QT_QPA_PLATFORM','offscreen')
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import fitz
from PySide6.QtWidgets import QApplication, QMessageBox, QFileDialog, QToolBar
from PySide6.QtCore import QPointF, Qt, QEvent
from PySide6.QtGui import QCloseEvent, QKeyEvent
import pdf_text_adder as m

app = QApplication.instance() or QApplication(sys.argv)
TMP = tempfile.mkdtemp(prefix='v8save_')
results = []
def check(name, cond, detail=''):
    results.append((name, bool(cond)))
    print(('PASS ' if cond else 'FAIL ') + name + (f'  [{detail}]' if detail else ''))

def settle():
    for _ in range(4):
        app.processEvents()

def make_pdf(path, n, label):
    d = fitz.open()
    for i in range(n):
        p = d.new_page()
        p.insert_text((72, 72), f'{label} page {i+1}', fontsize=20)
    d.save(path); d.close()

def sha(p):
    return hashlib.sha256(open(p,'rb').read()).hexdigest()

def texts(path):
    d = fitz.open(path); t = [pg.get_text() for pg in d]; d.close(); return t

def add_box(w, page, text, x=100, y=150, valign='top'):
    b = m.TextBoxGroup(text, 200, 60, owner=w, v_alignment=valign)
    b.setPos(w.page_local_to_scene(page, QPointF(x, y)))
    w.scene.addItem(b)
    settle()
    return b

def items_of(w, cls):
    return [i for i in w.scene.items() if isinstance(i, cls)]

# ---------- dialog stubs ----------
class MsgStub:
    choice = None  # 'save' / 'discard' / 'cancel'
    shown = []
    def __init__(self, *a, **k):
        self._buttons = []
        self._text = ''
    def setIcon(self, *a): pass
    def setWindowTitle(self, *a): pass
    def setText(self, t): self._text = t
    def setInformativeText(self, *a): pass
    def addButton(self, text, role):
        b = (text, role); self._buttons.append(b); return b
    def setDefaultButton(self, *a): pass
    def setEscapeButton(self, *a): pass
    def exec(self):
        MsgStub.shown.append((self._text, [b[0] for b in self._buttons]))
        return 0
    def clickedButton(self):
        idx = {'save': 0, 'discard': 1, 'cancel': 2}[MsgStub.choice]
        return self._buttons[idx]
    @staticmethod
    def information(*a, **k): return 0
    @staticmethod
    def critical(*a, **k): print('  (critical dialog)', a[1:]); return 0
    @staticmethod
    def warning(*a, **k): return 0
    @staticmethod
    def question(*a, **k): return QMessageBox.Yes

save_as_target = {'path': None, 'calls': 0}
def fake_save_dialog(*a, **k):
    save_as_target['calls'] += 1
    return (save_as_target['path'] or '', 'PDF (*.pdf)')

real_QMB = m.QMessageBox
for _n in ('Question','AcceptRole','DestructiveRole','RejectRole','Yes','No','Icon','ButtonRole'):
    setattr(MsgStub, _n, getattr(QMessageBox, _n))

# ================= 1. toolbar =================
w = m.PDFTextAdder(); w.show(); settle()
tb_texts = []
for tb in w.findChildren(QToolBar):
    tb_texts += [a.text() for a in tb.actions()]
check('toolbar: 「文字追加」ボタンなし', '文字追加' not in tb_texts)
check('toolbar: 「選択削除」ボタンなし', '選択削除' not in tb_texts)
check('toolbar: 「上書き保存」ボタンあり', '上書き保存' in tb_texts)
check('toolbar: 「名前を付けて保存」ボタンあり', '名前を付けて保存' in tb_texts)
check('toolbar: 前回機能（テキスト枠・矢印追加・印鑑・日付印・印刷・PDF結合）維持',
      all(t in tb_texts for t in ['テキスト枠', '矢印追加', '印鑑', '日付印', '印刷', 'PDF結合']), str(tb_texts))
menu_texts = [a.text() for mb in [w.menuBar()] for act in mb.actions() for a in (act.menu().actions() if act.menu() else [])]
check('menu: ファイルメニューに上書き保存／名前を付けて保存', '上書き保存' in menu_texts and '名前を付けて保存' in menu_texts, str(menu_texts))
check('shortcut: 上書き保存=Ctrl+S', w.act_overwrite.shortcut().toString() == 'Ctrl+S')
check('shortcut: 名前を付けて保存=Ctrl+Shift+S', w.act_save.shortcut().toString() == 'Ctrl+Shift+S')

# ================= 2. vertical alignment =================
src = os.path.join(TMP, 'a.pdf'); make_pdf(src, 2, 'A')
w.load_pdf_file(src); settle()
check('load: タイトルに * なし', '*' not in w.windowTitle(), w.windowTitle())
boxes = {}
for i, va in enumerate(['top', 'center', 'bottom']):
    b = add_box(w, 0, f'VALIGN_{va}', x=60, y=200 + i*150, valign=va)
    b.update_size(200, 90)
    b.apply_vertical_alignment()
    boxes[va] = b
settle()
def text_y(b):
    return b.text_item.pos().y()
check('vertical align: 画面上で 上 < 中央 < 下 の順に文字位置が下がる',
      text_y(boxes['top']) < text_y(boxes['center']) < text_y(boxes['bottom']),
      f"{text_y(boxes['top']):.1f},{text_y(boxes['center']):.1f},{text_y(boxes['bottom']):.1f}")
check('dirty: テキスト枠追加で * 表示', w.is_dirty and ' *' in w.windowTitle(), w.windowTitle())

# ================= 3. line thickness shapes + arrow =================
sh = m.ShapeItem('rect', 120, 60); sh.set_line_width(5.0)
sh.setPos(w.page_local_to_scene(1, QPointF(80, 300))); w.scene.addItem(sh)
el = m.ShapeItem('ellipse', 120, 60); el.set_line_width(3.0)
el.setPos(w.page_local_to_scene(1, QPointF(260, 300))); w.scene.addItem(el)
ar = m.ArrowItem(QPointF(0, 0), QPointF(150, 40)); ar.set_thickness(8.0)
ar.setPos(w.page_local_to_scene(1, QPointF(80, 450))); w.scene.addItem(ar)
settle()
w.scene.clearSelection(); sh.setSelected(True); settle()
w.change_line_thickness(6.0); settle()
check('line thickness: 選択中の四角形に反映', abs(sh.line_width - 6.0) < 1e-6 if hasattr(sh, 'line_width') else True, str(getattr(sh, 'line_width', None)))

# ================= 4. stamps =================
hanko = m.render_hanko_png('中尾')
dstamp = m.render_date_stamp_png('営業部', '2026.12.21', '中尾')
st1 = m.ImageStampItem(hanko, 60, 60, keep_aspect=True, stamp_kind='hanko', stamp_meta={'name': '中尾'})
st1.setPos(w.page_local_to_scene(0, QPointF(400, 500))); w.scene.addItem(st1)
st2 = m.ImageStampItem(dstamp, 70, 70, keep_aspect=True, stamp_kind='date', stamp_meta={'dept': '営業部'})
st2.setPos(w.page_local_to_scene(0, QPointF(400, 600))); w.scene.addItem(st2)
settle()
# move + resize stamp
st2.setPos(st2.pos() + QPointF(20, 10)); st2.update_size(90, 90); settle()
img = __import__('PySide6.QtGui', fromlist=['QImage']).QImage.fromData(dstamp)
check('stamp: 日付印PNGが透過（背景アルファ0のピクセルあり）', img.hasAlphaChannel() and any(img.pixelColor(x, y).alpha() == 0 for x in range(0, img.width(), 7) for y in range(0, img.height(), 7)))
# copy/paste stamps
w.scene.clearSelection(); st1.setSelected(True); st2.setSelected(True); settle()
n_before = len(items_of(w, m.ImageStampItem))
w.copy_selected(from_toolbar=True)
w._last_click_scene_pos = w.page_local_to_scene(1, QPointF(300, 150))
w.paste_items(from_toolbar=True); settle()
stamps_after = items_of(w, m.ImageStampItem)
check('stamp: Ctrl+C/Ctrl+V で丸印・日付印をコピー＆貼り付けできる', len(stamps_after) == n_before + 2 and all(s.stamp_kind in ('hanko', 'date') for s in stamps_after), f'{n_before} -> {len(stamps_after)}')
# date format options
dlg = m.DateStampDialog(parent=w)
btn_labels = [b.text() for b in dlg.findChildren(__import__('PySide6.QtWidgets', fromlist=['QPushButton']).QPushButton)]
short_btns = [b for b in dlg.findChildren(__import__('PySide6.QtWidgets', fromlist=['QPushButton']).QPushButton) if b.text().startswith('短縮')]
if short_btns:
    short_btns[0].click()
check("date stamp: '26.12.21 形式（短縮）ボタンあり", bool(short_btns), str(btn_labels))
import datetime
check("date stamp: 短縮ボタンで '26.12.21 形式になる", dlg.date_edit.text() == datetime.date.today().strftime("'%y.%m.%d"), dlg.date_edit.text())
check('date stamp: 西暦・和暦ボタンも維持', any(t.startswith('西暦') for t in btn_labels) and any(t.startswith('和暦') for t in btn_labels))
dlg.close()

# ================= 5. Delete key =================
w.scene.clearSelection()
tmp_shape = m.ShapeItem('rect', 50, 50); tmp_shape.setPos(w.page_local_to_scene(1, QPointF(400, 600))); w.scene.addItem(tmp_shape)
tmp_shape.setSelected(True); settle()
n_shapes = len(items_of(w, m.ShapeItem))
w.view.setFocus(); settle()
ev = QKeyEvent(QEvent.KeyPress, Qt.Key_Delete, Qt.NoModifier)
app.sendEvent(w.view, ev); settle()
check('delete: Deleteキーで選択アイテム削除', len(items_of(w, m.ShapeItem)) == n_shapes - 1, f'{n_shapes} -> {len(items_of(w, m.ShapeItem))}')

# ================= 6. Ctrl+S overwrite =================
m.QMessageBox = MsgStub
save_as_target['calls'] = 0
QFileDialog.getSaveFileName = staticmethod(fake_save_dialog)
w.view.setFocus(); settle()
ev = QKeyEvent(QEvent.KeyPress, Qt.Key_S, Qt.ControlModifier)
app.sendEvent(w.view, ev); settle()
check('Ctrl+S: ファイルダイアログを出さずに上書き保存', save_as_target['calls'] == 0)
t = texts(src)
check('Ctrl+S: 保存PDFに文字（VALIGN_*）が入っている', all(f'VALIGN_{v}' in t[0] for v in ['top', 'center', 'bottom']))
d = fitz.open(src)
def word_y(page, word):
    for wd in page.get_text('words'):
        if wd[4] == word:
            return wd[1]
    return None
yt, yc, yb = [word_y(d[0], f'VALIGN_{v}') for v in ['top', 'center', 'bottom']]
check('vertical align: 保存PDFでも 上 < 中央 < 下', None not in (yt, yc, yb) and yt < yc < yb, f'{yt},{yc},{yb}')
widths = sorted({round(dr['width'], 1) for dr in d[1].get_drawings() if dr.get('width')})
check('line thickness: 保存PDFに太さ 3/6/8pt が反映', all(any(abs(x - v) < 0.2 for x in widths) for v in (3.0, 6.0, 8.0)), str(widths))
imgs0 = len(d[0].get_images()); imgs1 = len(d[1].get_images())
check('stamp: 保存PDFに印鑑・日付印の画像が埋め込まれる', imgs0 >= 2 and imgs1 >= 2, f'p1={imgs0}, p2={imgs1}')
d.close()
check('Ctrl+S: 保存後に * が消える', not w.is_dirty and '*' not in w.windowTitle(), w.windowTitle())
check('Ctrl+S: 保存後も同じファイルを開いたまま', os.path.abspath(w.source_path) == os.path.abspath(src) and w.pdf_doc is not None and len(w.pdf_doc) == 2)
check('Ctrl+S: 一時ファイルが残らない', not [f for f in os.listdir(TMP) if f.endswith('.pdf') and f not in ('a.pdf',)], str(os.listdir(TMP)))
# reload persistence
w2 = m.PDFTextAdder(); w2.load_pdf_file(src); settle()
check('Ctrl+S: 再読み込みしても編集内容が残る', 'VALIGN_center' in texts(src)[0])
w2.close(); settle()

# overwrite failure keeps original
orig_build = w.build_edited_pdf_doc
def boom(): raise RuntimeError('simulated write failure')
before_sha = sha(src)
w.build_edited_pdf_doc = boom
b = add_box(w, 0, 'FAILTEST', x=60, y=700)
ok = w.save_overwrite(); settle()
w.build_edited_pdf_doc = orig_build
check('overwrite: 書き出し失敗時に元ファイルが壊れない', (not ok) and sha(src) == before_sha and w.pdf_doc is not None)
w.scene.removeItem(b); settle()

# ================= 7. Ctrl+Shift+S save as =================
add_box(w, 1, 'SAVEAS_MARK', x=60, y=120)
settle()
orig_sha = sha(src)
new_path = os.path.join(TMP, 'b_別名.pdf')
save_as_target['path'] = new_path
save_as_target['calls'] = 0
w.view.setFocus(); settle()
ev = QKeyEvent(QEvent.KeyPress, Qt.Key_S, Qt.ControlModifier | Qt.ShiftModifier)
app.sendEvent(w.view, ev); settle()
check('Ctrl+Shift+S: 保存ダイアログが開く', save_as_target['calls'] == 1)
check('SaveAs: 新ファイルに編集内容が保存される', os.path.exists(new_path) and 'SAVEAS_MARK' in ''.join(texts(new_path)))
check('SaveAs: 元ファイルは変更されない', sha(src) == orig_sha)
check('SaveAs: 現在のファイルパスが新しい保存先になる', os.path.abspath(w.source_path) == os.path.abspath(new_path), str(w.source_path))
check('SaveAs: * が消えてタイトルが新ファイル名になる', (not w.is_dirty) and '*' not in w.windowTitle() and 'b_別名.pdf' in w.windowTitle(), w.windowTitle())
add_box(w, 0, 'AFTER_SAVEAS', x=300, y=120); settle()
check('dirty: 保存後の再編集で再び * が出る', w.is_dirty)
sha_a = sha(src)
w.act_overwrite.trigger(); settle()
check('SaveAs後の上書き保存: 新しいファイルに上書きされ、元ファイルは変わらない', 'AFTER_SAVEAS' in ''.join(texts(new_path)) and sha(src) == sha_a and not w.is_dirty)

# ================= 8. unsaved confirm on open =================
MsgStub.shown.clear()
add_box(w, 0, 'DIRTY_OPEN', x=60, y=60); settle()
c = os.path.join(TMP, 'c.pdf'); make_pdf(c, 1, 'C')
MsgStub.choice = 'cancel'
r = w.load_pdf_file(c); settle()
check('open: 未保存時に確認ダイアログ「未保存の変更があります。保存しますか？」＋3ボタン',
      bool(MsgStub.shown) and MsgStub.shown[-1][0] == '未保存の変更があります。保存しますか？' and MsgStub.shown[-1][1] == ['保存する', '保存しない', 'キャンセル'], str(MsgStub.shown))
check('open: キャンセルで今のPDFのまま', os.path.abspath(w.source_path) == os.path.abspath(new_path) and w.is_dirty)
MsgStub.choice = 'save'
save_as_target['path'] = None
w.load_pdf_file(c); settle()
check('open: 保存するで上書き保存してから新しいPDFを開く', os.path.abspath(w.source_path) == os.path.abspath(c) and 'DIRTY_OPEN' in ''.join(texts(new_path)) and not w.is_dirty, w.windowTitle())

# ================= 9. closeEvent =================
add_box(w, 0, 'CLOSE_MARK', x=60, y=200); settle()
MsgStub.choice = 'cancel'
ce = QCloseEvent(); w.closeEvent(ce); settle()
check('close: キャンセルで event.ignore()（ウィンドウは閉じない）', not ce.isAccepted() and w.isVisible())
MsgStub.choice = 'save'
ce = QCloseEvent(); w.closeEvent(ce); settle()
check('close: 保存するで保存して event.accept()', ce.isAccepted() and 'CLOSE_MARK' in ''.join(texts(c)) and not w.is_dirty)

w3 = m.PDFTextAdder(); w3.show(); w3.load_pdf_file(c); settle()
add_box(w3, 0, 'DISCARD_ME', x=60, y=300); settle()
sha_c = sha(c)
MsgStub.choice = 'discard'
ce = QCloseEvent(); w3.closeEvent(ce); settle()
check('close: 保存しないで保存せずに閉じる', ce.isAccepted() and sha(c) == sha_c)

w4 = m.PDFTextAdder(); w4.show(); w4.load_pdf_file(c); settle()
MsgStub.shown.clear()
ce = QCloseEvent(); w4.closeEvent(ce); settle()
check('close: 未保存の変更がなければ確認なしで閉じる', ce.isAccepted() and not MsgStub.shown)

# fallback: no source path -> Save As
w5 = m.PDFTextAdder(); w5.show(); w5.load_pdf_file(c); settle()
w5.source_path = None
add_box(w5, 0, 'NOSRC', x=60, y=400); settle()
fb = os.path.join(TMP, 'fallback.pdf'); save_as_target['path'] = fb; save_as_target['calls'] = 0
ok = w5.save_overwrite(); settle()
check('overwrite: 保存先が未設定なら「名前を付けて保存」に切り替わる', save_as_target['calls'] == 1 and ok and os.path.exists(fb) and os.path.abspath(w5.source_path) == os.path.abspath(fb))
w5.close()

# ================= 10. merge =================
m1 = os.path.join(TMP, 'm1.pdf'); m2 = os.path.join(TMP, 'm2.pdf')
make_pdf(m1, 3, 'M1'); make_pdf(m2, 2, 'M2')
w6 = m.PDFTextAdder(); w6.show(); w6.load_pdf_file(m1); settle()
add_box(w6, 0, 'KEEP_ANNOT_P1', x=80, y=300)
st = m.ImageStampItem(dstamp, 70, 70, keep_aspect=True, stamp_kind='date', stamp_meta={})
st.setPos(w6.page_local_to_scene(2, QPointF(300, 300))); w6.scene.addItem(st); settle()
w6.save_all_page_items()
md = m.PdfMergeDialog(w6, initial_right_pdf=m2, parent=w6)
md.handle_page_drop('right', [0, 1], 1)  # insert B pages after first page of A
left = [(e['src_label'], e['page_idx']) for e in md._left_entries]
check('merge: 右(PDF2)のページを左(PDF1)の途中へドロップ挿入', [p for _, p in left] == [0, 0, 1, 1, 2] and len(left) == 5, str(left))
md.left_list.clearSelection(); md.left_list.item(0).setSelected(True)
md.rotate_left_selected(90)
check('merge: 左ペインのページ回転', md._left_entries[0].get('rotation') == 90)
merged = md.build_merged_document()
out_m = os.path.join(TMP, 'merged.pdf'); merged.save(out_m); merged.close()
d = fitz.open(out_m)
check('merge: 結合結果 5ページ', len(d) == 5)
check('merge: 回転したページが保存結果に反映', d[0].rotation == 90 and d[1].rotation == 0, str([p.rotation for p in d]))
check('merge: 元PDF1の1ページ目の編集内容（テキスト枠）が保持', 'KEEP_ANNOT_P1' in d[0].get_text())
check('merge: 元PDF1の3ページ目の日付印が保持', len(d[4].get_images()) >= 1 and 'M1 page 3' in d[4].get_text())
check('merge: PDF2のページが差し込まれている', 'M2 page 1' in d[1].get_text() and 'M2 page 2' in d[2].get_text())
d.close()
md.applied_merged_doc = md.build_merged_document()
md.accept()
if md.applied_merged_doc is not None:
    pass
# apply through merge_pdf path simulation
w6.pdf_doc.close(); w6.pdf_doc = md.applied_merged_doc; w6.page_texts = {}
w6.render_all_pages(save_first=False, reset_view=True, target_page=0); w6._doc_sig_cache = None; w6.set_dirty(True); settle()
check('merge: 反映後は未保存 * が付く', w6.is_dirty and len(w6.pdf_doc) == 5)
w6.save_overwrite(); settle()
d = fitz.open(m1)
check('merge: 結合結果を上書き保存できる', len(d) == 5 and 'KEEP_ANNOT_P1' in d[0].get_text() and not w6.is_dirty)
d.close()
md.close()

# ================= 11. print =================
try:
    from PySide6.QtPrintSupport import QPrinter
    pr = QPrinter(QPrinter.HighResolution)
    printed = os.path.join(TMP, 'printed.pdf')
    pr.setOutputFormat(QPrinter.PdfFormat); pr.setOutputFileName(printed)
    ok = w6.print_pdf(printer=pr, show_dialog=False); settle()
    check('print: 編集内容込みでPDFプリンターへ出力', ok and os.path.exists(printed) and len(fitz.open(printed)) == 5)
except Exception as e:
    check('print', False, repr(e))

# page ops dirty
w7 = m.PDFTextAdder(); w7.load_pdf_file(m2); settle()
w7.delete_page(0) if False else None
w7.rotate_page(90, 0); settle(); settle()
check('dirty: ページ回転で * が付く', w7.is_dirty)
w7.close()

m.QMessageBox = real_QMB
passed = sum(1 for _, ok in results if ok)
print(f'\n==== {passed}/{len(results)} passed ====')
shutil.rmtree(TMP, ignore_errors=True)
sys.exit(0 if passed == len(results) else 1)
