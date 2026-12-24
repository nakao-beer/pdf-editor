import os, sys, shutil, tempfile
os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import fitz
from PySide6.QtWidgets import QApplication, QMessageBox, QFileDialog, QDialog
from PySide6.QtCore import Qt, QPoint, QPointF, QMimeData, QUrl, QByteArray
from PySide6.QtGui import QDropEvent, QDragEnterEvent, QColor, QCloseEvent, QGuiApplication
import pdf_text_adder as m

app = QApplication.instance() or QApplication(sys.argv)
TMP = tempfile.mkdtemp(prefix='win_drag_merge_')
results = []

def check(name, cond, detail=''):
    results.append((name, bool(cond)))
    print(('PASS ' if cond else 'FAIL ') + name + (f'  [{detail}]' if detail else ''))

def settle():
    for _ in range(6):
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
    def critical(*a, **k): raise AssertionError(f'critical: {a}')
    @staticmethod
    def question(*a, **k): return QMessageBox.Yes
m.QMessageBox = MsgStub; m.QMessageBox.AcceptRole = 0; m.QMessageBox.ActionRole = 3; m.QMessageBox.RejectRole = 1; m.QMessageBox.Question = 4

# プレビュー画面を自動操作するスタブ
DIALOG = {'action': 'accept', 'adjust': None, 'seen': [], 'shot': None}
class DialogStub(m.MergePreviewDialog):
    def exec(self):
        DIALOG['seen'].append(self)
        if DIALOG.get('shot'):
            settle()
            self.grab().save(DIALOG['shot'])
        self.snap_drop = self.drop_index
        self.snap_order0 = self.result_order()
        self.snap_count = self.preview_list.count()
        self.snap_tips = [self.preview_list.item(i).toolTip() for i in range(self.preview_list.count())]
        if DIALOG['adjust']:
            DIALOG['adjust'](self)
        return QDialog.Accepted if DIALOG['action'] == 'accept' else QDialog.Rejected
m.MergePreviewDialog = DialogStub

def drop_event(widget, mime, pos, cls=QDropEvent):
    return cls(QPointF(pos), Qt.MoveAction | Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier)

def page_texts_of(doc):
    return [doc[i].get_text().strip().replace('\n', ' ') for i in range(len(doc))]

A = os.path.join(TMP, 'A_left.pdf'); B = os.path.join(TMP, 'B_right.pdf'); C = os.path.join(TMP, 'C_explorer.pdf')
make_pdf(A, 3, 'AAA'); make_pdf(B, 4, 'BBB'); make_pdf(C, 2, 'CCC')

# ---- 1. 2つ目のウィンドウを並べて開く ----
w1 = m.PDFTextAdder(); w1.show(); settle()
check('1a: 起動時にウィンドウ一覧へ登録', w1 in m.PDFTextAdder._open_windows)
w1.load_pdf_file(A); settle()
w2 = w1.open_second_window(ask_open=False); settle()
check('1b: 2つ目のウィンドウが作られ表示される', isinstance(w2, m.PDFTextAdder) and w2.isVisible())
check('1c: 参照が保持されている', w2 in w1._second_windows and w2 in m.PDFTextAdder._open_windows)
w2.load_pdf_file(B); settle()
av = (w1.screen() or QGuiApplication.primaryScreen()).availableGeometry()
g1, g2 = w1.geometry(), w2.geometry()
check('1d: 左右に並ぶ（w1が左、w2が右）', g1.x() < g2.x() and g1.right() <= g2.left() + 2, f'{g1} / {g2}')
check('1e: それぞれ画面の約半分の幅', abs(g1.width() - av.width() // 2) < 40 and abs(g2.width() - av.width() // 2) < 40, f'{g1.width()} {g2.width()} {av.width()}')
check('1f: 2段目ツールバーに「並べて開く」', w1.act_open_second_tb.text() == '並べて開く')
check('1g: ウィンドウIDが別々', w1.window_drag_id != w2.window_drag_id)

# ---- 2. ドラッグデータの作成 ----
tl1 = w1.thumb_list
check('2a: サムネイルは複数選択できる', tl1.selectionMode() == tl1.SelectionMode.ExtendedSelection)
md1 = tl1.mimeData([tl1.item(1)])
check('2b: 専用MIME形式が入る', md1.hasFormat(m.WINDOW_PAGE_DRAG_MIME))
info1 = m.decode_window_page_drag_payload(md1)
check('2c: 単一ページのデータを読める', info1 is not None and info1['pages'] == [1] and len(info1['doc']) == 1, str(info1 and info1['pages']))
check('2d: 中身はA の2ページ目', 'AAA page 2' in info1['doc'][0].get_text())
check('2e: ファイル名が入る', info1['filename'] == 'A_left.pdf')
check('2f: 同じプロセスの自分のウィンドウと判定', w1.is_own_window_drag(info1) and not w2.is_own_window_drag(info1))
info1['doc'].close()
tl1.item(0).setSelected(True); tl1.item(2).setSelected(True)
md2 = tl1.mimeData([tl1.item(0), tl1.item(2)])
info2 = m.decode_window_page_drag_payload(md2)
check('2g: 複数ページ選択のデータを読める', info2['pages'] == [0, 2] and len(info2['doc']) == 2, str(info2['pages']))
check('2h: 複数ページの中身', page_texts_of(info2['doc']) == ['AAA page 1', 'AAA page 3'], str(page_texts_of(info2['doc'])))
info2['doc'].close()
# 別プロセス相当：MIMEデータをバイト列として受け渡し、pid が違う
raw = bytes(md2.data(m.WINDOW_PAGE_DRAG_MIME).data())
import json
d = json.loads(raw.decode()); d['pid'] = os.getpid() + 1; d['window_id'] = w2.window_drag_id
cross = QMimeData(); cross.setData(m.WINDOW_PAGE_DRAG_MIME, QByteArray(json.dumps(d).encode()))
infc = m.decode_window_page_drag_payload(cross)
check('2i: 別プロセス（PDFデータ入り）のデータを復元できる', infc is not None and len(infc['doc']) == 2)
check('2j: pidが違えば自分のウィンドウ扱いしない（IDが同じでも）', not w2.is_own_window_drag(infc))
infc['doc'].close()

def payload_from(win, rows):
    return win.thumb_list.mimeData([win.thumb_list.item(r) for r in rows])

def row_pos(lst, row, lower=True):
    r = lst.visualItemRect(lst.item(row))
    return QPoint(r.center().x(), r.bottom() - 2 if lower else r.top() + 2)

def do_drop(widget, mime, pos):
    ev = drop_event(widget, mime, pos)
    widget.dropEvent(ev)
    settle()
    return ev

# ---- 3. Window2 のサムネイル一覧の各位置へドロップ ----
tl2 = w2.thumb_list
for label, pos_fn, expect_idx in [
    ('先頭', lambda: row_pos(tl2, 0, lower=False), 0),
    ('途中（P.2の後ろ）', lambda: row_pos(tl2, 1, lower=True), 2),
    ('末尾（最後のページの下半分）', lambda: row_pos(tl2, 3, lower=True), 4),
    ('末尾（一覧を下までスクロールした空き）', lambda: (tl2.scrollToBottom(), QPoint(tl2.viewport().width() // 2, tl2.viewport().height() - 3))[1], 4),
]:
    DIALOG['seen'].clear(); DIALOG['action'] = 'reject'
    mime = payload_from(w1, [1])
    ent = QDragEnterEvent(row_pos(tl2, 0), Qt.MoveAction | Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier)
    tl2.dragEnterEvent(ent)
    check(f'3: {label} ドロップ前にドラッグを受け付ける', ent.isAccepted())
    do_drop(tl2, mime, pos_fn())
    dlg = DIALOG['seen'][-1] if DIALOG['seen'] else None
    check(f'3: {label} へドロップでプレビュー画面が開く', dlg is not None)
    if dlg:
        order = dlg.snap_order0
        exp = [('old', i) for i in range(expect_idx)] + [('new', 0)] + [('old', i) for i in range(expect_idx, 4)]
        check(f'3: {label} のプレビュー並び順が正しい', order == exp and dlg.snap_drop == expect_idx, str(order))
    check(f'3: {label} キャンセルでBは4ページのまま', len(w2.pdf_doc) == 4)

# バッジ確認
DIALOG['seen'].clear(); DIALOG['action'] = 'reject'
do_drop(tl2, payload_from(w1, [0, 2]), row_pos(tl2, 1, lower=True))
dlg = DIALOG['seen'][-1]
tips = dlg.snap_tips
check('3: プレビューに全ページ（4+2）が並ぶ', dlg.snap_count == 6, str(dlg.snap_count))
check('3: 追加ページに【追加】表示', sum('【追加】' in t for t in tips) == 2 and any('A_left.pdf の 3 ページ目' in t for t in tips), str(tips))
check('3: 元ページに「もとの」表示', sum('もとの' in t for t in tips) == 4)

# ---- 4. Window2 の PDF 表示エリアへドロップ ----
DIALOG['seen'].clear(); DIALOG['action'] = 'reject'
w2.scroll_to_page(1) if hasattr(w2, 'scroll_to_page') else None
w2.current_page = 1
mime = payload_from(w1, [0])
ent = QDragEnterEvent(QPoint(50, 50), Qt.MoveAction | Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier)
w2.view.dragEnterEvent(ent)
check('4a: 表示エリアが別ウィンドウのページを受け付ける', ent.isAccepted())
do_drop(w2.view, mime, QPoint(50, 50))
dlg = DIALOG['seen'][-1] if DIALOG['seen'] else None
check('4b: 表示エリアへのドロップでプレビュー画面が開く', dlg is not None)
check('4c: 表示中ページ（P.2）の後ろが初期位置', dlg is not None and dlg.snap_drop == 2, str(dlg and dlg.snap_drop))
# ウィンドウ本体（ツールバー付近など）へのドロップ
DIALOG['seen'].clear()
do_drop(w2, payload_from(w1, [0]), QPoint(5, 5))
check('4d: ウィンドウ本体へのドロップでもプレビュー画面が開く', len(DIALOG['seen']) == 1)

# ---- 5. プレビュー画面で入れる場所を変える ----
_sd = m.decode_window_page_drag_payload(payload_from(w1, [0, 1]))['doc']; _td = fitz.open(B)
dlg = DialogStub.__mro__[1](_td, _sd, 'A_left.pdf', [0, 1], 2, parent=w2)
check('5-0: 初期位置はドロップ位置（P.2の後ろ）', dlg.insert_index == 2 and dlg.pos_combo.currentText().startswith('ドロップ位置'), dlg.pos_combo.currentText())
dlg.set_insert_index(0)
check('5a: 先頭に追加', dlg.result_order() == [('new', 0), ('new', 1)] + [('old', i) for i in range(4)], str(dlg.result_order()))
check('5b: 先頭のとき選択欄が「先頭に追加」', dlg.pos_combo.currentText() == '先頭に追加', dlg.pos_combo.currentText())
dlg.set_insert_index(4)
check('5c: 末尾に追加', dlg.result_order() == [('old', i) for i in range(4)] + [('new', 0), ('new', 1)], str(dlg.result_order()))
check('5d: 末尾のとき選択欄が「末尾に追加」', dlg.pos_combo.currentText() == '末尾に追加', dlg.pos_combo.currentText())
dlg.set_insert_index(1)
check('5e: P.1の後ろ', dlg.result_order() == [('old', 0), ('new', 0), ('new', 1), ('old', 1), ('old', 2), ('old', 3)], str(dlg.result_order()))
dlg.btn_next.click()
check('5f: 「1つ後ろへ」ボタン', dlg.insert_index == 2)
dlg.btn_prev.click(); dlg.btn_prev.click()
check('5g: 「1つ前へ」ボタン', dlg.insert_index == 0)
dlg.btn_bottom.click()
check('5h: 「末尾へ」ボタン', dlg.insert_index == 4)
dlg.set_insert_index(2)
i_top = [dlg.pos_combo.itemText(i) for i in range(dlg.pos_combo.count())].index('先頭に追加')
dlg.pos_combo.setCurrentIndex(i_top)
check('5i: 選択欄で「先頭に追加」を選ぶと反映', dlg.insert_index == 0 and dlg.result_order()[0] == ('new', 0))
check('5j: ドロップ位置の選択肢がある', dlg.pos_combo.itemText(0).startswith('ドロップ位置'), dlg.pos_combo.itemText(0))
check('5k: 確定・キャンセルボタン', dlg.btn_ok.text() == 'この内容で結合を確定' and dlg.btn_cancel.text() == 'キャンセル')
dlg.close(); _sd.close(); _td.close()

# スクリーンショット（実際のダイアログ表示で撮影）
real_dlg = DialogStub.__mro__[1]
src_doc = m.decode_window_page_drag_payload(payload_from(w1, [0, 1]))['doc']; tgt = fitz.open(B)
shot = real_dlg(tgt, src_doc, 'A_left.pdf', [0, 1], 2, parent=w2)
shot.set_insert_index(2)
shot.show(); settle()
shot.grab().save(os.path.join(HERE, 'merge_preview_dialog.png'))
shot.close(); src_doc.close(); tgt.close()

# ---- 6. キャンセルで何も変わらない ----
# w2 に注釈を追加
w2.current_page = 0
from PySide6.QtGui import QFont
tb = m.TextBoxGroup('B注釈テキスト', width=200, height=50, font=QFont('Yu Gothic', 14), text_color=QColor(0, 0, 0))
w2.scene.addItem(tb)
tb.setPos(w2.page_rect(2).topLeft() + QPointF(100, 300))
w2.save_all_page_items(); settle()
before_pages = page_texts_of(w2.pdf_doc)
before_items = {k: len(v) for k, v in w2.page_texts.items() if v}
check('6pre: Bの3ページ目に注釈がある', before_items.get(2) == 1, str(before_items))
DIALOG['action'] = 'reject'
do_drop(tl2, payload_from(w1, [0, 1]), row_pos(tl2, 0, lower=False))
w2.save_all_page_items()
check('6a: キャンセルでページ数そのまま', len(w2.pdf_doc) == 4)
check('6b: キャンセルで内容そのまま', page_texts_of(w2.pdf_doc) == before_pages)
check('6c: キャンセルで注釈そのまま', {k: len(v) for k, v in w2.page_texts.items() if v} == before_items)
check('6d: キャンセルでサムネイル数そのまま', tl2.count() == 4)

# ---- 7. 確定で結合 ----
w2._undo_stack.append({}); w2._redo_stack.append({}); w2.update_undo_redo_buttons()
DIALOG['action'] = 'accept'
DIALOG['adjust'] = lambda d: d.set_insert_index(1)  # P.1 の後ろへ
do_drop(tl2, payload_from(w1, [0, 2]), row_pos(tl2, 3, lower=True))
DIALOG['adjust'] = None
settle()
check('7a: 結合後は6ページ', len(w2.pdf_doc) == 6, str(len(w2.pdf_doc)))
exp = ['BBB page 1', 'AAA page 1', 'AAA page 3', 'BBB page 2', 'BBB page 3', 'BBB page 4']
check('7b: 結合後の各ページの中身と順番', page_texts_of(w2.pdf_doc) == exp, str(page_texts_of(w2.pdf_doc)))
after_items = {k: len(v) for k, v in w2.page_texts.items() if v}
check('7c: 既存の注釈が新しいページ番号（3→5）へずれる', after_items == {4: 1}, str(after_items))
check('7d: サムネイルが6枚に更新', tl2.count() == 6, str(tl2.count()))
check('7e: Undo/Redo履歴がクリアされボタンも無効', not w2._undo_stack and not w2._redo_stack and not w2.btn_undo.isEnabled() and not w2.btn_redo.isEnabled())
check('7f: 未保存マーク * が付く', w2.is_dirty and '*' in w2.windowTitle(), w2.windowTitle())
check('7g: 元に戻すボタンは存在する（既存機能維持）', hasattr(w2, 'btn_redo'))
check('7h: ドラッグ元のウィンドウは変わらない', len(w1.pdf_doc) == 3)

# ---- 8. 別名保存 ----
OUT = os.path.join(TMP, 'merged_out.pdf')
m.QFileDialog.getSaveFileName = staticmethod(lambda *a, **k: (OUT, 'PDF (*.pdf)'))
ok = w2.save_pdf(); settle()
check('8a: 別名保存できる', ok and os.path.exists(OUT))
sd = fitz.open(OUT)
st = page_texts_of(sd)
check('8b: 保存したPDFは6ページで順番どおり', len(sd) == 6 and st[1].startswith('AAA page 1') and st[2].startswith('AAA page 3'), str(st))
check('8c: 保存したPDFのずれたページに注釈が入っている', 'B注釈テキスト' in sd[4].get_text() and not any('B注釈テキスト' in sd[i].get_text() for i in range(6) if i != 4))
sd.close()

# ---- 9. 自分のウィンドウへのドロップ ----
DIALOG['seen'].clear(); DIALOG['action'] = 'accept'
n1 = len(w1.pdf_doc)
mime = payload_from(w1, [0])
ent = QDragEnterEvent(QPoint(50, 50), Qt.MoveAction | Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier)
w1.view.dragEnterEvent(ent)
check('9a: 自分の表示エリアは自分のページを受け付けない', not ent.isAccepted())
do_drop(w1.view, mime, QPoint(50, 50))
do_drop(w1, mime, QPoint(5, 5))
check('9b: 自分の表示エリア・本体へのドロップは無視', len(DIALOG['seen']) == 0 and len(w1.pdf_doc) == n1)
check('9c: 自分のサムネイル一覧では自分のページを結合扱いしない', not tl1._is_external_window_pages(mime))

# 同じウィンドウ内の並べ替えが従来どおり動くか
w1.apply_page_order([2, 0, 1]); settle()
check('9d: 並べ替え機能が動く', page_texts_of(w1.pdf_doc) == ['AAA page 3', 'AAA page 1', 'AAA page 2'], str(page_texts_of(w1.pdf_doc)))
# 内部ドラッグ相当：rowsMoved
tl1.model().blockSignals(False)
tl1.model().moveRow(tl1.rootIndex(), 0, tl1.rootIndex(), 3); settle(); settle()
check('9e: サムネイルのドラッグ並べ替え（rowsMoved）で順番が変わる', page_texts_of(w1.pdf_doc) == ['AAA page 1', 'AAA page 2', 'AAA page 3'], str(page_texts_of(w1.pdf_doc)))

# 別プロセスからで自分と同じIDの場合（pid違い）は受け付ける＝別exe同士でも動く
DIALOG['seen'].clear(); DIALOG['action'] = 'reject'
d = json.loads(bytes(mime.data(m.WINDOW_PAGE_DRAG_MIME).data()).decode()); d['pid'] = os.getpid() + 1
cross2 = QMimeData(); cross2.setData(m.WINDOW_PAGE_DRAG_MIME, QByteArray(json.dumps(d).encode()))
ent = QDragEnterEvent(QPoint(50, 50), Qt.CopyAction, cross2, Qt.LeftButton, Qt.NoModifier)
w1.view.dragEnterEvent(ent)
check('9f: 別プロセス（別exe）からのページは受け付ける', ent.isAccepted())

# ---- 10. エクスプローラーからのPDFドロップ ----
fm = QMimeData(); fm.setUrls([QUrl.fromLocalFile(C)])
ent = QDragEnterEvent(QPoint(50, 50), Qt.CopyAction, fm, Qt.LeftButton, Qt.NoModifier)
w1.dragEnterEvent(ent)
check('10a: 本体はPDFファイルのドロップを受け付ける', ent.isAccepted())
ent2 = QDragEnterEvent(QPoint(50, 50), Qt.CopyAction, fm, Qt.LeftButton, Qt.NoModifier)
w1.view.dragEnterEvent(ent2)
check('10b: 表示エリアはファイルドロップを自分で処理せず親へ渡す', not ent2.isAccepted())
class BoxStub:
    AcceptRole = QMessageBox.AcceptRole; ActionRole = QMessageBox.ActionRole; RejectRole = QMessageBox.RejectRole
    last = None
    def __init__(self, *a): self.buttons = []
    def setWindowTitle(self, *a): pass
    def setText(self, *a): pass
    def addButton(self, text, role):
        b = (text, role); self.buttons.append(b); return b
    def exec(self): pass
    def clickedButton(self): return self.buttons[1]  # 「新しく開く」
m.QMessageBox = type('M', (MsgStub,), {})
import PySide6.QtWidgets as QW
orig_box = m.QMessageBox
class MsgStub2(MsgStub):
    AcceptRole = QMessageBox.AcceptRole; ActionRole = QMessageBox.ActionRole; RejectRole = QMessageBox.RejectRole
m.QMessageBox = MsgStub2
m.QMessageBox.__dict__  # noqa
# QMessageBox(self) 呼び出しに対応するため BoxStub を差し込む
class MsgStub3(MsgStub2):
    def __new__(cls, *a, **k):
        return BoxStub()
m.QMessageBox = MsgStub3
w5 = m.PDFTextAdder(); w5.show(); settle()
do_drop(w5, fm, QPoint(5, 5))
check('10c: PDFファイルをドロップすると新しいPDFとして開く', os.path.basename(w5.source_path) == 'C_explorer.pdf' and len(w5.pdf_doc) == 2, str(w5.source_path))
# すでにPDFが開いているウィンドウにファイルをドロップ → 従来の選択肢ダイアログ（「新しく開く」を選択）
w5.is_dirty = False
fm2 = QMimeData(); fm2.setUrls([QUrl.fromLocalFile(A)])
do_drop(w5, fm2, QPoint(5, 5))
check('10d: PDFを開いている状態でファイルドロップ→「新しく開く」で従来どおり開ける', os.path.basename(w5.source_path) == 'A_left.pdf' and len(w5.pdf_doc) == 3, str(w5.source_path))
w5.mark_clean(); w5.close(); settle()
m.QMessageBox = MsgStub; m.QMessageBox.AcceptRole = 0; m.QMessageBox.ActionRole = 3; m.QMessageBox.RejectRole = 1; m.QMessageBox.Question = 4

# ドラッグ元の注釈も一緒に運ばれるか
w2b = m.PDFTextAdder(); w2b.show(); w2b.load_pdf_file(B); settle()
w3 = m.PDFTextAdder(); w3.show(); w3.load_pdf_file(A); settle()
t3 = m.TextBoxGroup('A持ち込み注釈', width=220, height=50, font=QFont('Yu Gothic', 14), text_color=QColor(0, 0, 0))
w3.scene.addItem(t3); t3.setPos(w3.page_rect(0).topLeft() + QPointF(80, 250)); w3.save_all_page_items(); settle()
DIALOG['action'] = 'accept'; DIALOG['adjust'] = lambda d: d.set_insert_index(0)
do_drop(w2b.thumb_list, payload_from(w3, [0]), row_pos(w2b.thumb_list, 0, lower=False))
DIALOG['adjust'] = None
check('11a: 先頭へ結合', page_texts_of(w2b.pdf_doc)[0].startswith('AAA page 1') and len(w2b.pdf_doc) == 5)
check('11b: ドラッグ元ページの注釈も一緒に運ばれる', 'A持ち込み注釈' in w2b.pdf_doc[0].get_text())

# 空のウィンドウへドロップ
w4 = m.PDFTextAdder(); w4.show(); settle()
DIALOG['action'] = 'accept'
do_drop(w4.view, payload_from(w3, [1]), QPoint(30, 30))
check('12: PDFを開いていないウィンドウへドロップしても取り込める', w4.pdf_doc is not None and len(w4.pdf_doc) == 1 and 'AAA page 2' in w4.pdf_doc[0].get_text())

# ---- 閉じたときの後片付け ----
for w in (w2, w2b, w3, w4):
    if w.pdf_doc is not None:
        w.mark_clean()
    w.close(); settle()
check('13a: 閉じたウィンドウは一覧から外れる', all(w not in m.PDFTextAdder._open_windows for w in (w2, w2b, w3, w4)))
check('13b: 開いているウィンドウは残る', w1 in m.PDFTextAdder._open_windows)

passed = sum(1 for _, ok in results if ok)
print(f'\n==== {passed}/{len(results)} passed ====')
shutil.rmtree(TMP, ignore_errors=True)
sys.exit(0 if passed == len(results) else 1)
