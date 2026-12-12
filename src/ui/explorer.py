"""Directory selection and paginated preview."""
import os
import re
from pathlib import Path
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QImage,QPixmap
from PyQt5.QtWidgets import (QDialog,QVBoxLayout,QHBoxLayout,QTreeWidget,QTreeWidgetItem,
    QLabel,QScrollArea,QSpinBox,QLineEdit,QCheckBox,QComboBox,QMessageBox,QShortcut)
from qfluentwidgets import PushButton,PrimaryPushButton
from src.core.code_processor import decode_content
from src.core.studio import SKIP


from src.ui.prompts import Messages as QMessageBox, TextInput as QInputDialog


def action(row,label,callback,primary=False):
    b = (PrimaryPushButton if primary else PushButton)(label)
    b.setAutoDefault(False)
    if primary:
        b.setObjectName("primary")
    b.clicked.connect(lambda checked=False:callback())
    row.addWidget(b)
    return b


def horizontal(layout):
    row = QHBoxLayout()
    layout.addLayout(row)
    return row


from .prompts import Panel,header

class Explorer(Panel):
    def __init__(self,parent,entries):
        super().__init__(parent)
        self.setWindowTitle('源码目录')
        self.resize(980,690)
        self.config = parent.build_config()
        self.entries = entries
        self.items = {}
        self.history = []
        self.future = []
        layout = QVBoxLayout(self)
        header(layout,'选择源码','勾选目录可批量选择文件。推荐结果可以继续编辑。','FOLDER')
        row = horizontal(layout)
        self.query = QLineEdit()
        self.query.setPlaceholderText('搜索路径、函数名或代码内容')
        row.addWidget(self.query,1)
        self.types = QComboBox()
        self.types.addItems(['全部类型']+sorted({Path(p).suffix for p in entries}))
        row.addWidget(self.types)
        self.regex = QCheckBox('正则')
        self.content = QCheckBox('搜索正文')
        row.addWidget(self.regex)
        row.addWidget(self.content)
        action(row,'查找',self.search)
        self.query.returnPressed.connect(self.search)
        self.types.currentIndexChanged.connect(self.search)
        self.tree = QTreeWidget()
        self.tree.setHeaderLabels(['路径','输出行','建议'])
        self.tree.setColumnWidth(0,560)
        self.tree.setAlternatingRowColors(True)
        layout.addWidget(self.tree)
        selected = set(parent.selected_files if parent.file_selection_explicit else entries)
        folders = {}
        seen = set()
        self.rank = {}
        for file,(count,digest) in entries.items():
            path = Path(file)
            base = next((Path(d).absolute() for d in self.config['indirs'] if path.is_relative_to(Path(d).absolute())),path.parent)
            top = self.tree
            for folder in reversed([d for d in path.parents if d==base or d.is_relative_to(base)]):
                if folder not in folders:
                    node = QTreeWidgetItem(top,[folder.name or str(folder),'0'])
                    node.setFlags(node.flags()|Qt.ItemIsAutoTristate|Qt.ItemIsUserCheckable)
                    node.setToolTip(0,str(folder))
                    folders[folder] = node
                top = folders[folder]
                top.setText(1,str(int(top.text(1))+count))
            parts = {x.lower() for x in path.relative_to(base).parts}
            stem = path.stem.lower()
            reason = ''
            if not count:
                reason = '空文件'
            elif parts & SKIP or '.min.' in file or '.generated.' in file:
                reason = '依赖或产物'
            elif parts & {'tests','test','examples','demo'} or re.search(r'^test_|_test$|\.spec$',stem):
                reason = '测试或示例'
            elif digest in seen:
                reason = '内容重复'
            else:
                seen.add(digest)
            rank = 0 if stem in ('main','index','app','manage','program','__main__') else 1 if parts & {'core','services','service','business'} else 2
            self.rank[file] = (bool(reason),rank,-count)
            item = QTreeWidgetItem(top,[path.name,str(count),reason or ('入口' if rank==0 else '核心目录' if rank==1 else '')])
            item.setCheckState(0,Qt.Checked if file in selected else Qt.Unchecked)
            item.setToolTip(0,file)
            self.items[file] = item
        self.tree.expandToDepth(0)
        self.order = list(dict.fromkeys([p for p in parent.selected_files if p in entries]+list(entries)))
        self.info = QLabel()
        self.info.setObjectName('dialogHint')
        layout.addWidget(self.info)
        row = horizontal(layout)
        action(row,'展开',self.tree.expandAll)
        action(row,'折叠',self.tree.collapseAll)
        for title,mode in [('选中可见',1),('清空可见',0),('反选',2)]:
            action(row,title,lambda n=mode:self.toggle(n))
        action(row,'撤销',lambda:self.step(self.history,self.future)).setShortcut('Ctrl+Z')
        action(row,'重做',lambda:self.step(self.future,self.history)).setShortcut('Ctrl+Y')
        row = horizontal(layout)
        row.addWidget(QLabel('目标页数'))
        self.pages = QSpinBox()
        self.pages.setRange(0,99999)
        self.pages.setSpecialValueText('全部')
        self.pages.setValue(60)
        row.addWidget(self.pages)
        self.policy = QComboBox()
        self.policy.addItems(['入口与核心优先','按行数降序','目录顺序'])
        row.addWidget(self.policy)
        self.ignore = QCheckBox('跳过建议排除项')
        self.ignore.setChecked(True)
        row.addWidget(self.ignore)
        action(row,'推荐方案',self.recommend)
        row.addStretch()
        action(row,'取消',self.reject)
        action(row,'应用选择',self.accept,True)
        self.current = self.snapshot()
        from PyQt5.QtCore import QTimer
        self.selection_timer = QTimer(self)
        self.selection_timer.setSingleShot(True)
        self.selection_timer.timeout.connect(self.changed)
        self.tree.itemChanged.connect(lambda *_: self.selection_timer.start(0))
        self.changed()

    def snapshot(self):
        return tuple(p for p in self.order if self.items[p].checkState(0)==Qt.Checked)

    def changed(self,*_):
        current = self.snapshot()
        if current!=self.current:
            self.history = (self.history+[self.current])[-40:]
            self.future.clear()
            self.current = current
        self.info.setText(f'选中 {len(current)} / {len(self.items)} 个文件   ·   {sum(self.entries[p][0] for p in current):,} 行   ·   推荐按完整文件选取，页数为估算')

    def apply(self,paths):
        paths = list(paths)
        self.order = list(dict.fromkeys(paths+self.order))
        active = set(paths)
        self.tree.blockSignals(True)
        for p,item in self.items.items():
            item.setCheckState(0,Qt.Checked if p in active else Qt.Unchecked)
        self.tree.blockSignals(False)
        self.changed()

    def step(self,source,target):
        if source:
            target.append(self.current)
            self.current = source.pop()
            self.apply(self.current)

    def toggle(self,mode):
        self.apply(p for p,item in self.items.items() if
                   (item.checkState(0)==Qt.Checked if item.isHidden() else
                    item.checkState(0)!=Qt.Checked if mode==2 else mode))

    def search(self,*_):
        try:
            pattern = re.compile(self.query.text() if self.regex.isChecked() else re.escape(self.query.text()),re.I)
            for p,item in self.items.items():
                valid = not self.types.currentIndex() or p.endswith(self.types.currentText())
                if valid and self.query.text():
                    valid = pattern.search(decode_content(p,self.config['encoding']) if self.content.isChecked() else p)
                item.setHidden(not valid)
            def hide(parent):
                for i in range(parent.childCount()):
                    child = parent.child(i)
                    if child.childCount():
                        hide(child)
                        child.setHidden(all(child.child(j).isHidden() for j in range(child.childCount())))
            hide(self.tree.invisibleRootItem())
            self.tree.expandAll()
        except Exception as exc:
            QMessageBox.warning(self,'搜索失败',str(exc))

    def recommend(self):
        c = self.config
        target = self.pages.value()*max(1,int((29.7-c['top_margin']-c['bottom_margin'])*72/2.54/
            max(.1,c['space_before']+c['space_after']+c['line_spacing'])))
        keys = [self.rank.get,lambda p:-self.entries[p][0],str.casefold]
        result,total = [],0
        for p in sorted(self.items,key=keys[self.policy.currentIndex()]):
            if self.items[p].isHidden() or self.ignore.isChecked() and self.rank[p][0]:
                continue
            result.append(p)
            total += self.entries[p][0]
            if target and total>=target:
                break
        self.apply(result)


def preview(parent,result):
    import pypdfium2 as pdf
    import pypdfium2.raw as raw
    document = pdf.PdfDocument(result['pdf_path'])
    dialog = Panel(parent)
    dialog.setWindowTitle('文档预览')
    dialog.resize(1100,800)
    layout = QVBoxLayout(dialog)
    header(layout,'文档预览',f'共 {len(document)} 页 · 点击左侧源文件可跳转到对应页面。','VIEW')
    bar = horizontal(layout)
    page = QSpinBox()
    page.setRange(1,len(document))
    page.setSuffix(f' / {len(document)}')
    action(bar,'上一页',page.stepDown)
    bar.addWidget(page)
    action(bar,'下一页',page.stepUp)
    zoom = QSpinBox()
    zoom.setRange(30,250)
    zoom.setValue(110)
    zoom.setSuffix('%')
    bar.addWidget(zoom)
    if len(document)>=31:
        action(bar,'第 30 页',lambda:page.setValue(30))
        action(bar,'第 31 页',lambda:page.setValue(31))
    bar.addStretch()
    action(bar,'关闭预览',dialog.accept,True)
    body = horizontal(layout)
    tree = QTreeWidget()
    tree.setHeaderLabels(['源文件','页码'])
    tree.setColumnWidth(0,210)
    tree.setMaximumWidth(320)
    body.addWidget(tree)
    for i,name in enumerate(result.get('sources',[]),10000):
        span = result.get('mapping',{}).get(f'CCDFile{i}')
        if span:
            node = QTreeWidgetItem(tree,[name,f'{span[0]}–{span[1]}'])
            node.setData(0,Qt.UserRole,span[0])
            node.setToolTip(0,name)
    tree.itemClicked.connect(lambda item,col:page.setValue(item.data(0,Qt.UserRole)))
    tree.setVisible(bool(tree.topLevelItemCount()))
    image = QLabel()
    scroll = QScrollArea()
    scroll.setObjectName("canvas")
    scroll.setAlignment(Qt.AlignCenter)
    scroll.setWidget(image)
    body.addWidget(scroll,1)
    def render(*_):
        pdfpage = document[page.value()-1]
        bitmap = pdfpage.render(scale=zoom.value()/75,force_bitmap_format=raw.FPDFBitmap_BGR,rev_byteorder=True)
        frame = QImage(bytes(bitmap.buffer),bitmap.width,bitmap.height,bitmap.stride,QImage.Format_RGB888).copy()
        image.setPixmap(QPixmap.fromImage(frame))
        image.adjustSize()
        scroll.verticalScrollBar().setValue(0)
        bitmap.close()
        pdfpage.close()
    page.valueChanged.connect(render)
    zoom.valueChanged.connect(render)
    try:
        render()
        dialog.exec_()
    finally:
        document.close()
