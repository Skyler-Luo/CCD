from PyQt5.QtWidgets import QHBoxLayout, QPushButton, QHeaderView
from PyQt5.QtCore import Qt


def action(row, label, callback, primary=False):
    b = QPushButton(label)
    b.setAutoDefault(False)
    b.setMinimumHeight(34)
    b.setObjectName("primary" if primary else "action")
    b.setProperty("mainAction", primary)
    b.clicked.connect(lambda checked=False: callback())
    row.addWidget(b)
    return b


def horizontal(layout):
    row = QHBoxLayout()
    row.setSpacing(7)
    layout.addLayout(row)
    return row


def flex_columns(tree, *sizes):
    # Keep an expanding filename column without clipping statuses at narrow widths.
    head = tree.header()
    head.setStretchLastSection(False)
    head.setMinimumSectionSize(50)
    tree.setTextElideMode(Qt.ElideMiddle)
    for i, width in enumerate(sizes):
        head.setSectionResizeMode(i, QHeaderView.Interactive if width else QHeaderView.Stretch)
        if width:
            tree.setColumnWidth(i, width)
