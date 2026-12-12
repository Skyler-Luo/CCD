"""Render original vector artwork into a multi-resolution Windows icon."""
from pathlib import Path
import struct
from PyQt5.QtCore import QByteArray,QBuffer,QIODevice,Qt
from PyQt5.QtGui import QImage,QPainter
from PyQt5.QtSvg import QSvgRenderer

svg = QSvgRenderer('assets/ccd.svg')
if not svg.isValid():
    raise ValueError('Invalid SVG')
image = QImage(1024,1024,QImage.Format_ARGB32_Premultiplied)
image.fill(Qt.transparent)
p = QPainter(image)
p.setRenderHint(QPainter.Antialiasing)
svg.render(p)
p.end()
image.save('assets/logo.png')
sizes = [16,20,24,32,40,48,64,96,128,256]
table = struct.pack('<HHH',0,1,len(sizes))
data = b''
for n in sizes:
    buffer = QBuffer()
    buffer.open(QIODevice.WriteOnly)
    image.scaled(n,n,Qt.KeepAspectRatio,Qt.SmoothTransformation).save(buffer,'PNG')
    png = bytes(buffer.data())
    table += struct.pack('<BBBBHHII',n%256,n%256,0,0,1,32,len(png),6+16*len(sizes)+len(data))
    data += png
Path('assets/logo.ico').write_bytes(table+data)
