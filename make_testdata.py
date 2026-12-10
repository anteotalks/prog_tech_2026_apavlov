import os

import av
import numpy as np
from docx import Document
from openpyxl import Workbook
from PIL import Image
from pptx import Presentation
from pypdf import PdfWriter


os.makedirs("testdata", exist_ok=True)


def make_video(name, codec="mpeg4"):
    # Пишем короткое видео через PyAV
    out = av.open(f"testdata/{name}", "w")
    stream = out.add_stream(codec, rate=25)
    stream.width = 320
    stream.height = 240
    stream.pix_fmt = "yuv420p"

    for i in range(25):
        arr = np.full((240, 320, 3), i * 10, dtype=np.uint8)
        frame = av.VideoFrame.from_ndarray(arr, format="rgb24")
        for packet in stream.encode(frame):
            out.mux(packet)

    for packet in stream.encode():
        out.mux(packet)

    out.close()


Image.new("RGB", (640, 480), "navy").save("testdata/photo.jpg")
Image.new("RGBA", (100, 100), (255, 0, 0, 128)).save("testdata/logo.png")
Image.new("P", (50, 50)).save("testdata/anim.gif")
Image.new("RGB", (200, 150), "green").save("testdata/pic.webp")

make_video("movie.mp4")
make_video("clip.mkv")
make_video("trailer.mov")
make_video("old.avi")
make_video("clip.webm", "libvpx")

wb = Workbook()
wb.active["A1"] = "test"
wb.save("testdata/table.xlsx")

doc = Document()
doc.add_paragraph("Привет, мир")
doc.save("testdata/letter.docx")

prs = Presentation()
prs.slides.add_slide(prs.slide_layouts[0])
prs.save("testdata/slides.pptx")

open("testdata/notes.txt", "w", encoding="utf-8").write("Первая строка\nВторая строка\n")

pdf = PdfWriter()
pdf.add_blank_page(width=595, height=842)
pdf.add_metadata({
    "/Title": "Пример PDF",
    "/Author": "Иван",
    "/Subject": "Проверка",
    "/Creator": "make_testdata",
    "/Producer": "pypdf",
})
with open("testdata/document.pdf", "wb") as f:
    pdf.write(f)

open("testdata/doc.rtf", "w", encoding="cp1251").write(
    r"{\rtf1\ansi\ansicpg1251{\info{\author Иван}{\title Отчёт}}Текст документа.}"
)

open("testdata/page.html", "w", encoding="utf-8").write(
    '<html lang="ru"><head><meta charset="utf-8"><title>Пример</title></head>'
    '<body><h1>Заголовок</h1><a href="#">ссылка</a><img src="x.png"></body></html>'
)
