import os
import shutil
import subprocess
import uuid
from fastapi import FastAPI, Request, UploadFile, File
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.templating import Jinja2Templates

from pptx import Presentation
from pptx.util import Emu
from PIL import Image
import fitz  # PyMuPDF

app = FastAPI()
templates = Jinja2Templates(directory="templates")

UPLOAD_DIR = "uploads"
OUTPUT_DIR = "outputs"
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)


@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})


@app.post("/convert")
async def convert_pdf(file: UploadFile = File(...)):
    # Lấy tên gốc của file
    original_name = os.path.splitext(file.filename)[0]  # bỏ đuôi .pdf
    pdf_id = str(uuid.uuid4())

    # Lưu file pdf với tên random (để tránh trùng trong uploads)
    input_path = os.path.join(UPLOAD_DIR, f"{pdf_id}.pdf")
    with open(input_path, "wb") as f:
        f.write(await file.read())

    # Chạy pdf2pptx (chỉ truyền input)
    subprocess.run(["pdf2pptx", input_path], check=True)

    # File output mặc định là <input>.pptx
    generated_pptx = input_path.replace(".pdf", ".pptx")
    output_path = os.path.join(OUTPUT_DIR, f"{pdf_id}.pptx")

    # (phần xử lý slide giữ nguyên như bạn viết)
    doc = fitz.open(input_path)
    first_page = doc[0]
    width_pt, height_pt = first_page.rect.width, first_page.rect.height

    width_emu = int(width_pt / 72 * 914400)
    height_emu = int(height_pt / 72 * 914400)

    prs = Presentation(generated_pptx)
    min_emu, max_emu = 914400, 51206400
    width_emu = max(min_emu, min(width_emu, max_emu))
    height_emu = max(min_emu, min(height_emu, max_emu))

    prs.slide_width = Emu(width_emu)
    prs.slide_height = Emu(height_emu)

    for i, slide in enumerate(prs.slides):
        page = doc[i]
        pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)

        img_path = os.path.join(OUTPUT_DIR, f"{pdf_id}_{i}.png")
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        white_bg = Image.new("RGB", img.size, (255, 255, 255))
        white_bg.paste(img, (0, 0))
        white_bg.save(img_path)

        slide.shapes.add_picture(img_path, 0, 0, prs.slide_width, prs.slide_height)
        os.remove(img_path)

    prs.save(output_path)

    # Trả về file với tên gốc + .pptx
    return FileResponse(output_path, filename=f"{original_name}.pptx")

