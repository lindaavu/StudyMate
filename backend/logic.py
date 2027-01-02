import os
import re
from docx import Document
from pypdf import PdfReader
from pptx import Presentation

def doc_file(duong_dan):
    duoi_file = os.path.splitext(duong_dan)[1].lower()
    nd = "" 
    if duoi_file == ".docx":
        doc = Document(duong_dan)
        for paragraph in doc.paragraphs:
            nd += paragraph.text + "\n"
    elif duoi_file == ".pdf":
        pdf = PdfReader(duong_dan)
        for page in pdf.pages:
            nd += page.extract_text() or ""
            nd += "\n"
    elif duoi_file == ".pptx":
        ppt = Presentation(duong_dan)
        for slide in ppt.slides:
            for shape in slide.shapes:
                if shape.has_text_frame:
                    nd += shape.text + "\n"
    else:
        return "Định dạng file không được hỗ trợ !"
    return nd

def chia_theo_muc(nd):
    cac_muc = re.split(r'(?=^\s*(?:CHƯƠNG\s+(?:\d+|[IVX]+)|\d+\.\s*\S|[IVX]+\.\s+|BÀI\s+\d+))', nd, flags=re.MULTILINE | re.IGNORECASE)
    chunks = []
    for muc in cac_muc:
        muc = muc.strip()
        if muc: # xem muc co nd kh (neu co nd -> True, kco nd -> False)
            chunks.append(muc)
    return chunks

            

