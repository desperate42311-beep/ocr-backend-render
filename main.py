import os
import time
import shutil
import base64
import cv2
import fitz
import mammoth
import requests
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from docx import Document
from premailer import transform
from paddleocr import PPStructure
from paddleocr.ppstructure.recovery.recovery_to_doc import sorted_layout_boxes, convert_info_docx

app = FastAPI(title="API OCR Email & Word")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

CLOUDINARY_CLOUD_NAME = os.getenv("CLOUDINARY_CLOUD_NAME", "")
CLOUDINARY_UPLOAD_PRESET = os.getenv("CLOUDINARY_UPLOAD_PRESET", "")

moteur_ocr = PPStructure(recovery=True, lang='fr', use_gpu=False)

def uploader_cloudinary(contenu_bytes, nom_fichier, mime_type):
    resource_type = "raw" if mime_type == "application/pdf" else "image"
    endpoint = f"https://api.cloudinary.com/v1_1/{CLOUDINARY_CLOUD_NAME}/{resource_type}/upload"
    files = {"file": (nom_fichier, contenu_bytes, mime_type)}
    data = {"upload_preset": CLOUDINARY_UPLOAD_PRESET}
    res = requests.post(endpoint, files=files, data=data)
    res.raise_for_status()
    return res.json()["secure_url"]

@app.get("/")
def health_check():
    return {"status": "online", "moteur": "PaddleOCR PP-Structure FR"}

@app.post("/api/convertir")
async def convertir_document(file: UploadFile = File(...)):
    if not CLOUDINARY_CLOUD_NAME or not CLOUDINARY_UPLOAD_PRESET:
        raise HTTPException(status_code=500, detail="Variables Cloudinary manquantes sur Render.")

    horodatage = int(time.time())
    dossier_temp = f"/tmp/ocr_{horodatage}"
    os.makedirs(dossier_temp, exist_ok=True)

    try:
        chemin_entree = os.path.join(dossier_temp, file.filename)
        nom_sans_ext = os.path.splitext(file.filename)[0]

        with open(chemin_entree, "wb") as buffer:
            buffer.write(await file.read())

        liste_images = []
        if chemin_entree.lower().endswith(".pdf"):
            doc_pdf = fitz.open(chemin_entree)
            for idx, page in enumerate(doc_pdf):
                pix = page.get_pixmap(dpi=200)
                img_path = os.path.join(dossier_temp, f"page_{idx + 1}.png")
                pix.save(img_path)
                liste_images.append(img_path)
            doc_pdf.close()
            chemin_pdf_final = chemin_entree
        else:
            liste_images.append(chemin_entree)
            chemin_pdf_final = os.path.join(dossier_temp, f"{nom_sans_ext}.pdf")
            img_doc = fitz.open(chemin_entree)
            with open(chemin_pdf_final, "wb") as f:
                f.write(img_doc.convert_to_pdf())
            img_doc.close()

        doc_maitre = Document()
        for idx, img_path in enumerate(liste_images):
            img = cv2.imread(img_path)
            h, w, _ = img.shape
            resultat = moteur_ocr(img)
            blocs = sorted_layout_boxes(resultat, w)
            nom_part = f"part_{idx + 1}"
            convert_info_docx(img, blocs, save_folder=dossier_temp, img_name=nom_part)
            sous_doc = Document(os.path.join(dossier_temp, f"{nom_part}.docx"))
            for el in sous_doc.element.body:
                doc_maitre.element.body.append(el)

        chemin_docx = os.path.join(dossier_temp, f"{nom_sans_ext}_editable.docx")
        doc_maitre.save(chemin_docx)

        with open(chemin_pdf_final, "rb") as f_pdf:
            url_pdf = uploader_cloudinary(f_pdf.read(), f"{horodatage}_{nom_sans_ext}.pdf", "application/pdf")

        compteur = [0]
        def gerer_image(image):
            compteur[0] += 1
            with image.open() as img_stream:
                url_img = uploader_cloudinary(img_stream.read(), f"{horodatage}_img_{compteur[0]}.png", "image/png")
                return {"src": url_img, "style": "max-width:100%; height:auto; display:block; margin:12px auto;"}

        with open(chemin_docx, "rb") as f_docx:
            corps_html = mammoth.convert_to_html(f_docx, convert_image=mammoth.images.img_element(gerer_image)).value

        gabarit_html = f"""<!DOCTYPE html>
<html lang="fr">
<head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1.0">
<style>
  body {{ font-family: Arial, sans-serif; margin: 0; padding: 16px; background-color: #f4f6f9; }}
  .email-wrapper {{ max-width: 650px; margin: 0 auto; background: #ffffff; padding: 28px; border-radius: 6px; }}
  table {{ width: 100% !important; border-collapse: collapse; margin: 18px 0; }}
  th, td {{ border: 1px solid #cccccc; padding: 10px; text-align: left; font-size: 14px; }}
  .download-section {{ text-align: center; margin-top: 30px; padding-top: 20px; border-top: 1px solid #eeeeee; }}
  .download-btn {{ background-color: #0b5ed7; color: #ffffff !important; text-decoration: none; padding: 13px 26px; border-radius: 5px; font-weight: bold; display: inline-block; }}
</style></head>
<body>
  <div class="email-wrapper">
    {corps_html}
    <div class="download-section">
      <a href="{url_pdf}" class="download-btn" target="_blank">Telecharger le document PDF</a>
    </div>
  </div>
</body></html>"""

        html_final = transform(gabarit_html)
        with open(chemin_docx, "rb") as f_b64:
            docx_b64 = base64.b64encode(f_b64.read()).decode("utf-8")

        return {
            "statut": "succes",
            "nom_fichier": nom_sans_ext,
            "html_email": html_final,
            "docx_base64": docx_b64,
            "url_pdf": url_pdf
        }
    finally:
        shutil.rmtree(dossier_temp, ignore_errors=True)
