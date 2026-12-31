import os
import json
import uuid
import tempfile
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from google import genai
from google.genai import types
from docx import Document
from docx.shared import Pt, RGBColor
from premailer import transform
import cloudinary
import cloudinary.uploader
from deep_translator import GoogleTranslator

app = FastAPI(title="OCR Hybrid Cloud API - Gemini Flash")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

cloudinary.config(
    cloud_name=os.getenv("CLOUDINARY_CLOUD_NAME"),
    api_key=os.getenv("CLOUDINARY_API_KEY"),
    api_secret=os.getenv("CLOUDINARY_API_SECRET"),
    secure=True,
)

client = genai.Client(api_key=os.getenv("GEMINI_API_KEY"))

SYSTEM_PROMPT = """
Tu es un moteur OCR et d'extraction documentaire de haute precision.
Analyse l'integralite du document (toutes les pages du PDF ou l'image).
Extrais fidelement le titre principal, les sous-titres, les paragraphes et les tableaux.
Renvoie STRICTEMENT un objet JSON valide avec cette structure :
{
  "titre": "Titre du document",
  "blocs": [
    {"type": "heading", "contenu": "Titre de section"},
    {"type": "paragraph", "contenu": "Texte du paragraphe..."},
    {"type": "table", "lignes": [["Col 1", "Col 2"], ["Val 1", "Val 2"]]}
  ]
}
"""

def traduire_texte(texte: str, cible: str) -> str:
    if not cible or cible == "none" or not texte.strip():
        return texte
    try:
        return GoogleTranslator(source="auto", target=cible).translate(texte)
    except Exception:
        return texte

def generer_docx(data: dict, chemin_sortie: str, langue: str):
    doc = Document()
    titre = traduire_texte(data.get("titre", "Document Converti"), langue)
    h0 = doc.add_heading(titre, level=0)
    h0.runs[0].font.color.rgb = RGBColor(26, 54, 93)

    for bloc in data.get("blocs", []):
        b_type = bloc.get("type")
        if b_type == "heading":
            doc.add_heading(traduire_texte(bloc.get("contenu", ""), langue), level=2)
        elif b_type == "paragraph":
            p = doc.add_paragraph(traduire_texte(bloc.get("contenu", ""), langue))
            p.paragraph_format.space_after = Pt(8)
        elif b_type == "table":
            lignes = bloc.get("lignes", [])
            if lignes:
                nb_cols = max(len(r) for r in lignes)
                table = doc.add_table(rows=len(lignes), cols=nb_cols)
                table.style = "Table Grid"
                for i, row in enumerate(lignes):
                    for j in range(nb_cols):
                        val = row[j] if j < len(row) else ""
                        table.cell(i, j).text = traduire_texte(str(val), langue)
                doc.add_paragraph("")
    doc.save(chemin_sortie)

def generer_html_email(data: dict, pdf_url: str, docx_url: str, langue: str) -> str:
    titre = traduire_texte(data.get("titre", "Document Converti"), langue)
    corps_html = ""
    for bloc in data.get("blocs", []):
        b_type = bloc.get("type")
        if b_type == "heading":
            txt = traduire_texte(bloc.get("contenu", ""), langue)
            corps_html += f'<h2 style="color:#1a365d;font-size:18px;margin:20px 0 8px 0;border-bottom:1px solid #e2e8f0;padding-bottom:4px;">{txt}</h2>'
        elif b_type == "paragraph":
            txt = traduire_texte(bloc.get("contenu", ""), langue)
            corps_html += f'<p style="color:#2d3748;font-size:15px;line-height:1.6;margin:0 0 12px 0;">{txt}</p>'
        elif b_type == "table":
            lignes = bloc.get("lignes", [])
            if lignes:
                corps_html += '<table width="100%" cellpadding="8" cellspacing="0" border="1" style="border-collapse:collapse;border-color:#cbd5e0;margin:16px 0;font-size:14px;">'
                for idx, row in enumerate(lignes):
                    bg = "#edf2f7" if idx == 0 else "#ffffff"
                    fw = "bold" if idx == 0 else "normal"
                    corps_html += f'<tr style="background-color:{bg};font-weight:{fw};">'
                    for cell in row:
                        val = traduire_texte(str(cell), langue)
                        corps_html += f'<td style="border:1px solid #cbd5e0;padding:8px;color:#1a202c;">{val}</td>'
                    corps_html += "</tr>"
                corps_html += "</table>"

    raw_html = f"""<!DOCTYPE html>
<html lang="fr">
<head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0"></head>
<body style="margin:0;padding:0;background-color:#f4f6f9;font-family:Arial,Helvetica,sans-serif;">
  <table width="100%" cellpadding="0" cellspacing="0" style="background-color:#f4f6f9;padding:20px 10px;">
    <tr><td align="center">
      <table width="600" cellpadding="0" cellspacing="0" style="max-width:600px;width:100%;background-color:#ffffff;border-radius:8px;overflow:hidden;border:1px solid #e2e8f0;">
        <tr><td style="background-color:#1a365d;padding:24px;text-align:center;color:#ffffff;"><h1 style="margin:0;font-size:22px;">{titre}</h1></td></tr>
        <tr><td style="padding:24px;">{corps_html}
          <div style="margin-top:28px;padding-top:20px;border-top:1px solid #e2e8f0;text-align:center;">
            <a href="{pdf_url}" style="display:inline-block;background-color:#2b6cb0;color:#ffffff;text-decoration:none;padding:12px 20px;border-radius:6px;font-weight:bold;font-size:14px;margin:4px;">Telecharger PDF Original</a>
            <a href="{docx_url}" style="display:inline-block;background-color:#2f855a;color:#ffffff;text-decoration:none;padding:12px 20px;border-radius:6px;font-weight:bold;font-size:14px;margin:4px;">Telecharger Word (.docx)</a>
          </div>
        </td></tr>
        <tr><td style="background-color:#edf2f7;padding:14px;text-align:center;font-size:12px;color:#718096;">Document genere automatiquement - Version Email Responsive</td></tr>
      </table>
    </td></tr>
  </table>
</body>
</html>"""
    return transform(raw_html)

@app.get("/")
def health():
    return {"status": "online", "engine": "gemini-2.5-flash", "ram_mode": "light-512mb"}

@app.post("/convert")
async def convert_document(file: UploadFile = File(...), target_lang: str = Form("none")):
    uid = str(uuid.uuid4())[:8]
    ext = os.path.splitext(file.filename or "doc.pdf")[1].lower() or ".pdf"
    mime_type = file.content_type or ("application/pdf" if ext == ".pdf" else "image/jpeg")

    with tempfile.TemporaryDirectory() as tmpdir:
        input_path = os.path.join(tmpdir, f"source_{uid}{ext}")
        docx_path = os.path.join(tmpdir, f"resultat_{uid}.docx")
        content = await file.read()
        with open(input_path, "wb") as f:
            f.write(content)

        try:
            response = client.models.generate_content(
                model="gemini-2.5-flash",
                contents=[types.Part.from_bytes(data=content, mime_type=mime_type), SYSTEM_PROMPT],
                config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.1),
            )
            data = json.loads(response.text)
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Erreur OCR Gemini : {str(e)}")

        generer_docx(data, docx_path, target_lang)

        up_orig = cloudinary.uploader.upload(input_path, resource_type="auto", folder="ocr_hybrid/originals", public_id=f"orig_{uid}")
        up_docx = cloudinary.uploader.upload(docx_path, resource_type="raw", folder="ocr_hybrid/word", public_id=f"doc_{uid}.docx")

        pdf_url = up_orig.get("secure_url", "")
        docx_url = up_docx.get("secure_url", "")
        html_email = generer_html_email(data, pdf_url, docx_url, target_lang)

        return {
            "status": "success",
            "engine_used": "cloud-gemini",
            "title": data.get("titre", "Document"),
            "pdf_url": pdf_url,
            "docx_url": docx_url,
            "html_email": html_email,
        }
