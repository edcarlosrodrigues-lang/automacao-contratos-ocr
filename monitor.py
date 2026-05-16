import os, time, shutil, fitz, pytesseract, datetime, re
from PIL import Image
import openpyxl

pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

BASE = r"C:\CONTRATOS"
ENTRADA = os.path.join(BASE, "Entrada")
PROCESSADOS = os.path.join(BASE, "Processados")
PRONTOS = os.path.join(BASE, "Prontos")
EXCEL = os.path.join(BASE, "controle_contratos.xlsx")

for p in [ENTRADA, PROCESSADOS, PRONTOS]:
    os.makedirs(p, exist_ok=True)

def extrair(texto, arquivo):
    txt = texto.upper()
    idc = re.search(r'(S0\d+)', arquivo)
    idc = idc.group(1) if idc else ""
    cnpj = ""
    for rgx in [r'DOCUMENTO:\s*([\d\./-]+)', r'CNPJ[:\s]*([\d\./-]+)', r'(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})']:
        m = re.search(rgx, txt)
        if m: cnpj = m.group(1).strip(); break
    razao = ""
    for rgx in [r'CLIENTE:\s*([^\n]+)', r'À\s+([^\n]+)', r'RAZ[AÃ]O SOCIAL[:\s-]+([^\n]+)']:
        m = re.search(rgx, txt)
        if m: razao = m.group(1).strip().title(); break
    return idc, razao, cnpj

def excel_vertical(nome, idc, razao, cnpj, pags):
    now = datetime.datetime.now()
    if not os.path.exists(EXCEL):
        wb = openpyxl.Workbook(); wb.active.title="Contratos"; wb.save(EXCEL)
    wb = openpyxl.load_workbook(EXCEL); ws = wb.active
    if ws.max_row > 1: ws.append([]); ws.append([])
    for k,v in [("Data",now.strftime("%d/%m/%Y")),("Hora",now.strftime("%H:%M:%S")),("Nome_Contrato",nome),("ID",idc),("Razao_Social",razao),("CNPJ",cnpj),("Paginas",pags),("Status","OK")]:
        ws.append([k,v])
    ws.column_dimensions['A'].width=18; ws.column_dimensions['B'].width=50; wb.save(EXCEL)

def processar(pdf):
    nome = os.path.basename(pdf); base = os.path.splitext(nome)[0]
    print(f"\n[PROCESSANDO] {nome}")
    doc = fitz.open(pdf); saida = fitz.open(); texto_total=""
    for pg in doc:
        pix = pg.get_pixmap(dpi=300); img = Image.frombytes("RGB",[pix.width,pix.height],pix.samples)
        if img.width>img.height: img=img.rotate(90,expand=True)
        texto_total += "\n"+pytesseract.image_to_string(img,lang='por')
        saida.insert_pdf(fitz.open("pdf",pytesseract.image_to_pdf_or_hocr(img,lang='por',extension='pdf')))
    out = os.path.join(PRONTOS,f"{base}_VERTICAL.pdf"); saida.save(out); saida.close(); doc.close()
    idc,razao,cnpj = extrair(texto_total,nome); excel_vertical(base,idc,razao,cnpj,len(saida))
    shutil.move(pdf,os.path.join(PROCESSADOS,nome)); print(f"✓ {razao} | {cnpj}")

def monitorar():
    print("ROBO v6.6.2"); 
    while True:
        for f in os.listdir(ENTRADA):
            if f.lower().endswith('.pdf'): processar(os.path.join(ENTRADA,f))
        time.sleep(2)

if __name__ == "__main__": monitorar()
