# app.py
import os
import re
import unicodedata
from flask import Flask, render_template, request, send_file
from werkzeug.utils import secure_filename
from pdfminer.high_level import extract_text
from openpyxl import load_workbook
from openpyxl.styles import Font
from flask import Flask, render_template, request, send_file
import os
from pathlib import Path

app = Flask(__name__)
UPLOAD_FOLDER = Path("uploads")
UPLOAD_FOLDER.mkdir(exist_ok=True)

# Pastas dos scripts
SCRIPT_FOLDER = Path("script")

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        aba = request.form.get("function")  # "pmf" ou "outras"
        pdf_file = request.files.get("pdf_file")
        banco_file = request.files.get("banco_file")
        modelo_file = request.files.get("modelo_file")

        if not all([pdf_file, banco_file, modelo_file]):
            return "Todos os arquivos devem ser enviados!", 400

        # Salvar arquivos temporariamente
        pdf_path = UPLOAD_FOLDER / pdf_file.filename
        banco_path = UPLOAD_FOLDER / banco_file.filename
        modelo_path = UPLOAD_FOLDER / modelo_file.filename
        pdf_file.save(pdf_path)
        banco_file.save(banco_path)
        modelo_file.save(modelo_path)

        # Seleciona o script conforme a aba
        if aba == "pmf":
            script_path = SCRIPT_FOLDER / "pmf_script.py"
        else:
            script_path = SCRIPT_FOLDER / "outras_script.py"

        # Executa o script como módulo, passando os arquivos
        # Cada script deve ter uma função `processar(pdf_path, banco_path, modelo_path)`
        import importlib.util
        spec = importlib.util.spec_from_file_location("modulo_script", script_path)
        modulo = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(modulo)

        resultado_path = modulo.processar(str(pdf_path), str(banco_path), str(modelo_path))

        return send_file(resultado_path, as_attachment=True)

    return render_template("index.html")


UPLOAD_FOLDER = "uploads"
RESULT_FOLDER = "results"
ALLOWED_EXTENSIONS = {"pdf", "xlsx"}

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['RESULT_FOLDER'] = RESULT_FOLDER

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(RESULT_FOLDER, exist_ok=True)

DATAS_COLUNAS = ["G", "I", "K", "M", "O", "S", "U", "W"]
INTERVALOS = [
    (12, 36),
    (47, 74),
    (85, 112),
    (123, 150),
    (161, 188),
    (199, 226),
]

def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS

def processar_planilha(pdf_path, banco_path, modelo_path, resultado_path):
    texto = extract_text(pdf_path)

    # Ler banco de dados
    wb_banco = load_workbook(banco_path, data_only=True)
    banco_mf = {}
    for ws in wb_banco.worksheets:
        for row in ws.iter_rows(min_row=12, max_row=ws.max_row, min_col=6, max_col=6):
            mf = row[0].value
            if mf:
                nome_completo = ws.cell(row=row[0].row, column=4).value
                banco_mf[str(mf).strip()] = nome_completo

    # Regex
    regex_militar = re.compile(r"°\s*(.*?)\s+RG.*?MF\s+([\d/]+)\s+([A-ZÀ-ÚÇ\. ]+)", re.UNICODE)
    regex_data = re.compile(r"Data/hora:\s*(\d{2}/\d{2})/\d{4}")

    militares = []
    datas = regex_data.findall(texto)
    bloco_idx = 0

    for match in regex_militar.finditer(texto):
        posto = match.group(1).strip()
        mf = match.group(2).strip()
        nome_guerra = unicodedata.normalize('NFC', match.group(3).strip())
        data = datas[min(bloco_idx, len(datas)-1)] if datas else ""
        nome_completo = banco_mf.get(mf, "")
        militares.append((posto, nome_completo, nome_guerra, mf, data))
        if len(militares) % 2 == 0:
            bloco_idx += 1

    # Preencher planilha
    wb_modelo = load_workbook(modelo_path)
    ws_modelo = wb_modelo.active
    calibri_font = Font(name="Calibri")

    mf_linhas = {}
    for inicio, fim in INTERVALOS:
        for r in range(inicio, fim + 1):
            mf_cell = ws_modelo[f"F{r}"].value
            if mf_cell:
                if mf_cell in mf_linhas:
                    mf_linhas[mf_cell].append(r)
                else:
                    mf_linhas[mf_cell] = [r]

    def primeira_coluna_vazia(row):
        for col in DATAS_COLUNAS:
            if ws_modelo[f"{col}{row}"].value is None:
                return col
        return None

    def proxima_linha_disponivel(inicio, fim):
        for r in range(inicio, fim + 1):
            if ws_modelo[f"C{r}"].value is None:
                return r
        return None

    for posto, nome_completo, nome_guerra, mf, data in militares:
        linhas_existentes = mf_linhas.get(mf, [])
        adicionou = False

        for linha in linhas_existentes:
            col_vazia = primeira_coluna_vazia(linha)
            if col_vazia:
                ws_modelo[f"{col_vazia}{linha}"].value = data
                adicionou = True
                break

        if not adicionou:
            for inicio, fim in INTERVALOS:
                nova_linha = proxima_linha_disponivel(inicio, fim)
                if nova_linha:
                    ws_modelo[f"C{nova_linha}"] = posto
                    ws_modelo[f"D{nova_linha}"] = nome_completo
                    ws_modelo[f"E{nova_linha}"] = nome_guerra
                    ws_modelo[f"F{nova_linha}"] = mf
                    ws_modelo[f"G{nova_linha}"] = data
                    ws_modelo[f"D{nova_linha}"].font = calibri_font
                    ws_modelo[f"E{nova_linha}"].font = calibri_font
                    ws_modelo[f"F{nova_linha}"].font = calibri_font
                    if mf in mf_linhas:
                        mf_linhas[mf].append(nova_linha)
                    else:
                        mf_linhas[mf] = [nova_linha]
                    adicionou = True
                    break

    wb_modelo.save(resultado_path)
    return resultado_path

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        pdf_file = request.files.get("pdf_file")
        banco_file = request.files.get("banco_file")
        modelo_file = request.files.get("modelo_file")

        if not (pdf_file and banco_file and modelo_file):
            return "Todos os arquivos devem ser enviados!"

        pdf_path = os.path.join(UPLOAD_FOLDER, secure_filename(pdf_file.filename))
        banco_path = os.path.join(UPLOAD_FOLDER, secure_filename(banco_file.filename))
        modelo_path = os.path.join(UPLOAD_FOLDER, secure_filename(modelo_file.filename))
        resultado_path = os.path.join(RESULT_FOLDER, "Planilha_Final.xlsx")

        pdf_file.save(pdf_path)
        banco_file.save(banco_path)
        modelo_file.save(modelo_path)

        processar_planilha(pdf_path, banco_path, modelo_path, resultado_path)

        return send_file(resultado_path, as_attachment=True)

    return render_template("index.html")

if __name__ == "__main__":
    app.run(debug=True)
