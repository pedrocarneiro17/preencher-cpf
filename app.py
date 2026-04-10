import io
import csv
import base64
import unicodedata
from flask import Flask, request, render_template, jsonify
import openpyxl
import xlrd

app = Flask(__name__)

# ── normalização ─────────────────────────────────────────────────────────────

def normalize(name):
    name = name.lower()
    name = unicodedata.normalize("NFD", name).encode("ascii", "ignore").decode("ascii")
    return "".join(c for c in name if c.isalpha())

def primeiro_ultimo(name_raw):
    tokens = [t for t in name_raw.split() if t]
    if len(tokens) >= 2:
        return normalize(tokens[0]) + normalize(tokens[-1])
    return normalize(name_raw)

def format_cpf(cpf_raw):
    digits = "".join(c for c in str(cpf_raw) if c.isdigit())
    digits = digits.zfill(11)
    return f"{digits[:3]}.{digits[3:6]}.{digits[6:9]}-{digits[9:11]}"

# ── detecção de tipo de arquivo pelos bytes ───────────────────────────────────

def detecta_tipo(data: bytes) -> str:
    """Retorna 'xlsx', 'xls' ou 'csv' com base nos bytes iniciais."""
    if data[:4] == b'PK\x03\x04':
        return 'xlsx'
    if data[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        return 'xls'
    return 'csv'

# ── leitura genérica → lista de linhas (cada linha = lista de strings) ────────

def le_arquivo(data: bytes):
    tipo = detecta_tipo(data)

    if tipo == 'xlsx':
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
        ws = wb.active
        linhas = []
        for row in ws.iter_rows(values_only=True):
            linhas.append([str(c) if c is not None else "" for c in row])
        return linhas, tipo

    if tipo == 'xls':
        wb = xlrd.open_workbook(file_contents=data)
        ws = wb.sheet_by_index(0)
        linhas = []
        for r in range(ws.nrows):
            linhas.append([str(ws.cell_value(r, c)) for c in range(ws.ncols)])
        return linhas, tipo

    # CSV — tenta encodings e delimitadores
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            texto = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        texto = data.decode("utf-8", errors="replace")

    sample = texto[:2000]
    delim = ";" if sample.count(";") > sample.count(",") else ","
    reader = csv.reader(io.StringIO(texto), delimiter=delim)
    linhas = [row for row in reader]
    return linhas, tipo

# ── detecção de colunas pelo cabeçalho ───────────────────────────────────────

def acha_coluna(header: list[str], *termos) -> int:
    """Retorna o índice da primeira coluna cujo header contenha algum dos termos."""
    for termo in termos:
        for i, h in enumerate(header):
            if termo in normalize(h):
                return i
    return -1

# ── matching ─────────────────────────────────────────────────────────────────

def busca_cpf(nome_norm, nome_raw, evo_map, evo_palavras, evo_map_pl, evo_nome_orig, evo_pl_orig):
    cpf = evo_map.get(nome_norm)
    if cpf:
        return cpf, "exato", evo_nome_orig.get(nome_norm, "")

    if len(nome_norm) >= 6:
        for nome_evo, (cpf_evo, _) in evo_palavras.items():
            if nome_norm in nome_evo or nome_evo in nome_norm:
                return cpf_evo, "similaridade", evo_nome_orig.get(nome_evo, "")

    pl = primeiro_ultimo(nome_raw)
    cpf = evo_map_pl.get(pl)
    if cpf:
        return cpf, "similaridade", evo_pl_orig.get(pl, "")

    return None, None, None

# ── rotas ─────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/processar", methods=["POST"])
def processar():
    evo_file     = request.files.get("evo")
    gympass_file = request.files.get("gympass")

    if not evo_file or not gympass_file:
        return jsonify({"erro": "Envie os dois arquivos."}), 400

    # ── EVO ──────────────────────────────────────────────────────────────────
    linhas_evo, tipo_evo = le_arquivo(evo_file.read())
    if not linhas_evo:
        return jsonify({"erro": "Arquivo EVO vazio."}), 400

    header_evo = linhas_evo[0]
    col_nome_evo = acha_coluna(header_evo, "nome")
    col_cpf_evo  = acha_coluna(header_evo, "cpf", "documento", "doc")

    if col_nome_evo == -1 or col_cpf_evo == -1:
        return jsonify({"erro": f"EVO: não encontrei colunas de nome/CPF. Cabeçalho detectado: {header_evo}"}), 400

    evo_map       = {}
    evo_palavras  = {}
    evo_map_pl    = {}
    evo_nome_orig = {}
    evo_pl_orig   = {}

    for row in linhas_evo[1:]:
        if max(col_nome_evo, col_cpf_evo) >= len(row):
            continue
        nome    = row[col_nome_evo].strip()
        cpf_raw = row[col_cpf_evo].strip()
        if not nome or not cpf_raw:
            continue
        cpf_fmt   = format_cpf(cpf_raw)
        nome_norm = normalize(nome)
        evo_map[nome_norm]      = cpf_fmt
        evo_palavras[nome_norm] = (cpf_fmt, None)
        evo_nome_orig[nome_norm] = nome
        pl = primeiro_ultimo(nome)
        if pl not in evo_map_pl:
            evo_map_pl[pl]  = cpf_fmt
            evo_pl_orig[pl] = nome

    # ── Gym Pass ─────────────────────────────────────────────────────────────
    gympass_data = gympass_file.read()
    linhas_gp, tipo_gp = le_arquivo(gympass_data)
    if not linhas_gp:
        return jsonify({"erro": "Arquivo Gym Pass vazio."}), 400

    header_gp    = linhas_gp[0]
    col_nome_gp  = acha_coluna(header_gp, "nome")
    col_cpf_gp   = acha_coluna(header_gp, "cpf", "cin", "documento", "doc")

    if col_nome_gp == -1 or col_cpf_gp == -1:
        return jsonify({"erro": f"Gym Pass: não encontrei colunas de nome/CPF. Cabeçalho detectado: {header_gp}"}), 400

    # Reconstrói o workbook para escrever os CPFs
    tipo_final = detecta_tipo(gympass_data)
    if tipo_final == 'xlsx':
        wb = openpyxl.load_workbook(io.BytesIO(gympass_data))
        ws = wb.active
        rows_ws = list(ws.iter_rows(min_row=2))
        def set_cpf(idx, val):
            rows_ws[idx][col_cpf_gp].value = val
    else:
        # XLS ou CSV → cria novo workbook openpyxl com os dados
        wb = openpyxl.Workbook()
        ws = wb.active
        for r_idx, row in enumerate(linhas_gp, 1):
            for c_idx, val in enumerate(row, 1):
                ws.cell(row=r_idx, column=c_idx, value=val)
        rows_ws = list(ws.iter_rows(min_row=2))
        def set_cpf(idx, val):
            rows_ws[idx][col_cpf_gp].value = val

    exatos        = []
    similaridade  = []
    nao_encontrados = []

    for i, row_data in enumerate(linhas_gp[1:]):
        if col_nome_gp >= len(row_data):
            continue
        nome_raw  = row_data[col_nome_gp].strip()
        if not nome_raw:
            continue
        nome_norm = normalize(nome_raw)
        cpf, metodo, nome_evo = busca_cpf(
            nome_norm, nome_raw,
            evo_map, evo_palavras, evo_map_pl,
            evo_nome_orig, evo_pl_orig
        )
        if cpf:
            set_cpf(i, cpf)
            if metodo == "exato":
                exatos.append({"nome": nome_raw, "cpf": cpf})
            else:
                similaridade.append({"nome_gym": nome_raw, "nome_evo": nome_evo, "cpf": cpf})
        else:
            nao_encontrados.append(nome_raw)

    output = io.BytesIO()
    wb.save(output)
    arquivo_b64 = base64.b64encode(output.getvalue()).decode()

    return jsonify({
        "arquivo":         arquivo_b64,
        "tipo_evo":        tipo_evo,
        "tipo_gp":         tipo_gp,
        "col_nome_evo":    header_evo[col_nome_evo],
        "col_cpf_evo":     header_evo[col_cpf_evo],
        "col_nome_gp":     header_gp[col_nome_gp],
        "col_cpf_gp":      header_gp[col_cpf_gp],
        "exatos":          exatos,
        "similaridade":    similaridade,
        "nao_encontrados": nao_encontrados,
    })


if __name__ == "__main__":
    app.run(debug=True, port=5000)
