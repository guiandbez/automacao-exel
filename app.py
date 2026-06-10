from flask import Flask, render_template, jsonify, request, send_file
import openpyxl
import os
import subprocess

app = Flask(__name__)
CAMINHO = os.path.expanduser("~/OneDrive/Documentos/MeuArquivo.xlsx")


def get_workbook():
    if os.path.exists(CAMINHO):
        return openpyxl.load_workbook(CAMINHO)
    wb = openpyxl.Workbook()
    wb.active.title = "Clientes"
    wb["Clientes"].append(["Nome", "CPF/CNPJ", "Telefone", "Email", "Cidade"])
    wb.save(CAMINHO)
    return wb


def salvar(wb):
    wb.save(CAMINHO)


# ==============================================================
#  PÁGINA
# ==============================================================

@app.route("/")
def index():
    return render_template("index.html")


# ==============================================================
#  ABRIR / BAIXAR EXCEL
# ==============================================================

@app.route("/api/open-excel")
def abrir_excel():
    if not os.path.exists(CAMINHO):
        return jsonify({"error": "Arquivo não encontrado"}), 404
    try:
        os.startfile(CAMINHO)
        return jsonify({"success": True, "msg": "Excel aberto!"})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/download-excel")
def download_excel():
    if not os.path.exists(CAMINHO):
        return jsonify({"error": "Arquivo não encontrado"}), 404
    return send_file(CAMINHO, as_attachment=True, download_name="MeuArquivo.xlsx")


# ==============================================================
#  VALIDAÇÃO DE CAMPO
# ==============================================================

TIPOS_VALIDACAO = {
    "cpf": {
        "label": "CPF/CNPJ",
        "regex": r"^\d{3}\.?\d{3}\.?\d{3}-?\d{2}$|^\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2}$",
        "msg": "CPF: 000.000.000-00 ou CNPJ: 00.000.000/0000-00",
        "max": 18,
        "placeholder": "000.000.000-00",
    },
    "email": {
        "label": "Email",
        "regex": r"^[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+$",
        "msg": "Exemplo: nome@email.com",
        "max": 100,
        "placeholder": "nome@email.com",
    },
    "telefone": {
        "label": "Telefone",
        "regex": r"^$$?\d{2}$$?\s?\d{4,5}-?\d{4}$",
        "msg": "Exemplo: (11) 99999-9999",
        "max": 16,
        "placeholder": "(00) 00000-0000",
    },
    "preco": {
        "label": "Preço",
        "regex": r"^\d+([,.]?\d{1,2})?$",
        "msg": "Exemplo: 150.00",
        "max": 12,
        "placeholder": "0.00",
    },
    "numero": {
        "label": "Número",
        "regex": r"^\d+$",
        "msg": "Apenas números inteiros",
        "max": 10,
        "placeholder": "0",
    },
    "nome": {
        "label": "Nome",
        "regex": r"^.+$",
        "msg": "Campo obrigatório",
        "max": 100,
        "placeholder": "Nome completo",
    },
    "obrigatorio": {
        "label": "Campo",
        "regex": r"^.+$",
        "msg": "Campo obrigatório",
        "max": 200,
        "placeholder": "",
    },
    "opcional": {
        "label": "Campo",
        "regex": r"^.*$",
        "msg": "",
        "max": 200,
        "placeholder": "",
    },
}

# Mapeamento de colunas para tipo de validação
MAPEAMENTO_COLUNAS = {
    "nome": "nome",
    "nome completo": "nome",
    "razão social": "nome",
    "razao social": "nome",
    "cpf": "cpf",
    "cpf/cnpj": "cpf",
    "cnpj": "cpf",
    "email": "email",
    "e-mail": "email",
    "telefone": "telefone",
    "celular": "telefone",
    "whatsapp": "telefone",
    "fone": "telefone",
    "preço": "preco",
    "preco": "preco",
    "valor": "preco",
    "salário": "preco",
    "salario": "preco",
    "quantidade": "numero",
    "qtd": "numero",
    "qtde": "numero",
    "cidade": "obrigatorio",
    "cargo": "obrigatorio",
    "descrição": "opcional",
    "descricao": "opcional",
    "observação": "opcional",
    "observacao": "opcional",
}


def detectar_tipo(coluna_nome):
    nome_lower = coluna_nome.strip().lower()
    return MAPEAMENTO_COLUNAS.get(nome_lower, "obrigatorio")


@app.route("/api/sheets/<nome>/validation")
def obter_validacao(nome):
    wb = get_workbook()
    if nome not in wb.sheetnames:
        return jsonify({"error": "Aba não encontrada"}), 404

    ws = wb[nome]
    cabecalhos = [str(c.value) if c.value else "" for c in ws[1]]
    validacoes = []

    for col in cabecalhos:
        tipo = detectar_tipo(col)
        info = TIPOS_VALIDACAO[tipo].copy()
        info["tipo"] = tipo
        info["coluna"] = col
        validacoes.append(info)

    return jsonify(validacoes)


@app.route("/api/validate", methods=["POST"])
def validar_campo():
    dados = request.json
    valor = dados.get("value", "")
    coluna = dados.get("column", "")

    tipo = detectar_tipo(coluna)
    regra = TIPOS_VALIDACAO[tipo]

    import re

    if not valor.strip() and tipo != "opcional":
        return jsonify({"valid": False, "msg": f"{regra['label']} é obrigatório"})

    if valor.strip() and not re.match(regra["regex"], valor):
        return jsonify({"valid": False, "msg": regra["msg"]})

    if len(valor) > regra["max"]:
        return jsonify({"valid": False, "msg": f"Máximo de {regra['max']} caracteres"})

    return jsonify({"valid": True})


# ==============================================================
#  ABAS
# ==============================================================

@app.route("/api/sheets")
def listar_abas():
    wb = get_workbook()
    resultado = []
    for nome in wb.sheetnames:
        ws = wb[nome]
        resultado.append({"name": nome, "records": max(0, ws.max_row - 1)})
    return jsonify(resultado)


@app.route("/api/sheets", methods=["POST"])
def criar_aba():
    dados = request.json
    nome = dados.get("name", "").strip()
    colunas = dados.get("columns", [])

    if not nome:
        return jsonify({"error": "Nome é obrigatório"}), 400
    if not colunas:
        return jsonify({"error": "Precisa ter pelo menos uma coluna"}), 400

    wb = get_workbook()
    if nome in wb.sheetnames:
        return jsonify({"error": f"Aba '{nome}' já existe"}), 400

    ws = wb.create_sheet(nome)
    ws.append(colunas)
    salvar(wb)
    return jsonify({"success": True, "name": nome})


@app.route("/api/sheets/<nome>")
def obter_aba(nome):
    wb = get_workbook()
    if nome not in wb.sheetnames:
        return jsonify({"error": "Aba não encontrada"}), 404

    ws = wb[nome]
    cabecalhos = []
    linhas = []

    for idx, row in enumerate(ws.iter_rows(values_only=True)):
        if idx == 0:
            cabecalhos = [str(v) if v is not None else "" for v in row]
        else:
            linhas.append([str(v) if v is not None else "" for v in row])

    return jsonify({"name": nome, "headers": cabecalhos, "rows": linhas})


@app.route("/api/sheets/<nome>", methods=["PATCH"])
def renomear_aba(nome):
    wb = get_workbook()
    if nome not in wb.sheetnames:
        return jsonify({"error": "Aba não encontrada"}), 404

    novo_nome = request.json.get("new_name", "").strip()
    if not novo_nome:
        return jsonify({"error": "Novo nome é obrigatório"}), 400
    if novo_nome in wb.sheetnames:
        return jsonify({"error": f"Aba '{novo_nome}' já existe"}), 400

    wb[nome].title = novo_nome
    salvar(wb)
    return jsonify({"success": True, "old_name": nome, "new_name": novo_nome})


@app.route("/api/sheets/<nome>", methods=["DELETE"])
def excluir_aba(nome):
    wb = get_workbook()
    if nome not in wb.sheetnames:
        return jsonify({"error": "Aba não encontrada"}), 404
    if len(wb.sheetnames) == 1:
        return jsonify({"error": "Não é possível excluir a última aba"}), 400

    wb.remove(wb[nome])
    salvar(wb)
    return jsonify({"success": True})


# ==============================================================
#  LINHAS
# ==============================================================

@app.route("/api/sheets/<nome>/rows", methods=["POST"])
def adicionar_linha(nome):
    wb = get_workbook()
    if nome not in wb.sheetnames:
        return jsonify({"error": "Aba não encontrada"}), 404

    valores = request.json.get("values", [])
    ws = wb[nome]
    ws.append(valores)
    salvar(wb)
    return jsonify({"success": True})


@app.route("/api/sheets/<nome>/rows/<int:idx>", methods=["PUT"])
def editar_linha(nome, idx):
    wb = get_workbook()
    if nome not in wb.sheetnames:
        return jsonify({"error": "Aba não encontrada"}), 404

    ws = wb[nome]
    linha = idx + 2

    if linha < 2 or linha > ws.max_row:
        return jsonify({"error": "Registro não encontrado"}), 404

    valores = request.json.get("values", [])
    for col, valor in enumerate(valores, start=1):
        ws.cell(row=linha, column=col, value=valor)

    salvar(wb)
    return jsonify({"success": True})


@app.route("/api/sheets/<nome>/rows/<int:idx>", methods=["DELETE"])
def excluir_linha(nome, idx):
    wb = get_workbook()
    if nome not in wb.sheetnames:
        return jsonify({"error": "Aba não encontrada"}), 404

    ws = wb[nome]
    linha = idx + 2

    if linha < 2 or linha > ws.max_row:
        return jsonify({"error": "Registro não encontrado"}), 404

    ws.delete_rows(linha)
    salvar(wb)
    return jsonify({"success": True})


# ==============================================================
#  COLUNAS
# ==============================================================

@app.route("/api/sheets/<nome>/columns", methods=["POST"])
def adicionar_coluna(nome):
    wb = get_workbook()
    if nome not in wb.sheetnames:
        return jsonify({"error": "Aba não encontrada"}), 404

    nome_coluna = request.json.get("name", "").strip()
    if not nome_coluna:
        return jsonify({"error": "Nome da coluna é obrigatório"}), 400

    ws = wb[nome]
    nova_col = ws.max_column + 1
    ws.cell(row=1, column=nova_col, value=nome_coluna)
    salvar(wb)
    return jsonify({"success": True})


@app.route("/api/sheets/<nome>/columns/<int:idx>", methods=["PATCH"])
def renomear_coluna(nome, idx):
    wb = get_workbook()
    if nome not in wb.sheetnames:
        return jsonify({"error": "Aba não encontrada"}), 404

    novo_nome = request.json.get("name", "").strip()
    if not novo_nome:
        return jsonify({"error": "Nome é obrigatório"}), 400

    ws = wb[nome]
    col = idx + 1

    if col < 1 or col > ws.max_column:
        return jsonify({"error": "Coluna não encontrada"}), 404

    ws.cell(row=1, column=col, value=novo_nome)
    salvar(wb)
    return jsonify({"success": True})


@app.route("/api/sheets/<nome>/columns/<int:idx>", methods=["DELETE"])
def excluir_coluna(nome, idx):
    wb = get_workbook()
    if nome not in wb.sheetnames:
        return jsonify({"error": "Aba não encontrada"}), 404

    ws = wb[nome]
    col = idx + 1

    if col < 1 or col > ws.max_column:
        return jsonify({"error": "Coluna não encontrada"}), 404

    if ws.max_column == 1:
        return jsonify({"error": "Não é possível remover a última coluna"}), 400

    ws.delete_cols(col)
    salvar(wb)
    return jsonify({"success": True})


# ==============================================================
#  INICIAR
# ==============================================================

if __name__ == "__main__":
    app.run(debug=True, port=5000)
