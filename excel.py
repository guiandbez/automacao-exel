import openpyxl
import os

caminho = os.path.expanduser("~/OneDrive/Documentos/MeuArquivo.xlsx")

# ============================================================
#  FUNÇÕES DE INICIALIZAÇÃO
# ============================================================

def inicializar_planilha():
    if os.path.exists(caminho):
        wb = openpyxl.load_workbook(caminho)
    else:
        wb = openpyxl.Workbook()

    abas_padrao = {
        "Clientes":     ["Nome", "CPF/CNPJ", "Telefone", "Email", "Cidade"],
        "Funcionários": ["Nome", "CPF", "Cargo", "Salário", "Telefone"],
        "Produtos":     ["Nome", "Descrição", "Preço", "Quantidade"],
    }

    for nome_aba, cabecalho in abas_padrao.items():
        if nome_aba not in wb.sheetnames:
            if nome_aba == "Clientes" and "Sheet" in wb.sheetnames:
                ws = wb["Sheet"]
                ws.title = "Clientes"
            else:
                ws = wb.create_sheet(nome_aba)
            ws.append(cabecalho)

    wb.save(caminho)
    return wb


def salvar(wb):
    wb.save(caminho)


# ============================================================
#  CADASTRO
# ============================================================

def cadastrar_cliente():
    print("\n=== CADASTRO DE CLIENTE ===")
    nome   = input("Nome: ")
    cpf    = input("CPF/CNPJ: ")
    tel    = input("Telefone: ")
    email  = input("Email: ")
    cidade = input("Cidade: ")

    wb = openpyxl.load_workbook(caminho)
    ws = wb["Clientes"]
    ws.append([nome, cpf, tel, email, cidade])
    salvar(wb)
    print(f"\nCliente '{nome}' cadastrado com sucesso!")


def cadastrar_funcionario():
    print("\n=== CADASTRO DE FUNCIONÁRIO ===")
    nome    = input("Nome: ")
    cpf     = input("CPF: ")
    cargo   = input("Cargo: ")
    salario = input("Salário: ")
    tel     = input("Telefone: ")

    wb = openpyxl.load_workbook(caminho)
    ws = wb["Funcionários"]
    ws.append([nome, cpf, cargo, salario, tel])
    salvar(wb)
    print(f"\nFuncionário '{nome}' cadastrado com sucesso!")


def cadastrar_produto():
    print("\n=== CADASTRO DE PRODUTO/SERVIÇO ===")
    nome = input("Nome: ")
    desc = input("Descrição: ")
    preco = input("Preço: ")
    qtd  = input("Quantidade: ")

    wb = openpyxl.load_workbook(caminho)
    ws = wb["Produtos"]
    ws.append([nome, desc, preco, qtd])
    salvar(wb)
    print(f"\nProduto '{nome}' cadastrado com sucesso!")


# ============================================================
#  LISTAGEM
# ============================================================

def listar_registros(aba):
    wb = openpyxl.load_workbook(caminho)
    if aba not in wb.sheetnames:
        print(f"\nA aba '{aba}' não existe!")
        return False
    ws = wb[aba]
    if ws.max_row == 0:
        print(f"\nA aba '{aba}' está vazia!")
        return False

    print(f"\n=== {aba.upper()} ===")
    for idx, row in enumerate(ws.iter_rows(values_only=True)):
        linha = " | ".join(str(valor) if valor else "" for valor in row)
        if idx == 0:
            print(linha)
            print("-" * len(linha))
        else:
            print(f"[{idx}] {linha}")
    print()
    return True


def listar_todas_abas():
    wb = openpyxl.load_workbook(caminho)
    print("\n=== ABAS EXISTENTES ===")
    for idx, nome in enumerate(wb.sheetnames, start=1):
        ws = wb[nome]
        total = ws.max_row - 1 if ws.max_row > 0 else 0
        print(f"  {idx} - {nome} ({total} registros)")
    print()


# ============================================================
#  CRIAÇÃO E RENOMEAÇÃO DE ABAS
# ============================================================

def criar_nova_aba():
    print("\n=== CRIAR NOVA ABA ===")
    nome = input("Nome da nova aba: ").strip()

    if not nome:
        print("\nNome não pode estar vazio!")
        return

    wb = openpyxl.load_workbook(caminho)
    if nome in wb.sheetnames:
        print(f"\nA aba '{nome}' já existe!")
        return

    print("\nQuais colunas essa aba terá?")
    print("Digite os nomes separados por vírgula")
    print("Exemplo: Nome, Email, Telefone, Observação")
    colunas_input = input("Colunas: ")

    colunas = [c.strip() for c in colunas_input.split(",") if c.strip()]

    if not colunas:
        print("\nPrecisa ter pelo menos uma coluna!")
        return

    ws = wb.create_sheet(nome)
    ws.append(colunas)
    salvar(wb)
    print(f"\nAba '{nome}' criada com as colunas: {', '.join(colunas)}")


def renomear_aba():
    print("\n=== RENOMEAR ABA ===")
    wb = openpyxl.load_workbook(caminho)

    for idx, nome in enumerate(wb.sheetnames, start=1):
        print(f"  {idx} - {nome}")
    print()

    escolha = input("Número da aba para renomear: ").strip()

    try:
        posicao = int(escolha) - 1
        nome_antigo = wb.sheetnames[posicao]
    except (ValueError, IndexError):
        print("\nOpção inválida!")
        return

    nome_novo = input(f"Novo nome para '{nome_antigo}': ").strip()

    if not nome_novo:
        print("\nNome não pode estar vazio!")
        return

    if nome_novo in wb.sheetnames:
        print(f"\nJá existe uma aba chamada '{nome_novo}'!")
        return

    ws = wb[nome_antigo]
    ws.title = nome_novo
    salvar(wb)
    print(f"\nAba renomeada: '{nome_antigo}' → '{nome_novo}'")


def excluir_aba():
    print("\n=== EXCLUIR ABA ===")
    wb = openpyxl.load_workbook(caminho)

    for idx, nome in enumerate(wb.sheetnames, start=1):
        print(f"  {idx} - {nome}")
    print()

    escolha = input("Número da aba para excluir: ").strip()

    try:
        posicao = int(escolha) - 1
        nome_aba = wb.sheetnames[posicao]
    except (ValueError, IndexError):
        print("\nOpção inválida!")
        return

    if len(wb.sheetnames) == 1:
        print("\nNão é possível excluir a última aba!")
        return

    confirmar = input(f"\nTem certeza que deseja excluir '{nome_aba}'? (s/n): ").strip().lower()
    if confirmar == "s":
        wb.remove(wb[nome_aba])
        salvar(wb)
        print(f"\nAba '{nome_aba}' excluída!")
    else:
        print("\nOperação cancelada.")


# ============================================================
#  EDITAR CONTEÚDO
# ============================================================

def editar_registro():
    print("\n=== EDITAR REGISTRO ===")
    wb = openpyxl.load_workbook(caminho)

    for idx, nome in enumerate(wb.sheetnames, start=1):
        print(f"  {idx} - {nome}")
    print()

    escolha = input("Número da aba: ").strip()

    try:
        posicao = int(escolha) - 1
        nome_aba = wb.sheetnames[posicao]
    except (ValueError, IndexError):
        print("\nOpção inválida!")
        return

    ws = wb[nome_aba]

    # Mostra os registros
    print(f"\n=== {nome_aba.upper()} ===")
    colunas = []
    for row_idx, row in enumerate(ws.iter_rows(values_only=True)):
        if row_idx == 0:
            colunas = list(row)
            linha = " | ".join(str(v) if v else "" for v in row)
            print(linha)
            print("-" * len(linha))
        else:
            linha = " | ".join(str(v) if v else "" for v in row)
            print(f"[{row_idx}] {linha}")

    if ws.max_row <= 1:
        print("\nNenhum registro para editar!")
        return

    print()
    num_linha = input("Número do registro para editar: ").strip()

    try:
        num_linha = int(num_linha)
        if num_linha < 1 or num_linha >= ws.max_row:
            raise ValueError
    except ValueError:
        print("\nNúmero inválido!")
        return

    # Mostra as colunas disponíveis
    print("\nColunas disponíveis:")
    for idx, col in enumerate(colunas, start=1):
        valor_atual = ws.cell(row=num_linha + 1, column=idx).value
        print(f"  {idx} - {col}: {valor_atual}")

    print()
    num_coluna = input("Número da coluna para editar: ").strip()

    try:
        num_coluna = int(num_coluna)
        if num_coluna < 1 or num_coluna > len(colunas):
            raise ValueError
    except ValueError:
        print("\nNúmero inválido!")
        return

    valor_antigo = ws.cell(row=num_linha + 1, column=num_coluna).value
    print(f"\nValor atual de '{colunas[num_coluna - 1]}': {valor_antigo}")
    valor_novo = input("Novo valor: ")

    ws.cell(row=num_linha + 1, column=num_coluna, value=valor_novo)
    salvar(wb)
    print(f"\nRegistro atualizado com sucesso!")


def excluir_registro():
    print("\n=== EXCLUIR REGISTRO ===")
    wb = openpyxl.load_workbook(caminho)

    for idx, nome in enumerate(wb.sheetnames, start=1):
        print(f"  {idx} - {nome}")
    print()

    escolha = input("Número da aba: ").strip()

    try:
        posicao = int(escolha) - 1
        nome_aba = wb.sheetnames[posicao]
    except (ValueError, IndexError):
        print("\nOpção inválida!")
        return

    ws = wb[nome_aba]

    # Mostra os registros
    print(f"\n=== {nome_aba.upper()} ===")
    for row_idx, row in enumerate(ws.iter_rows(values_only=True)):
        if row_idx == 0:
            linha = " | ".join(str(v) if v else "" for v in row)
            print(linha)
            print("-" * len(linha))
        else:
            linha = " | ".join(str(v) if v else "" for v in row)
            print(f"[{row_idx}] {linha}")

    if ws.max_row <= 1:
        print("\nNenhum registro para excluir!")
        return

    print()
    num_linha = input("Número do registro para excluir: ").strip()

    try:
        num_linha = int(num_linha)
        if num_linha < 1 or num_linha >= ws.max_row:
            raise ValueError
    except ValueError:
        print("\nNúmero inválido!")
        return

    confirmar = input(f"\nConfirma exclusão do registro [{num_linha}]? (s/n): ").strip().lower()
    if confirmar == "s":
        ws.delete_rows(num_linha + 1)
        salvar(wb)
        print("\nRegistro excluído!")
    else:
        print("\nOperação cancelada.")


def editar_cabecalho():
    print("\n=== EDITAR CABEÇALHO DA ABA ===")
    wb = openpyxl.load_workbook(caminho)

    for idx, nome in enumerate(wb.sheetnames, start=1):
        print(f"  {idx} - {nome}")
    print()

    escolha = input("Número da aba: ").strip()

    try:
        posicao = int(escolha) - 1
        nome_aba = wb.sheetnames[posicao]
    except (ValueError, IndexError):
        print("\nOpção inválida!")
        return

    ws = wb[nome_aba]

    print(f"\nCabeçalho atual de '{nome_aba}':")
    colunas = []
    for idx, cell in enumerate(ws[1], start=1):
        colunas.append(cell.value)
        print(f"  {idx} - {cell.value}")

    print("\nO que deseja fazer?")
    print("  1 - Renomear uma coluna")
    print("  2 - Adicionar nova coluna")
    print("  3 - Remover uma coluna")
    print("  0 - Voltar")
    print()

    acao = input("Opção: ").strip()

    if acao == "1":
        num = input("Número da coluna para renomear: ").strip()
        try:
            num = int(num)
            antigo = ws.cell(row=1, column=num).value
            novo = input(f"Novo nome para '{antigo}': ").strip()
            ws.cell(row=1, column=num, value=novo)
            salvar(wb)
            print(f"\nColuna renomeada: '{antigo}' → '{novo}'")
        except (ValueError, IndexError):
            print("\nNúmero inválido!")

    elif acao == "2":
        nome_coluna = input("Nome da nova coluna: ").strip()
        nova_col = ws.max_column + 1
        ws.cell(row=1, column=nova_col, value=nome_coluna)
        salvar(wb)
        print(f"\nColuna '{nome_coluna}' adicionada!")

    elif acao == "3":
        num = input("Número da coluna para remover: ").strip()
        try:
            num = int(num)
            nome_col = ws.cell(row=1, column=num).value
            confirmar = input(f"Remove a coluna '{nome_col}' e todos os dados? (s/n): ").strip().lower()
            if confirmar == "s":
                ws.delete_cols(num)
                salvar(wb)
                print(f"\nColuna '{nome_col}' removida!")
        except (ValueError, IndexError):
            print("\nNúmero inválido!")


# ============================================================
#  MENU PRINCIPAL
# ============================================================

inicializar_planilha()

while True:
    print()
    print("=" * 50)
    print("          SISTEMA DE CADASTRO")
    print("=" * 50)
    print("  1  - Cadastrar cliente")
    print("  2  - Cadastrar funcionário")
    print("  3  - Cadastrar produto/serviço")
    print("-" * 50)
    print("  4  - Listar clientes")
    print("  5  - Listar funcionários")
    print("  6  - Listar produtos")
    print("  7  - Listar todas as abas")
    print("-" * 50)
    print("  8  - Editar registro")
    print("  9  - Excluir registro")
    print("-" * 50)
    print("  10 - Criar nova aba")
    print("  11 - Renomear aba")
    print("  12 - Editar cabeçalho da aba")
    print("  13 - Excluir aba")
    print("-" * 50)
    print("  14 - Abrir planilha no Excel")
    print("  0  - Sair")
    print("=" * 50)

    opcao = input("Escolha uma opção: ").strip()

    if   opcao == "1":  cadastrar_cliente()
    elif opcao == "2":  cadastrar_funcionario()
    elif opcao == "3":  cadastrar_produto()
    elif opcao == "4":  listar_registros("Clientes")
    elif opcao == "5":  listar_registros("Funcionários")
    elif opcao == "6":  listar_registros("Produtos")
    elif opcao == "7":  listar_todas_abas()
    elif opcao == "8":  editar_registro()
    elif opcao == "9":  excluir_registro()
    elif opcao == "10": criar_nova_aba()
    elif opcao == "11": renomear_aba()
    elif opcao == "12": editar_cabecalho()
    elif opcao == "13": excluir_aba()
    elif opcao == "14":
        os.startfile(caminho)
        print("\nAbrindo Excel...")
    elif opcao == "0":
        print("\nSaindo... Até mais!")
        break
    else:
        print("\nOpção inválida, tente novamente.")
