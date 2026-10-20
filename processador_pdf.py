import re
import os
import threading
from pathlib import Path
from datetime import date, datetime
from typing import Optional

import pikepdf
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# Padrão de texto para localizar o nome
PADRAO_NOME = re.compile(r"Nome:\s*(.+?)\s*Setor/opera[cç][aã]o:", re.IGNORECASE)


def extrair_nome(texto: str) -> str:
    """Procura o nome da pessoa no texto extraído do PDF."""
    if not texto:
        return "NÃO ENCONTRADO"
    m = PADRAO_NOME.search(texto)
    if m:
        return m.group(1).strip()
    return "NÃO ENCONTRADO"


def extrair_equipamentos(caminho_pdf: Path) -> str:
    """
    Extrai os itens das tabelas (Quantidade | Marca | Modelo | Obs.:).
    Formata cada linha como 'Qtd / Marca / Modelo / Obs' e une por quebra de linha.
    Filtra cabeçalhos, rodapés e tabelas de devolução/defeitos/preços.
    """
    linhas_formatadas = []

    # Termos que indicam o fim definitivo da lista de equipamentos
    TERMOS_PARADA = [
        "devolução",
        "atestamos que os bens",
        "tabela de identificação de danos",
        "valor por unidade",
        "assinatura:"
    ]

    # Termos de cabeçalho, rodapé e outras tabelas que devem ser ignorados
    TERMOS_IGNORAR = [
        "formulários",
        "termo de responsabilidade",
        "página:",
        "rev.",
        "análise",
        "apresentando defeitos",
        "falta de peças",
        "quantidade"
    ]

    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            em_tabela_equipamentos = False

            for pagina in pdf.pages:
                tables = pagina.extract_tables()
                for table in tables:
                    if not table:
                        continue

                    for row in table:
                        # Limpa células: remove Nulos, quebras de linha internas e espaços duplos
                        celulas_limpas = [
                            " ".join((celula or "").split())
                            for celula in row
                        ]

                        # Ignora linhas totalmente vazias
                        if not any(celulas_limpas):
                            continue

                        texto_linha = " ".join(celulas_limpas).lower()

                        # Identifica o início da tabela de equipamentos
                        if "quantidade" in texto_linha and "marca" in texto_linha:
                            em_tabela_equipamentos = True
                            continue  # Pula a linha do cabeçalho

                        # Se encontrar algum termo de parada/fim, desativa a captura
                        if any(termo in texto_linha for termo in TERMOS_PARADA):
                            em_tabela_equipamentos = False
                            continue

                        # Se estiver dentro da tabela de equipamentos
                        if em_tabela_equipamentos:
                            # Ignora se for cabeçalho, rodapé ou tabela de defeitos
                            if any(termo in texto_linha for termo in TERMOS_IGNORAR):
                                continue

                            # Obtém a primeira célula preenchida
                            primeira_celula = celulas_limpas[0].strip() if celulas_limpas else ""

                            # Valida se a linha realmente começa com um número (quantidade: "01", "1", etc.)
                            if re.match(r"^\d+", primeira_celula):
                                # Remove células vazias do final
                                while celulas_limpas and not celulas_limpas[-1]:
                                    celulas_limpas.pop()

                                if celulas_limpas:
                                    linha_str = " / ".join(celulas_limpas)
                                    linhas_formatadas.append(linha_str)

    except Exception as e:
        print(f"Erro ao extrair equipamentos de {caminho_pdf.name}: {e}")

    return "\n".join(linhas_formatadas)


def identificar_posicao_devolucao(caminho_pdf: Path):
    """Localiza a palavra 'Devolução' e calcula a coordenada Y."""
    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            for idx, pagina in enumerate(pdf.pages, start=1):
                words = pagina.extract_words()
                for w in words:
                    if re.search(r"\bDevolução\b", w["text"]):
                        altura = float(pagina.height)
                        top = float(w["top"])
                        y_devolucao_pdf = altura - top
                        return idx, y_devolucao_pdf
    except Exception:
        pass
    return None, None


def formatar_data_pdf(data_bruta: str) -> str:
    """Converte a data interna do PDF para o formato legível."""
    if not data_bruta.startswith("D:"):
        return data_bruta
    try:
        parte = data_bruta[2:16]
        dt = datetime.strptime(parte, "%Y%m%d%H%M%S")
        return dt.strftime("%d/%m/%Y %H:%M:%S")
    except Exception:
        return data_bruta


def verificar_assinatura(caminho_pdf: Path, pag_dev: int, y_dev_pdf: float):
    """Verifica se há assinaturas e as divide entre Empréstimo e Devolução."""
    try:
        pdf = pikepdf.open(caminho_pdf)
    except Exception as e:
        return "", "", f"Erro ao abrir PDF: {e}"

    assinaturas_emprestimo = []
    assinaturas_devolucao = []
    detalhes = []

    for i, page in enumerate(pdf.pages, start=1):
        annots = page.get("/Annots", [])
        for a in annots:
            if a.get("/FT") == "/Sig":
                valor = a.get("/V")
                nome_campo = str(a.get("/T", ""))
                if valor is not None:
                    nome_assinante = str(valor.get("/Name", ""))
                    data_bruta = str(valor.get("/M", ""))
                    data_fmt = formatar_data_pdf(data_bruta)

                    info_str = f"{data_fmt} ({nome_assinante})" if nome_assinante else data_fmt
                    detalhes.append(f"Pág {i} [campo={nome_campo}, data={data_fmt}]")

                    eh_devolucao = False
                    if pag_dev is not None:
                        if i > pag_dev:
                            eh_devolucao = True
                        elif i == pag_dev and y_dev_pdf is not None:
                            rect = a.get("/Rect", [0, 0, 0, 0])
                            sig_y = (float(rect[1]) + float(rect[3])) / 2.0
                            if sig_y < y_dev_pdf:
                                eh_devolucao = True

                    if eh_devolucao:
                        assinaturas_devolucao.append(info_str)
                    else:
                        assinaturas_emprestimo.append(info_str)

    str_emprestimo = "; ".join(assinaturas_emprestimo)
    str_devolucao = "; ".join(assinaturas_devolucao)
    str_detalhes = "; ".join(detalhes) if detalhes else "Nenhum campo de assinatura preenchido"

    return str_emprestimo, str_devolucao, str_detalhes


def extrair_texto_completo(caminho_pdf: Path) -> str:
    """Extrai todo o texto do PDF."""
    partes = []
    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            for pagina in pdf.pages:
                t = pagina.extract_text()
                if t:
                    partes.append(t)
    except Exception:
        pass
    return "\n".join(partes)


def processar_pdf(caminho_pdf: Path) -> dict:
    """Orquestra o processamento de um único PDF."""
    texto = extrair_texto_completo(caminho_pdf)
    nome = extrair_nome(texto)
    equipamentos = extrair_equipamentos(caminho_pdf)
    
    pag_dev, y_dev_pdf = identificar_posicao_devolucao(caminho_pdf)
    empr_dt, dev_dt, detalhes = verificar_assinatura(caminho_pdf, pag_dev, y_dev_pdf)

    return {
        "arquivo": caminho_pdf.name,
        "caminho": str(caminho_pdf),
        "nome": nome,
        "equipamentos": equipamentos,
        "emprestimo": empr_dt,
        "devolucao": dev_dt,
        "detalhes": detalhes,
    }

def obter_caminho_saida_unico(pasta: Path, nome_base: str = "resultado_assinaturas") -> Path:
    """
    Gera um caminho de arquivo único.
    Se 'resultado_assinaturas.xlsx' já existir ou estiver aberto/bloqueado,
    testa 'resultado_assinaturas_1.xlsx', 'resultado_assinaturas_2.xlsx', etc.
    """
    caminho = pasta / f"{nome_base}.xlsx"
    contador = 1

    while True:
        if not caminho.exists():
            return caminho
        
        # Se o arquivo existe, tenta abrir em modo de escrita rápida para checar se está bloqueado pelo Excel
        try:
            with open(caminho, "a+"):
                # Se não está bloqueado e é o nome original, podemos tentar sobrescrever
                if contador == 1:
                    return caminho
        except IOError:
            # Se deu erro de permissão (está aberto no Excel), força incrementar o contador
            pass

        # Incrementa o sufixo: resultado_assinaturas_1.xlsx, resultado_assinaturas_2.xlsx...
        caminho = pasta / f"{nome_base}_{contador}.xlsx"
        contador += 1


def gerar_planilha(resultados: list, caminho_saida: Path):
    """Cria e formata o arquivo Excel."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Todos os dados"

    cabecalhos = [
        "Arquivo", 
        "Nome", 
        "Equipamentos", 
        "Empréstimo", 
        "Devolução", 
        "Detalhes da Assinatura", 
        "Caminho Completo"
    ]
    ws.append(cabecalhos)

    fonte_cabecalho = Font(name="Arial", bold=True, color="FFFFFF")
    preenchimento_cabecalho = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    
    for col_idx, _ in enumerate(cabecalhos, start=1):
        celula = ws.cell(row=1, column=col_idx)
        celula.font = fonte_cabecalho
        celula.fill = preenchimento_cabecalho
        celula.alignment = Alignment(horizontal="center", vertical="center")

    fonte_normal = Font(name="Arial")
    alinhamento_celulas = Alignment(vertical="top", wrap_text=True)

    for r in resultados:
        row = [
            r["arquivo"], 
            r["nome"], 
            r["equipamentos"], 
            r["emprestimo"], 
            r["devolucao"], 
            r["detalhes"], 
            r["caminho"]
        ]
        ws.append(row)
        linha_atual = ws.max_row
        for col_idx in range(1, len(row) + 1):
            cel = ws.cell(row=linha_atual, column=col_idx)
            cel.font = fonte_normal
            cel.alignment = alinhamento_celulas

    larguras = [35, 30, 50, 22, 22, 50, 60]
    for i, largura in enumerate(larguras, start=1):
        ws.column_dimensions[get_column_letter(i)].width = largura

    ws.freeze_panes = "A2"
    wb.save(caminho_saida)


def executar_processamento(
    caminho_pasta: str,
    apenas_pasta_atual: bool,
    callback_log=None,
    callback_progresso=None,
    data_inicio: Optional[date] = None,
    data_fim: Optional[date] = None,
    evento_cancelamento: Optional[threading.Event] = None,
    callback_status=None
):
    """Função principal executada pela interface."""
    def log(msg):
        if callback_log:
            callback_log(msg)

    def cancelado():
        return evento_cancelamento is not None and evento_cancelamento.is_set()

    pasta = Path(caminho_pasta)
    if not pasta.exists() or not pasta.is_dir():
        log("❌ ERRO: O caminho informado não existe ou não é uma pasta válida.")
        return None

    if apenas_pasta_atual:
        log("🔍 Buscando PDFs apenas na pasta selecionada (ignorando subpastas)...")
    else:
        log("🔍 Buscando PDFs na pasta e em todas as subpastas...")

    if data_inicio or data_fim:
        log("📅 Filtrando pela data de modificação (limites inclusivos)...")
    if callback_status:
        callback_status("Varrendo as pastas...")

    arquivos_pdf = []
    pastas_verificadas = 0
    pdfs_verificados = 0
    erro_varredura = None

    def registrar_erro_varredura(erro):
        nonlocal erro_varredura
        erro_varredura = erro
        log(f"⚠️ Não foi possível acessar uma pasta durante a varredura: {erro}")

    for raiz, diretorios, arquivos in os.walk(
        pasta,
        topdown=True,
        onerror=registrar_erro_varredura
    ):
        if cancelado():
            break

        if apenas_pasta_atual and Path(raiz) != pasta:
            diretorios.clear()
            continue

        diretorios.sort()
        if apenas_pasta_atual:
            diretorios.clear()
        arquivos.sort()
        pastas_verificadas += 1
        pasta_atual = Path(raiz)
        if callback_status and (pastas_verificadas == 1 or pastas_verificadas % 10 == 0):
            callback_status(f"Varrendo: {pasta_atual}")
        if pastas_verificadas == 1 or pastas_verificadas % 10 == 0:
            log(f"🔎 Varrendo pasta: {pasta_atual}")

        for nome_arquivo in arquivos:
            if cancelado():
                break
            if not nome_arquivo.lower().endswith(".pdf"):
                continue

            pdf = pasta_atual / nome_arquivo
            pdfs_verificados += 1
            if pdfs_verificados == 1 or pdfs_verificados % 50 == 0:
                log(f"🔎 Verificando arquivos PDF: {pdfs_verificados} (último: {nome_arquivo})")

            if data_inicio or data_fim:
                try:
                    data_modificacao = datetime.fromtimestamp(pdf.stat().st_mtime).date()
                except OSError as erro:
                    log(f"⚠️ Não foi possível verificar a data de modificação de {pdf.name}: {erro}")
                    continue

                if data_inicio and data_modificacao < data_inicio:
                    continue
                if data_fim and data_modificacao > data_fim:
                    continue

            arquivos_pdf.append(pdf)

    arquivos_pdf.sort()
    if erro_varredura is not None and not cancelado():
        log("⚠️ A varredura terminou com pastas que não puderam ser acessadas.")

    if cancelado():
        log(f"⏹️ Varredura cancelada. {len(arquivos_pdf)} arquivo(s) PDF encontrado(s) até agora.")

    total = len(arquivos_pdf)
    if total == 0:
        if cancelado():
            log("📄 Nenhum arquivo foi processado antes do cancelamento.")
        elif data_inicio or data_fim:
            log("⚠️ Nenhum arquivo PDF encontrado dentro do intervalo de datas informado.")
        else:
            log("⚠️ Nenhum arquivo PDF encontrado no local especificado.")
        if not cancelado():
            return None

    log(f"📄 Encontrados {total} arquivo(s) PDF.\n")
    resultados = []

    for idx, caminho_pdf in enumerate(arquivos_pdf, start=1):
        if cancelado():
            break
        log(f"[{idx}/{total}] Processando: {caminho_pdf.name}")
        if callback_status:
            callback_status(f"Processando {idx}/{total}: {caminho_pdf.name}")
        res = processar_pdf(caminho_pdf)
        resultados.append(res)
        
        if callback_progresso:
            callback_progresso(idx / total)

    # Define automaticamente o nome com sufixo se necessário (ex: resultado_assinaturas_1.xlsx)
    caminho_saida = obter_caminho_saida_unico(pasta)
    
    gerar_planilha(resultados, caminho_saida)
    if cancelado():
        log(f"\n⏹️ Processamento cancelado. Planilha gerada com os resultados concluídos em:\n{caminho_saida}")
    else:
        log(f"\n✅ Concluído! Planilha gerada em:\n{caminho_saida}")
    return str(caminho_saida)