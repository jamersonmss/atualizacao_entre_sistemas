"""
Cruzamento e atualização de preços entre planilhas de sistemas ERP distintos.

Ações executadas:
1. Código exato: atualiza o Preço na planilha destino.
2. Código aproximado (ex.: zero à esquerda, pontuação ou alta similaridade):
   não altera automaticamente e gera um relatório em PDF para revisão manual.
3. Código inexistente no destino: cria uma nova linha em destino_atualizado.xlsx
   (com ID vazio) para cadastro automático na importação.
"""

from __future__ import annotations

import difflib
import re
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


# ==============================================================================
# CONFIGURAÇÕES GERAIS (AJUSTE AQUI QUANDO NECESSÁRIO)
# ==============================================================================

PASTA_BASE = Path(__file__).resolve().parent
ARQUIVO_ORIGEM = PASTA_BASE / "origem.xlsx"
ARQUIVO_DESTINO = PASTA_BASE / "destino.xlsx"

PASTA_SAIDA = PASTA_BASE / "saida"
ARQUIVO_DESTINO_ATUALIZADO = PASTA_SAIDA / "destino_atualizado.xlsx"
ARQUIVO_RELATORIO_PDF = PASTA_SAIDA / "relatorio_codigos_aproximados.pdf"

# Nomes exatos das colunas principais em cada planilha
COL_CODIGO_ORIGEM = "Código"
COL_NOME_ORIGEM = "Nome"
COL_PRECO_ORIGEM = "Preço"
COL_ESTOQUE_ORIGEM = "Estoque Atual"

COL_ID_DESTINO = "ID"
COL_CODIGO_DESTINO = "Código"
COL_DESCRICAO_DESTINO = "Descrição"
COL_PRECO_DESTINO = "Preço"
COL_ESTOQUE_DESTINO = "Estoque"

# Sensibilidade da busca aproximada (0.80 = 80% de similaridade de caracteres)
LIMIAR_SIMILARIDADE = 0.80

# ------------------------------------------------------------------------------
# ESPAÇO PARA EXPANSÃO FUTURA — NOVAS COLUNAS NA PLANILHA ORIGEM
# Quando o cliente enviar mais colunas em origem.xlsx, basta descomentar ou
# adicionar o par "Coluna na Origem": "Coluna no Destino".
# ------------------------------------------------------------------------------
MAPEAMENTO_COLUNAS_EXTRAS: dict[str, str] = {
    # "NCM": "NCM",
    # "EAN": "GTIN/EAN",
    # "Preço de Custo": "Preço de custo",
    # "Unidade": "Unidade",
    # "Marca": "Marca",
    # "Peso Líquido": "Peso líquido (Kg)",
    # "Peso Bruto": "Peso bruto (Kg)",
    # "Categoria": "Categoria do produto",
}

# Se True, também atualiza as colunas extras acima em produtos já existentes
ATUALIZAR_COLUNAS_EXTRAS_EM_EXISTENTES = False

# Valores padrão aplicados ao criar um produto novo no arquivo de destino
VALORES_PADRAO_NOVO_PRODUTO: dict[str, object] = {
    "Unidade": "UN",
    "Origem": 0,
    "Situação": "Ativo",
    "Valor IPI fixo": "0,00",
    "Preço de custo": "0,00",
    "Estoque maximo": "0,00",
    "Estoque minimo": "0,00",
    "Peso líquido (Kg)": "0,000",
    "Peso bruto (Kg)": "0,000",
    "Largura do Produto": 0,
    "Altura do Produto": 0,
    "Profundidade do produto": 0,
    "Unidade por Caixa": "0,00",
    "Produto Variação": "Produto",
    "Tipo Produção": "Terceiros",
    "Tributos": "0,00",
    "Código Integração": 0,
    "Volumes": 0,
    "Cross-Docking": 0,
    "Meses Garantia no Fornecedor": 0,
    "Clonar dados do pai": "NÃO",
    "Condição do produto": "NOVO",
    "Frete Grátis": "NÃO",
    "Unidade de medida": "Centímetro",
    "Preço de compra": "0,00",
}


# ==============================================================================
# FUNÇÕES DE LIMPEZA E FORMATAÇÃO
# ==============================================================================

def limpar_codigo(valor: object) -> str:
    """Remove espaços, tabulações (\\t) e sufixo '.0' gerado pelo Excel."""
    if pd.isna(valor):
        return ""
    texto = str(valor).strip()
    if texto.endswith(".0") and texto[:-2].isdigit():
        texto = texto[:-2]
    return texto


def normalizar_codigo_comparacao(codigo: str) -> str:
    """Remove pontuação, espaços e zeros à esquerda para detectar equivalência."""
    sem_simbolos = re.sub(r"[\s\-_./]+", "", codigo).upper()
    sem_zeros = sem_simbolos.lstrip("0")
    return sem_zeros if sem_zeros else "0"


def converter_preco_para_float(valor: object) -> float | None:
    """Converte preços em formato numérico, BR ('1.234,56') ou US ('1234.56')."""
    if pd.isna(valor):
        return None
    if isinstance(valor, (int, float)):
        return float(valor)

    texto = str(valor).strip().replace("R$", "").strip()
    if not texto:
        return None

    if "," in texto and "." in texto:
        texto = texto.replace(".", "").replace(",", ".")
    elif "," in texto:
        texto = texto.replace(",", ".")

    try:
        return float(texto)
    except ValueError:
        return None


def formatar_preco_br(valor: float | None) -> str:
    """Formata float para texto com vírgula no padrão da planilha destino."""
    if valor is None:
        return "0,00"
    return f"{valor:.2f}".replace(".", ",")


def texto_seguro_pdf(valor: object) -> str:
    """Prepara texto para ReportLab escapando caracteres especiais (&, <, >)."""
    if pd.isna(valor):
        return ""
    return escape(str(valor).strip())


# ==============================================================================
# BUSCA DE CÓDIGOS APROXIMADOS
# ==============================================================================

def buscar_codigo_aproximado(
    codigo_origem: str,
    mapa_normalizado_destino: dict[str, str],
    codigos_destino: list[str],
    limiar: float = LIMIAR_SIMILARIDADE,
) -> tuple[str | None, str | None]:
    """
    Procura código aproximado no destino:
    1) Igual após remover zeros à esquerda e pontuação/espaços.
    2) Similaridade de caracteres >= limiar (difflib).
    """
    norm_origem = normalizar_codigo_comparacao(codigo_origem)
    if norm_origem in mapa_normalizado_destino:
        cod_sugerido = mapa_normalizado_destino[norm_origem]
        return cod_sugerido, "Zero à esquerda / pontuação"

    melhor_codigo: str | None = None
    melhor_score = 0.0
    cod_origem_upper = codigo_origem.upper()

    for cod_dest in codigos_destino:
        score = difflib.SequenceMatcher(None, cod_origem_upper, cod_dest.upper()).ratio()
        if score > melhor_score:
            melhor_score = score
            melhor_codigo = cod_dest

    if melhor_codigo is not None and melhor_score >= limiar:
        return melhor_codigo, f"Similaridade ({melhor_score * 100:.0f}%)"

    return None, None


# ==============================================================================
# GERAÇÃO DO RELATÓRIO PDF
# ==============================================================================

def gerar_relatorio_pdf(
    caminho_pdf: Path,
    aproximados: list[dict[str, str]],
    resumo: dict[str, int],
) -> None:
    """Gera o relatório PDF em paisagem listando os códigos aproximados."""
    doc = SimpleDocTemplate(
        str(caminho_pdf),
        pagesize=landscape(A4),
        leftMargin=1.2 * cm,
        rightMargin=1.2 * cm,
        topMargin=1.2 * cm,
        bottomMargin=1.2 * cm,
    )

    styles = getSampleStyleSheet()
    titulo_style = ParagraphStyle(
        "TituloCustom",
        parent=styles["Heading1"],
        fontSize=15,
        textColor=colors.HexColor("#1F4E78"),
        spaceAfter=6,
    )
    subtitulo_style = ParagraphStyle(
        "SubtituloCustom",
        parent=styles["Normal"],
        fontSize=9,
        textColor=colors.HexColor("#555555"),
        spaceAfter=12,
    )
    header_style = ParagraphStyle(
        "CabecalhoTabela",
        parent=styles["Normal"],
        fontSize=8.5,
        leading=10,
        textColor=colors.white,
    )
    cell_style = ParagraphStyle(
        "CelulaTabela",
        parent=styles["Normal"],
        fontSize=8,
        leading=10,
        textColor=colors.HexColor("#222222"),
    )

    agora = datetime.now().strftime("%d/%m/%Y %H:%M")
    elementos = [
        Paragraph("Relatório de Códigos Aproximados (Revisão Manual)", titulo_style),
        Paragraph(
            f"Gerado em: {agora} &nbsp;|&nbsp; "
            f"Total Origem: <b>{resumo['total_origem']}</b> &nbsp;|&nbsp; "
            f"Atualizados (Exatos): <b>{resumo['atualizados']}</b> &nbsp;|&nbsp; "
            f"Aproximados (Não Alterados): <b>{resumo['aproximados']}</b> &nbsp;|&nbsp; "
            f"Novos Criados: <b>{resumo['novos']}</b>",
            subtitulo_style,
        ),
    ]

    if not aproximados:
        elementos.append(Spacer(1, 0.5 * cm))
        elementos.append(
            Paragraph(
                "Nenhum código aproximado foi encontrado. Todos os itens da origem "
                "tiveram correspondência exata ou foram criados como novos produtos.",
                styles["Normal"],
            )
        )
    else:
        dados_tabela = [
            [
                Paragraph("<b>Cód. Origem</b>", header_style),
                Paragraph("<b>Produto (Origem)</b>", header_style),
                Paragraph("<b>Preço Origem</b>", header_style),
                Paragraph("<b>Cód. Destino (Sugerido)</b>", header_style),
                Paragraph("<b>Produto (Destino)</b>", header_style),
                Paragraph("<b>Preço Atual Destino</b>", header_style),
                Paragraph("<b>Motivo da Aproximação</b>", header_style),
            ]
        ]

        for item in aproximados:
            dados_tabela.append(
                [
                    Paragraph(texto_seguro_pdf(item["codigo_origem"]), cell_style),
                    Paragraph(texto_seguro_pdf(item["nome_origem"]), cell_style),
                    Paragraph(f"R$ {texto_seguro_pdf(item['preco_origem'])}", cell_style),
                    Paragraph(texto_seguro_pdf(item["codigo_destino"]), cell_style),
                    Paragraph(texto_seguro_pdf(item["descricao_destino"]), cell_style),
                    Paragraph(f"R$ {texto_seguro_pdf(item['preco_destino'])}", cell_style),
                    Paragraph(texto_seguro_pdf(item["motivo"]), cell_style),
                ]
            )

        larguras = [2.6 * cm, 6.7 * cm, 2.6 * cm, 3.0 * cm, 6.5 * cm, 2.6 * cm, 3.3 * cm]
        tabela = Table(dados_tabela, colWidths=larguras, repeatRows=1)
        tabela.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CCCCCC")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                    ("LEFTPADDING", (0, 0), (-1, -1), 5),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F7FA")]),
                ]
            )
        )
        elementos.append(tabela)

    doc.build(elementos)


# ==============================================================================
# FLUXO PRINCIPAL
# ==============================================================================

def processar_planilhas() -> None:
    if not ARQUIVO_ORIGEM.exists():
        raise FileNotFoundError(f"Arquivo de origem não encontrado: {ARQUIVO_ORIGEM}")
    if not ARQUIVO_DESTINO.exists():
        raise FileNotFoundError(f"Arquivo de destino não encontrado: {ARQUIVO_DESTINO}")

    PASTA_SAIDA.mkdir(parents=True, exist_ok=True)

    print("Carregando planilhas...")
    df_origem = pd.read_excel(ARQUIVO_ORIGEM, dtype=object)
    df_destino = pd.read_excel(ARQUIVO_DESTINO, dtype=object)

    # Validação de colunas obrigatórias
    for col in (COL_CODIGO_ORIGEM, COL_PRECO_ORIGEM):
        if col not in df_origem.columns:
            raise ValueError(f"Coluna obrigatória '{col}' não encontrada em {ARQUIVO_ORIGEM.name}")
    for col in (COL_CODIGO_DESTINO, COL_PRECO_DESTINO):
        if col not in df_destino.columns:
            raise ValueError(f"Coluna obrigatória '{col}' não encontrada em {ARQUIVO_DESTINO.name}")

    # Indexa os códigos do destino (suporta múltiplos registros com mesmo código)
    mapa_exato_destino: dict[str, list[int]] = {}
    mapa_norm_destino: dict[str, str] = {}

    for idx, row in df_destino.iterrows():
        cod_dest = limpar_codigo(row[COL_CODIGO_DESTINO])
        if not cod_dest:
            continue
        mapa_exato_destino.setdefault(cod_dest, []).append(idx)

        norm = normalizar_codigo_comparacao(cod_dest)
        if norm not in mapa_norm_destino:
            mapa_norm_destino[norm] = cod_dest

    codigos_destino_lista = list(mapa_exato_destino.keys())

    total_origem = 0
    atualizados = 0
    aproximados: list[dict[str, str]] = []
    novos_produtos: list[dict[str, object]] = []
    codigos_novos_ja_adicionados: set[str] = set()

    for _, row_o in df_origem.iterrows():
        cod_origem = limpar_codigo(row_o[COL_CODIGO_ORIGEM])
        if not cod_origem:
            continue

        total_origem += 1
        preco_float = converter_preco_para_float(row_o[COL_PRECO_ORIGEM])
        preco_fmt = formatar_preco_br(preco_float)
        nome_origem = "" if COL_NOME_ORIGEM not in df_origem.columns or pd.isna(row_o[COL_NOME_ORIGEM]) else str(row_o[COL_NOME_ORIGEM]).strip()

        # ------------------------------------------------------------------
        # AÇÃO 1: CÓDIGO EXATO -> ATUALIZA PREÇO NO DESTINO
        # ------------------------------------------------------------------
        if cod_origem in mapa_exato_destino:
            for idx_d in mapa_exato_destino[cod_origem]:
                df_destino.at[idx_d, COL_PRECO_DESTINO] = preco_fmt

                if ATUALIZAR_COLUNAS_EXTRAS_EM_EXISTENTES:
                    for col_o, col_d in MAPEAMENTO_COLUNAS_EXTRAS.items():
                        if col_o in df_origem.columns and col_d in df_destino.columns and not pd.isna(row_o[col_o]):
                            df_destino.at[idx_d, col_d] = row_o[col_o]

            atualizados += 1
            continue

        # ------------------------------------------------------------------
        # AÇÃO 2: CÓDIGO APROXIMADO -> REGISTRA PARA RELATÓRIO PDF
        # ------------------------------------------------------------------
        cod_sugerido, motivo = buscar_codigo_aproximado(
            cod_origem, mapa_norm_destino, codigos_destino_lista
        )
        if cod_sugerido is not None and motivo is not None:
            idx_ref = mapa_exato_destino[cod_sugerido][0]
            desc_dest = "" if pd.isna(df_destino.at[idx_ref, COL_DESCRICAO_DESTINO]) else str(df_destino.at[idx_ref, COL_DESCRICAO_DESTINO]).strip()
            preco_dest = "" if pd.isna(df_destino.at[idx_ref, COL_PRECO_DESTINO]) else str(df_destino.at[idx_ref, COL_PRECO_DESTINO]).strip()

            aproximados.append(
                {
                    "codigo_origem": cod_origem,
                    "nome_origem": nome_origem,
                    "preco_origem": preco_fmt,
                    "codigo_destino": cod_sugerido,
                    "descricao_destino": desc_dest,
                    "preco_destino": preco_dest,
                    "motivo": motivo,
                }
            )
            continue

        # ------------------------------------------------------------------
        # AÇÃO 3: CÓDIGO INEXISTENTE -> CRIA NOVO PRODUTO PARA IMPORTAÇÃO
        # ------------------------------------------------------------------
        if cod_origem in codigos_novos_ja_adicionados:
            continue
        codigos_novos_ja_adicionados.add(cod_origem)

        nova_linha: dict[str, object] = {col: None for col in df_destino.columns}

        # Preenche padrões do sistema destino
        for col_d, val_padrao in VALORES_PADRAO_NOVO_PRODUTO.items():
            if col_d in nova_linha:
                nova_linha[col_d] = val_padrao

        # ID vazio indica criação de novo produto na importação
        if COL_ID_DESTINO in nova_linha:
            nova_linha[COL_ID_DESTINO] = None

        nova_linha[COL_CODIGO_DESTINO] = cod_origem
        if COL_DESCRICAO_DESTINO in nova_linha:
            nova_linha[COL_DESCRICAO_DESTINO] = nome_origem
        nova_linha[COL_PRECO_DESTINO] = preco_fmt

        if COL_ESTOQUE_ORIGEM in df_origem.columns and COL_ESTOQUE_DESTINO in nova_linha:
            est = row_o[COL_ESTOQUE_ORIGEM]
            nova_linha[COL_ESTOQUE_DESTINO] = 0 if pd.isna(est) else est

        # Aplica colunas extras mapeadas (expansão futura)
        for col_o, col_d in MAPEAMENTO_COLUNAS_EXTRAS.items():
            if col_o in df_origem.columns and col_d in nova_linha and not pd.isna(row_o[col_o]):
                nova_linha[col_d] = row_o[col_o]

        novos_produtos.append(nova_linha)

    # Anexa os novos produtos ao final da planilha destino
    if novos_produtos:
        df_novos = pd.DataFrame(novos_produtos, columns=df_destino.columns)
        df_destino_final = pd.concat([df_destino, df_novos], ignore_index=True)
    else:
        df_destino_final = df_destino

    # Salva planilha atualizada
    df_destino_final.to_excel(ARQUIVO_DESTINO_ATUALIZADO, index=False, sheet_name="Worksheet")

    # Gera relatório PDF
    resumo = {
        "total_origem": total_origem,
        "atualizados": atualizados,
        "aproximados": len(aproximados),
        "novos": len(novos_produtos),
    }
    gerar_relatorio_pdf(ARQUIVO_RELATORIO_PDF, aproximados, resumo)

    print("\nProcessamento concluído com sucesso!")
    print(f"- Itens lidos na origem:          {resumo['total_origem']}")
    print(f"- Preços atualizados (exatos):    {resumo['atualizados']}")
    print(f"- Códigos aproximados (PDF):      {resumo['aproximados']}")
    print(f"- Novos produtos adicionados:     {resumo['novos']}")
    print(f"\nPlanilha gerada:  {ARQUIVO_DESTINO_ATUALIZADO}")
    print(f"Relatório PDF:    {ARQUIVO_RELATORIO_PDF}")


if __name__ == "__main__":
    processar_planilhas()