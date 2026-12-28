import os
import csv
import math
import ctypes
import threading
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime, timedelta
import pandas as pd
import winsound
import pythoncom
import win32com.client

# Importações para geração do Relatório em PDF (ReportLab)
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.platypus import (
    SimpleDocTemplate,
    Table,
    TableStyle,
    Paragraph,
    Spacer,
    PageBreak,
    Image,
)

# ==============================================================================
# CONTROLE DE ENERGIA DO WINDOWS (IMPEDE SUSPENSÃO ENQUANTO O PAINEL ESTIVER ABERTO)
# ==============================================================================
ES_CONTINUOUS = 0x80000000
ES_SYSTEM_REQUIRED = 0x00000001


def impedir_suspensao_windows():
    """
    Mantém o processador e a rede ativos em segundo plano enquanto o Monitorador
    estiver em execução, permitindo que o monitor apague e a tela bloqueie normalmente.
    """
    try:
        ctypes.windll.kernel32.SetThreadExecutionState(ES_CONTINUOUS | ES_SYSTEM_REQUIRED)
    except Exception:
        pass


# ==============================================================================
# CONFIGURAÇÕES GERAIS E REGRAS DE RAMPA / MÁQUINAS
# ==============================================================================
#PASTA_RAIZ_PROGRAMACAO = r"N:\Arquivos de uso diário\Programação Diaria de Produção de Geração"
PASTA_RAIZ_PROGRAMACAO = r"C:\Arquivos de uso diário\Programação Diaria de Produção de Geração"
PASTA_BASE = os.path.join(PASTA_RAIZ_PROGRAMACAO, "Acompanhamento PDP")
CAMINHO_LOG = os.path.join(PASTA_BASE, "Log_Acompanhamento_PDO_2026.csv")
NOME_ABA = "Planilha1"

# --- CONFIGURAÇÃO DA EXPORTAÇÃO AUTOMÁTICA INVISÍVEL (VBA) ---
NOME_MACRO_VBA = "Exportar_Aba_Acompanhamento_PDP"
HORARIO_AUTO_EXPORTACAO_PDP = (23, 15)     # 23h15min para gerar/atualizar o PDP do dia seguinte silenciosamente
DIAS_DESLOCAMENTO_AUTO_EXPORTACAO = 1      # 1 = Dia seguinte (D+1)

MESES_PT = {
    1: "01 - Janeiro",
    2: "02 - Fevereiro",
    3: "03 - Março",
    4: "04 - Abril",
    5: "05 - Maio",
    6: "06 - Junho",
    7: "07 - Julho",
    8: "08 - Agosto",
    9: "09 - Setembro",
    10: "10 - Outubro",
    11: "11 - Novembro",
    12: "12 - Dezembro",
}

CAMINHO_LOGO_COG = os.path.join(PASTA_BASE, "logo_cog.png")
CAMINHO_LOGO_ALUPAR = os.path.join(PASTA_BASE, "logo_Alupar.png")

INTERVALO_LEITURA_PLANILHA_SEG = 180  # 3 minutos (180 segundos) - além da detecção instantânea por mtime
ANTECEDENCIA_PADRAO_MIN = 10          # Para usinas sem regra de rampa (UHE MGP) e retentativas ONS
MARGEM_AVISO_RAMPA_MIN = 5            # Avisa 5 min antes do horário de iniciar a rampa/partida

# Horários de cobrança: 21h, 22h e 23h caso o arquivo do dia seguinte ainda esteja pendente
HORARIOS_COBRANCA_PDP_AMANHA = [(21, 0), (22, 0), (23, 0)]

USINAS = ["UHE MGP", "UHE SJO", "UHE FGO"]

LIMITES_NOMINAIS = {
    "UHE MGP": 68.40,
    "UHE SJO": 51.00,
    "UHE FGO": 252.00
}

# Parâmetros específicos da UHE FGO
FGO_NOMINAL_UG = 84.0
FGO_TEMPO_PARTIDA_1A_UG_MIN = 15       # Partida até sincronismo da 1ª UG
FGO_INTERVALO_ENTRE_SINCS_MIN = 5      # Intervalo mínimo entre sincronismo de UGs subsequentes
FGO_POTENCIA_SINCRONISMO_UG = 24.0
FGO_LIMITE_3_UGS_OPERANDO = 72.0       # Acima ou igual a 72 MW, considera 3 UGs em operação

MOTIVO_ONS_BAIXA_CARGA = "O ONS não autorizou devido a baixa carga no SIN"

MOTIVOS_ELEVACAO = [
    "Conveniência Operativa (baixa afluência)",
    "Disponibilidade de Geração abaixo do programado",
    MOTIVO_ONS_BAIXA_CARGA
]

MOTIVOS_REDUCAO = [
    "Otimização do recurso hídrico disponível",
    "Conveniência Operativa (manutenção de nível / operação)"
]

MENSAGEM_FONIA_ONS = "Atenção: o não atendimento do PDP deve ser comunicado ao ONS via fonia."

# ==============================================================================
# PALETA DE CORES — PAINEL TKINTER (MODERN CYAN & EMERALD)
# ==============================================================================
COR_FUNDO_PRINCIPAL = "#081421"     # Azul-marinho profundo
COR_FUNDO_ALERTA = "#2b1322"        # Pulso suave de alerta pendente
COR_CARD = "#0F2338"                # Azul petróleo escuro dos cards
COR_CARD_INTERNO = "#132D46"        # Destaque interno
COR_BORDA_CIANO = "#1D4E68"         # Borda sutil ciano/azul
COR_ESMERALDA = "#00E676"           # Verde esmeralda vibrante
COR_ESMERALDA_ESCURO = "#0B3B2E"    # Fundo badge verde
COR_CIANO = "#00B0FF"               # Ciano elétrico
COR_CIANO_ESCURO = "#0C2E45"        # Fundo botão nota / geração manual
COR_TEXTO_CLARO = "#F1F5F9"         # Branco gelo
COR_TEXTO_SUAVE = "#94A3B8"         # Cinza azulado para rótulos
COR_AMBAR = "#FFB300"               # Laranja/âmbar para redução/atenção e status pendente
COR_AMBAR_ESCURO = "#3B280C"        # Fundo badge âmbar
COR_CORAL = "#FF5252"               # Vermelho coral para crítico
COR_BTN_INATIVO_BG = "#16304B"
COR_BTN_INATIVO_FG = "#64748B"

# ==============================================================================
# PALETA DE CORES — RELATÓRIO PDF (INSTITUCIONAL CLÁSSICA)
# ==============================================================================
PDF_COR_AZUL_INSTITUCIONAL = colors.HexColor("#003366")   # Azul-marinho corporativo
PDF_COR_VERDE_CABECALHO = colors.HexColor("#00994D")      # Verde institucional (cabeçalho e barras de instalação)
PDF_COR_VERDE_DESTAQUE = colors.HexColor("#EBF7EE")       # Destaque suave na linha onde ocorre variação
PDF_COR_VERDE_SETA = "#008744"                            # Verde nítido para seta de elevação (▲)
PDF_COR_VERMELHO_SETA = "#D92D20"                         # Vermelho nítido para seta de redução (▼)
PDF_COR_FUNDO_QUADRO_REGRAS = colors.HexColor("#F2F6FA")  # Fundo azul-gelo claro para quadros
PDF_COR_BORDA_QUADRO_REGRAS = colors.HexColor("#2B5B84")  # Borda azul para quadro de regras
PDF_COR_LINHA_ALTERNADA = colors.HexColor("#F8FAFC")      # Cinza bem claro para linhas pares
PDF_COR_BORDA_GRADE = colors.HexColor("#BFCCD9")          # Grade cinza-azulada suave
PDF_COR_TEXTO_PRINCIPAL = colors.HexColor("#1A202C")      # Texto escuro nítido
PDF_COR_TEXTO_SECUNDARIO = colors.HexColor("#4A5568")     # Texto de apoio / rodapé


# ==============================================================================
# MÓDULO INTEGRADO: GERAÇÃO DO RELATÓRIO DIÁRIO EM PDF
# ==============================================================================
def _pdf_carregar_planilha_diaria_5_colunas(caminho_pdp):
    """
    Lê a planilha diária PDP_DD_MM_AAAA.xlsx (5 colunas: Data, Intervalo, UHE MGP, UHE SJO, UHE FGO).
    """
    if not os.path.exists(caminho_pdp):
        return pd.DataFrame(columns=["Data", "Intervalo", "UHE MGP", "UHE SJO", "UHE FGO"])

    df = pd.read_excel(caminho_pdp, sheet_name=NOME_ABA, header=3)
    df = df.iloc[:, :5].copy()
    df.columns = ["Data", "Intervalo", "UHE MGP", "UHE SJO", "UHE FGO"]
    df = df.dropna(subset=["Data", "Intervalo"]).copy()

    df["Intervalo"] = df["Intervalo"].astype(str).str.strip()

    for col in USINAS:
        df[col] = df[col].astype(str).str.replace(",", ".", regex=False)
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

    return df


def _pdf_carregar_log_do_dia(caminho_log, data_alvo_str):
    """
    Lê o CSV de log com segurança (mesmo com linhas informativas de 1 coluna)
    e filtra apenas as tratativas operacionais da data alvo.
    """
    colunas_esperadas = [
        "Data_PDP",
        "Usina",
        "Semi-hora Intervalo de atendimento",
        "Alteração Programada",
        "Data/Hora - Ciência",
        "Ciência Informada",
        "Tipo de Justificativa",
        "Justificativa ONS",
        "Comentário - Operador",
    ]

    if not os.path.exists(caminho_log):
        return pd.DataFrame(columns=colunas_esperadas)

    df_log = pd.read_csv(
        caminho_log,
        sep=";",
        encoding="utf-8-sig",
        dtype=str,
        names=colunas_esperadas,
        header=0,
    ).fillna("-")

    # Ignora todas as linhas informativas de geração (automática ou manual) que começam com "As "
    mascara_informativa = df_log["Data_PDP"].str.strip().str.startswith("As ", na=False)

    df_operacional = df_log[(~mascara_informativa) & (df_log["Data_PDP"].str.strip() == data_alvo_str)].copy()
    return df_operacional


def _pdf_desenhar_rodape_paginas(canvas, doc):
    """Desenha o rodapé padrão em todas as páginas."""
    canvas.saveState()
    largura_pagina, _ = A4
    emissao_str = getattr(doc, "emissao_formatada", datetime.now().strftime("%d/%m/%Y às %H:%M"))

    canvas.setStrokeColor(PDF_COR_BORDA_GRADE)
    canvas.setLineWidth(0.6)
    canvas.line(32, 30, largura_pagina - 32, 30)

    canvas.setFont("Helvetica", 7.5)
    canvas.setFillColor(PDF_COR_TEXTO_SECUNDARIO)
    canvas.drawString(
        32,
        19,
        f"Emitido em: {emissao_str} | Pelo Monitoramento do PDP do COG Alupar",
    )
    canvas.drawRightString(largura_pagina - 32, 19, f"Página {canvas.getPageNumber()}")
    canvas.restoreState()


def _pdf_formatar_celula_potencia(valor_atual, valor_anterior, estilo_celula):
    """
    Formata a célula da usina na Página 1:
    - Se houve elevação: adiciona seta verde para cima (▲)
    - Se houve redução: adiciona seta vermelha para baixo (▼)
    - Se manteve: exibe apenas o valor numérico
    """
    if valor_anterior is not None and valor_atual > valor_anterior:
        return Paragraph(
            f"<b>{valor_atual:.1f} <font color='{PDF_COR_VERDE_SETA}'>▲</font></b>",
            estilo_celula,
        )
    if valor_anterior is not None and valor_atual < valor_anterior:
        return Paragraph(
            f"<b>{valor_atual:.1f} <font color='{PDF_COR_VERMELHO_SETA}'>▼</font></b>",
            estilo_celula,
        )
    return f"{valor_atual:.1f}"


def obter_caminho_pdf_diario(pasta_base, data_ref):
    """Retorna o caminho padronizado do PDF diário (sem espaços extras no nome)."""
    pasta_destino_pdf = os.path.join(
        pasta_base,
        "Relatório_PDP_Consolidade",
        data_ref.strftime("%Y"),
    )
    nome_pdf = f"Relatorio_Consolidacao_PDP_{data_ref.strftime('%d_%m_%Y')}.pdf"
    return os.path.join(pasta_destino_pdf, nome_pdf)


def gerar_relatorio_diario_pdf(
    data_ref_str,
    caminho_pdp,
    caminho_log,
    pasta_base,
    caminho_logo_cog=None,
    caminho_logo_alupar=None,
):
    """
    Gera o Relatório de Consolidação do PDP no padrão visual validado (A4 Retrato, 2 páginas)
    e salva em: {pasta_base}\\Relatório_PDP_Consolidade\\{AAAA}\\Relatorio_Consolidacao_PDP_DD_MM_AAAA.pdf
    """
    dt_ref = datetime.strptime(data_ref_str, "%d/%m/%Y")
    caminho_pdf = obter_caminho_pdf_diario(pasta_base, dt_ref)
    os.makedirs(os.path.dirname(caminho_pdf), exist_ok=True)

    df_pdp = _pdf_carregar_planilha_diaria_5_colunas(caminho_pdp)
    df_log_dia = _pdf_carregar_log_do_dia(caminho_log, data_ref_str)

    doc = SimpleDocTemplate(
        caminho_pdf,
        pagesize=A4,
        leftMargin=32,
        rightMargin=32,
        topMargin=20,
        bottomMargin=36,
    )
    doc.emissao_formatada = datetime.now().strftime("%d/%m/%Y às %H:%M")

    largura_util = A4[0] - 64  # 531 pt

    estilos_base = getSampleStyleSheet()
    estilos = {
        "TituloPrincipal": ParagraphStyle(
            "TituloPrincipal",
            parent=estilos_base["Normal"],
            fontName="Helvetica-Bold",
            fontSize=12,
            leading=15,
            textColor=PDF_COR_AZUL_INSTITUCIONAL,
            alignment=TA_CENTER,
        ),
        "SubtituloBanner": ParagraphStyle(
            "SubtituloBanner",
            parent=estilos_base["Normal"],
            fontName="Helvetica",
            fontSize=8.5,
            leading=11,
            textColor=PDF_COR_TEXTO_SECUNDARIO,
            alignment=TA_CENTER,
        ),
        "DataDestaque": ParagraphStyle(
            "DataDestaque",
            parent=estilos_base["Normal"],
            fontName="Helvetica-Bold",
            fontSize=10,
            textColor=PDF_COR_AZUL_INSTITUCIONAL,
            alignment=TA_CENTER,
        ),
        "CelulaPotencia": ParagraphStyle(
            "CelulaPotencia",
            parent=estilos_base["Normal"],
            fontName="Helvetica",
            fontSize=7.8,
            leading=9.5,
            textColor=PDF_COR_TEXTO_PRINCIPAL,
            alignment=TA_CENTER,
        ),
        "RegrasTexto": ParagraphStyle(
            "RegrasTexto",
            parent=estilos_base["Normal"],
            fontName="Helvetica",
            fontSize=8,
            leading=11.5,
            textColor=PDF_COR_TEXTO_PRINCIPAL,
        ),
        "SecaoRegistros": ParagraphStyle(
            "SecaoRegistros",
            parent=estilos_base["Normal"],
            fontName="Helvetica-Bold",
            fontSize=10.5,
            leading=14,
            textColor=PDF_COR_AZUL_INSTITUCIONAL,
            spaceBefore=6,
            spaceAfter=8,
        ),
        "InstalacaoHeader": ParagraphStyle(
            "InstalacaoHeader",
            parent=estilos_base["Normal"],
            fontName="Helvetica-Bold",
            fontSize=9,
            textColor=colors.white,
        ),
        "SemVariacao": ParagraphStyle(
            "SemVariacao",
            parent=estilos_base["Normal"],
            fontName="Helvetica",
            fontSize=8.5,
            leading=12,
            textColor=PDF_COR_TEXTO_PRINCIPAL,
        ),
        "CelulaLog": ParagraphStyle(
            "CelulaLog",
            parent=estilos_base["Normal"],
            fontName="Helvetica",
            fontSize=7.5,
            leading=9.5,
            textColor=PDF_COR_TEXTO_PRINCIPAL,
            alignment=TA_LEFT,
        ),
        "CelulaLogCentro": ParagraphStyle(
            "CelulaLogCentro",
            parent=estilos_base["Normal"],
            fontName="Helvetica",
            fontSize=7.5,
            leading=9.5,
            textColor=PDF_COR_TEXTO_PRINCIPAL,
            alignment=TA_CENTER,
        ),
    }

    elementos = []

    # ==========================================================================
    # PÁGINA 1 — CABEÇALHO INSTITUCIONAL + PROGRAMAÇÃO DIÁRIA (48 SEMI-HORAS)
    # ==========================================================================
    img_cog = ""
    if caminho_logo_cog and os.path.exists(caminho_logo_cog):
        img_cog = Image(caminho_logo_cog, width=95, height=36, kind="proportional")

    img_alupar = ""
    if caminho_logo_alupar and os.path.exists(caminho_logo_alupar):
        img_alupar = Image(caminho_logo_alupar, width=90, height=34, kind="proportional")

    bloco_titulo = [
        Paragraph("RELATÓRIO DE CONSOLIDAÇÃO DO PDP", estilos["TituloPrincipal"]),
        Paragraph("Programação Diária de Geração e Acompanhamento de Rampas", estilos["SubtituloBanner"]),
    ]

    tabela_banner = Table(
        [[img_cog, bloco_titulo, img_alupar]],
        colWidths=[105, largura_util - 210, 105],
        rowHeights=[48],
    )
    tabela_banner.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.white),
                ("ALIGN", (0, 0), (0, 0), "LEFT"),
                ("ALIGN", (1, 0), (1, 0), "CENTER"),
                ("ALIGN", (2, 0), (2, 0), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("BOX", (0, 0), (-1, -1), 0.8, PDF_COR_AZUL_INSTITUCIONAL),
                ("LINEBELOW", (0, 0), (-1, -1), 2.0, PDF_COR_AZUL_INSTITUCIONAL),
            ]
        )
    )
    elementos.append(tabela_banner)

    # Faixa com a Data da Programação
    tabela_data = Table(
        [[Paragraph(f"{data_ref_str}", estilos["DataDestaque"])]],
        colWidths=[largura_util],
        rowHeights=[18],
    )
    tabela_data.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), PDF_COR_FUNDO_QUADRO_REGRAS),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("BOX", (0, 0), (-1, -1), 0.6, PDF_COR_BORDA_GRADE),
            ]
        )
    )
    elementos.append(tabela_data)
    elementos.append(Spacer(1, 5))

    # Tabela das 48 Semi-horas com setas ▲ (verde) e ▼ (vermelha) nas colunas das usinas
    dados_tabela_pdp = [["Intervalo", "UHE MGP (MW)", "UHE SJO (MW)", "UHE FGO (MW)"]]
    linhas_com_variacao = []

    if df_pdp.empty:
        dados_tabela_pdp.append(["Sem dados localizados na planilha diária", "-", "-", "-"])
    else:
        for idx, row in df_pdp.iterrows():
            ant = df_pdp.iloc[idx - 1] if idx > 0 else None

            cel_mgp = _pdf_formatar_celula_potencia(
                row["UHE MGP"], ant["UHE MGP"] if ant is not None else None, estilos["CelulaPotencia"]
            )
            cel_sjo = _pdf_formatar_celula_potencia(
                row["UHE SJO"], ant["UHE SJO"] if ant is not None else None, estilos["CelulaPotencia"]
            )
            cel_fgo = _pdf_formatar_celula_potencia(
                row["UHE FGO"], ant["UHE FGO"] if ant is not None else None, estilos["CelulaPotencia"]
            )

            dados_tabela_pdp.append([
                row["Intervalo"],
                cel_mgp,
                cel_sjo,
                cel_fgo,
            ])

            if ant is not None and (
                row["UHE MGP"] != ant["UHE MGP"]
                or row["UHE SJO"] != ant["UHE SJO"]
                or row["UHE FGO"] != ant["UHE FGO"]
            ):
                linhas_com_variacao.append(idx + 1)

    alturas_pdp = [17] + [13.7] * (len(dados_tabela_pdp) - 1)
    col_widths_pdp = [141, 130, 130, 130]  # Soma = 531 pt

    tabela_pdp = Table(
        dados_tabela_pdp,
        colWidths=col_widths_pdp,
        rowHeights=alturas_pdp,
        repeatRows=1,
    )

    estilo_pdp = [
        ("BACKGROUND", (0, 0), (-1, 0), PDF_COR_VERDE_CABECALHO),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8.5),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 7.8),
        ("TEXTCOLOR", (0, 1), (-1, -1), PDF_COR_TEXTO_PRINCIPAL),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ("GRID", (0, 0), (-1, -1), 0.4, PDF_COR_BORDA_GRADE),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, PDF_COR_LINHA_ALTERNADA]),
    ]

    for linha_idx in linhas_com_variacao:
        estilo_pdp.append(("BACKGROUND", (0, linha_idx), (-1, linha_idx), PDF_COR_VERDE_DESTAQUE))
        estilo_pdp.append(("FONTNAME", (0, linha_idx), (-1, linha_idx), "Helvetica-Bold"))

    tabela_pdp.setStyle(TableStyle(estilo_pdp))
    elementos.append(tabela_pdp)

    # ==========================================================================
    # PÁGINA 2 — REGRAS DE RESTRIÇÃO LOCAL E REGISTROS POR INSTALAÇÃO
    # ==========================================================================
    elementos.append(PageBreak())

    texto_regras = (
        "<b>REGRAS DE RESTRIÇÃO LOCAL E MANOBRAS (PARÂMETROS DO MONITORADOR):</b><br/>"
        "• <b>UHE MGP (Nominal 68,40 MW):</b> Ajuste direto sem restrição de rampa cadastrada.<br/>"
        "• <b>UHE SJO (Nominal 51,00 MW):</b> Rampa de elevação e redução limitada a 10 MW a cada 2 minutos.<br/>"
        "• <b>UHE FGO (Nominal 252,00 MW):</b> Partida da UG em aproximadamente 15 min (sincronismo em 24 MW); "
        "sincronismos subsequentes espaçados em 5 min; rampa de 10 MW a cada 5 min.<br/>"
        "<i><b>Nota Operacional:</b> Estas variações são devidas a restrições locais, sendo assim não se deve fazer "
        "variação de potência durante este intervalo de 2 min ou 5 min; o tempo neste caso é o mínimo possível para "
        "executar as manobras como regra.</i>"
    )

    quadro_regras = Table(
        [[Paragraph(texto_regras, estilos["RegrasTexto"])]],
        colWidths=[largura_util],
    )
    quadro_regras.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), PDF_COR_FUNDO_QUADRO_REGRAS),
                ("BOX", (0, 0), (-1, -1), 0.7, PDF_COR_BORDA_QUADRO_REGRAS),
                ("LINEBEFORE", (0, 0), (0, -1), 3.0, PDF_COR_AZUL_INSTITUCIONAL),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                ("TOPPADDING", (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
            ]
        )
    )
    elementos.append(quadro_regras)
    elementos.append(Spacer(1, 10))

    elementos.append(
        Paragraph(
            f"Registros de Variação de Geração e Ciência — {data_ref_str}",
            estilos["SecaoRegistros"],
        )
    )

    for usina in USINAS:
        banner_inst = Table(
            [[Paragraph(f"INSTALAÇÃO: {usina}", estilos["InstalacaoHeader"])]],
            colWidths=[largura_util],
            rowHeights=[21],
        )
        banner_inst.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), PDF_COR_VERDE_CABECALHO),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ]
            )
        )
        elementos.append(banner_inst)

        df_usina = df_log_dia[df_log_dia["Usina"].str.strip() == usina] if not df_log_dia.empty else pd.DataFrame()

        if df_usina.empty:
            box_vazio = Table(
                [[
                    Paragraph(
                        f"Nenhuma variação de rampa registrada para a {usina} nesta data (geração mantida).",
                        estilos["SemVariacao"],
                    )
                ]],
                colWidths=[largura_util],
                rowHeights=[24],
            )
            box_vazio.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, -1), PDF_COR_FUNDO_QUADRO_REGRAS),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("LEFTPADDING", (0, 0), (-1, -1), 10),
                        ("BOX", (0, 0), (-1, -1), 0.4, PDF_COR_BORDA_GRADE),
                    ]
                )
            )
            elementos.append(box_vazio)
        else:
            dados_usina_tbl = [[
                "Intervalo",
                "Alteração Programada",
                "Ciência",
                "Status",
                "Justificativa / ONS",
                "Comentário",
            ]]
            for _, row in df_usina.iterrows():
                just_txt = row["Tipo de Justificativa"]
                if row["Justificativa ONS"] not in ("-", "", "Não aplicável (PDP atendido)"):
                    just_txt = f"<b>{row['Tipo de Justificativa']}</b><br/>{row['Justificativa ONS']}"

                dados_usina_tbl.append([
                    Paragraph(row["Semi-hora Intervalo de atendimento"], estilos["CelulaLogCentro"]),
                    Paragraph(row["Alteração Programada"], estilos["CelulaLog"]),
                    Paragraph(row["Data/Hora - Ciência"], estilos["CelulaLogCentro"]),
                    Paragraph(f"<b>{row['Ciência Informada']}</b>", estilos["CelulaLogCentro"]),
                    Paragraph(just_txt, estilos["CelulaLog"]),
                    Paragraph(row["Comentário - Operador"], estilos["CelulaLog"]),
                ])

            tbl_usina = Table(
                dados_usina_tbl,
                colWidths=[62, 132, 66, 78, 118, 75],
                repeatRows=1,
            )
            tbl_usina.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, 0), PDF_COR_AZUL_INSTITUCIONAL),
                        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                        ("FONTSIZE", (0, 0), (-1, 0), 7.5),
                        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("TOPPADDING", (0, 1), (-1, -1), 3),
                        ("BOTTOMPADDING", (0, 1), (-1, -1), 3),
                        ("LEFTPADDING", (0, 0), (-1, -1), 3),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                        ("GRID", (0, 0), (-1, -1), 0.4, PDF_COR_BORDA_GRADE),
                        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, PDF_COR_LINHA_ALTERNADA]),
                    ]
                )
            )
            elementos.append(tbl_usina)

        elementos.append(Spacer(1, 10))

    doc.build(elementos, onFirstPage=_pdf_desenhar_rodape_paginas, onLaterPages=_pdf_desenhar_rodape_paginas)
    return caminho_pdf


# ==============================================================================
# AUXILIARES DE CAMINHOS DIÁRIOS E PLANILHA DE CONSOLIDAÇÃO
# ==============================================================================
def obter_caminho_planilha_diaria(data_ref):
    """Retorna o caminho completo: ...\\Acompanhamento PDP\\AAAA_PDP_Consolidado\\PDP_DD_MM_AAAA.xlsx"""
    pasta_ano = os.path.join(PASTA_BASE, f"{data_ref.strftime('%Y')}_PDP_Consolidado")
    nome_arq = f"PDP_{data_ref.strftime('%d_%m_%Y')}.xlsx"
    return os.path.join(pasta_ano, nome_arq)


def obter_caminho_planilha_consolidado(data_alvo):
    """
    Monta o caminho exato da planilha de origem na rede conforme a data alvo:
    ...\\2026\\Programação_Validação\\12 - Dezembro\\15 - Propostas Curvas de Geração_Validações.xlsm
    """
    ano_str = data_alvo.strftime("%Y")
    mes_pasta = MESES_PT[data_alvo.month]
    dia_str = data_alvo.strftime("%d")
    nome_arquivo = f"{dia_str} - Propostas Curvas de Geração_Validações.xlsm"

    return os.path.join(
        PASTA_RAIZ_PROGRAMACAO,
        ano_str,
        "Programação_Validação",
        mes_pasta,
        nome_arquivo
    )


def obter_assinatura_arquivos_diarios():
    """Retorna a assinatura (existência + mtime) dos arquivos de hoje e amanhã para recarga instantânea."""
    hoje = datetime.now().date()
    amanha = hoje + timedelta(days=1)
    assinatura = []
    for dt in (hoje, amanha):
        caminho = obter_caminho_planilha_diaria(dt)
        if os.path.exists(caminho):
            assinatura.append((caminho, os.path.getmtime(caminho)))
        else:
            assinatura.append((caminho, None))
    return tuple(assinatura)


# ==============================================================================
# CÁLCULO DE RAMPA E PARTIDA DE MÁQUINAS
# ==============================================================================
def calcular_detalhes_manobra(usina, val_atual, val_alvo):
    delta_mw = abs(val_alvo - val_atual)
    if delta_mw == 0:
        return 0, "Sem alteração"

    if usina == "UHE MGP":
        return ANTECEDENCIA_PADRAO_MIN, "Ajuste direto (10 min)"

    if usina == "UHE SJO":
        blocos_2min = math.ceil(delta_mw / 10.0)
        min_rampa = blocos_2min * 2
        return min_rampa, f"Rampa SJO ({blocos_2min}x 2m = {min_rampa}m)"

    if usina == "UHE FGO":
        if val_atual >= FGO_LIMITE_3_UGS_OPERANDO:
            ugs_atuais = 3
        elif val_atual > 0:
            ugs_atuais = math.ceil(val_atual / FGO_NOMINAL_UG)
        else:
            ugs_atuais = 0

        if val_alvo > val_atual:
            ugs_necessarias = math.ceil(val_alvo / FGO_NOMINAL_UG)
            ugs_a_partir = max(0, ugs_necessarias - ugs_atuais)

            if ugs_a_partir > 0:
                tempo_sinc = FGO_TEMPO_PARTIDA_1A_UG_MIN + ((ugs_a_partir - 1) * FGO_INTERVALO_ENTRE_SINCS_MIN)
                potencia_apos_sinc = val_atual + (ugs_a_partir * FGO_POTENCIA_SINCRONISMO_UG)
                mw_para_rampar = max(0.0, val_alvo - potencia_apos_sinc)
                blocos_5min = math.ceil(mw_para_rampar / 10.0)
                min_rampa = blocos_5min * 5
                tempo_total = tempo_sinc + min_rampa

                obs = f"Partir {ugs_a_partir} UG(s) ({tempo_sinc}m sinc -> +{ugs_a_partir*24:.0f}MW) + {min_rampa}m rampa"
                return tempo_total, obs
            else:
                blocos_5min = math.ceil(delta_mw / 10.0)
                min_rampa = blocos_5min * 5
                obs = f"{ugs_atuais} UG(s) em op. | Rampa {min_rampa}m ({blocos_5min}x 5m)"
                return min_rampa, obs
        else:
            blocos_5min = math.ceil(delta_mw / 10.0)
            min_rampa = blocos_5min * 5
            if val_alvo == 0:
                obs = f"Rampa {min_rampa}m + Parada UG(s)"
            else:
                obs = f"Rampa redução {min_rampa}m ({blocos_5min}x 5m)"
            return min_rampa, obs

    return ANTECEDENCIA_PADRAO_MIN, "-"


def formatar_intervalo_semi_hora(ts_inicio):
    if ts_inicio.hour == 23 and ts_inicio.minute == 30:
        return "23:30 - 23:59"
    ts_fim = ts_inicio + timedelta(minutes=30)
    return f"{ts_inicio.strftime('%H:%M')} - {ts_fim.strftime('%H:%M')}"


# ==============================================================================
# LEITURA DE DADOS DIÁRIOS (5 COLUNAS) E GRAVAÇÃO DE LOG
# ==============================================================================
def carregar_dados():
    """
    Lê as planilhas diárias (PDP_DD_MM_AAAA.xlsx) dentro da subpasta anual
    (ex.: 2026_PDP_Consolidado) para hoje e amanhã.
    Layout esperado (linha 4 = cabeçalho): Data | Intervalo | UHE MGP | UHE SJO | UHE FGO
    """
    hoje = datetime.now().date()
    amanha = hoje + timedelta(days=1)

    caminho_hoje = obter_caminho_planilha_diaria(hoje)
    caminho_amanha = obter_caminho_planilha_diaria(amanha)

    lista_dfs = []
    for arq in (caminho_hoje, caminho_amanha):
        if os.path.exists(arq):
            df_temp = pd.read_excel(arq, sheet_name=NOME_ABA, header=3)
            lista_dfs.append(df_temp)

    if not lista_dfs:
        raise FileNotFoundError(
            f"Planilha diária não encontrada:\n{os.path.basename(caminho_hoje)}"
        )

    df = pd.concat(lista_dfs, ignore_index=True)
    df = df.iloc[:, :5].copy()
    df.columns = ["Data", "Intervalo", "UHE MGP", "UHE SJO", "UHE FGO"]
    df = df.dropna(subset=["Data", "Intervalo"]).copy()

    # Garante conversão numérica mesmo se houver vírgula decimal
    for col_usina in USINAS:
        df[col_usina] = df[col_usina].astype(str).str.replace(",", ".", regex=False)
        df[col_usina] = pd.to_numeric(df[col_usina], errors="coerce")

    df["Data_Formatada"] = pd.to_datetime(df["Data"], dayfirst=True).dt.date

    # Extrai "00:00" da coluna Intervalo ("00:00 - 00:30")
    df["Hora_Inicio_Str"] = (
        df["Intervalo"]
        .astype(str)
        .str.split("-")
        .str[0]
        .str.strip()
        .str[:5]
    )

    df["Inicio_Timestamp"] = pd.to_datetime(
        df["Data_Formatada"].astype(str) + " " + df["Hora_Inicio_Str"]
    )
    df = df.sort_values("Inicio_Timestamp").drop_duplicates(subset=["Inicio_Timestamp"]).reset_index(drop=True)
    return df


def _garantir_cabecalho_log():
    arquivo_novo = not os.path.exists(CAMINHO_LOG)
    if arquivo_novo:
        with open(CAMINHO_LOG, mode="a", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow([
                "Data_PDP",
                "Usina",
                "Semi-hora Intervalo de atendimento",
                "Alteração Programada",
                "Data/Hora - Ciência",
                "Ciência Informada",
                "Tipo de Justificativa",
                "Justificativa ONS",
                "Comentário - Operador"
            ])


def registrar_log_individual(
    data_pdp,
    usina,
    intervalo_atendimento,
    alteracao_programada,
    data_hora_ciencia,
    ciencia_informada,
    tipo_justificativa,
    justificativa_ons,
    comentario_operador
):
    _garantir_cabecalho_log()

    with open(CAMINHO_LOG, mode="a", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow([
            data_pdp,
            usina,
            intervalo_atendimento,
            alteracao_programada,
            data_hora_ciencia,
            ciencia_informada,
            tipo_justificativa,
            justificativa_ons,
            comentario_operador
        ])


def registrar_log_geracao_automatica_pdp(momento_geracao, data_programacao):
    """
    Grava uma linha no arquivo de log escrevendo a mensagem apenas na Coluna A:
    "As XXhXXmin do dia XX/XX/XXXX foi gerado a programação do dia XX/XX/XXXX automaticamente pelo Monitor do PDP do COG Alupar"
    """
    _garantir_cabecalho_log()

    hora_fmt = momento_geracao.strftime("%Hh%Mmin")
    dia_geracao_fmt = momento_geracao.strftime("%d/%m/%Y")
    dia_prog_fmt = data_programacao.strftime("%d/%m/%Y")

    mensagem_completa = (
        f"As {hora_fmt} do dia {dia_geracao_fmt} foi gerado a programação do dia "
        f"{dia_prog_fmt} automaticamente pelo Monitor do PDP do COG Alupar"
    )

    with open(CAMINHO_LOG, mode="a", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow([mensagem_completa])


def registrar_log_geracao_manual_pdp(momento_deteccao, data_programacao):
    """
    Grava uma linha no arquivo de log escrevendo a mensagem apenas na Coluna A
    quando o arquivo do dia seguinte for criado ou atualizado manualmente pelo operador:
    "As XXhXXmin do dia XX/XX/XXXX foi gerado a programação do dia XX/XX/XXXX manualmente pelo Operador do COG Alupar"
    """
    _garantir_cabecalho_log()

    hora_fmt = momento_deteccao.strftime("%Hh%Mmin")
    dia_geracao_fmt = momento_deteccao.strftime("%d/%m/%Y")
    dia_prog_fmt = data_programacao.strftime("%d/%m/%Y")

    mensagem_completa = (
        f"As {hora_fmt} do dia {dia_geracao_fmt} foi gerado a programação do dia "
        f"{dia_prog_fmt} manualmente pelo Operador do COG Alupar"
    )

    with open(CAMINHO_LOG, mode="a", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow([mensagem_completa])


def buscar_proximo_degrau_usina(df, agora, usina):
    minuto_bloco = 0 if agora.minute < 30 else 30
    inicio_atual = agora.replace(minute=minuto_bloco, second=0, microsecond=0)

    limite_futuro = inicio_atual + timedelta(hours=3)
    df_janela = df[(df["Inicio_Timestamp"] >= inicio_atual) & (df["Inicio_Timestamp"] <= limite_futuro)].copy()

    if df_janela.empty:
        return None

    linha_atual = df_janela.iloc[0]
    val_atual = linha_atual[usina] if pd.notna(linha_atual[usina]) else None
    if val_atual is None:
        return None

    linha_prox = df_janela.iloc[1] if len(df_janela) > 1 else None
    val_prox_semi_hora = linha_prox[usina] if (linha_prox is not None and pd.notna(linha_prox[usina])) else None

    val_referencia = val_atual
    for idx in range(1, len(df_janela)):
        linha_futura = df_janela.iloc[idx]
        val_futuro = linha_futura[usina] if pd.notna(linha_futura[usina]) else None

        if val_futuro is None:
            break

        if val_futuro != val_referencia:
            ts_virada = linha_futura["Inicio_Timestamp"]
            duracao_total, obs_manobra = calcular_detalhes_manobra(usina, val_referencia, val_futuro)
            ts_inicio_manobra = ts_virada - timedelta(minutes=duracao_total)
            ts_alerta = ts_inicio_manobra - timedelta(minutes=MARGEM_AVISO_RAMPA_MIN)

            return {
                "usina": usina,
                "val_atual": val_atual,
                "val_prox_semi_hora": val_prox_semi_hora,
                "val_alvo": val_futuro,
                "eh_reducao": (val_futuro < val_referencia),
                "ts_virada": ts_virada,
                "duracao_total_min": duracao_total,
                "obs_manobra": obs_manobra,
                "ts_inicio_manobra": ts_inicio_manobra,
                "ts_alerta": ts_alerta
            }

    return {
        "usina": usina,
        "val_atual": val_atual,
        "val_prox_semi_hora": val_prox_semi_hora,
        "val_alvo": val_atual,
        "eh_reducao": False,
        "ts_virada": inicio_atual + timedelta(minutes=30),
        "duracao_total_min": 0,
        "obs_manobra": "-",
        "ts_inicio_manobra": None,
        "ts_alerta": None
    }


def obter_programacao_proximas_2h(df, agora):
    """
    Retorna os próximos 5 blocos de semi-hora (bloco atual + 2 horas seguintes)
    do dia vigente, junto com o valor da semi-hora anterior para sinalizar degraus.
    """
    minuto_bloco = 0 if agora.minute < 30 else 30
    inicio_atual = agora.replace(minute=minuto_bloco, second=0, microsecond=0)
    fim_janela = inicio_atual + timedelta(hours=2)

    df_futuro = df[
        (df["Inicio_Timestamp"] >= inicio_atual)
        & (df["Inicio_Timestamp"] <= fim_janela)
        & (df["Data_Formatada"] == agora.date())
    ].copy()

    linhas_resultado = []
    for _, row in df_futuro.iterrows():
        ts_bloco = row["Inicio_Timestamp"]
        idx_global = df.index[df["Inicio_Timestamp"] == ts_bloco]
        ant = None
        if len(idx_global) > 0 and idx_global[0] > 0:
            ant = df.iloc[idx_global[0] - 1]

        linhas_resultado.append({
            "eh_atual": (ts_bloco == inicio_atual),
            "data": ts_bloco.strftime("%d/%m/%Y"),
            "intervalo": formatar_intervalo_semi_hora(ts_bloco),
            "mgp": row["UHE MGP"],
            "sjo": row["UHE SJO"],
            "fgo": row["UHE FGO"],
            "ant_mgp": ant["UHE MGP"] if ant is not None else row["UHE MGP"],
            "ant_sjo": ant["UHE SJO"] if ant is not None else row["UHE SJO"],
            "ant_fgo": ant["UHE FGO"] if ant is not None else row["UHE FGO"],
        })

    return linhas_resultado


# ==============================================================================
# POP-UP DE ALERTA — OPÇÃO 1 (MODERN CYAN & EMERALD)
# ==============================================================================
class PopupAlertaGrande(tk.Toplevel):
    def __init__(self, parent, mensagens_alerta):
        super().__init__(parent)
        self.title("ALERTA OPERACIONAL — COG - ALUPAR")
        self.configure(bg=COR_ESMERALDA)
        self.resizable(False, False)
        self.attributes("-topmost", True)
        self.lift()
        self.focus_force()

        container = tk.Frame(self, bg=COR_FUNDO_PRINCIPAL, padx=26, pady=22)
        container.pack(fill="both", expand=True, padx=2, pady=2)

        frame_topo_popup = tk.Frame(container, bg=COR_FUNDO_PRINCIPAL)
        frame_topo_popup.pack(fill="x", pady=(0, 12))

        lbl_badge = tk.Label(
            frame_topo_popup,
            text="  COG — ALUPAR  ",
            font=("Segoe UI", 9, "bold"),
            fg=COR_ESMERALDA,
            bg=COR_ESMERALDA_ESCURO,
            highlightbackground=COR_ESMERALDA,
            highlightthickness=1,
            pady=3
        )
        lbl_badge.pack(side="left")

        lbl_sub_badge = tk.Label(
            frame_topo_popup,
            text="MONITORAMENTO PDP / PDO",
            font=("Segoe UI", 9, "bold"),
            fg=COR_CIANO,
            bg=COR_FUNDO_PRINCIPAL
        )
        lbl_sub_badge.pack(side="right")

        tk.Frame(container, bg=COR_ESMERALDA, height=2).pack(fill="x", pady=(0, 14))

        lbl_titulo = tk.Label(
            container,
            text="▲  ATENÇÃO: AVISO OPERACIONAL PDP / PDO  ▲",
            font=("Segoe UI", 13, "bold"),
            fg=COR_ESMERALDA,
            bg=COR_FUNDO_PRINCIPAL,
            wraplength=760
        )
        lbl_titulo.pack(pady=(0, 12))

        frame_card_outer = tk.Frame(
            container,
            bg=COR_CARD,
            highlightbackground=COR_BORDA_CIANO,
            highlightthickness=1
        )
        frame_card_outer.pack(fill="x", pady=4)

        tk.Frame(frame_card_outer, bg=COR_ESMERALDA, width=5).pack(side="left", fill="y")

        frame_texto = tk.Frame(frame_card_outer, bg=COR_CARD, padx=20, pady=16)
        frame_texto.pack(side="left", fill="both", expand=True)

        lbl_corpo = tk.Label(
            frame_texto,
            text="\n\n".join(mensagens_alerta),
            font=("Segoe UI", 11, "bold"),
            fg=COR_TEXTO_CLARO,
            bg=COR_CARD,
            justify="left",
            wraplength=710
        )
        lbl_corpo.pack(anchor="w")

        lbl_rodape = tk.Label(
            container,
            text="Feche este aviso para retornar ao painel operacional.",
            font=("Segoe UI", 10),
            fg=COR_TEXTO_SUAVE,
            bg=COR_FUNDO_PRINCIPAL
        )
        lbl_rodape.pack(pady=(14, 14))

        btn_fechar = tk.Button(
            container,
            text="✓  ENTENDI — IR PARA O PAINEL",
            font=("Segoe UI", 11, "bold"),
            bg=COR_ESMERALDA,
            fg=COR_FUNDO_PRINCIPAL,
            activebackground="#00C853",
            activeforeground=COR_FUNDO_PRINCIPAL,
            relief="flat",
            cursor="hand2",
            padx=22,
            pady=9,
            command=self.destroy
        )
        btn_fechar.pack()

        self.update_idletasks()
        largura = self.winfo_reqwidth()
        altura = self.winfo_reqheight()
        x = (self.winfo_screenwidth() // 2) - (largura // 2)
        y = (self.winfo_screenheight() // 2) - (altura // 2)
        self.geometry(f"+{x}+{y}")


# ==============================================================================
# JANELAS DE TRATATIVA, NOTA, GERAÇÃO MANUAL DO PDP E RELATÓRIO PDF
# ==============================================================================
class DialogoGerarRelatorioPDF(tk.Toplevel):
    """Pop-up para o operador escolher a data e gerar manualmente o Relatório PDP Consolidado em PDF."""
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Relatório PDP Consolidado")
        largura, altura = 460, 260
        self.resizable(False, False)
        self.configure(bg=COR_FUNDO_PRINCIPAL)
        self.attributes("-topmost", True)
        self.grab_set()

        self.update_idletasks()
        x = (self.winfo_screenwidth() // 2) - (largura // 2)
        y = (self.winfo_screenheight() // 2) - (altura // 2)
        self.geometry(f"{largura}x{altura}+{x}+{y}")
        self.lift()
        self.focus_force()

        self.data_selecionada = None

        hoje = datetime.now().date()
        self.var_dia = tk.StringVar(value=f"{hoje.day:02d}")
        self.var_mes = tk.StringVar(value=f"{hoje.month:02d}")
        self.var_ano = tk.StringVar(value=str(hoje.year))

        container = tk.Frame(self, bg=COR_FUNDO_PRINCIPAL, padx=24, pady=18)
        container.pack(fill="both", expand=True)

        tk.Label(
            container,
            text="RELATÓRIO PDP CONSOLIDADO (PDF)",
            font=("Segoe UI", 10, "bold"),
            fg=COR_CIANO,
            bg=COR_FUNDO_PRINCIPAL
        ).pack(pady=(0, 6))

        tk.Label(
            container,
            text="Selecione a data desejada para gerar o relatório:",
            font=("Segoe UI", 10),
            fg=COR_TEXTO_CLARO,
            bg=COR_FUNDO_PRINCIPAL
        ).pack(pady=(0, 14))

        # Seletores de Dia / Mês / Ano (sem dependências externas)
        frame_data = tk.Frame(container, bg=COR_CARD, highlightbackground=COR_BORDA_CIANO, highlightthickness=1, padx=14, pady=12)
        frame_data.pack(fill="x", pady=(0, 12))

        frame_inner = tk.Frame(frame_data, bg=COR_CARD)
        frame_inner.pack()

        tk.Label(frame_inner, text="Dia", font=("Segoe UI", 8, "bold"), fg=COR_TEXTO_SUAVE, bg=COR_CARD).grid(row=0, column=0, padx=6)
        tk.Label(frame_inner, text="Mês", font=("Segoe UI", 8, "bold"), fg=COR_TEXTO_SUAVE, bg=COR_CARD).grid(row=0, column=2, padx=6)
        tk.Label(frame_inner, text="Ano", font=("Segoe UI", 8, "bold"), fg=COR_TEXTO_SUAVE, bg=COR_CARD).grid(row=0, column=4, padx=6)

        spn_dia = ttk.Spinbox(frame_inner, from_=1, to=31, format="%02.0f", textvariable=self.var_dia, width=5, font=("Segoe UI", 11, "bold"), justify="center")
        spn_dia.grid(row=1, column=0, padx=4, pady=(2, 0))

        tk.Label(frame_inner, text="/", font=("Segoe UI", 12, "bold"), fg=COR_ESMERALDA, bg=COR_CARD).grid(row=1, column=1)

        spn_mes = ttk.Spinbox(frame_inner, from_=1, to=12, format="%02.0f", textvariable=self.var_mes, width=5, font=("Segoe UI", 11, "bold"), justify="center")
        spn_mes.grid(row=1, column=2, padx=4, pady=(2, 0))

        tk.Label(frame_inner, text="/", font=("Segoe UI", 12, "bold"), fg=COR_ESMERALDA, bg=COR_CARD).grid(row=1, column=3)

        spn_ano = ttk.Spinbox(frame_inner, from_=2020, to=2035, textvariable=self.var_ano, width=7, font=("Segoe UI", 11, "bold"), justify="center")
        spn_ano.grid(row=1, column=4, padx=4, pady=(2, 0))

        # Atalhos rápidos Ontem / Hoje
        frame_atalhos = tk.Frame(container, bg=COR_FUNDO_PRINCIPAL)
        frame_atalhos.pack(pady=(0, 14))

        tk.Button(
            frame_atalhos,
            text="Ontem",
            font=("Segoe UI", 9, "bold"),
            bg=COR_CIANO_ESCURO,
            fg=COR_CIANO,
            relief="flat",
            cursor="hand2",
            width=10,
            pady=3,
            command=lambda: self._definir_data(datetime.now().date() - timedelta(days=1))
        ).pack(side="left", padx=6)

        tk.Button(
            frame_atalhos,
            text="Hoje",
            font=("Segoe UI", 9, "bold"),
            bg=COR_CIANO_ESCURO,
            fg=COR_CIANO,
            relief="flat",
            cursor="hand2",
            width=10,
            pady=3,
            command=lambda: self._definir_data(datetime.now().date())
        ).pack(side="left", padx=6)

        # Botões principais
        frame_btns = tk.Frame(container, bg=COR_FUNDO_PRINCIPAL)
        frame_btns.pack()

        tk.Button(
            frame_btns,
            text="✓  Gerar PDF",
            font=("Segoe UI", 10, "bold"),
            bg=COR_ESMERALDA,
            fg=COR_FUNDO_PRINCIPAL,
            activebackground="#00C853",
            activeforeground=COR_FUNDO_PRINCIPAL,
            relief="flat",
            cursor="hand2",
            width=15,
            pady=6,
            command=self._confirmar
        ).pack(side="left", padx=10)

        tk.Button(
            frame_btns,
            text="✕  Cancelar",
            font=("Segoe UI", 10, "bold"),
            bg=COR_CARD,
            fg=COR_TEXTO_CLARO,
            activebackground=COR_BORDA_CIANO,
            activeforeground=COR_TEXTO_CLARO,
            relief="flat",
            cursor="hand2",
            width=13,
            pady=6,
            command=self.destroy
        ).pack(side="left", padx=10)

    def _definir_data(self, dt_ref):
        self.var_dia.set(f"{dt_ref.day:02d}")
        self.var_mes.set(f"{dt_ref.month:02d}")
        self.var_ano.set(str(dt_ref.year))

    def _confirmar(self):
        try:
            dia = int(self.var_dia.get().strip())
            mes = int(self.var_mes.get().strip())
            ano = int(self.var_ano.get().strip())
            self.data_selecionada = datetime(ano, mes, dia).date()
            self.destroy()
        except ValueError:
            messagebox.showwarning(
                "Data Inválida",
                "Por favor, informe uma data válida (Dia / Mês / Ano).",
                parent=self
            )


class DialogoConfirmacaoConsolidacaoONS(tk.Toplevel):
    """Pop-up de confirmação antes de gerar manualmente o PDP do dia seguinte."""
    def __init__(self, parent, data_alvo_str):
        super().__init__(parent)
        self.title(f"Gerar PDP — {data_alvo_str}")
        largura, altura = 470, 215
        self.resizable(False, False)
        self.configure(bg=COR_FUNDO_PRINCIPAL)
        self.attributes("-topmost", True)
        self.grab_set()

        self.update_idletasks()
        x = (self.winfo_screenwidth() // 2) - (largura // 2)
        y = (self.winfo_screenheight() // 2) - (altura // 2)
        self.geometry(f"{largura}x{altura}+{x}+{y}")
        self.lift()
        self.focus_force()

        self.confirmado = False

        container = tk.Frame(self, bg=COR_FUNDO_PRINCIPAL, padx=24, pady=20)
        container.pack(fill="both", expand=True)

        lbl_data = tk.Label(
            container,
            text=f"PROGRAMAÇÃO DIÁRIA — {data_alvo_str}",
            font=("Segoe UI", 9, "bold"),
            fg=COR_CIANO,
            bg=COR_FUNDO_PRINCIPAL
        )
        lbl_data.pack(pady=(0, 8))

        lbl_pergunta = tk.Label(
            container,
            text="O PDP já foi consolidado pelo ONS?",
            font=("Segoe UI", 12, "bold"),
            fg=COR_TEXTO_CLARO,
            bg=COR_FUNDO_PRINCIPAL,
            justify="center"
        )
        lbl_pergunta.pack(pady=(6, 22))

        frame_btns = tk.Frame(container, bg=COR_FUNDO_PRINCIPAL)
        frame_btns.pack()

        btn_sim = tk.Button(
            frame_btns,
            text="✓  SIM",
            font=("Segoe UI", 10, "bold"),
            bg=COR_ESMERALDA,
            fg=COR_FUNDO_PRINCIPAL,
            activebackground="#00C853",
            activeforeground=COR_FUNDO_PRINCIPAL,
            relief="flat",
            cursor="hand2",
            width=13,
            pady=7,
            command=self._escolher_sim
        )
        btn_sim.pack(side="left", padx=12)

        btn_nao = tk.Button(
            frame_btns,
            text="✕  NÃO",
            font=("Segoe UI", 10, "bold"),
            bg=COR_CARD,
            fg=COR_TEXTO_CLARO,
            activebackground=COR_BORDA_CIANO,
            activeforeground=COR_TEXTO_CLARO,
            relief="flat",
            cursor="hand2",
            width=13,
            pady=7,
            command=self.destroy
        )
        btn_nao.pack(side="left", padx=12)

    def _escolher_sim(self):
        self.confirmado = True
        self.destroy()


class DialogoJustificativa(tk.Toplevel):
    def __init__(self, parent, usina, eh_reducao):
        super().__init__(parent)
        self.title(f"Tipo de Justificativa - {usina} ({'Redução' if eh_reducao else 'Elevação'})")
        self.geometry("520x240")
        self.resizable(False, False)
        self.configure(bg=COR_FUNDO_PRINCIPAL)
        self.attributes("-topmost", True)
        self.grab_set()

        self.motivo_selecionado = None
        self.eh_reducao = eh_reducao

        tipo_txt = "REDUÇÃO de geração (sem obrigatoriedade de fonia ONS)" if eh_reducao else "ELEVAÇÃO / NÃO ATENDIMENTO ao PDP"
        opcoes = MOTIVOS_REDUCAO if eh_reducao else MOTIVOS_ELEVACAO

        lbl = tk.Label(
            self,
            text=f"Usina: {usina} — {tipo_txt}\nSelecione o motivo:",
            font=("Segoe UI", 10, "bold"),
            fg=COR_TEXTO_CLARO,
            bg=COR_FUNDO_PRINCIPAL,
            justify="center"
        )
        lbl.pack(pady=(20, 12), padx=20)

        self.combo_motivo = ttk.Combobox(
            self,
            values=opcoes,
            state="readonly",
            font=("Segoe UI", 10),
            width=56
        )
        self.combo_motivo.current(0)
        self.combo_motivo.pack(pady=5, padx=20)

        frame_botoes = tk.Frame(self, bg=COR_FUNDO_PRINCIPAL)
        frame_botoes.pack(pady=22)

        btn_confirmar = tk.Button(
            frame_botoes,
            text="✓ Confirmar",
            font=("Segoe UI", 10, "bold"),
            bg=COR_ESMERALDA,
            fg=COR_FUNDO_PRINCIPAL,
            relief="flat",
            cursor="hand2",
            padx=18,
            pady=6,
            command=self.confirmar
        )
        btn_confirmar.pack(side="left", padx=8)

        btn_cancelar = tk.Button(
            frame_botoes,
            text="✕ Cancelar",
            font=("Segoe UI", 10),
            bg=COR_CARD,
            fg=COR_TEXTO_CLARO,
            relief="flat",
            cursor="hand2",
            padx=18,
            pady=6,
            command=self.destroy
        )
        btn_cancelar.pack(side="left", padx=8)

        self.update_idletasks()
        x = (self.winfo_screenwidth() // 2) - (520 // 2)
        y = (self.winfo_screenheight() // 2) - (240 // 2)
        self.geometry(f"+{x}+{y}")

    def confirmar(self):
        self.motivo_selecionado = self.combo_motivo.get()
        self.destroy()


class DialogoConfirmacaoFoniaONS(tk.Toplevel):
    def __init__(self, parent, usina, resumo_alteracao):
        super().__init__(parent)
        self.title("Comunicação Obrigatória ao ONS via Fonia")
        self.geometry("550x255")
        self.resizable(False, False)
        self.configure(bg=COR_FUNDO_PRINCIPAL)
        self.attributes("-topmost", True)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self._bloquear_fechamento)

        self.registro_validacao = None
        self.var_check = tk.BooleanVar(value=False)

        lbl_alerta = tk.Label(
            self,
            text=f"⚠ {MENSAGEM_FONIA_ONS}",
            font=("Segoe UI", 11, "bold"),
            fg=COR_AMBAR,
            bg=COR_FUNDO_PRINCIPAL,
            wraplength=500,
            justify="center"
        )
        lbl_alerta.pack(pady=(20, 8), padx=20)

        lbl_usina = tk.Label(
            self,
            text=f"Usina: {usina}  |  Programado: {resumo_alteracao}",
            font=("Segoe UI", 10, "bold"),
            fg=COR_CIANO,
            bg=COR_FUNDO_PRINCIPAL
        )
        lbl_usina.pack(pady=(0, 15))

        chk = tk.Checkbutton(
            self,
            text="Confirmo que comunicarei o não atendimento do PDP ao ONS via fonia.",
            variable=self.var_check,
            font=("Segoe UI", 10, "bold"),
            fg=COR_TEXTO_CLARO,
            bg=COR_FUNDO_PRINCIPAL,
            selectcolor=COR_CARD,
            activebackground=COR_FUNDO_PRINCIPAL,
            activeforeground=COR_ESMERALDA,
            command=self._alternar_botao
        )
        chk.pack(pady=5, padx=20)

        self.btn_ok = tk.Button(
            self,
            text="✓ OK — Validar Comunicação ONS",
            font=("Segoe UI", 10, "bold"),
            bg=COR_BTN_INATIVO_BG,
            fg=COR_BTN_INATIVO_FG,
            relief="flat",
            state="disabled",
            padx=20,
            pady=7,
            command=self.confirmar
        )
        self.btn_ok.pack(pady=(18, 15))

        self.update_idletasks()
        x = (self.winfo_screenwidth() // 2) - (550 // 2)
        y = (self.winfo_screenheight() // 2) - (255 // 2)
        self.geometry(f"+{x}+{y}")

    def _bloquear_fechamento(self):
        messagebox.showwarning(
            "Confirmação Obrigatória",
            "Marque a caixa de confirmação de comunicação ao ONS via fonia e clique em OK.",
            parent=self
        )

    def _alternar_botao(self):
        if self.var_check.get():
            self.btn_ok.config(state="normal", bg=COR_ESMERALDA, fg=COR_FUNDO_PRINCIPAL, cursor="hand2")
        else:
            self.btn_ok.config(state="disabled", bg=COR_BTN_INATIVO_BG, fg=COR_BTN_INATIVO_FG, cursor="arrow")

    def confirmar(self):
        ts_validacao = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        self.registro_validacao = f"Validado em {ts_validacao} - {MENSAGEM_FONIA_ONS}"
        self.destroy()


class DialogoComentarioBreve(tk.Toplevel):
    MAX_CHARS = 200

    def __init__(self, parent, usina):
        super().__init__(parent)
        self.title(f"Comentário - Operador ({usina})")
        largura, altura = 480, 290
        self.resizable(False, False)
        self.configure(bg=COR_FUNDO_PRINCIPAL)
        self.attributes("-topmost", True)
        self.grab_set()

        self.update_idletasks()
        x = (self.winfo_screenwidth() // 2) - (largura // 2)
        y = (self.winfo_screenheight() // 2) - (altura // 2)
        self.geometry(f"{largura}x{altura}+{x}+{y}")
        self.lift()
        self.focus_force()

        self.comentario_final = "-"

        self.frame_pergunta = tk.Frame(self, bg=COR_FUNDO_PRINCIPAL)
        self.frame_pergunta.pack(fill="both", expand=True, padx=20, pady=25)

        lbl_perg = tk.Label(
            self.frame_pergunta,
            text=f"Usina: {usina}\n\nDeseja adicionar mais algum comentário breve?",
            font=("Segoe UI", 11, "bold"),
            fg=COR_TEXTO_CLARO,
            bg=COR_FUNDO_PRINCIPAL,
            justify="center"
        )
        lbl_perg.pack(pady=(15, 25))

        frame_btns_sn = tk.Frame(self.frame_pergunta, bg=COR_FUNDO_PRINCIPAL)
        frame_btns_sn.pack()

        btn_nao = tk.Button(
            frame_btns_sn,
            text="NÃO",
            font=("Segoe UI", 10, "bold"),
            bg=COR_CARD,
            fg=COR_TEXTO_CLARO,
            relief="flat",
            cursor="hand2",
            width=12,
            pady=6,
            command=self.escolher_nao
        )
        btn_nao.pack(side="left", padx=12)

        btn_sim = tk.Button(
            frame_btns_sn,
            text="SIM",
            font=("Segoe UI", 10, "bold"),
            bg=COR_CIANO,
            fg=COR_FUNDO_PRINCIPAL,
            relief="flat",
            cursor="hand2",
            width=12,
            pady=6,
            command=self.escolher_sim
        )
        btn_sim.pack(side="left", padx=12)

        self.frame_texto = tk.Frame(self, bg=COR_FUNDO_PRINCIPAL)

        lbl_instr = tk.Label(
            self.frame_texto,
            text=f"Digite o comentário operacional para {usina}:",
            font=("Segoe UI", 10, "bold"),
            fg=COR_CIANO,
            bg=COR_FUNDO_PRINCIPAL
        )
        lbl_instr.pack(anchor="w", pady=(12, 6))

        self.txt_comentario = tk.Text(
            self.frame_texto,
            height=4,
            width=52,
            font=("Segoe UI", 10),
            bg=COR_CARD,
            fg=COR_TEXTO_CLARO,
            insertbackground=COR_ESMERALDA,
            highlightbackground=COR_BORDA_CIANO,
            highlightthickness=1,
            relief="flat",
            wrap="word"
        )
        self.txt_comentario.pack(fill="x")
        self.txt_comentario.bind("<KeyRelease>", self._atualizar_contador)

        frame_rodape = tk.Frame(self.frame_texto, bg=COR_FUNDO_PRINCIPAL)
        frame_rodape.pack(fill="x", pady=(6, 12))

        lbl_nota_limite = tk.Label(
            frame_rodape,
            text="Nota: Limite máximo de 200 caracteres.",
            font=("Segoe UI", 8, "italic"),
            fg=COR_TEXTO_SUAVE,
            bg=COR_FUNDO_PRINCIPAL
        )
        lbl_nota_limite.pack(side="left")

        self.lbl_contador = tk.Label(
            frame_rodape,
            text=f"0 / {self.MAX_CHARS} caracteres",
            font=("Segoe UI", 8, "bold"),
            fg=COR_ESMERALDA,
            bg=COR_FUNDO_PRINCIPAL
        )
        self.lbl_contador.pack(side="right")

        btn_salvar = tk.Button(
            self.frame_texto,
            text="✓ Salvar Comentário e Concluir",
            font=("Segoe UI", 10, "bold"),
            bg=COR_ESMERALDA,
            fg=COR_FUNDO_PRINCIPAL,
            relief="flat",
            cursor="hand2",
            padx=18,
            pady=6,
            command=self.salvar_comentario
        )
        btn_salvar.pack(pady=(4, 10))

    def escolher_nao(self):
        self.comentario_final = "-"
        self.destroy()

    def escolher_sim(self):
        self.frame_pergunta.pack_forget()
        self.frame_texto.pack(fill="both", expand=True, padx=20, pady=10)
        self.txt_comentario.focus_set()

    def _atualizar_contador(self, event=None):
        conteudo = self.txt_comentario.get("1.0", "end-1c")
        if len(conteudo) > self.MAX_CHARS:
            self.txt_comentario.delete("1.0", "end")
            self.txt_comentario.insert("1.0", conteudo[:self.MAX_CHARS])
            conteudo = conteudo[:self.MAX_CHARS]

        qtd = len(conteudo)
        cor = COR_CORAL if qtd >= self.MAX_CHARS else (COR_AMBAR if qtd >= 170 else COR_ESMERALDA)
        self.lbl_contador.config(text=f"{qtd} / {self.MAX_CHARS} caracteres", fg=cor)

    def salvar_comentario(self):
        texto = self.txt_comentario.get("1.0", "end-1c").strip()
        texto_limpo = texto.replace("\n", " ").replace(";", ",")
        self.comentario_final = texto_limpo if texto_limpo else "-"
        self.destroy()


class DialogoNotaAvulsa(tk.Toplevel):
    """Janela aberta ao clicar no botão 📝 da linha de uma usina para registrar observação avulsa."""
    MAX_CHARS = 200

    def __init__(self, parent, usina, intervalo_str):
        super().__init__(parent)
        self.title(f"Nota Operacional — {usina} ({intervalo_str})")
        largura, altura = 500, 265
        self.resizable(False, False)
        self.configure(bg=COR_FUNDO_PRINCIPAL)
        self.attributes("-topmost", True)
        self.grab_set()

        self.update_idletasks()
        x = (self.winfo_screenwidth() // 2) - (largura // 2)
        y = (self.winfo_screenheight() // 2) - (altura // 2)
        self.geometry(f"{largura}x{altura}+{x}+{y}")
        self.lift()
        self.focus_force()

        self.nota_salva = None

        frame_body = tk.Frame(self, bg=COR_FUNDO_PRINCIPAL, padx=20, pady=14)
        frame_body.pack(fill="both", expand=True)

        lbl_titulo = tk.Label(
            frame_body,
            text=f"📝 Registrar Nota Operacional — {usina}  |  Intervalo: {intervalo_str}",
            font=("Segoe UI", 10, "bold"),
            fg=COR_CIANO,
            bg=COR_FUNDO_PRINCIPAL
        )
        lbl_titulo.pack(anchor="w", pady=(0, 8))

        self.txt_nota = tk.Text(
            frame_body,
            height=4,
            width=54,
            font=("Segoe UI", 10),
            bg=COR_CARD,
            fg=COR_TEXTO_CLARO,
            insertbackground=COR_ESMERALDA,
            highlightbackground=COR_BORDA_CIANO,
            highlightthickness=1,
            relief="flat",
            wrap="word"
        )
        self.txt_nota.pack(fill="x")
        self.txt_nota.bind("<KeyRelease>", self._atualizar_contador)
        self.txt_nota.focus_set()

        frame_rodape = tk.Frame(frame_body, bg=COR_FUNDO_PRINCIPAL)
        frame_rodape.pack(fill="x", pady=(6, 14))

        lbl_nota_limite = tk.Label(
            frame_rodape,
            text="Limite máximo de 200 caracteres.",
            font=("Segoe UI", 8, "italic"),
            fg=COR_TEXTO_SUAVE,
            bg=COR_FUNDO_PRINCIPAL
        )
        lbl_nota_limite.pack(side="left")

        self.lbl_contador = tk.Label(
            frame_rodape,
            text=f"0 / {self.MAX_CHARS} caracteres",
            font=("Segoe UI", 8, "bold"),
            fg=COR_ESMERALDA,
            bg=COR_FUNDO_PRINCIPAL
        )
        self.lbl_contador.pack(side="right")

        frame_btns = tk.Frame(frame_body, bg=COR_FUNDO_PRINCIPAL)
        frame_btns.pack()

        btn_salvar = tk.Button(
            frame_btns,
            text="✓ Salvar Nota no Log",
            font=("Segoe UI", 10, "bold"),
            bg=COR_ESMERALDA,
            fg=COR_FUNDO_PRINCIPAL,
            relief="flat",
            cursor="hand2",
            padx=18,
            pady=6,
            command=self.salvar
        )
        btn_salvar.pack(side="left", padx=8)

        btn_cancelar = tk.Button(
            frame_btns,
            text="✕ Cancelar",
            font=("Segoe UI", 10),
            bg=COR_CARD,
            fg=COR_TEXTO_CLARO,
            relief="flat",
            cursor="hand2",
            padx=16,
            pady=6,
            command=self.destroy
        )
        btn_cancelar.pack(side="left", padx=8)

    def _atualizar_contador(self, event=None):
        conteudo = self.txt_nota.get("1.0", "end-1c")
        if len(conteudo) > self.MAX_CHARS:
            self.txt_nota.delete("1.0", "end")
            self.txt_nota.insert("1.0", conteudo[:self.MAX_CHARS])
            conteudo = conteudo[:self.MAX_CHARS]

        qtd = len(conteudo)
        cor = COR_CORAL if qtd >= self.MAX_CHARS else (COR_AMBAR if qtd >= 170 else COR_ESMERALDA)
        self.lbl_contador.config(text=f"{qtd} / {self.MAX_CHARS} caracteres", fg=cor)

    def salvar(self):
        texto = self.txt_nota.get("1.0", "end-1c").strip()
        texto_limpo = texto.replace("\n", " ").replace(";", ",")
        if not texto_limpo:
            messagebox.showwarning(
                "Nota Vazia",
                "Digite uma observação antes de salvar ou clique em Cancelar.",
                parent=self
            )
            return
        self.nota_salva = texto_limpo
        self.destroy()


# ==============================================================================
# APLICAÇÃO PRINCIPAL — OPÇÃO 1 (MODERN CYAN & EMERALD)
# ==============================================================================
class MonitorPDOApp:
    # 7 colunas alinhadas: Usina | Atual/Alvo | Detalhe | Status | Ação Executada | Ação Não Executada | Nota
    COL_MINSIZES = [105, 175, 255, 155, 165, 185, 65]
    # 5 colunas da mini-tabela das próximas 2h: Data | Intervalo | UHE MGP | UHE SJO | UHE FGO
    TABELA_2H_MINSIZES = [180, 230, 230, 230, 230]

    def __init__(self, root):
        self.root = root
        self.root.title("Monitoramento PDP - COG-Alupar")
        self.root.attributes("-topmost", True)
        self.root.configure(bg=COR_FUNDO_PRINCIPAL)
        self.root.resizable(False, False)

        self.df_dados = None
        self.alertas_disparados = set()
        self.pendencias_ciencia = {}
        self.widgets_usinas = {}
        self.celulas_tabela_2h = []
        self.retentativa_ons_pendente = {}
        self.auto_exportacao_em_andamento = False
        self.ignorando_deteccao_manual = False
        self.assinatura_arquivos_atual = None

        impedir_suspensao_windows()
        self._construir_interface()

        # Ajusta a altura exatamente ao conteúdo sem sobra de espaço inferior e centraliza
        self.root.update_idletasks()
        largura = 1180
        altura = self.root.winfo_reqheight()
        x = (self.root.winfo_screenwidth() // 2) - (largura // 2)
        y = (self.root.winfo_screenheight() // 2) - (altura // 2)
        self.root.geometry(f"{largura}x{altura}+{x}+{y}")

        self.atualizar_dados_planilha()
        self.loop_relogio()

    def _aplicar_grade_alinhada(self, frame_grid):
        for idx_col, min_px in enumerate(self.COL_MINSIZES):
            frame_grid.columnconfigure(idx_col, minsize=min_px, uniform=f"col_pdp_{idx_col}")

    def _aplicar_grade_tabela_2h(self, frame_grid):
        for idx_col, min_px in enumerate(self.TABELA_2H_MINSIZES):
            frame_grid.columnconfigure(idx_col, minsize=min_px, weight=1, uniform=f"col_t2h_{idx_col}")

    def _construir_interface(self):
        # 1. Cabeçalho Superior
        frame_topo = tk.Frame(self.root, bg=COR_FUNDO_PRINCIPAL)
        frame_topo.pack(fill="x", padx=22, pady=(12, 8))

        frame_esq = tk.Frame(frame_topo, bg=COR_FUNDO_PRINCIPAL)
        frame_esq.pack(side="left")

        self.lbl_data = tk.Label(
            frame_esq, text="--/--/----", font=("Segoe UI", 18, "bold"),
            fg=COR_CIANO, bg=COR_FUNDO_PRINCIPAL
        )
        self.lbl_data.pack(side="left")

        self.lbl_hora = tk.Label(
            frame_esq, text="--:--:--", font=("Segoe UI", 18, "bold"),
            fg=COR_ESMERALDA, bg=COR_FUNDO_PRINCIPAL
        )
        self.lbl_hora.pack(side="left", padx=(10, 14))

        lbl_tag_empresa = tk.Label(
            frame_esq,
            text="  COG — ALUPAR  ",
            font=("Segoe UI", 9, "bold"),
            fg=COR_TEXTO_SUAVE,
            bg=COR_CARD,
            highlightbackground=COR_BORDA_CIANO,
            highlightthickness=1,
            pady=3
        )
        lbl_tag_empresa.pack(side="left")

        # Cápsula direita de contagem regressiva
        frame_contagem = tk.Frame(
            frame_topo,
            bg=COR_CARD,
            highlightbackground=COR_ESMERALDA,
            highlightthickness=1,
            padx=14,
            pady=5
        )
        frame_contagem.pack(side="right")

        self.lbl_contagem_txt = tk.Label(
            frame_contagem, text="Próxima semi-hora (--:--): ",
            font=("Segoe UI", 10, "bold"), fg=COR_TEXTO_CLARO, bg=COR_CARD
        )
        self.lbl_contagem_txt.pack(side="left")

        self.lbl_contagem_tempo = tk.Label(
            frame_contagem, text="--m --s",
            font=("Segoe UI", 10, "bold"), fg=COR_ESMERALDA, bg=COR_CARD
        )
        self.lbl_contagem_tempo.pack(side="left")

        # Linha divisória esmeralda
        tk.Frame(self.root, bg=COR_ESMERALDA, height=2).pack(fill="x", padx=22, pady=(0, 6))

        # 2. Cabeçalho das Colunas dos Cards
        frame_headers = tk.Frame(self.root, bg=COR_FUNDO_PRINCIPAL, padx=12)
        frame_headers.pack(fill="x", padx=22, pady=(2, 3))
        self._aplicar_grade_alinhada(frame_headers)

        titulos_colunas = [
            "Usina",
            "Atual / Alvo (MW)",
            "Detalhe Partida / Rampa",
            "Status",
            "Ação Executada",
            "Ação Não Executada",
            "Nota",
        ]
        for idx_c, titulo_c in enumerate(titulos_colunas):
            tk.Label(
                frame_headers, text=titulo_c, font=("Segoe UI", 9, "bold"),
                fg=COR_TEXTO_SUAVE, bg=COR_FUNDO_PRINCIPAL
            ).grid(row=0, column=idx_c)

        # 3. Cards Individuais por Usina
        frame_cards_container = tk.Frame(self.root, bg=COR_FUNDO_PRINCIPAL)
        frame_cards_container.pack(fill="x", padx=22, pady=2)

        for usina in USINAS:
            card_outer = tk.Frame(
                frame_cards_container,
                bg=COR_CARD,
                highlightbackground=COR_BORDA_CIANO,
                highlightthickness=1
            )
            card_outer.pack(fill="x", pady=4)

            filete = tk.Frame(card_outer, bg=COR_ESMERALDA, width=5)
            filete.pack(side="left", fill="y")

            card_body = tk.Frame(card_outer, bg=COR_CARD, pady=8, padx=6)
            card_body.pack(side="left", fill="both", expand=True)
            self._aplicar_grade_alinhada(card_body)

            # Coluna 0: Badge da Usina
            lbl_nome = tk.Label(
                card_body, text=usina, font=("Segoe UI", 10, "bold"),
                fg=COR_ESMERALDA, bg=COR_ESMERALDA_ESCURO,
                highlightbackground=COR_ESMERALDA, highlightthickness=1, pady=4, width=10
            )
            lbl_nome.grid(row=0, column=0)

            # Coluna 1: Atual -> Alvo (MW)
            frame_pot = tk.Frame(card_body, bg=COR_CARD)
            frame_pot.grid(row=0, column=1)

            lbl_atual = tk.Label(
                frame_pot, text="--", font=("Segoe UI", 11, "bold"),
                fg=COR_TEXTO_CLARO, bg=COR_CARD, width=8, anchor="e"
            )
            lbl_atual.pack(side="left")

            lbl_seta = tk.Label(
                frame_pot, text="  →  ", font=("Segoe UI", 11, "bold"),
                fg=COR_CIANO, bg=COR_CARD
            )
            lbl_seta.pack(side="left")

            lbl_alvo = tk.Label(
                frame_pot, text="--", font=("Segoe UI", 11, "bold"),
                fg=COR_ESMERALDA, bg=COR_CARD, width=8, anchor="w"
            )
            lbl_alvo.pack(side="left")

            # Coluna 2: Início Manobra + Detalhe
            frame_det = tk.Frame(card_body, bg=COR_CARD)
            frame_det.grid(row=0, column=2)

            lbl_rampa = tk.Label(
                frame_det, text="Início: -", font=("Segoe UI", 10, "bold"),
                fg=COR_TEXTO_CLARO, bg=COR_CARD
            )
            lbl_rampa.pack()

            lbl_detalhe = tk.Label(
                frame_det, text="Sem variação prevista", font=("Segoe UI", 9),
                fg=COR_TEXTO_SUAVE, bg=COR_CARD, wraplength=245, justify="center"
            )
            lbl_detalhe.pack()

            # Coluna 3: Badge de Status
            lbl_status = tk.Label(
                card_body, text="MANTÉM", font=("Segoe UI", 9, "bold"),
                fg=COR_ESMERALDA, bg=COR_ESMERALDA_ESCURO,
                highlightbackground=COR_ESMERALDA, highlightthickness=1,
                pady=4, width=17
            )
            lbl_status.grid(row=0, column=3)

            # Coluna 4: Botão Executada
            btn_exec = tk.Button(
                card_body, text="✓ Ciente / Executada", font=("Segoe UI", 9, "bold"),
                bg=COR_BTN_INATIVO_BG, fg=COR_BTN_INATIVO_FG,
                relief="flat", state="disabled", width=17, pady=5,
                command=lambda u=usina: self.registrar_executada(u)
            )
            btn_exec.grid(row=0, column=4)

            # Coluna 5: Botão Não Executada
            btn_nao_exec = tk.Button(
                card_body, text="✕ Ciente / Não Executada", font=("Segoe UI", 9, "bold"),
                bg=COR_BTN_INATIVO_BG, fg=COR_BTN_INATIVO_FG,
                relief="flat", state="disabled", width=20, pady=5,
                command=lambda u=usina: self.registrar_nao_executada(u)
            )
            btn_nao_exec.grid(row=0, column=5)

            # Coluna 6: Botão Nota (📝) - Sempre ativo para registro rápido
            btn_nota = tk.Button(
                card_body, text="📝", font=("Segoe UI", 10, "bold"),
                bg=COR_CIANO_ESCURO, fg=COR_CIANO,
                activebackground=COR_CIANO, activeforeground=COR_FUNDO_PRINCIPAL,
                highlightbackground=COR_CIANO, highlightthickness=1,
                relief="flat", cursor="hand2", width=4, pady=3,
                command=lambda u=usina: self.registrar_nota_avulsa(u)
            )
            btn_nota.grid(row=0, column=6)

            self.widgets_usinas[usina] = {
                "card_outer": card_outer,
                "filete": filete,
                "atual": lbl_atual,
                "seta": lbl_seta,
                "alvo": lbl_alvo,
                "rampa": lbl_rampa,
                "detalhe": lbl_detalhe,
                "status": lbl_status,
                "btn_exec": btn_exec,
                "btn_nao_exec": btn_nao_exec,
                "btn_nota": btn_nota,
            }

        # 4. Mini-Tabela: Programação das Próximas 2 Horas (Atual + 4 Semi-horas)
        frame_secao_2h = tk.Frame(
            self.root,
            bg=COR_CARD,
            highlightbackground=COR_BORDA_CIANO,
            highlightthickness=1,
        )
        frame_secao_2h.pack(fill="x", padx=22, pady=(6, 4))

        # Faixa de título da mini-tabela
        frame_titulo_2h = tk.Frame(frame_secao_2h, bg=COR_CARD_INTERNO, padx=10, pady=4)
        frame_titulo_2h.pack(fill="x")

        tk.Label(
            frame_titulo_2h,
            text="⏱  PROGRAMAÇÃO DO DIA VIGENTE — PRÓXIMAS 2 HORAS",
            font=("Segoe UI", 9, "bold"),
            fg=COR_CIANO,
            bg=COR_CARD_INTERNO,
        ).pack(side="left")

        tk.Label(
            frame_titulo_2h,
            text="Atualização automática a cada semi-hora",
            font=("Segoe UI", 8, "italic"),
            fg=COR_TEXTO_SUAVE,
            bg=COR_CARD_INTERNO,
        ).pack(side="right")

        # Cabeçalho da mini-tabela (Data | Intervalo | UHE MGP | UHE SJO | UHE FGO)
        frame_cab_2h = tk.Frame(frame_secao_2h, bg=COR_ESMERALDA_ESCURO)
        frame_cab_2h.pack(fill="x")
        self._aplicar_grade_tabela_2h(frame_cab_2h)

        colunas_2h = ["Data", "Intervalo", "UHE MGP (MW)", "UHE SJO (MW)", "UHE FGO (MW)"]
        for idx_col, nome_col in enumerate(colunas_2h):
            tk.Label(
                frame_cab_2h,
                text=nome_col,
                font=("Segoe UI", 9, "bold"),
                fg=COR_ESMERALDA,
                bg=COR_ESMERALDA_ESCURO,
                pady=4,
            ).grid(row=0, column=idx_col, sticky="ew")

        # 5 linhas dinâmicas (bloco atual + 4 blocos futuros)
        frame_linhas_2h = tk.Frame(frame_secao_2h, bg=COR_CARD)
        frame_linhas_2h.pack(fill="x")
        self._aplicar_grade_tabela_2h(frame_linhas_2h)

        self.celulas_tabela_2h = []
        for idx_row in range(5):
            bg_padrao = COR_CARD if idx_row % 2 == 0 else COR_CARD_INTERNO
            linha_widgets = []
            for idx_col in range(5):
                lbl_cel = tk.Label(
                    frame_linhas_2h,
                    text="--",
                    font=("Segoe UI", 9, "bold" if idx_row == 0 else "normal"),
                    fg=COR_TEXTO_CLARO,
                    bg=bg_padrao,
                    pady=3,
                )
                lbl_cel.grid(row=idx_row, column=idx_col, sticky="ew")
                linha_widgets.append(lbl_cel)
            self.celulas_tabela_2h.append(linha_widgets)

        # 5. Rodapé de Sincronização (esquerda) + Botões de Ação (canto inferior direito)
        frame_rodape_sync = tk.Frame(self.root, bg=COR_FUNDO_PRINCIPAL)
        frame_rodape_sync.pack(fill="x", padx=22, pady=(8, 12))

        frame_rodape_status = tk.Frame(frame_rodape_sync, bg=COR_FUNDO_PRINCIPAL)
        frame_rodape_status.pack(side="left")

        self.lbl_status_arquivo = tk.Label(
            frame_rodape_status, text="↻ Iniciando leitura da programação diária...",
            font=("Segoe UI", 10, "bold"), fg=COR_ESMERALDA, bg=COR_FUNDO_PRINCIPAL
        )
        self.lbl_status_arquivo.pack(side="left")

        self.lbl_status_amanha = tk.Label(
            frame_rodape_status, text="",
            font=("Segoe UI", 10, "bold"), fg=COR_AMBAR, bg=COR_FUNDO_PRINCIPAL
        )
        self.lbl_status_amanha.pack(side="left")

        frame_rodape_botoes = tk.Frame(frame_rodape_sync, bg=COR_FUNDO_PRINCIPAL)
        frame_rodape_botoes.pack(side="right")

        self.btn_relatorio_pdf = tk.Button(
            frame_rodape_botoes,
            text="Relatório PDP Consolidado",
            font=("Segoe UI", 9, "bold"),
            bg=COR_ESMERALDA_ESCURO,
            fg=COR_ESMERALDA,
            activebackground=COR_ESMERALDA,
            activeforeground=COR_FUNDO_PRINCIPAL,
            highlightbackground=COR_ESMERALDA,
            highlightthickness=1,
            relief="flat",
            cursor="hand2",
            padx=12,
            pady=3,
            command=self.solicitar_relatorio_pdf_manual
        )
        self.btn_relatorio_pdf.pack(side="left", padx=(0, 8))

        amanha_inicial = (datetime.now().date() + timedelta(days=1)).strftime("%d/%m/%Y")
        self.btn_gerar_pdp_amanha = tk.Button(
            frame_rodape_botoes,
            text=f"Gerar PDP do dia {amanha_inicial}",
            font=("Segoe UI", 9, "bold"),
            bg=COR_CIANO_ESCURO,
            fg=COR_CIANO,
            activebackground=COR_CIANO,
            activeforeground=COR_FUNDO_PRINCIPAL,
            highlightbackground=COR_CIANO,
            highlightthickness=1,
            relief="flat",
            cursor="hand2",
            padx=12,
            pady=3,
            command=self.solicitar_geracao_pdp_amanha
        )
        self.btn_gerar_pdp_amanha.pack(side="left")

    def _atualizar_tabela_proximas_2h(self, agora):
        """Atualiza visualmente as 5 linhas da tabela das próximas 2 horas."""
        if not self.celulas_tabela_2h:
            return

        if self.df_dados is None:
            for row_widgets in self.celulas_tabela_2h:
                for lbl in row_widgets:
                    lbl.config(text="--", fg=COR_TEXTO_SUAVE, bg=COR_CARD)
            return

        linhas = obter_programacao_proximas_2h(self.df_dados, agora)

        for idx_row, row_widgets in enumerate(self.celulas_tabela_2h):
            bg_base = COR_ESMERALDA_ESCURO if idx_row == 0 else (COR_CARD if idx_row % 2 == 0 else COR_CARD_INTERNO)

            if idx_row >= len(linhas):
                for lbl in row_widgets:
                    lbl.config(text="-", fg=COR_TEXTO_SUAVE, bg=bg_base, font=("Segoe UI", 9))
                continue

            item = linhas[idx_row]
            fonte_linha = ("Segoe UI", 9, "bold") if idx_row == 0 else ("Segoe UI", 9)

            # Coluna 0: Data
            row_widgets[0].config(
                text=item["data"],
                fg=COR_ESMERALDA if idx_row == 0 else COR_TEXTO_CLARO,
                bg=bg_base,
                font=fonte_linha,
            )

            # Coluna 1: Intervalo (sinaliza o bloco atual)
            intervalo_txt = f"{item['intervalo']}  (Atual)" if idx_row == 0 else item["intervalo"]
            row_widgets[1].config(
                text=intervalo_txt,
                fg=COR_ESMERALDA if idx_row == 0 else COR_CIANO,
                bg=bg_base,
                font=fonte_linha,
            )

            # Colunas 2, 3, 4: UHE MGP, UHE SJO, UHE FGO
            pares_usinas = [
                (item["mgp"], item["ant_mgp"]),
                (item["sjo"], item["ant_sjo"]),
                (item["fgo"], item["ant_fgo"]),
            ]

            for offset_col, (val_atual, val_ant) in enumerate(pares_usinas, start=2):
                if pd.isna(val_atual):
                    row_widgets[offset_col].config(text="-", fg=COR_TEXTO_SUAVE, bg=bg_base, font=fonte_linha)
                    continue

                if pd.notna(val_ant) and val_atual > val_ant:
                    txt_pot = f"{val_atual:.1f}  ▲"
                    cor_pot = COR_ESMERALDA
                    fonte_cel = ("Segoe UI", 9, "bold")
                elif pd.notna(val_ant) and val_atual < val_ant:
                    txt_pot = f"{val_atual:.1f}  ▼"
                    cor_pot = COR_AMBAR
                    fonte_cel = ("Segoe UI", 9, "bold")
                else:
                    txt_pot = f"{val_atual:.1f}"
                    cor_pot = COR_TEXTO_CLARO
                    fonte_cel = fonte_linha

                row_widgets[offset_col].config(
                    text=txt_pot,
                    fg=cor_pot,
                    bg=bg_base,
                    font=fonte_cel,
                )

    def tocar_alarme(self):
        def _som():
            for _ in range(4):
                winsound.Beep(1100, 350)
                winsound.Beep(1500, 350)
        threading.Thread(target=_som, daemon=True).start()

    def _habilitar_botoes_usina(self, usina):
        w = self.widgets_usinas[usina]
        w["btn_exec"].config(state="normal", bg=COR_ESMERALDA, fg=COR_FUNDO_PRINCIPAL, cursor="hand2")
        w["btn_nao_exec"].config(state="normal", bg=COR_AMBAR, fg=COR_FUNDO_PRINCIPAL, cursor="hand2")

    def _desabilitar_botoes_usina(self, usina):
        w = self.widgets_usinas[usina]
        w["btn_exec"].config(state="disabled", bg=COR_BTN_INATIVO_BG, fg=COR_BTN_INATIVO_FG, cursor="arrow")
        w["btn_nao_exec"].config(state="disabled", bg=COR_BTN_INATIVO_BG, fg=COR_BTN_INATIVO_FG, cursor="arrow")
        if usina in self.pendencias_ciencia:
            del self.pendencias_ciencia[usina]

    def _solicitar_comentario_breve(self, usina):
        dialogo_com = DialogoComentarioBreve(self.root, usina)
        self.root.wait_window(dialogo_com)
        return dialogo_com.comentario_final

    def solicitar_relatorio_pdf_manual(self):
        """Abre a janela de seleção de data e gera manualmente o Relatório PDP Consolidado em PDF."""
        dialogo = DialogoGerarRelatorioPDF(self.root)
        self.root.wait_window(dialogo)

        if not dialogo.data_selecionada:
            return

        dt_sel = dialogo.data_selecionada
        dt_sel_str = dt_sel.strftime("%d/%m/%Y")
        caminho_pdp_sel = obter_caminho_planilha_diaria(dt_sel)

        if not os.path.exists(caminho_pdp_sel):
            messagebox.showwarning(
                "Planilha Não Encontrada",
                f"Não foi localizada a planilha diária para {dt_sel_str}:\n\n{caminho_pdp_sel}",
                parent=self.root
            )
            return

        try:
            caminho_gerado = gerar_relatorio_diario_pdf(
                dt_sel_str,
                caminho_pdp_sel,
                CAMINHO_LOG,
                PASTA_BASE,
                CAMINHO_LOGO_COG,
                CAMINHO_LOGO_ALUPAR
            )
            self.alertas_disparados.add(f"PDF_GERADO_{dt_sel_str}")
            self.lbl_status_arquivo.config(
                text=f"✓ Relatório PDF gerado ({dt_sel_str}): {os.path.basename(caminho_gerado)}",
                fg=COR_CIANO
            )
            self.lbl_status_amanha.config(text="")
            self.root.after(6000, self._atualizar_rodape_sincronizacao)
            messagebox.showinfo(
                "Relatório PDP Consolidado",
                f"Relatório PDF do dia {dt_sel_str} gerado com sucesso!\n\nArquivo salvo em:\n{caminho_gerado}",
                parent=self.root
            )
        except Exception as e:
            self.lbl_status_arquivo.config(
                text=f"⚠ Erro ao gerar PDF ({dt_sel_str}): {str(e)[:50]}",
                fg=COR_CORAL
            )
            self.lbl_status_amanha.config(text="")
            self.root.after(8000, self._atualizar_rodape_sincronizacao)
            messagebox.showerror(
                "Erro ao Gerar PDF",
                f"Não foi possível gerar o relatório em PDF para {dt_sel_str}:\n\n{e}",
                parent=self.root
            )

    def solicitar_geracao_pdp_amanha(self):
        """Exibe o pop-up 'O PDP já foi consolidado pelo ONS?' e, se SIM, exporta o PDP de amanhã."""
        if self.auto_exportacao_em_andamento:
            self.lbl_status_arquivo.config(
                text="↻ Exportação do PDP já está em andamento, aguarde...",
                fg=COR_CIANO,
            )
            self.lbl_status_amanha.config(text="")
            return

        amanha = datetime.now().date() + timedelta(days=1)
        amanha_str = amanha.strftime("%d/%m/%Y")

        dialogo = DialogoConfirmacaoConsolidacaoONS(self.root, amanha_str)
        self.root.wait_window(dialogo)

        if not dialogo.confirmado:
            return

        self.auto_exportacao_em_andamento = True
        self.lbl_status_arquivo.config(
            text=f"↻ Gerando PDP do dia {amanha_str} em segundo plano...",
            fg=COR_CIANO,
        )
        self.lbl_status_amanha.config(text="")

        threading.Thread(
            target=self._rodar_vba_em_segundo_plano,
            args=(amanha, True),
            daemon=True,
        ).start()

    def registrar_nota_avulsa(self, usina):
        """Abre a janela 📝 para registrar uma nota operacional avulsa da usina diretamente no log."""
        agora = datetime.now()
        minuto_bloco = 0 if agora.minute < 30 else 30
        inicio_bloco = agora.replace(minute=minuto_bloco, second=0, microsecond=0)
        intervalo_str = formatar_intervalo_semi_hora(inicio_bloco)

        dialogo = DialogoNotaAvulsa(self.root, usina, intervalo_str)
        self.root.wait_window(dialogo)

        if dialogo.nota_salva:
            w = self.widgets_usinas[usina]
            pot_atual_txt = w["atual"].cget("text")
            pot_alvo_txt = w["alvo"].cget("text")
            resumo_estado = f"Geração atual: {pot_atual_txt} | Alvo: {pot_alvo_txt}"

            try:
                registrar_log_individual(
                    data_pdp=agora.strftime("%d/%m/%Y"),
                    usina=usina,
                    intervalo_atendimento=intervalo_str,
                    alteracao_programada=resumo_estado,
                    data_hora_ciencia=agora.strftime("%d/%m/%Y %H:%M:%S"),
                    ciencia_informada="Nota Operacional",
                    tipo_justificativa="Observação avulsa do operador",
                    justificativa_ons="-",
                    comentario_operador=dialogo.nota_salva,
                )
                self.lbl_status_arquivo.config(
                    text=f"✓ Nota registrada para {usina} às {agora.strftime('%H:%M:%S')}",
                    fg=COR_CIANO,
                )
                self.lbl_status_amanha.config(text="")
                self.root.after(4000, self._atualizar_rodape_sincronizacao)
            except Exception as e:
                messagebox.showerror(
                    "Erro ao Salvar Nota",
                    f"Não foi possível gravar a nota no arquivo de log:\n{e}",
                    parent=self.root,
                )

    def registrar_executada(self, usina):
        info = self.pendencias_ciencia.get(usina)
        if not info:
            return

        data_hora_ciencia = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        comentario = self._solicitar_comentario_breve(usina)

        if usina in self.retentativa_ons_pendente:
            del self.retentativa_ons_pendente[usina]

        registrar_log_individual(
            data_pdp=info["data_pdp"],
            usina=usina,
            intervalo_atendimento=info["intervalo_atendimento"],
            alteracao_programada=info["alteracao_programada"],
            data_hora_ciencia=data_hora_ciencia,
            ciencia_informada="Ciente / Manobra Executada",
            tipo_justificativa="Atendido conforme PDP",
            justificativa_ons="Não aplicável (PDP atendido)",
            comentario_operador=comentario
        )
        self._desabilitar_botoes_usina(usina)

    def registrar_nao_executada(self, usina):
        info = self.pendencias_ciencia.get(usina)
        if not info:
            return

        data_hora_ciencia = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        eh_reducao = info.get("eh_reducao", False)

        dialogo = DialogoJustificativa(self.root, usina, eh_reducao)
        self.root.wait_window(dialogo)

        if dialogo.motivo_selecionado:
            motivo = dialogo.motivo_selecionado

            if eh_reducao:
                if usina in self.retentativa_ons_pendente:
                    del self.retentativa_ons_pendente[usina]
                justificativa_ons_txt = "Não aplicável (Redução para otimização hídrica/operativa)"

            elif motivo == MOTIVO_ONS_BAIXA_CARGA:
                self.retentativa_ons_pendente[usina] = info["val_alvo_num"]
                justificativa_ons_txt = f"ONS já negou em {data_hora_ciencia} (baixa carga SIN) - Nova tentativa agendada"

            else:
                if usina in self.retentativa_ons_pendente:
                    del self.retentativa_ons_pendente[usina]
                dialogo_fonia = DialogoConfirmacaoFoniaONS(self.root, usina, info["resumo_potencia"])
                self.root.wait_window(dialogo_fonia)
                justificativa_ons_txt = dialogo_fonia.registro_validacao

            comentario = self._solicitar_comentario_breve(usina)

            registrar_log_individual(
                data_pdp=info["data_pdp"],
                usina=usina,
                intervalo_atendimento=info["intervalo_atendimento"],
                alteracao_programada=info["alteracao_programada"],
                data_hora_ciencia=data_hora_ciencia,
                ciencia_informada="Ciente / Manobra Não Executada",
                tipo_justificativa=motivo,
                justificativa_ons=justificativa_ons_txt,
                comentario_operador=comentario
            )
            self._desabilitar_botoes_usina(usina)

    def _atualizar_rodape_sincronizacao(self):
        """
        Atualiza visualmente o rodapé com o arquivo sincronizado (verde)
        e o status do dia seguinte: 'Carregado' em verde ou 'Pendente' em amarelo.
        """
        agora = datetime.now()
        hora_sync = agora.strftime("%H:%M:%S")
        amanha = agora.date() + timedelta(days=1)

        arq_hoje_nome = os.path.basename(obter_caminho_planilha_diaria(agora.date()))
        existe_amanha = os.path.exists(obter_caminho_planilha_diaria(amanha))

        data_amanha_str = amanha.strftime("%d/%m/%Y")
        status_amanha = "Carregado" if existe_amanha else "Pendente"

        self.lbl_status_arquivo.config(
            text=f"↻ {arq_hoje_nome} sincronizado às {hora_sync}",
            fg=COR_ESMERALDA
        )
        self.lbl_status_amanha.config(
            text=f"  |  PDP do dia {data_amanha_str} - {status_amanha}",
            fg=COR_ESMERALDA if existe_amanha else COR_AMBAR
        )

    def atualizar_dados_planilha(self, reagendar=True):
        try:
            self.df_dados = carregar_dados()
            self.assinatura_arquivos_atual = obter_assinatura_arquivos_diarios()
            self._atualizar_rodape_sincronizacao()
            self._atualizar_tabela_proximas_2h(datetime.now())
        except Exception as e:
            self.lbl_status_arquivo.config(
                text=f"⚠ Erro ao ler programação diária: {str(e)[:65]}",
                fg=COR_CORAL
            )
            self.lbl_status_amanha.config(text="")

        if reagendar:
            self.root.after(INTERVALO_LEITURA_PLANILHA_SEG * 1000, self.atualizar_dados_planilha)

    def _rodar_vba_em_segundo_plano(self, data_alvo, origem_manual=False):
        """
        Abre a planilha 'DD - Propostas Curvas de Geração_Validações.xlsm' correspondente
        à data alvo em modo invisível, roda a macro VBA (sobrescrevendo se já existir)
        e registra no log (como manual se acionado pelo botão, ou automático às 23h15).
        """
        pythoncom.CoInitialize()
        excel = None
        wb = None
        try:
            caminho_origem = obter_caminho_planilha_consolidado(data_alvo)
            caminho_destino_esperado = obter_caminho_planilha_diaria(data_alvo)

            if not os.path.exists(caminho_origem):
                self.root.after(
                    0,
                    lambda: (
                        self.lbl_status_arquivo.config(
                            text=f"⚠ Arquivo de origem não encontrado: {os.path.basename(caminho_origem)}",
                            fg=COR_CORAL,
                        ),
                        self.lbl_status_amanha.config(text=""),
                        self.root.after(6000, self._atualizar_rodape_sincronizacao),
                    ),
                )
                return

            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False

            # Abre em modo somente leitura para evitar bloqueio na rede
            wb = excel.Workbooks.Open(caminho_origem, ReadOnly=True)
            excel.Application.Run(f"'{wb.Name}'!{NOME_MACRO_VBA}")

            wb.Close(SaveChanges=False)
            wb = None
            excel.Quit()
            excel = None

            # Confirma se o arquivo alvo está na pasta anual e registra no log
            if os.path.exists(caminho_destino_esperado):
                self.ignorando_deteccao_manual = True
                momento_execucao = datetime.now()
                if origem_manual:
                    registrar_log_geracao_manual_pdp(momento_execucao, data_alvo)
                else:
                    registrar_log_geracao_automatica_pdp(momento_execucao, data_alvo)
                self.root.after(0, lambda: self.atualizar_dados_planilha(reagendar=False))
        except Exception as e:
            erro_msg = str(e)[:65]
            self.root.after(
                0,
                lambda: (
                    self.lbl_status_arquivo.config(
                        text=f"⚠ Falha na exportação/log: {erro_msg}",
                        fg=COR_CORAL,
                    ),
                    self.lbl_status_amanha.config(text=""),
                    self.root.after(6000, self._atualizar_rodape_sincronizacao),
                ),
            )
        finally:
            try:
                if wb is not None:
                    wb.Close(SaveChanges=False)
                if excel is not None:
                    excel.Quit()
            except Exception:
                pass
            self.auto_exportacao_em_andamento = False
            pythoncom.CoUninitialize()

    def acionar_auto_exportacao_vba(self, agora):
        """
        Dispara silenciosamente a exportação do PDP do dia seguinte a partir das 23h15.
        Se o PC estava suspenso no horário exato, executa assim que acordar antes da virada do dia.
        """
        hora_prog, min_prog = HORARIO_AUTO_EXPORTACAO_PDP
        if (agora.hour, agora.minute) < (hora_prog, min_prog):
            return

        data_alvo = agora.date() + timedelta(days=DIAS_DESLOCAMENTO_AUTO_EXPORTACAO)
        chave_auto = f"AUTO_EXPORT_VBA_{data_alvo.strftime('%Y-%m-%d')}"

        if chave_auto in self.alertas_disparados or self.auto_exportacao_em_andamento:
            return

        self.alertas_disparados.add(chave_auto)
        self.auto_exportacao_em_andamento = True
        threading.Thread(
            target=self._rodar_vba_em_segundo_plano,
            args=(data_alvo, False),
            daemon=True
        ).start()

    def verificar_pdp_dia_seguinte(self, agora):
        """Alerta nos horários definidos caso o arquivo PDP do dia seguinte ainda não tenha sido exportado."""
        if (agora.hour, agora.minute) not in HORARIOS_COBRANCA_PDP_AMANHA:
            return

        amanha = agora.date() + timedelta(days=1)
        chave_aviso = f"COBRANCA_PDP_{amanha.strftime('%Y-%m-%d')}_{agora.hour:02d}:{agora.minute:02d}"

        if chave_aviso in self.alertas_disparados:
            return

        caminho_amanha = obter_caminho_planilha_diaria(amanha)
        nome_arq_amanha = os.path.basename(caminho_amanha)
        pasta_ano_nome = f"{amanha.strftime('%Y')}_PDP_Consolidado"

        if not os.path.exists(caminho_amanha):
            self.alertas_disparados.add(chave_aviso)
            self.tocar_alarme()
            self.root.deiconify()
            self.root.lift()

            msg_cobranca = [
                f"• PENDÊNCIA DE EXPORTAÇÃO DO PDP ({amanha.strftime('%d/%m/%Y')})\n"
                f"   O arquivo '{nome_arq_amanha}' ainda não foi localizado na pasta '{pasta_ano_nome}'.\n"
                f"   Por favor, clique no botão 'Gerar PDP do dia {amanha.strftime('%d/%m/%Y')}' após a consolidação pelo ONS."
            ]
            PopupAlertaGrande(self.root, msg_cobranca)

    def loop_relogio(self):
        agora = datetime.now()
        self.lbl_data.config(text=agora.strftime("%d/%m/%Y"))
        self.lbl_hora.config(text=agora.strftime("%H:%M:%S"))

        # Mantém o texto do botão inferior sempre atualizado para o dia posterior à data vigente
        amanha_str = (agora.date() + timedelta(days=1)).strftime("%d/%m/%Y")
        texto_btn_esperado = f"Gerar PDP do dia {amanha_str}"
        if self.btn_gerar_pdp_amanha.cget("text") != texto_btn_esperado:
            self.btn_gerar_pdp_amanha.config(text=texto_btn_esperado)

        # Reforça periodicamente a sinalização de sistema ativo para o Windows
        if agora.second == 0:
            impedir_suspensao_windows()

        # Detecta instantaneamente (a cada 1s) se o arquivo diário foi criado ou atualizado na rede
        nova_assinatura = obter_assinatura_arquivos_diarios()
        if self.assinatura_arquivos_atual is not None and nova_assinatura != self.assinatura_arquivos_atual:
            mtime_amanha_antigo = self.assinatura_arquivos_atual[1][1]
            mtime_amanha_novo = nova_assinatura[1][1]

            self.atualizar_dados_planilha(reagendar=False)

            # Se o arquivo do dia seguinte foi gerado ou atualizado externamente pelo Excel
            if (
                mtime_amanha_novo is not None
                and mtime_amanha_novo != mtime_amanha_antigo
                and not self.auto_exportacao_em_andamento
                and not self.ignorando_deteccao_manual
            ):
                try:
                    amanha = agora.date() + timedelta(days=1)
                    registrar_log_geracao_manual_pdp(agora, amanha)
                except Exception as e:
                    self.lbl_status_arquivo.config(
                        text=f"⚠ Erro ao gravar log manual no CSV: {str(e)[:55]}",
                        fg=COR_CORAL,
                    )

            self.ignorando_deteccao_manual = False

        # 1. Gera/sobrescreve silenciosamente o PDP do dia seguinte a partir das 23h15 e registra no log
        self.acionar_auto_exportacao_vba(agora)

        # 2. Rede de segurança: cobra o operador às 21h, 22h e 23h se o arquivo ainda estiver pendente
        self.verificar_pdp_dia_seguinte(agora)

        # 3. Geração automática do Relatório Diário (a partir das 23:55 ou ao acordar se ontem ficou pendente)
        datas_verificar_pdf = []
        if (agora.hour, agora.minute) >= (23, 55):
            datas_verificar_pdf.append(agora.date())

        ontem = agora.date() - timedelta(days=1)
        datas_verificar_pdf.append(ontem)

        for dt_pdf in datas_verificar_pdf:
            dt_pdf_str = dt_pdf.strftime("%d/%m/%Y")
            chave_pdf = f"PDF_GERADO_{dt_pdf_str}"
            if chave_pdf in self.alertas_disparados:
                continue

            caminho_pdf_esperado = obter_caminho_pdf_diario(PASTA_BASE, dt_pdf)
            caminho_pdp_ref = obter_caminho_planilha_diaria(dt_pdf)

            if not os.path.exists(caminho_pdf_esperado) and os.path.exists(caminho_pdp_ref):
                self.alertas_disparados.add(chave_pdf)
                try:
                    caminho_gerado = gerar_relatorio_diario_pdf(
                        dt_pdf_str, caminho_pdp_ref, CAMINHO_LOG, PASTA_BASE, CAMINHO_LOGO_COG, CAMINHO_LOGO_ALUPAR
                    )
                    self.lbl_status_arquivo.config(
                        text=f"✓ Relatório PDF gerado ({dt_pdf_str}): {os.path.basename(caminho_gerado)}",
                        fg=COR_CIANO
                    )
                    self.lbl_status_amanha.config(text="")
                    self.root.after(6000, self._atualizar_rodape_sincronizacao)
                except Exception as e:
                    self.lbl_status_arquivo.config(
                        text=f"⚠ Erro ao gerar PDF ({dt_pdf_str}): {str(e)[:50]}",
                        fg=COR_CORAL
                    )
                    self.lbl_status_amanha.config(text="")
                    self.root.after(8000, self._atualizar_rodape_sincronizacao)
            elif os.path.exists(caminho_pdf_esperado):
                self.alertas_disparados.add(chave_pdf)
                self._atualizar_rodape_sincronizacao()

        minuto_bloco = 0 if agora.minute < 30 else 30
        prox_semi_hora = agora.replace(minute=minuto_bloco, second=0, microsecond=0) + timedelta(minutes=30)
        seg_restantes = int((prox_semi_hora - agora).total_seconds())
        min_restantes = seg_restantes // 60

        self.lbl_contagem_txt.config(text=f"Próxima semi-hora ({prox_semi_hora.strftime('%H:%M')}) em: ")
        self.lbl_contagem_tempo.config(text=f"{min_restantes}m {seg_restantes % 60}s")

        # Atualiza a mini-tabela das próximas 2h (desliza automaticamente ao virar a semi-hora)
        self._atualizar_tabela_proximas_2h(agora)

        if self.df_dados is not None:
            novos_alertas_texto = []

            for usina in USINAS:
                w = self.widgets_usinas[usina]
                dados_degrau = buscar_proximo_degrau_usina(self.df_dados, agora, usina)

                if dados_degrau is None:
                    w["atual"].config(text="VAZIO")
                    w["alvo"].config(text="VAZIO")
                    w["rampa"].config(text="Início: -")
                    w["detalhe"].config(text="Sem dados na planilha")
                    w["status"].config(text="SEM DADOS", fg=COR_AMBAR, bg=COR_AMBAR_ESCURO, highlightbackground=COR_AMBAR)
                    continue

                val_atual = dados_degrau["val_atual"]
                val_prox = dados_degrau["val_prox_semi_hora"]
                val_alvo = dados_degrau["val_alvo"]
                eh_reducao = dados_degrau["eh_reducao"]
                ts_virada = dados_degrau["ts_virada"]
                ts_manobra = dados_degrau["ts_inicio_manobra"]
                ts_alerta = dados_degrau["ts_alerta"]
                duracao_total = dados_degrau["duracao_total_min"]
                obs_manobra = dados_degrau["obs_manobra"]

                w["atual"].config(text=f"{val_atual:.1f} MW")
                w["alvo"].config(text=f"{val_alvo:.1f} MW")

                if val_alvo > LIMITES_NOMINAIS[usina]:
                    w["status"].config(text="ACIMA NOMINAL!", fg=COR_CORAL, bg="#3B1219", highlightbackground=COR_CORAL)
                    w["rampa"].config(text="Início: -")
                    w["detalhe"].config(text="Valor > Nominal")
                    continue

                # 1. Degrau futuro programado na planilha
                if ts_manobra is not None and val_atual != val_alvo:
                    if usina in self.retentativa_ons_pendente and val_prox != self.retentativa_ons_pendente[usina]:
                        del self.retentativa_ons_pendente[usina]

                    hora_manobra_str = ts_manobra.strftime("%H:%M")
                    hora_virada_str = ts_virada.strftime("%H:%M")
                    intervalo_str = formatar_intervalo_semi_hora(ts_virada)
                    w["rampa"].config(text=f"Início: {hora_manobra_str} ({duracao_total} min)")
                    w["detalhe"].config(text=obs_manobra)
                    w["seta"].config(text="  ↘  " if eh_reducao else "  ↗  ", fg=COR_AMBAR if eh_reducao else COR_ESMERALDA)

                    if agora >= ts_alerta:
                        tipo_label = "REDUZIR" if eh_reducao else "ELEVAR"
                        seta_st = "▼" if eh_reducao else "▲"
                        cor_st = COR_AMBAR if eh_reducao else COR_ESMERALDA
                        bg_st = COR_AMBAR_ESCURO if eh_reducao else COR_ESMERALDA_ESCURO

                        w["status"].config(
                            text=f"{seta_st} {tipo_label} → {hora_virada_str}",
                            fg=cor_st, bg=bg_st, highlightbackground=cor_st
                        )
                        w["filete"].config(bg=cor_st)

                        chave_unica = f"{usina}_{ts_virada.strftime('%Y-%m-%d %H:%M')}"

                        if chave_unica not in self.alertas_disparados:
                            self.alertas_disparados.add(chave_unica)
                            resumo_pot = f"{val_atual:.1f} MW -> {val_alvo:.1f} MW"
                            alteracao_prog_str = f"Início manobra às {hora_manobra_str} | {resumo_pot} ({obs_manobra})"

                            self.pendencias_ciencia[usina] = {
                                "data_pdp": ts_virada.strftime("%d/%m/%Y"),
                                "intervalo_atendimento": intervalo_str,
                                "alteracao_programada": alteracao_prog_str,
                                "resumo_potencia": resumo_pot,
                                "eh_reducao": eh_reducao,
                                "val_alvo_num": val_alvo
                            }
                            self._habilitar_botoes_usina(usina)

                            novos_alertas_texto.append(
                                f"• {usina} ({tipo_label}): {resumo_pot}  |  Intervalo: {intervalo_str}\n"
                                f"   Início da Manobra: {hora_manobra_str}  |  Regra: {obs_manobra}"
                            )
                    else:
                        w["status"].config(
                            text=f"PROGRAMADO {hora_virada_str}",
                            fg=COR_CIANO, bg="#0C2E45", highlightbackground=COR_CIANO
                        )
                        w["filete"].config(bg=COR_CIANO)

                # 2. Retentativa pendente após negativa do ONS por baixa carga no SIN
                elif usina in self.retentativa_ons_pendente:
                    alvo_pendente = self.retentativa_ons_pendente[usina]

                    if val_prox is not None and val_prox < alvo_pendente:
                        del self.retentativa_ons_pendente[usina]
                        w["rampa"].config(text="Início: -")
                        w["detalhe"].config(text="Sem variação prevista")
                        w["seta"].config(text="  →  ", fg=COR_CIANO)
                        w["status"].config(text="MANTÉM", fg=COR_ESMERALDA, bg=COR_ESMERALDA_ESCURO, highlightbackground=COR_ESMERALDA)
                        w["filete"].config(bg=COR_ESMERALDA)
                    else:
                        hora_prox_str = prox_semi_hora.strftime("%H:%M")
                        intervalo_str = formatar_intervalo_semi_hora(prox_semi_hora)
                        ts_tentativa = prox_semi_hora - timedelta(minutes=ANTECEDENCIA_PADRAO_MIN)
                        hora_tentativa_str = ts_tentativa.strftime("%H:%M")

                        w["alvo"].config(text=f"{alvo_pendente:.1f} MW")
                        w["seta"].config(text="  ↗  ", fg=COR_AMBAR)
                        w["rampa"].config(text=f"Início: {hora_tentativa_str} (10 min)")
                        w["detalhe"].config(text="Nova tentativa elevação (ONS)")
                        w["status"].config(text=f"RETENTATIVA {hora_prox_str}", fg=COR_AMBAR, bg=COR_AMBAR_ESCURO, highlightbackground=COR_AMBAR)
                        w["filete"].config(bg=COR_AMBAR)

                        if min_restantes <= ANTECEDENCIA_PADRAO_MIN:
                            chave_retentativa = f"{usina}_RETENTATIVA_{prox_semi_hora.strftime('%Y-%m-%d %H:%M')}"
                            if chave_retentativa not in self.alertas_disparados:
                                self.alertas_disparados.add(chave_retentativa)
                                resumo_pot = f"Retentativa elevação -> {alvo_pendente:.1f} MW"
                                alteracao_prog_str = f"Início manobra às {hora_tentativa_str} | {resumo_pot} (Nova consulta ONS)"

                                self.pendencias_ciencia[usina] = {
                                    "data_pdp": prox_semi_hora.strftime("%d/%m/%Y"),
                                    "intervalo_atendimento": intervalo_str,
                                    "alteracao_programada": alteracao_prog_str,
                                    "resumo_potencia": resumo_pot,
                                    "eh_reducao": False,
                                    "val_alvo_num": alvo_pendente
                                }
                                self._habilitar_botoes_usina(usina)

                                novos_alertas_texto.append(
                                    f"• {usina} (NOVA TENTATIVA ONS): Meta programada {alvo_pendente:.1f} MW  |  Intervalo: {intervalo_str}\n"
                                    f"   Motivo anterior: {MOTIVO_ONS_BAIXA_CARGA} — Realizar nova consulta ao ONS."
                                )

                # 3. Operação normal sem alteração
                else:
                    w["rampa"].config(text="Início: -")
                    w["detalhe"].config(text="Sem variação prevista")
                    w["seta"].config(text="  →  ", fg=COR_CIANO)
                    w["status"].config(text="MANTÉM", fg=COR_ESMERALDA, bg=COR_ESMERALDA_ESCURO, highlightbackground=COR_ESMERALDA)
                    w["filete"].config(bg=COR_ESMERALDA)

            if novos_alertas_texto:
                self.tocar_alarme()
                self.root.deiconify()
                self.root.lift()
                PopupAlertaGrande(self.root, novos_alertas_texto)

            if self.pendencias_ciencia:
                cor_atual = self.root.cget("bg")
                self.root.configure(bg=COR_FUNDO_ALERTA if cor_atual == COR_FUNDO_PRINCIPAL else COR_FUNDO_PRINCIPAL)
            else:
                self.root.configure(bg=COR_FUNDO_PRINCIPAL)

        self.root.after(1000, self.loop_relogio)


if __name__ == "__main__":
    root = tk.Tk()
    app = MonitorPDOApp(root)
    root.mainloop()