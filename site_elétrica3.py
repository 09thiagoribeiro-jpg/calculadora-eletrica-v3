import math
import json
import streamlit as st
from fpdf import FPDF
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from io import BytesIO

# ==============================================================================
# 1. CONFIGURAÇÃO DA PÁGINA E ESTILIZAÇÃO CSS MODERNA
# ==============================================================================
st.set_page_config(
    page_title="Ribeiro Elétrica Pro | Engenharia NBR 5410",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded"
)

def aplicar_estilo_moderno():
    st.markdown("""
        <style>
        /* Importação de Fonte Moderna */
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
        
        html, body, [class*="css"] {
            font-family: 'Inter', sans-serif;
        }

        /* Fundo e containers */
        .main {
            background-color: #0b0f19;
        }

        /* Banner Principal */
        .hero-banner {
            background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
            padding: 28px 32px;
            border-radius: 16px;
            margin-bottom: 24px;
            border: 1px solid #334155;
            border-left: 6px solid #0284c7;
            box-shadow: 0 10px 25px -5px rgba(0, 0, 0, 0.4);
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
        }
        .hero-title {
            margin: 0;
            font-size: 28px;
            font-weight: 800;
            letter-spacing: 0.5px;
            color: #f8fafc;
        }
        .hero-title span {
            color: #38bdf8;
        }
        .hero-subtitle {
            margin: 6px 0 0 0;
            color: #94a3b8;
            font-size: 14px;
            font-weight: 500;
        }
        .nbr-badge {
            background-color: rgba(2, 132, 199, 0.15);
            color: #38bdf8;
            border: 1px solid #0284c7;
            padding: 8px 16px;
            border-radius: 999px;
            font-size: 12px;
            font-weight: 700;
            letter-spacing: 0.8px;
        }

        /* Cards de KPI / Métricas */
        .kpi-card {
            background-color: #111827;
            border: 1px solid #1f2937;
            border-radius: 12px;
            padding: 16px;
            text-align: center;
            box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.2);
        }
        .kpi-label {
            color: #9ca3af;
            font-size: 12px;
            font-weight: 600;
            text-transform: uppercase;
            letter-spacing: 0.5px;
        }
        .kpi-value {
            color: #f3f4f6;
            font-size: 22px;
            font-weight: 800;
            margin-top: 4px;
        }
        .kpi-sub {
            color: #38bdf8;
            font-size: 11px;
            margin-top: 2px;
            font-weight: 500;
        }

        /* Cards de Circuitos */
        .circuit-card {
            background-color: #111827;
            border: 1px solid #1f2937;
            border-left: 4px solid #38bdf8;
            padding: 16px;
            border-radius: 10px;
            margin-bottom: 12px;
            transition: transform 0.15s ease;
        }
        .circuit-card-220 {
            border-left: 4px solid #f59e0b;
        }
        .circuit-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 8px;
        }
        .circuit-title {
            font-weight: 700;
            font-size: 15px;
            color: #f8fafc;
        }
        .badge-127 {
            background-color: rgba(56, 189, 248, 0.15);
            color: #38bdf8;
            padding: 3px 8px;
            border-radius: 6px;
            font-size: 11px;
            font-weight: 700;
        }
        .badge-220 {
            background-color: rgba(245, 158, 11, 0.15);
            color: #fbbf24;
            padding: 3px 8px;
            border-radius: 6px;
            font-size: 11px;
            font-weight: 700;
        }
        .badge-dr {
            background-color: rgba(16, 185, 129, 0.15);
            color: #34d399;
            padding: 3px 8px;
            border-radius: 6px;
            font-size: 11px;
            font-weight: 600;
        }

        /* Tela de Login */
        .login-box {
            max-width: 420px;
            margin: 60px auto 20px auto;
            background: linear-gradient(145deg, #0f172a, #1e293b);
            padding: 35px;
            border-radius: 16px;
            border: 1px solid #334155;
            text-align: center;
            box-shadow: 0 20px 25px -5px rgba(0, 0, 0, 0.5);
        }
        </style>
    """, unsafe_allow_html=True)

aplicar_estilo_moderno()

# ==============================================================================
# 2. SISTEMA DE SEGURANÇA E LOGIN CORPORATIVO
# ==============================================================================
if "autenticado" not in st.session_state:
    st.session_state.autenticado = False

if not st.session_state.autenticado:
    st.markdown("""
        <div class="login-box">
            <div style="font-size: 46px; margin-bottom: 10px;">⚡</div>
            <h2 style="color: #ffffff; margin: 0; font-weight: 800;">RIBEIRO ELÉTRICA <span style="color: #38bdf8;">PRO</span></h2>
            <p style="color: #94a3b8; font-size: 13px; margin-top: 6px;">Plataforma de Dimensionamento e Laudos Técnicos<br>Conformidade ABNT NBR 5410</p>
        </div>
    """, unsafe_allow_html=True)
    
    col_l1, col_l2, col_l3 = st.columns([1, 1.2, 1])
    with col_l2:
        senha = st.text_input("Chave de Acesso do Projetista:", type="password", placeholder="Digite sua senha...")
        if st.button("🔓 Acessar Sistema", use_container_width=True, type="primary"):
            if senha == "mudar123":
                st.session_state.autenticado = True
                st.rerun()
            else:
                st.error("Credencial inválida. Verifique sua senha de acesso.")
    st.stop()

# ==============================================================================
# 3. INICIALIZAÇÃO DE VARIÁVEIS DE SESSÃO
# ==============================================================================
if "comodos" not in st.session_state:
    st.session_state.comodos = []
if "tues_temporarias" not in st.session_state:
    st.session_state.tues_temporarias = []
if "comodos_contagem" not in st.session_state:
    st.session_state.comodos_contagem = {}

# ==============================================================================
# 4. FUNÇÕES AUXILIARES DE GERAÇÃO DE DOCUMENTOS (PDF + UNIFILAR & WORD)
# ==============================================================================
def limpar_texto_pdf(texto):
    """Garante compatibilidade de caracteres com fontes padrão FPDF."""
    substituicoes = {
        "²": "2", "³": "3", "—": "-", "–": "-", "•": "-",
        "á": "a", "à": "a", "ã": "a", "â": "a", "Á": "A", "Ã": "A", "Â": "A",
        "é": "e", "ê": "e", "É": "E", "Ê": "E",
        "í": "i", "Í": "I",
        "ó": "o", "ô": "o", "õ": "o", "Ó": "O", "Ô": "O", "Õ": "O",
        "ú": "u", "ü": "u", "Ú": "U",
        "ç": "c", "Ç": "C", "°": "o"
    }
    for k, v in substituicoes.items():
        texto = texto.replace(k, v)
    return texto.encode('latin-1', 'replace').decode('latin-1')

def desenhar_simbolo_disjuntor(pdf, x, y, vertical=True, cor=(30, 41, 59)):
    """Desenha símbolo normativo de disjuntor termomagnético no diagrama unifilar."""
    pdf.set_draw_color(*cor)
    pdf.set_line_width(0.45)
    if vertical:
        # Bolinhas superior e inferior
        pdf.ellipse(x - 1.1, y - 5.5, 2.2, 2.2)
        pdf.ellipse(x - 1.1, y + 3.3, 2.2, 2.2)
        # Arco do disjuntor à direita
        pdf.line(x + 0.8, y - 4.4, x + 3.2, y - 1.5)
        pdf.line(x + 3.2, y - 1.5, x + 3.2, y + 1.5)
        pdf.line(x + 3.2, y + 1.5, x + 0.8, y + 4.4)
        # Traço térmico/magnético
        pdf.line(x + 3.2, y, x + 5.2, y)

def gerar_pdf_completo(cliente, obra, responsavel, registro, concessionaria, circuitos, padrao, inc_padrao, protecao):
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    
    # --- PÁGINA 1: LAUDO TÉCNICO E MEMÓRIA DE CÁLCULO ---
    pdf.add_page()
    
    # Cabeçalho Institucional
    pdf.set_fill_color(15, 23, 42)
    pdf.rect(10, 10, 190, 24, 'F')
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 13)
    pdf.set_xy(10, 13)
    pdf.cell(190, 7, "MEMORIAL TECNICO E DIAGRAMA UNIFILAR ELETRICO", ln=True, align="C")
    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_text_color(148, 163, 184)
    pdf.cell(190, 5, "Dimensionamento em conformidade com a ABNT NBR 5410 e Normas da Concessionaria Local", ln=True, align="C")
    
    pdf.set_text_color(15, 23, 42)
    pdf.set_xy(10, 38)
    
    # Bloco de Dados do Projeto
    pdf.set_fill_color(241, 245, 249)
    pdf.rect(10, 38, 190, 24, 'F')
    pdf.set_font("Helvetica", "B", 9.5)
    pdf.set_xy(13, 40)
    pdf.cell(184, 5, limpar_texto_pdf(f"CLIENTE: {cliente.upper() if cliente else 'NAO INFORMADO'}"), ln=True)
    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_x(13)
    pdf.cell(184, 5, limpar_texto_pdf(f"Endereco da Obra: {obra if obra else 'Nao informado'}"), ln=True)
    pdf.set_x(13)
    pdf.cell(184, 5, limpar_texto_pdf(f"Responsavel Tecnico: {responsavel if responsavel else 'Nao informado'} | Registro Profissional: {registro if registro else 'Nao informado'}"), ln=True)
    pdf.set_x(13)
    pdf.cell(184, 5, limpar_texto_pdf(f"Concessionaria / Norma Regional: {concessionaria}"), ln=True)
    pdf.ln(5)

    # Padrão de Entrada
    if inc_padrao:
        pdf.set_font("Helvetica", "B", 10.5)
        pdf.set_text_color(2, 132, 199)
        pdf.cell(190, 7, "1. PADRAO DE ENTRADA E PROTECAO GERAL DO QGD", ln=True)
        pdf.set_text_color(30, 41, 59)
        pdf.set_font("Helvetica", "", 9)
        pdf.cell(190, 5, limpar_texto_pdf(f"- Fornecimento: {padrao['tipo']} | Demanda Diversificada: {padrao['demanda_kva']:.2f} kVA | Motivo: {padrao['motivo']}"), ln=True)
        pdf.cell(190, 5, limpar_texto_pdf(f"- Disjuntor Geral de Entrada: {padrao['disjuntor']} A ({padrao['polos_geral']}) | Ramal de Entrada: Cabo Cobre {padrao['cabo']} mm2"), ln=True)
        pdf.cell(190, 5, limpar_texto_pdf(f"- Protecao Contra Surtos e Choques: {protecao['qtd_dps']}x DPS Classe II (45kA / 275V) + 1x IDR Geral {protecao['idr_polos']} {protecao['idr_amperagem']}A (30mA)"), ln=True)
        pdf.ln(4)

    # Tabela de Circuitos Terminais
    pdf.set_font("Helvetica", "B", 10.5)
    pdf.set_text_color(2, 132, 199)
    pdf.cell(190, 7, "2. QUADRO DE CARGAS E DIMENSIONAMENTO DOS CIRCUITOS (ABNT NBR 5410)", ln=True)
    
    # Cabeçalho da Tabela
    pdf.set_fill_color(15, 23, 42)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 7.5)
    headers = [("Circ.", 12), ("Descricao do Circuito", 64), ("Tensao", 16), ("Pot (VA)", 18), ("Ib (A)", 15), ("Cabo", 17), ("Disjuntor", 24), ("dV (%)", 12), ("DR", 12)]
    for h_txt, h_w in headers:
        pdf.cell(h_w, 7, h_txt, border=1, align="C", fill=True)
    pdf.ln()

    pdf.set_text_color(30, 41, 59)
    pdf.set_font("Helvetica", "", 7.5)
    for idx, circ in enumerate(circuitos):
        fill = idx % 2 == 1
        pdf.set_fill_color(248, 250, 252) if fill else pdf.set_fill_color(255, 255, 255)
        nome_curto = limpar_texto_pdf(circ['nome'])[:38]
        disj_str = f"{circ['disjuntor']}A ({circ['polos_short']})"
        dr_str = "SIM" if "OBRIG" in circ['dr'] else "OPC"
        
        pdf.cell(12, 6, f"C{circ['numero']}", border=1, align="C", fill=fill)
        pdf.cell(64, 6, f" {nome_curto}", border=1, align="L", fill=fill)
        pdf.cell(16, 6, f"{circ['tensao']}V", border=1, align="C", fill=fill)
        pdf.cell(18, 6, f"{circ['potencia']:.0f}", border=1, align="C", fill=fill)
        pdf.cell(15, 6, f"{circ['corrente']:.1f}", border=1, align="C", fill=fill)
        pdf.cell(17, 6, f"{circ['bitola']} mm2", border=1, align="C", fill=fill)
        pdf.cell(24, 6, disj_str, border=1, align="C", fill=fill)
        pdf.cell(12, 6, f"{circ['queda_tensao']:.2f}%", border=1, align="C", fill=fill)
        pdf.cell(12, 6, dr_str, border=1, align="C", fill=fill)
        pdf.ln()

    # --- PÁGINA 2: DIAGRAMA UNIFILAR DO QUADRO DE DISTRIBUIÇÃO (PAISAGEM) ---
    pdf.add_page(orientation="L")
    
    # Moldura Técnica de Engenharia (Prancha A4 Paisagem: 297 x 210 mm)
    pdf.set_draw_color(15, 23, 42)
    pdf.set_line_width(0.6)
    pdf.rect(8, 8, 281, 194)
    
    # Carimbo Técnico no canto inferior direito
    pdf.set_fill_color(241, 245, 249)
    pdf.rect(189, 174, 100, 28, 'DF')
    pdf.set_font("Helvetica", "B", 8)
    pdf.set_text_color(15, 23, 42)
    pdf.set_xy(191, 176)
    pdf.cell(96, 4, "DIAGRAMA UNIFILAR - QGD RESIDENCIAL", ln=True)
    pdf.set_font("Helvetica", "", 7)
    pdf.set_x(191)
    pdf.cell(96, 4, limpar_texto_pdf(f"Cliente: {cliente if cliente else 'Nao informado'}"), ln=True)
    pdf.set_x(191)
    pdf.cell(96, 4, limpar_texto_pdf(f"Resp. Tec.: {responsavel if responsavel else 'Nao informado'} | Reg: {registro}"), ln=True)
    pdf.set_x(191)
    pdf.cell(96, 4, limpar_texto_pdf(f"Padrao: {padrao['tipo']} ({padrao['disjuntor']}A) | Norma: ABNT NBR 5410"), ln=True)

    # Título Superior do Diagrama
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(15, 23, 42)
    pdf.set_xy(14, 12)
    pdf.cell(200, 6, limpar_texto_pdf(f"ESQUEMA UNIFILAR DO QUADRO GERAL DE DISTRIBUICAO (QGD) - {padrao['tipo'].upper()}"), ln=True)

    # --- DESENHO DO RAMAL DE ENTRADA E DISJUNTOR GERAL ---
    x_entrada = 42
    pdf.set_draw_color(30, 41, 59)
    pdf.set_line_width(0.6)
    pdf.line(x_entrada, 24, x_entrada, 34)  # Linha superior vinda do medidor
    
    pdf.set_font("Helvetica", "", 8)
    pdf.set_text_color(71, 85, 105)
    pdf.set_xy(x_entrada + 4, 24)
    tensao_rede_txt = "Rede 127/220 V" if padrao['tipo'] != "Monofásico" else "Rede 127 V (F+N+T)"
    pdf.cell(50, 4, f"{tensao_rede_txt} | Cabo {padrao['cabo']} mm2")

    # Disjuntor Geral
    desenhar_simbolo_disjuntor(pdf, x_entrada, 39.5)
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.set_text_color(15, 23, 42)
    pdf.set_xy(x_entrada + 7, 37)
    pdf.cell(55, 5, limpar_texto_pdf(f"Geral {padrao['disjuntor']} A ({padrao['polos_short']})"))

    # Linha do Disjuntor Geral até o Barramento Principal
    pdf.set_draw_color(30, 41, 59)
    pdf.set_line_width(0.6)
    pdf.line(x_entrada, 45, x_entrada, 58)

    # --- BARRAMENTO PRINCIPAL (VERMELHO - IGUAL À IMAGEM DE REFERÊNCIA) ---
    total_colunas = len(circuitos) + 3  # +1 para DPS, +2 para Reservas
    x_inicio_barra = 22
    x_fim_barra = 274
    y_barra = 58

    pdf.set_draw_color(220, 38, 38)  # Vermelho destaque
    pdf.set_line_width(1.6)
    pdf.line(x_inicio_barra, y_barra, x_fim_barra, y_barra)

    # Espaçamento dinâmico entre saídas
    espaco = (x_fim_barra - x_inicio_barra - 16) / max(total_colunas - 1, 1)
    espaco = min(espaco, 24)  # Limite máximo para não ficar muito espalhado

    # 1. SAÍDA DO DPS + ATERRAMENTO (PRIMEIRA POSIÇÃO À ESQUERDA)
    x_dps = x_inicio_barra + 8
    pdf.set_draw_color(30, 41, 59)
    pdf.set_line_width(0.5)
    pdf.line(x_dps, y_barra, x_dps, 72)
    
    # Caixinha do DPS com seta para baixo
    pdf.rect(x_dps - 3.5, 72, 7, 11)
    pdf.line(x_dps, 74, x_dps, 81)
    pdf.line(x_dps - 1.5, 79, x_dps, 81)
    pdf.line(x_dps + 1.5, 79, x_dps, 81)
    
    # Linha até símbolo de Terra (PE)
    pdf.line(x_dps, 83, x_dps, 91)
    pdf.line(x_dps - 4.5, 91, x_dps + 4.5, 91)
    pdf.line(x_dps - 3.0, 93, x_dps + 3.0, 93)
    pdf.line(x_dps - 1.5, 95, x_dps + 1.5, 95)
    
    pdf.set_font("Helvetica", "B", 8)
    pdf.set_text_color(15, 23, 42)
    pdf.set_xy(x_dps - 10, 98)
    pdf.cell(20, 4, "DPS", align="C")
    pdf.set_font("Helvetica", "", 6.5)
    pdf.set_text_color(100, 116, 139)
    pdf.set_xy(x_dps - 10, 102)
    pdf.cell(20, 4, f"{protecao['qtd_dps']}x 45kA", align="C")

    # 2. BLOCO DE IDR 30mA (SEPARADO PARA CIRCUITOS COM DR OBRIGATÓRIO)
    circs_sem_dr = [c for c in circuitos if "OBRIG" not in c['dr']]
    circs_com_dr = [c for c in circuitos if "OBRIG" in c['dr']]

    idx_pos = 1

    # Desenhar circuitos diretos do barramento (Iluminação e TUGs secas)
    for c in circs_sem_dr:
        xc = x_inicio_barra + 8 + (idx_pos * espaco)
        pdf.set_draw_color(30, 41, 59)
        pdf.set_line_width(0.5)
        pdf.line(xc, y_barra, xc, 88)
        desenhar_simbolo_disjuntor(pdf, xc, 93.5)
        pdf.line(xc, 99, xc, 112)
        
        # Legendas inferiores
        pdf.set_font("Helvetica", "B", 7.5)
        pdf.set_text_color(15, 23, 42)
        pdf.set_xy(xc - 11, 115)
        pdf.cell(22, 4, f"C{c['numero']}", align="C")
        
        pdf.set_font("Helvetica", "", 6.5)
        nome_c_diag = limpar_texto_pdf(c['nome']).split("-")[0][:14]
        pdf.set_xy(xc - 11, 119)
        pdf.cell(22, 3.5, nome_c_diag, align="C")
        
        pdf.set_text_color(71, 85, 105)
        pdf.set_xy(xc - 11, 123)
        pdf.cell(22, 3.5, f"{c['disjuntor']} A ({c['polos_short']})", align="C")
        pdf.set_xy(xc - 11, 127)
        pdf.cell(22, 3.5, f"{c['bitola']} mm2", align="C")
        idx_pos += 1

    # Desenhar grupo protegido pelo IDR 30mA (Áreas molhadas, Banheiros e TUEs)
    if circs_com_dr:
        x_idr_inicio = x_inicio_barra + 8 + (idx_pos * espaco)
        x_idr_fim = x_inicio_barra + 8 + ((idx_pos + len(circs_com_dr) - 1) * espaco)
        x_idr_centro = (x_idr_inicio + x_idr_fim) / 2.0
        
        # Descida do barramento principal até o módulo DR
        pdf.set_draw_color(30, 41, 59)
        pdf.set_line_width(0.5)
        pdf.line(x_idr_centro, y_barra, x_idr_centro, 66)
        
        # Caixa vermelha do DR 30mA (igual à referência visual)
        pdf.set_draw_color(220, 38, 38)
        pdf.set_line_width(0.7)
        pdf.rect(x_idr_centro - 7, 66, 14, 7)
        pdf.set_font("Helvetica", "B", 7.5)
        pdf.set_text_color(220, 38, 38)
        pdf.set_xy(x_idr_centro - 7, 67.5)
        pdf.cell(14, 4, "DR", align="C")
        pdf.set_xy(x_idr_centro + 8, 67.5)
        pdf.cell(22, 4, f"{protecao['idr_amperagem']}A / 30mA")
        
        # Saída do DR para o sub-barramento protegido
        pdf.set_draw_color(30, 41, 59)
        pdf.set_line_width(0.5)
        pdf.line(x_idr_centro, 73, x_idr_centro, 79)
        
        # Sub-barramento horizontal escuro
        pdf.set_line_width(1.1)
        pdf.line(x_idr_inicio - 3, 79, x_idr_fim + 3, 79)
        
        for c in circs_com_dr:
            xc = x_inicio_barra + 8 + (idx_pos * espaco)
            pdf.set_draw_color(30, 41, 59)
            pdf.set_line_width(0.5)
            pdf.line(xc, 79, xc, 88)
            desenhar_simbolo_disjuntor(pdf, xc, 93.5)
            pdf.line(xc, 99, xc, 112)
            
            # Legendas inferiores
            pdf.set_font("Helvetica", "B", 7.5)
            pdf.set_text_color(15, 23, 42)
            pdf.set_xy(xc - 11, 115)
            pdf.cell(22, 4, f"C{c['numero']}", align="C")
            
            pdf.set_font("Helvetica", "", 6.5)
            # Pega nome do equipamento ou ambiente resumido
            partes = limpar_texto_pdf(c['nome']).split("-")
            nome_c_diag = (partes[1].strip() if len(partes) > 1 else partes[0])[:14]
            pdf.set_xy(xc - 11, 119)
            pdf.cell(22, 3.5, nome_c_diag, align="C")
            
            pdf.set_text_color(71, 85, 105)
            pdf.set_xy(xc - 11, 123)
            pdf.cell(22, 3.5, f"{c['disjuntor']} A ({c['polos_short']})", align="C")
            pdf.set_xy(xc - 11, 127)
            pdf.cell(22, 3.5, f"{c['bitola']} mm2", align="C")
            idx_pos += 1

    # 3. CIRCUITOS RESERVA (TRACEJADOS À DIREITA - IGUAL À REFERÊNCIA)
    for r in range(2):
        xr = x_inicio_barra + 8 + (idx_pos * espaco)
        pdf.set_draw_color(100, 116, 139)
        pdf.set_line_width(0.45)
        # Linha tracejada superior
        for y_dash in range(int(y_barra), 88, 4):
            pdf.line(xr, y_dash, xr, min(y_dash + 2, 88))
        desenhar_simbolo_disjuntor(pdf, xr, 93.5, cor=(100, 116, 139))
        # Linha tracejada inferior
        for y_dash in range(99, 112, 4):
            pdf.line(xr, y_dash, xr, min(y_dash + 2, 112))
            
        pdf.set_font("Helvetica", "B", 7)
        pdf.set_text_color(100, 116, 139)
        pdf.set_xy(xr - 10, 115)
        pdf.cell(20, 4, "Reserva", align="C")
        idx_pos += 1

    # Notas de Execução para o Eletricista no rodapé esquerdo da Prancha
    pdf.set_font("Helvetica", "B", 7.5)
    pdf.set_text_color(15, 23, 42)
    pdf.set_xy(14, 174)
    pdf.cell(160, 4, "NOTAS TECNICAS PARA MONTAGEM DO QUADRO (QGD):", ln=True)
    pdf.set_font("Helvetica", "", 7)
    pdf.set_text_color(71, 85, 105)
    pdf.set_x(14)
    pdf.cell(160, 4, "1. Utilizar barramentos pente de cobre isolados compativeis com a corrente nominal do disjuntor geral.", ln=True)
    pdf.set_x(14)
    pdf.cell(160, 4, "2. Identificar todos os cabos e disjuntores com anilhas numeradas conforme numeracao C1..Cn deste diagrama.", ln=True)
    pdf.set_x(14)
    pdf.cell(160, 4, "3. Barramentos de Neutro (azul) e Terra/PE (verde) devem ser fisicamente separados e isolados entre si.", ln=True)

    return bytes(pdf.output())


# --- FUNÇÕES DE ESTILIZAÇÃO AVANÇADA PARA O WORD (.DOCX) ---
def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def gerar_word_profissional(cliente, obra, responsavel, registro, concessionaria, circuitos, padrao, inc_padrao, protecao, resumo_disj, resumo_cabos):
    doc = Document()
    
    # Configuração de Margens
    for section in doc.sections:
        section.top_margin = Inches(0.7)
        section.bottom_margin = Inches(0.7)
        section.left_margin = Inches(0.7)
        section.right_margin = Inches(0.7)

    # Fonte padrão
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(10.5)
    style.font.color.rgb = RGBColor(30, 41, 59)

    # Banner de Título no Word
    tbl_header = doc.add_table(rows=1, cols=1)
    tbl_header.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell_h = tbl_header.cell(0, 0)
    cell_h.width = Inches(7.1)
    set_cell_background(cell_h, "0F172A")
    set_cell_margins(cell_h, top=180, bottom=180, left=200, right=200)
    
    p_h1 = cell_h.paragraphs[0]
    p_h1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_h1 = p_h1.add_run("MEMORIAL DESCRITIVO E LISTA DE MATERIAIS ELÉTRICOS\n")
    r_h1.bold = True
    r_h1.font.size = Pt(15)
    r_h1.font.color.rgb = RGBColor(255, 255, 255)
    
    r_h2 = p_h1.add_run("Projeto Executivo Residencial • Conformidade Integral ABNT NBR 5410")
    r_h2.font.size = Pt(10)
    r_h2.font.color.rgb = RGBColor(56, 189, 248)

    doc.add_paragraph()

    # Tabela de Identificação da Obra
    tbl_info = doc.add_table(rows=2, cols=2)
    tbl_info.style = 'Table Grid'
    dados_info = [
        ("CLIENTE / PROPRIETÁRIO:", cliente if cliente else "Não informado", "CONCESSIONÁRIA / NORMA:", concessionaria),
        ("ENDEREÇO DA OBRA:", obra if obra else "Não informado", "RESPONSÁVEL TÉCNICO:", f"{responsavel} (Reg: {registro})")
    ]
    for r_idx, (k1, v1, k2, v2) in enumerate(dados_info):
        c0 = tbl_info.cell(r_idx, 0)
        c1 = tbl_info.cell(r_idx, 1)
        c0.width = Inches(3.55)
        c1.width = Inches(3.55)
        set_cell_background(c0, "F8FAFC")
        set_cell_background(c1, "F8FAFC")
        set_cell_margins(c0, 90, 90, 120, 120)
        set_cell_margins(c1, 90, 90, 120, 120)
        
        p0 = c0.paragraphs[0]
        rk0 = p0.add_run(f"{k1}\n")
        rk0.bold = True
        rk0.font.size = Pt(8.5)
        rk0.font.color.rgb = RGBColor(2, 132, 199)
        p0.add_run(v1).bold = True

        p1 = c1.paragraphs[0]
        rk1 = p1.add_run(f"{k2}\n")
        rk1.bold = True
        rk1.font.size = Pt(8.5)
        rk1.font.color.rgb = RGBColor(2, 132, 199)
        p1.add_run(v2).bold = True

    # Seção 1: Padrão de Entrada
    if inc_padrao:
        h1 = doc.add_heading("1. PADRÃO DE ENTRADA E PROTEÇÃO GERAL DO QUADRO (QGD)", level=2)
        h1.runs[0].font.color.rgb = RGBColor(15, 23, 42)
        
        p_pad = doc.add_paragraph()
        p_pad.add_run("Critério de Atendimento: ").bold = True
        p_pad.add_run(f"{padrao['tipo']} ({padrao['motivo']})\n")
        p_pad.add_run("Demanda Máxima Diversificada: ").bold = True
        p_pad.add_run(f"{padrao['demanda_kva']:.2f} kVA\n")
        p_pad.add_run("Disjuntor Geral de Entrada: ").bold = True
        p_pad.add_run(f"{padrao['disjuntor']} A — Modelo {padrao['polos_geral']} (Curva C)\n")
        p_pad.add_run("Condutores do Ramal de Entrada: ").bold = True
        p_pad.add_run(f"Cabo de Cobre Isolado 0,6/1kV seção {padrao['cabo']} mm²\n")
        p_pad.add_run("Proteção Contra Surtos (DPS): ").bold = True
        p_pad.add_run(f"{protecao['qtd_dps']} unidades Classe II (45kA / 275V)\n")
        p_pad.add_run("Proteção Diferencial Residual (IDR Geral): ").bold = True
        p_pad.add_run(f"1 unidade {protecao['idr_polos']} de {protecao['idr_amperagem']} A — Sensibilidade 30 mA")

    # Seção 2: Tabela Técnica de Circuitos Terminais
    h2 = doc.add_heading("2. QUADRO DE DISTRIBUIÇÃO E CIRCUITOS TERMINAIS (NBR 5410)", level=2)
    h2.runs[0].font.color.rgb = RGBColor(15, 23, 42)

    tbl_circ = doc.add_table(rows=1, cols=7)
    tbl_circ.style = 'Table Grid'
    col_widths = [Inches(0.55), Inches(2.35), Inches(0.65), Inches(0.75), Inches(0.85), Inches(1.15), Inches(0.80)]
    headers_w = ["Circ.", "Descrição / Ambiente", "Tensão", "Potência", "Condutor", "Disjuntor DIN", "Proteção DR"]
    
    for i, title in enumerate(headers_w):
        cell = tbl_circ.rows[0].cells[i]
        cell.width = col_widths[i]
        set_cell_background(cell, "0F172A")
        set_cell_margins(cell, 90, 90, 80, 80)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(title)
        r.bold = True
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(255, 255, 255)

    for idx, circ in enumerate(circuitos):
        row = tbl_circ.add_row()
        bg = "F1F5F9" if idx % 2 == 1 else "FFFFFF"
        valores = [
            f"C{circ['numero']}",
            circ['nome'],
            f"{circ['tensao']} V",
            f"{circ['potencia']:.0f} VA",
            f"{circ['bitola']} mm²",
            f"{circ['disjuntor']}A ({circ['polos_desc']})",
            "OBRIGATÓRIO" if "OBRIG" in circ['dr'] else "Opcional"
        ]
        for i, val in enumerate(valores):
            cell = row.cells[i]
            cell.width = col_widths[i]
            set_cell_background(cell, bg)
            set_cell_margins(cell, 70, 70, 80, 80)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if i == 1 else WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(val)
            r.font.size = Pt(9)
            if i in [0, 4, 5]:
                r.bold = True

    # Seção 3: Lista Consolidada de Materiais para Compra e Execução
    h3 = doc.add_heading("3. LISTA DE MATERIAIS PARA COMPRA E EXECUÇÃO EM OBRA", level=2)
    h3.runs[0].font.color.rgb = RGBColor(15, 23, 42)
    
    p_nota = doc.add_paragraph("Relação consolidada de dispositivos e condutores necessários para a montagem completa do QGD:")
    p_nota.runs[0].italic = True
    p_nota.runs[0].font.size = Pt(9.5)

    tbl_mat = doc.add_table(rows=1, cols=3)
    tbl_mat.style = 'Table Grid'
    w_mat = [Inches(1.5), Inches(4.4), Inches(1.2)]
    for i, t in enumerate(["Categoria", "Especificação Técnica do Material", "Quantidade"]):
        c = tbl_mat.rows[0].cells[i]
        c.width = w_mat[i]
        set_cell_background(c, "0284C7")
        set_cell_margins(c, 80, 80, 100, 100)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i != 1 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(t)
        r.bold = True
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(255, 255, 255)

    itens_materiais = []
    if inc_padrao:
        itens_materiais.append(("Padrão de Entrada", f"Disjuntor Geral {padrao['polos_geral']} DIN/Caixa Moldada {padrao['disjuntor']} A", "1 un."))
        itens_materiais.append(("Padrão de Entrada", f"Cabo de Cobre Isolado 0,6/1kV — Seção {padrao['cabo']} mm² (Ramal)", "15,0 m"))
    
    itens_materiais.append(("Proteção QGD", f"Dispositivo de Proteção contra Surtos (DPS) Classe II 45kA / 275V", f"{protecao['qtd_dps']} un."))
    itens_materiais.append(("Proteção QGD", f"Interruptor Diferencial Residual (IDR) {protecao['idr_polos']} {protecao['idr_amperagem']}A / 30mA", "1 un."))

    for (amp, polos), qtd in sorted(resumo_disj.items()):
        tipo_p = "Bipolar (2P)" if polos == 2 else "Monopolar (1P)"
        itens_materiais.append(("Disjuntores DIN", f"Disjuntor Termomagnético {tipo_p} Curva C — {amp} A", f"{qtd} un."))

    for bitola, metros in sorted(resumo_cabos.items()):
        if metros > 0:
            itens_materiais.append(("Condutores", f"Cabo Flexível Anti-chama 450/750V — Seção {bitola} mm² (F/N/T)", f"{math.ceil(metros)} m"))

    for idx, (cat, spec, qtd) in enumerate(itens_materiais):
        row = tbl_mat.add_row()
        bg = "F8FAFC" if idx % 2 == 1 else "FFFFFF"
        for i, val in enumerate([cat, spec, qtd]):
            c = row.cells[i]
            c.width = w_mat[i]
            set_cell_background(c, bg)
            set_cell_margins(c, 65, 65, 100, 100)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i != 1 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(val)
            r.font.size = Pt(9)
            if i == 2:
                r.bold = True

    target = BytesIO()
    doc.save(target)
    return target.getvalue()


# ==============================================================================
# 5. BARRA LATERAL: BACKUP, CONFORMIDADE NBR 5410 E SAÍDA
# ==============================================================================
with st.sidebar:
    st.markdown("### ⚡ Painel de Controle")
    st.info("**Norma Vigente:** ABNT NBR 5410\n- Iluminação: mín. 1,5 mm²\n- Força (TUG/TUE): mín. 2,5 mm²\n- Queda de Tensão Máx.: 4,0%\n- Proteção DR (30mA): Áreas molhadas")
    
    st.markdown("---")
    st.markdown("### 💾 Backup do Projeto (.JSON)")
    json_string = json.dumps(st.session_state.comodos, indent=4)
    st.download_button(
        label="📤 Exportar Arquivo de Projeto",
        data=json_string,
        file_name="projeto_ribeiro_eletrica.json",
        mime="application/json",
        use_container_width=True
    )

    arquivo_importado = st.file_uploader("📥 Carregar Projeto Salvo", type=["json"])
    if arquivo_importado is not None:
        try:
            dados_carregados = json.load(arquivo_importado)
            st.session_state.comodos = dados_carregados
            contagem = {}
            for c in dados_carregados:
                if 'nome' in c:
                    partes_nome = c['nome'].rsplit(' ', 1)
                    nome_puro = partes_nome[0]
                    contagem[nome_puro] = contagem.get(nome_puro, 0) + 1
            st.session_state.comodos_contagem = contagem
            st.success("Projeto importado com sucesso!")
        except Exception:
            st.error("Arquivo JSON inválido.")

    st.markdown("---")
    if st.button("🔒 Encerrar Sessão", use_container_width=True):
        st.session_state.autenticado = False
        st.rerun()

# ==============================================================================
# 6. CABEÇALHO PRINCIPAL E DADOS DO PROJETO
# ==============================================================================
st.markdown("""
    <div class="hero-banner">
        <div>
            <h1 class="hero-title">⚡ RIBEIRO ELÉTRICA <span>PRO</span></h1>
            <p class="hero-subtitle">Dimensionamento Executivo, Memorial Descritivo e Diagrama Unifilar Automatizado</p>
        </div>
        <div class="nbr-badge">✔ 100% CONFORME ABNT NBR 5410</div>
    </div>
""", unsafe_allow_html=True)

with st.expander("📋 DADOS DO CLIENTE, RESPONSÁVEL TÉCNICO E PADRÃO DE ENTRADA", expanded=True):
    c_cli1, c_cli2 = st.columns(2)
    nome_cliente = c_cli1.text_input("Nome do Cliente / Proprietário", placeholder="Ex: João Silva")
    endereco_obra = c_cli2.text_input("Endereço Completo da Obra", placeholder="Ex: Av. Atlântica, 1050 - Conceição da Barra/ES")

    c_prof1, c_prof2, c_prof3 = st.columns([1.2, 0.8, 1.2])
    nome_responsavel = c_prof1.text_input("Responsável Técnico", placeholder="Ex: Eng. Thiago Henrique")
    registro_tecnico = c_prof2.text_input("Registro (CREA / CFT)", placeholder="Ex: 506325")
    estado_origem = c_prof3.selectbox(
        "Concessionária Local:",
        [
            "Espírito Santo (ES) - EDP ES",
            "São Paulo (SP) - ENEL SP",
            "São Paulo (SP) - CPFL Paulista",
            "Rio de Janeiro (RJ) - LIGHT",
            "Rio de Janeiro (RJ) - ENEL RJ"
        ]
    )

    c_pad1, c_pad2 = st.columns([1, 1.5])
    inclui_padrao_entrada = c_pad1.checkbox("Incluir Padrão de Entrada no Laudo", value=True)
    opcao_forcada_padrao = c_pad2.selectbox(
        "Critério de Seleção do Padrão de Entrada:",
        [
            "Automático Inteligente (Promove para Bifásico se houver carga 220V)",
            "Forçar Padrão Bifásico (Recomendado p/ equipamentos 220V)",
            "Forçar Padrão Trifásico"
        ]
    )

st.markdown("---")

# ==============================================================================
# 7. CADASTRO DE AMBIENTES E CARGAS (COLUNA ESQUERDA) + RESULTADOS (DIREITA)
# ==============================================================================
col_cadastro, col_projeto = st.columns([1.15, 1.45], gap="large")

with col_cadastro:
    st.markdown("### 📐 Cadastro de Ambientes e Cargas")
    
    opcoes_comodos = ["Sala", "Sala de Estar", "Quarto", "Suíte", "Corredor", "Banheiro", "Cozinha", "Área de Serviço", "Garagem", "Escritório", "Varanda"]
    nome_c = st.selectbox("Ambiente:", opcoes_comodos)
    
    idx_tipo = 1 if nome_c in ["Cozinha", "Área de Serviço", "Banheiro"] else 0
    tipo_c = st.radio("Classificação NBR 5410:", ["Área Seca", "Área Úmida/Molhada"], index=idx_tipo, horizontal=True)
    
    sugerir_suite = True if nome_c == "Suíte" else False
    possui_suite = st.checkbox("Possui Banheiro Integrado (Suíte)", value=sugerir_suite)
    
    c1, c2, c3 = st.columns(3)
    with c1:
        opcoes_larg = ["1.5", "2.0", "2.5", "3.0", "3.5", "4.0", "5.0", "Outra"]
        sel_larg = st.selectbox("Largura (m):", opcoes_larg, index=3)
        larg_c = st.number_input("Largura manual:", min_value=0.1, value=3.0, step=0.1, key="larg_m") if sel_larg == "Outra" else float(sel_larg)
            
    with c2:
        opcoes_comp = ["1.5", "2.0", "2.5", "3.0", "3.5", "4.0", "5.0", "Outra"]
        sel_comp = st.selectbox("Comprimento (m):", opcoes_comp, index=5)
        comp_c = st.number_input("Comp. manual:", min_value=0.1, value=4.0, step=0.1, key="comp_m") if sel_comp == "Outra" else float(sel_comp)
            
    with c3:
        opcoes_dist = ["5", "10", "15", "20", "25", "30", "Outra"]
        sel_dist = st.selectbox("Distância QGD (m):", opcoes_dist, index=2)
        dist_c = st.number_input("Dist. manual:", min_value=1.0, value=15.0, step=1.0, key="dist_m") if sel_dist == "Outra" else float(sel_dist)
        
    c_t1, c_t2 = st.columns(2)
    tensao_c = c_t1.selectbox("Tensão Base (Ilum/TUGs)", (127, 220))
    agrup_c = c_t2.number_input("Circuitos no mesmo eletroduto", min_value=1, value=2, step=1)
    
    st.markdown("#### 🔌 Equipamentos Específicos (TUEs)")
    equip_sugestao = st.selectbox(
        "Selecione o Equipamento Dedicado:",
        ["Nenhum / Selecione...", "Chuveiro Elétrico", "Ar Condicionado", "Lava e Seca", "Forno Elétrico", "Micro-ondas Grande", "Torneira Elétrica", "Outro (Manual)"]
    )
    
    opcoes_potencia = [0]
    fp_sugerido = 1.0
    tensao_sugerida = 220
    mostrar_manual = False
    
    if equip_sugestao == "Chuveiro Elétrico":
        opcoes_potencia, fp_sugerido, tensao_sugerida = [4400, 5500, 6800, 7500], 1.0, 220
    elif equip_sugestao == "Ar Condicionado":
        opcoes_potencia, fp_sugerido, tensao_sugerida = [900, 1200, 1600, 2200], 0.80, 220
    elif equip_sugestao == "Lava e Seca":
        opcoes_potencia, fp_sugerido, tensao_sugerida = [2000, 2500, 3000], 0.85, 220
    elif equip_sugestao == "Forno Elétrico":
        opcoes_potencia, fp_sugerido, tensao_sugerida = [1500, 2200, 3500], 1.0, 220
    elif equip_sugestao == "Micro-ondas Grande":
        opcoes_potencia, fp_sugerido, tensao_sugerida = [1200, 1500, 1800], 0.90, 127
    elif equip_sugestao == "Torneira Elétrica":
        opcoes_potencia, fp_sugerido, tensao_sugerida = [3500, 4500, 5500], 1.0, 220
    elif equip_sugestao == "Outro (Manual)":
        mostrar_manual = True

    col_tue_final, col_tue_v = st.columns([1.5, 0.7])
    with col_tue_final:
        if mostrar_manual:
            nome_tue = st.text_input("Nome da TUE:", placeholder="Ex: Hidromassagem")
            w_tue = st.number_input("Potência Ativa (W):", min_value=0, value=0, step=100)
            fp_tue = st.number_input("Fator de Potência:", min_value=0.1, max_value=1.0, value=0.9)
        elif equip_sugestao != "Nenhum / Selecione...":
            nome_tue = equip_sugestao
            w_tue = st.selectbox("Potência Comercial (W):", opcoes_potencia)
            fp_tue = fp_sugerido
        else:
            nome_tue, w_tue, fp_tue = "", 0, 1.0
            
    with col_tue_v:
        v_tue = st.selectbox("Tensão (V)", (220, 127), index=0 if tensao_sugerida == 220 else 1) if equip_sugestao != "Nenhum / Selecione..." else 220

    if st.button("➕ Adicionar Equipamento ao Cômodo", use_container_width=True):
        if nome_tue and w_tue > 0:
            va_calculado = w_tue / fp_tue
            st.session_state.tues_temporarias.append({
                "equipamento": nome_tue, "potencia_w": w_tue,
                "potencia_va": va_calculado, "tensao": v_tue, "fp": fp_tue
            })
            st.toast(f"✅ {nome_tue} ({w_tue}W - {v_tue}V) adicionado!")
            
    if st.session_state.tues_temporarias:
        st.caption("**Equipamentos prontos para vincular:**")
        tues_para_remover = []
        for idx, t in enumerate(st.session_state.tues_temporarias):
            t_col1, t_col2 = st.columns([4, 1])
            t_col1.write(f"• **{t['equipamento']}**: {t['potencia_w']}W ({t['tensao']}V)")
            if t_col2.button("✖", key=f"del_tue_temp_{idx}"):
                tues_para_remover.append(idx)
        if tues_para_remover:
            for index in sorted(tues_para_remover, reverse=True):
                st.session_state.tues_temporarias.pop(index)
            st.rerun()
            
    st.markdown("---")
    c_btn1, c_btn2 = st.columns([1.6, 1])
    if c_btn1.button("💾 SALVAR AMBIENTE", type="primary", use_container_width=True):
        if nome_c:
            is_molhada = "Úmida" in tipo_c
            area_calc = larg_c * comp_c
            per_calc = 2 * (larg_c + comp_c)
            # Regra NBR 5410: 100VA nos primeiros 6m² + 60VA a cada 4m² inteiros
            va_ilum = 100 if area_calc <= 6 else 100 + (math.floor((area_calc - 6) / 4) * 60)
            
            va_tugs_quarto = 0
            va_tugs_banheiro = 0
            
            if possui_suite:
                q_tugs_q = max(1, math.ceil(per_calc / 5))
                va_tugs_quarto = q_tugs_q * 100
                va_tugs_banheiro = 600
                is_molhada = False
            else:
                if is_molhada:
                    q_tugs = max(1, math.ceil(per_calc / 3.5))
                    va_tugs_quarto = (3 * 600) + ((q_tugs - 3) * 100) if q_tugs > 3 else q_tugs * 600
                else:
                    q_tugs = max(1, math.ceil(per_calc / 5))
                    va_tugs_quarto = q_tugs * 100
                
            st.session_state.comodos_contagem[nome_c] = st.session_state.comodos_contagem.get(nome_c, 0) + 1
            nome_final = f"{nome_c} {st.session_state.comodos_contagem[nome_c]}"
            
            st.session_state.comodos.append({
                "nome": nome_final, "molhada": is_molhada, "largura": larg_c, "comprimento": comp_c,
                "area": area_calc, "perimetro": per_calc, "tensao": tensao_c, "distancia": dist_c,
                "va_ilum": va_ilum, "va_tugs": va_tugs_quarto, "agrupados": agrup_c,
                "is_suite": possui_suite, "va_banheiro": va_tugs_banheiro,
                "tues": list(st.session_state.tues_temporarias)
            })
            st.session_state.tues_temporarias = []
            st.rerun()

    if c_btn2.button("🗑️ Limpar Tudo", use_container_width=True):
        st.session_state.comodos = []
        st.session_state.tues_temporarias = []
        st.session_state.comodos_contagem = {}
        st.rerun()

# ==============================================================================
# 8. MOTOR DE CÁLCULO NBR 5410 E DASHBOARD DE SAÍDA (COLUNA DIREITA)
# ==============================================================================
with col_projeto:
    st.markdown("### 📊 Engenharia e Quadro de Distribuição (QGD)")
    if not st.session_state.comodos:
        st.info("👈 Cadastre o primeiro ambiente ao lado para gerar automaticamente o dimensionamento elétrico, o memorial em Word e o diagrama unifilar em PDF.")
    else:
        circuitos = []
        c_num = 1
        
        # 1. Iluminação (Separada das tomadas conforme NBR 5410 item 9.5.3.1)
        for v in (127, 220):
            ilum_comodos = [c for c in st.session_state.comodos if c['tensao'] == v]
            if ilum_comodos:
                circuitos.append({
                    "numero": c_num, "nome": f"Iluminação Geral ({v}V)", "potencia": sum(c['va_ilum'] for c in ilum_comodos),
                    "tensao": v, "tipo": "ILUM", "dr": "RECOMENDADO", "distancia": max(c['distancia'] for c in ilum_comodos), "agrupados": max(c['agrupados'] for c in ilum_comodos)
                })
                c_num += 1
        
        # 2. TUGs Áreas Molhadas, Banheiros e Áreas Secas
        for v in (127, 220):
            umidas = [c for c in st.session_state.comodos if c['tensao'] == v and c['molhada']]
            for u in umidas:
                circuitos.append({
                    "numero": c_num, "nome": f"TUGs Área Molhada - {u['nome']}", "potencia": u['va_tugs'],
                    "tensao": v, "tipo": "TUG", "dr": "OBRIGATÓRIO (DR)", "distancia": u['distancia'], "agrupados": u['agrupados']
                })
                c_num += 1
            
            suites = [c for c in st.session_state.comodos if c['tensao'] == v and c['is_suite']]
            for s in suites:
                circuitos.append({
                    "numero": c_num, "nome": f"TUG Banheiro - {s['nome']}", "potencia": s['va_banheiro'],
                    "tensao": v, "tipo": "TUG", "dr": "OBRIGATÓRIO (DR)", "distancia": s['distancia'], "agrupados": s['agrupados']
                })
                c_num += 1
            
            secas = [c for c in st.session_state.comodos if c['tensao'] == v and not c['molhada'] and not c['is_suite']]
            for s in suites:
                secas.append({"nome": f"Quarto {s['nome']}", "va_tugs": s['va_tugs'], "distancia": s['distancia'], "agrupados": s['agrupados']})
                
            c_nome, c_va, c_dist, c_agrup = [], 0, 0, 1
            limite = 1200 if v == 127 else 2500
            
            for s in secas:
                if c_va + s['va_tugs'] <= limite:
                    c_nome.append(s['nome'])
                    c_va += s['va_tugs']
                    c_dist = max(c_dist, s['distancia'])
                    c_agrup = max(c_agrup, s['agrupados'])
                else:
                    if c_va > 0:
                        circuitos.append({"numero": c_num, "nome": f"TUGs Secas ({', '.join(c_nome)})", "potencia": c_va, "tensao": v, "tipo": "TUG", "dr": "RECOMENDADO", "distancia": c_dist, "agrupados": c_agrup})
                        c_num += 1
                    c_nome, c_va, c_dist, c_agrup = [s['nome']], s['va_tugs'], s['distancia'], s['agrupados']
            if c_va > 0:
                circuitos.append({"numero": c_num, "nome": f"TUGs Secas ({', '.join(c_nome)})", "potencia": c_va, "tensao": v, "tipo": "TUG", "dr": "RECOMENDADO", "distancia": c_dist, "agrupados": c_agrup})
                c_num += 1

        # 3. TUEs Exclusivas
        for c in st.session_state.comodos:
            for t in c['tues']:
                circuitos.append({
                    "numero": c_num, "nome": f"TUE - {t['equipamento']} ({c['nome']})", "potencia": t['potencia_va'],
                    "potencia_w": t['potencia_w'], "tensao": t['tensao'], "tipo": "TUE", "dr": "OBRIGATÓRIO (DR)", "distancia": c['distancia'], "agrupados": c['agrupados']
                })
                c_num += 1

        # Cálculo de Demanda e Fatores de Simultaneidade
        pot_ilum_tug_w = sum(circ['potencia'] * 0.8 for circ in circuitos if circ['tipo'] != "TUE") 
        pot_tue_w = sum(circ.get('potencia_w', circ['potencia']) for circ in circuitos if circ['tipo'] == "TUE")
        
        if pot_ilum_tug_w <= 1000: fd_ilum = 0.86
        elif pot_ilum_tug_w <= 2000: fd_ilum = 0.75
        elif pot_ilum_tug_w <= 5000: fd_ilum = 0.52
        elif pot_ilum_tug_w <= 8000: fd_ilum = 0.40
        else: fd_ilum = 0.35
        
        num_tues = len([circ for circ in circuitos if circ['tipo'] == "TUE"])
        if num_tues <= 1: fd_tue = 1.0
        elif num_tues == 2: fd_tue = 0.84
        elif num_tues == 3: fd_tue = 0.76
        elif num_tues == 4: fd_tue = 0.68
        else: fd_tue = 0.55
        
        demanda_total_w = (pot_ilum_tug_w * fd_ilum) + (pot_tue_w * fd_tue)
        demanda_kva = (demanda_total_w / 0.92) / 1000  
        
        if "ENEL SP" in estado_origem or "CPFL" in estado_origem:
            lim_mono, lim_bi = 12.0, 25.0
        elif "LIGHT" in estado_origem or "ENEL RJ" in estado_origem:
            lim_mono, lim_bi = 10.0, 20.0
        else:  
            lim_mono, lim_bi = 15.0, 30.0

        # LÓGICA APRIMORADA: VERIFICA PRESENÇA DE CARGAS 220V E OPÇÃO DO USUÁRIO
        tem_carga_220 = any(c['tensao'] == 220 for c in circuitos)
        
        if "Forçar Padrão Trifásico" in opcao_forcada_padrao or demanda_kva > lim_bi:
            motivo = "Demanda > limite bifásico" if demanda_kva > lim_bi else "Opção manual selecionada"
            padrao = {"tipo": "Trifásico", "disjuntor": 63, "cabo": 25.0, "demanda_kva": demanda_kva, "polos_geral": "Tripolar (3P)", "polos_short": "3P", "motivo": motivo}
            config_protecao = {"qtd_dps": 4, "dps_v": "275V", "idr_polos": "Tetrapolar (4P)", "idr_amperagem": 63}
        elif "Forçar Padrão Bifásico" in opcao_forcada_padrao or demanda_kva > lim_mono or tem_carga_220:
            if demanda_kva > lim_mono:
                motivo = f"Demanda ({demanda_kva:.2f} kVA) excede limite monofásico"
            elif tem_carga_220:
                motivo = "Presença de equipamentos 220V na residência"
            else:
                motivo = "Opção bifásica selecionada pelo projetista"
            dj_bi = 63 if demanda_kva > 15.0 else 50
            cabo_bi = 16.0 if dj_bi == 50 else 25.0
            padrao = {"tipo": "Bifásico", "disjuntor": dj_bi, "cabo": cabo_bi, "demanda_kva": demanda_kva, "polos_geral": "Bipolar (2P)", "polos_short": "2P", "motivo": motivo}
            config_protecao = {"qtd_dps": 3, "dps_v": "275V", "idr_polos": "Tetrapolar / Bipolar 2P", "idr_amperagem": 63}
        else:
            padrao = {"tipo": "Monofásico", "disjuntor": 40, "cabo": 10.0, "demanda_kva": demanda_kva, "polos_geral": "Monopolar (1P)", "polos_short": "1P", "motivo": "Demanda dentro do limite e cargas 127V"}
            config_protecao = {"qtd_dps": 2, "dps_v": "275V", "idr_polos": "Bipolar (Fase + Neutro)", "idr_amperagem": 40}

        # Dimensionamento de Cabos e Disjuntores por Circuito (Método B1 - Tabela 36 NBR 5410)
        resumo_disjuntores = {}
        resumo_cabos = {1.5: 0.0, 2.5: 0.0, 4.0: 0.0, 6.0: 0.0, 10.0: 0.0, 16.0: 0.0}

        for circ in circuitos:
            circ['corrente'] = circ['potencia'] / circ['tensao']
            f_agrup = 1.0 if circ['agrupados'] == 1 else 0.80 if circ['agrupados'] == 2 else 0.70 if circ['agrupados'] == 3 else 0.65
            b_final = 1.5 if circ['tipo'] == "ILUM" else 2.5 
            
            while True:
                cap_base = 17.5 if b_final==1.5 else 24.0 if b_final==2.5 else 32.0 if b_final==4.0 else 41.0 if b_final==6.0 else 57.0 if b_final==10.0 else 76.0
                cap_corrigida = cap_base * f_agrup
                q_v = (2.0 * 0.0178 * circ['distancia'] * circ['corrente']) / b_final
                pct = (q_v / circ['tensao']) * 100.0
                
                if circ['corrente'] <= cap_corrigida and pct <= 4.0:
                    circ['bitola'] = b_final
                    circ['queda_tensao'] = pct
                    circ['iz_corrigida'] = cap_corrigida
                    break
                else:
                    secoes_superiores = {1.5: 2.5, 2.5: 4.0, 4.0: 6.0, 6.0: 10.0, 10.0: 16.0}
                    b_final = secoes_superiores.get(b_final, 16.0)
                    if b_final == 16.0:
                        circ['bitola'] = 16.0
                        circ['queda_tensao'] = pct
                        circ['iz_corrigida'] = cap_corrigida
                        break

            i_proj = circ['corrente']
            disjuntores_din = [10, 16, 20, 25, 32, 40, 50, 63]
            dj_adequado = 10
            for d in disjuntores_din:
                if d >= i_proj and d <= circ['iz_corrigida']:
                    dj_adequado = d
                    break
                elif d >= i_proj:
                    dj_adequado = d  
            
            circ['disjuntor'] = dj_adequado
            # Se circuito 220V em rede 127/220V, disjuntor deve ser Bipolar (2P)
            num_polos = 2 if circ['tensao'] == 220 else 1
            circ['polos'] = num_polos
            circ['polos_short'] = "2P" if num_polos == 2 else "1P"
            circ['polos_desc'] = "Bipolar" if num_polos == 2 else "Monopolar"
            
            resumo_disjuntores[(dj_adequado, num_polos)] = resumo_disjuntores.get((dj_adequado, num_polos), 0) + 1
            resumo_cabos[circ['bitola']] = resumo_cabos.get(circ['bitola'], 0.0) + (circ['distancia'] * 3.0)

        # --- KPI CARDS NO TOPO ---
        k1, k2, k3, k4 = st.columns(4)
        with k1:
            st.markdown(f'<div class="kpi-card"><div class="kpi-label">Padrão Entrada</div><div class="kpi-value">{padrao["tipo"]}</div><div class="kpi-sub">Cabo {padrao["cabo"]} mm²</div></div>', unsafe_allow_html=True)
        with k2:
            st.markdown(f'<div class="kpi-card"><div class="kpi-label">Demanda Total</div><div class="kpi-value">{demanda_kva:.2f} kVA</div><div class="kpi-sub">{estado_origem.split("-")[-1].strip()}</div></div>', unsafe_allow_html=True)
        with k3:
            st.markdown(f'<div class="kpi-card"><div class="kpi-label">Disjuntor Geral</div><div class="kpi-value">{padrao["disjuntor"]} A</div><div class="kpi-sub">{padrao["polos_geral"]}</div></div>', unsafe_allow_html=True)
        with k4:
            st.markdown(f'<div class="kpi-card"><div class="kpi-label">Circuitos QGD</div><div class="kpi-value">{len(circuitos)}</div><div class="kpi-sub">+ 2 Reservas</div></div>', unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        # --- ABAS DE DETALHAMENTO ---
        d_aba, mat_aba, v_aba = st.tabs(["🗂️ Quadro de Circuitos (QGD)", "📦 Lista de Materiais", "🏠 Ambientes Salvos"])

        with d_aba:
            if inclui_padrao_entrada:
                st.info(f"⚡ **Enquadramento do Padrão ({padrao['tipo']}):** {padrao['motivo']}. Proteção Geral com Disjuntor **{padrao['disjuntor']}A ({padrao['polos_short']})**, **{config_protecao['qtd_dps']}x DPS 45kA** e **1x IDR {config_protecao['idr_amperagem']}A (30mA)**.")
            
            for circ in circuitos:
                classe_card = "circuit-card circuit-card-220" if circ['tensao'] == 220 else "circuit-card"
                badge_v = f'<span class="badge-220">{circ["tensao"]}V ({circ["polos_short"]})</span>' if circ['tensao'] == 220 else f'<span class="badge-127">{circ["tensao"]}V ({circ["polos_short"]})</span>'
                badge_dr_html = f'<span class="badge-dr">🛡️ {circ["dr"]}</span>' if "OBRIG" in circ['dr'] else ""
                
                st.markdown(f"""
                <div class="{classe_card}">
                    <div class="circuit-header">
                        <span class="circuit-title">C{circ['numero']} — {circ['nome']}</span>
                        <div>{badge_v} {badge_dr_html}</div>
                    </div>
                    <div style="font-size: 13px; color: #cbd5e1;">
                        <b>Cabo:</b> {circ['bitola']} mm² &nbsp;|&nbsp; 
                        <b>Disjuntor:</b> {circ['disjuntor']} A ({circ['polos_desc']}) &nbsp;|&nbsp; 
                        <b>Potência:</b> {circ['potencia']:.0f} VA &nbsp;|&nbsp; 
                        <b>Queda ΔV:</b> {circ['queda_tensao']:.2f}%
                    </div>
                </div>
                """, unsafe_allow_html=True)

        with mat_aba:
            st.markdown("#### 🛒 Quantitativo Técnico Consolidado")
            if inclui_padrao_entrada:
                st.write(f"• **Disjuntor Geral {padrao['polos_geral']} {padrao['disjuntor']}A:** 1 un.")
                st.write(f"• **Cabo de Cobre Isolado {padrao['cabo']} mm² (Entrada):** 15,0 metros")
            
            st.write(f"• **DPS Classe II (45kA / 275V):** {config_protecao['qtd_dps']} un.")
            st.write(f"• **IDR Geral {config_protecao['idr_polos']} {config_protecao['idr_amperagem']}A (30mA):** 1 un.")
            
            st.markdown("**Disjuntores dos Circuitos Terminais:**")
            for (amp, polos), quant in sorted(resumo_disjuntores.items()):
                nome_p = "Bipolar (2P)" if polos == 2 else "Monopolar (1P)"
                st.write(f"• Disjuntor DIN {nome_p} Curva C **{amp}A**: **{quant} un.**")
                
            st.markdown("**Condutores Elétricos (Estimativa F+N+T):**")
            for bit, metros in sorted(resumo_cabos.items()):
                if metros > 0:
                    st.write(f"• Cabo Flexível 750V **{bit} mm²**: **{math.ceil(metros)} metros**")

        with v_aba:
            comodo_remover = None
            for idx, co in enumerate(st.session_state.comodos):
                with st.expander(f"📍 {co['nome'].upper()} ({co['area']:.1f} m²)"):
                    st.write(f"Dimensões: {co['largura']}m x {co['comprimento']}m | Perímetro: {co['perimetro']:.1f}m | Distância QGD: {co['distancia']}m")
                    st.write(f"Iluminação: {co['va_ilum']} VA | TUGs: {co['va_tugs']} VA")
                    if co["tues"]:
                        for tu in co["tues"]:
                            st.caption(f"⚡ {tu['equipamento']}: {tu['potencia_w']}W ({tu['tensao']}V)")
                    if st.button("Remover Ambiente", key=f"del_comodo_{idx}"):
                        comodo_remover = idx
            if comodo_remover is not None:
                st.session_state.comodos.pop(comodo_remover)
                st.rerun()

        # --- BOTÕES DE DOWNLOAD OFICIAIS ---
        st.markdown("---")
        st.markdown("#### 📥 Exportação de Documentação Executiva")
        c_down1, c_down2 = st.columns(2)
        
        with c_down1:
            dados_pdf = gerar_pdf_completo(
                nome_cliente, endereco_obra, nome_responsavel, registro_tecnico,
                estado_origem, circuitos, padrao, inclui_padrao_entrada, config_protecao
            )
            st.download_button(
                label="📐 BAIXAR LAUDO + DIAGRAMA UNIFILAR (PDF)",
                data=dados_pdf,
                file_name=f"projeto_unifilar_{nome_cliente.replace(' ', '_') if nome_cliente else 'obra'}.pdf",
                mime="application/pdf",
                type="primary",
                use_container_width=True
            )
                
        with c_down2:
            dados_word = gerar_word_profissional(
                nome_cliente, endereco_obra, nome_responsavel, registro_tecnico,
                estado_origem, circuitos, padrao, inclui_padrao_entrada, config_protecao,
                resumo_disjuntores, resumo_cabos
            )
            st.download_button(
                label="📝 BAIXAR MEMORIAL DESCRITIVO (WORD)",
                data=dados_word,
                file_name=f"memorial_eletrico_{nome_cliente.replace(' ', '_') if nome_cliente else 'obra'}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
