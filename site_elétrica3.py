import os
import math
import json
import streamlit as st
from fpdf import FPDF
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from io import BytesIO
from PIL import Image, ImageDraw, ImageFont

# ==============================================================================
# 1. CONFIGURAÇÃO DA PÁGINA E ESTILIZAÇÃO CSS MODERNA
# ==============================================================================
st.set_page_config(
    page_title="RB | Serviços Elétricos e Automação Residencial",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded"
)

def aplicar_estilo_moderno():
    st.markdown("""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
        html, body, [class*="css"] { font-family: 'Inter', sans-serif; }
        .main { background-color: #0b0f19; }
        .hero-banner {
            background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
            padding: 24px 30px; border-radius: 16px; margin-bottom: 24px;
            border: 1px solid #334155; border-left: 6px solid #0284c7;
            box-shadow: 0 10px 25px -5px rgba(0, 0, 0, 0.4);
            display: flex; justify-content: space-between; align-items: center; gap: 18px; flex-wrap: wrap;
        }
        .brand-lockup { display: flex; align-items: center; gap: 18px; }
        .hero-title { margin: 0; font-size: 24px; font-weight: 800; letter-spacing: 0.4px; color: #f8fafc; line-height: 1.15; }
        .hero-title span { display: block; font-size: 13px; font-weight: 700; color: #38bdf8; letter-spacing: 1.1px; margin-top: 4px; }
        .hero-subtitle { margin: 6px 0 0 0; color: #94a3b8; font-size: 13px; font-weight: 500; }
        .nbr-badge {
            background-color: rgba(2, 132, 199, 0.15); color: #38bdf8; border: 1px solid #0284c7;
            padding: 8px 16px; border-radius: 999px; font-size: 12px; font-weight: 700; letter-spacing: 0.8px;
        }
        .kpi-card {
            background-color: #111827; border: 1px solid #1f2937; border-radius: 12px;
            padding: 16px; text-align: center; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.2);
        }
        .kpi-label { color: #9ca3af; font-size: 12px; font-weight: 600; text-transform: uppercase; letter-spacing: 0.5px; }
        .kpi-value { color: #f3f4f6; font-size: 22px; font-weight: 800; margin-top: 4px; }
        .kpi-sub { color: #38bdf8; font-size: 11px; margin-top: 2px; font-weight: 500; }
        .circuit-card {
            background-color: #111827; border: 1px solid #1f2937; border-left: 4px solid #38bdf8;
            padding: 16px; border-radius: 10px; margin-bottom: 12px; transition: transform 0.15s ease;
        }
        .circuit-card-220 { border-left: 4px solid #f59e0b; }
        .circuit-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px; }
        .circuit-title { font-weight: 700; font-size: 15px; color: #f8fafc; }
        .badge-127 { background-color: rgba(56, 189, 248, 0.15); color: #38bdf8; padding: 3px 8px; border-radius: 6px; font-size: 11px; font-weight: 700; }
        .badge-220 { background-color: rgba(245, 158, 11, 0.15); color: #fbbf24; padding: 3px 8px; border-radius: 6px; font-size: 11px; font-weight: 700; }
        .login-box {
            max-width: 420px; margin: 60px auto 20px auto;
            background: linear-gradient(145deg, #0f172a, #1e293b);
            padding: 35px; border-radius: 16px; border: 1px solid #334155;
            text-align: center; box-shadow: 0 20px 25px -5px rgba(0, 0, 0, 0.5);
        }
        </style>
    """, unsafe_allow_html=True)

LOGO_RB_SVG = """
<svg width="92" height="58" viewBox="0 0 184 116" fill="none" xmlns="http://www.w3.org/2000/svg" aria-label="Logo RB">
  <rect x="2" y="2" width="180" height="112" rx="16" fill="#0b1324" stroke="#38bdf8" stroke-width="2.5"/>
  <!-- R em formato de disjuntor + borne -->
  <path d="M22 92V24H58C71 24 79 32 79 44C79 55 72 62 61 64L82 92" stroke="#f8fafc" stroke-width="8" stroke-linecap="round" stroke-linejoin="round"/>
  <circle cx="22" cy="24" r="5" fill="#38bdf8"/>
  <circle cx="22" cy="92" r="5" fill="#38bdf8"/>
  <line x1="48" y1="64" x2="66" y2="50" stroke="#f59e0b" stroke-width="4" stroke-linecap="round"/>
  <!-- B em formato de barramento / chave dupla -->
  <path d="M104 92V24H142C154 24 162 31 162 41C162 49 157 54 150 56C159 58 165 65 165 74C165 85 156 92 143 92H104Z" stroke="#38bdf8" stroke-width="8" stroke-linecap="round" stroke-linejoin="round"/>
  <line x1="104" y1="57" x2="148" y2="57" stroke="#34d399" stroke-width="4"/>
  <circle cx="151" cy="41" r="3.5" fill="#f59e0b"/>
  <circle cx="153" cy="74" r="3.5" fill="#f59e0b"/>
</svg>
"""

aplicar_estilo_moderno()

# ==============================================================================
# 2. SISTEMA DE SEGURANÇA E LOGIN CORPORATIVO
# ==============================================================================
if "autenticado" not in st.session_state:
    st.session_state.autenticado = False

if not st.session_state.autenticado:
    st.markdown(f"""
        <div class="login-box">
            <div style="display:flex; justify-content:center; margin-bottom:12px;">{LOGO_RB_SVG}</div>
            <h2 style="color: #ffffff; margin: 0; font-weight: 800; font-size: 20px;">RIBEIRO</h2>
            <div style="color: #38bdf8; font-weight: 700; font-size: 11px; letter-spacing: 1px; margin-top: 4px;">SERVIÇOS ELÉTRICOS E AUTOMAÇÃO RESIDENCIAL</div>
            <p style="color: #94a3b8; font-size: 13px; margin-top: 10px;">Dimensionamento e Laudos Técnicos • ABNT NBR 5410</p>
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
# 4. FUNÇÕES AUXILIARES (PDF + UNIFILAR FIEL AO PROJETO, JPG & WORD)
# ==============================================================================
def limpar_texto_pdf(texto):
    substituicoes = {
        "²": "2", "³": "3", "—": "-", "–": "-", "•": "-",
        "á": "a", "à": "a", "ã": "a", "â": "a", "Á": "A", "Ã": "A", "Â": "A",
        "é": "e", "ê": "e", "É": "E", "Ê": "E",
        "í": "i", "Í": "I", "ó": "o", "ô": "o", "õ": "o", "Ó": "O", "Ô": "O", "Õ": "O",
        "ú": "u", "ü": "u", "Ú": "U", "ç": "c", "Ç": "C", "°": "o"
    }
    for k, v in substituicoes.items():
        texto = texto.replace(k, v)
    return texto.encode('latin-1', 'replace').decode('latin-1')

def desenhar_simbolo_disjuntor(pdf, x, y, polos=1, cor=(15, 23, 42)):
    pdf.set_draw_color(*cor)
    pdf.set_line_width(0.45)
    pdf.ellipse(x - 1.1, y - 5.5, 2.2, 2.2)
    pdf.ellipse(x - 1.1, y + 3.3, 2.2, 2.2)
    pdf.line(x + 0.8, y - 4.4, x + 3.2, y - 1.5)
    pdf.line(x + 3.2, y - 1.5, x + 3.2, y + 1.5)
    pdf.line(x + 3.2, y + 1.5, x + 0.8, y + 4.4)
    pdf.line(x + 3.2, y - 0.8, x + 5.4, y - 0.8)
    if polos >= 2:
        pdf.line(x + 3.2, y + 1.2, x + 5.4, y + 1.2)

def desenhar_terra_pdf(pdf, x, y):
    pdf.set_draw_color(15, 23, 42)
    pdf.set_line_width(0.55)
    pdf.line(x, y, x, y + 4)
    pdf.line(x - 4.5, y + 4, x + 4.5, y + 4)
    pdf.line(x - 3.0, y + 6, x + 3.0, y + 6)
    pdf.line(x - 1.5, y + 8, x + 1.5, y + 8)

def desenhar_marcas_condutores_circuito(pdf, xc, circ):
    """Desenha marcas normativas fiéis ao circuito real (F, N e PE)."""
    pdf.set_draw_color(15, 23, 42)
    pdf.set_line_width(0.45)
    y_base = 119
    fases = 2 if (circ['polos'] == 2 or circ['tensao'] == 220) else 1
    tem_neutro = (circ['tensao'] == 127)
    tem_terra = True

    # Marcas de fase (traços horizontais)
    for f in range(fases):
        yf = y_base + f * 2.6
        pdf.line(xc - 2.6, yf, xc + 2.6, yf)

    # Marca de neutro (traço com retorno vertical curto)
    if tem_neutro:
        yn = y_base + fases * 2.6 + 1.2
        pdf.line(xc - 2.6, yn, xc + 2.6, yn)
        pdf.line(xc + 2.6, yn, xc + 2.6, yn + 2.2)

    # Marca de terra/PE (ramo lateral + barra)
    if tem_terra:
        yt = 131.5
        pdf.line(xc, yt, xc + 3.2, yt)
        pdf.line(xc + 3.2, yt, xc + 3.2, yt + 2.6)

def gerar_pdf_completo(cliente, obra, responsavel, registro, concessionaria, circuitos, padrao, inc_padrao, protecao):
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)

    # --- PÁGINA 1: LAUDO TÉCNICO ---
    pdf.add_page()
    pdf.set_fill_color(15, 23, 42)
    pdf.rect(10, 10, 190, 24, 'F')
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 12.5)
    pdf.set_xy(10, 13)
    pdf.cell(190, 7, "RB - SERVICOS ELETRICOS E AUTOMACAO RESIDENCIAL", ln=True, align="C")
    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_text_color(148, 163, 184)
    pdf.cell(190, 5, "Memorial Tecnico e Dimensionamento - ABNT NBR 5410", ln=True, align="C")

    pdf.set_text_color(15, 23, 42)
    pdf.set_xy(10, 38)
    pdf.set_fill_color(241, 245, 249)
    pdf.rect(10, 38, 190, 24, 'F')
    pdf.set_font("Helvetica", "B", 9.5)
    pdf.set_xy(13, 40)
    pdf.cell(184, 5, limpar_texto_pdf(f"CLIENTE: {cliente.upper() if cliente else 'NAO INFORMADO'}"), ln=True)
    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_x(13)
    pdf.cell(184, 5, limpar_texto_pdf(f"Endereco da Obra: {obra if obra else 'Nao informado'}"), ln=True)
    pdf.set_x(13)
    pdf.cell(184, 5, limpar_texto_pdf(f"Responsavel Tecnico: {responsavel if responsavel else 'Nao informado'} | Registro: {registro if registro else 'Nao informado'}"), ln=True)
    pdf.set_x(13)
    pdf.cell(184, 5, limpar_texto_pdf(f"Concessionaria: {concessionaria}"), ln=True)
    pdf.ln(5)

    if inc_padrao:
        pdf.set_font("Helvetica", "B", 10.5)
        pdf.set_text_color(2, 132, 199)
        pdf.cell(190, 7, "1. PADRAO DE ENTRADA E PROTECAO GERAL DO QGD", ln=True)
        pdf.set_text_color(30, 41, 59)
        pdf.set_font("Helvetica", "", 9)
        pdf.cell(190, 5, limpar_texto_pdf(f"- Fornecimento: {padrao['tipo']} | Demanda: {padrao['demanda_kva']:.2f} kVA | Motivo: {padrao['motivo']}"), ln=True)
        pdf.cell(190, 5, limpar_texto_pdf(f"- Geral: {padrao['disjuntor']} A ({padrao['polos_geral']}) | Ramal: Cobre {padrao['cabo']} mm2"), ln=True)
        pdf.cell(190, 5, limpar_texto_pdf(f"- DPS: {protecao['qtd_dps']}x Classe II (45kA/275V) + IDR: {protecao['idr_polos']} {protecao['idr_amperagem']}A (30mA)"), ln=True)
        pdf.ln(4)

    pdf.set_font("Helvetica", "B", 10.5)
    pdf.set_text_color(2, 132, 199)
    pdf.cell(190, 7, "2. QUADRO DE CARGAS E CIRCUITOS (ABNT NBR 5410)", ln=True)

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

    # --- PÁGINA 2: DIAGRAMA UNIFILAR (BASEADO NO EXEMPLO, FIEL AO PROJETO) ---
    pdf.add_page(orientation="L")
    pdf.set_draw_color(15, 23, 42)
    pdf.set_line_width(0.6)
    pdf.rect(8, 8, 281, 194)

    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(15, 23, 42)
    pdf.set_xy(14, 11)
    pdf.cell(240, 6, limpar_texto_pdf(f"DIAGRAMA UNIFILAR - QGD RESIDENCIAL ({padrao['tipo'].upper()})"))

    cx = 56
    pdf.set_line_width(0.55)
    pdf.line(cx, 17, cx, 24)
    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_xy(cx + 8, 20)
    pdf.cell(65, 4, "Rede 127/220 V" if padrao['tipo'] != "Monofásico" else "Rede 127 V")

    r_med = 5.0
    pdf.ellipse(cx - r_med, 24, r_med * 2, r_med * 2)
    pdf.set_font("Helvetica", "B", 7)
    pdf.set_xy(cx - r_med, 27.2)
    pdf.cell(r_med * 2, 3.5, "kWh", align="C")
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.set_xy(cx + 7, 27.5)
    pdf.cell(30, 4, "Medidor")

    pdf.line(cx, 24 + r_med * 2, cx, 43)
    pdf.line(cx - 2.5, 37.5, cx + 2.5, 37.5)
    pdf.line(cx - 2.5, 39.5, cx + 2.5, 39.5)
    pdf.set_font("Helvetica", "", 8)
    pdf.set_xy(cx + 4.5, 36.8)
    pdf.cell(35, 4, f"{padrao['cabo']} mm2")

    desenhar_simbolo_disjuntor(pdf, cx, 48.5, polos=2 if padrao['tipo'] != "Monofásico" else 1)
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.set_xy(cx + 8, 46.5)
    pdf.cell(65, 4.5, limpar_texto_pdf(f"DG {padrao['polos_short']} {padrao['disjuntor']} A"))

    pdf.line(cx, 54, cx, 66)
    pdf.line(cx, 60, cx + 52, 60)
    pdf.line(cx + 52, 60, cx + 52, 67)
    pdf.rect(cx + 48.5, 67, 7, 11)
    pdf.line(cx + 47.2, 77, cx + 56.2, 68)
    desenhar_terra_pdf(pdf, cx + 52, 78)
    pdf.set_font("Helvetica", "B", 8)
    pdf.set_xy(cx + 58, 70.5)
    pdf.cell(65, 4, f"DPS classe II ({protecao['qtd_dps']}x)")

    desenhar_simbolo_disjuntor(pdf, cx, 71.5, polos=2 if padrao['tipo'] != "Monofásico" else 1)
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.set_xy(cx + 8, 69.5)
    pdf.cell(75, 4.5, limpar_texto_pdf(f"DR {protecao['idr_amperagem']} A 30 mA"))
    pdf.line(cx, 77, cx, 90)

    mostrados = circuitos[:9]
    colunas_diag = list(mostrados) + [{
        "numero": len(circuitos) + 1, "nome": "Reserva",
        "disjuntor": 20, "polos": 2 if padrao['tipo'] != "Monofásico" else 1,
        "polos_short": "2P" if padrao['tipo'] != "Monofásico" else "1P",
        "tensao": 220 if padrao['tipo'] != "Monofásico" else 127,
        "bitola": None, "tipo": "RES"
    }]
    n_cols = len(colunas_diag)
    x_min, x_max, y_bar = 16, 280, 90
    pdf.set_line_width(1.1)
    pdf.line(x_min, y_bar, x_max, y_bar)
    esp = (x_max - x_min - 20) / max(n_cols - 1, 1)

    for i, c in enumerate(colunas_diag):
        xc = x_min + 10 + i * esp
        pdf.set_draw_color(15, 23, 42)
        pdf.set_line_width(0.5)
        pdf.line(xc, y_bar, xc, 102)
        desenhar_simbolo_disjuntor(pdf, xc, 107.5, polos=c['polos'])
        pdf.line(xc, 113, xc, 136)

        if c['tipo'] != "RES":
            desenhar_marcas_condutores_circuito(pdf, xc, c)

        pdf.set_font("Helvetica", "B", 8)
        pdf.set_text_color(185, 28, 28) if c['tipo'] != "RES" else pdf.set_text_color(100, 116, 139)
        pdf.set_xy(xc - 13, 138)
        pdf.cell(26, 4, f"C{c['numero']}", align="C")

        pdf.set_text_color(15, 23, 42)
        pdf.set_font("Helvetica", "", 6.4)
        nome_c = limpar_texto_pdf(c['nome'])
        if len(nome_c) > 22:
            nome_c = nome_c[:20] + ".."
        pdf.set_xy(xc - 13.5, 142.5)
        pdf.multi_cell(27, 3.2, nome_c, align="C")

        pdf.set_font("Helvetica", "", 7)
        pdf.set_xy(xc - 13, 153.5)
        pdf.cell(26, 3.8, f"{c['polos_short']} {c['disjuntor']}A {c['tensao']}V" if c['tipo'] != "RES" else f"{c['polos_short']} {c['disjuntor']}A", align="C")
        pdf.set_xy(xc - 13, 157.5)
        pdf.cell(26, 3.8, f"{c['bitola']} mm2" if c['bitola'] else "-", align="C")

    pdf.set_draw_color(15, 23, 42)
    pdf.set_line_width(1.1)
    pdf.line(16, 169, 267, 169)
    pdf.set_font("Helvetica", "B", 9)
    pdf.set_xy(269, 167)
    pdf.cell(15, 4, "PE")
    desenhar_terra_pdf(pdf, 32, 169)

    pdf.set_font("Helvetica", "", 7.2)
    pdf.set_xy(16, 181)
    pdf.cell(160, 4, "Legenda de condutores: 127V 1P = F+N+PE | 220V 2P = 2F+PE (Neutro apenas onde exigido).")

    pdf.set_fill_color(241, 245, 249)
    pdf.rect(185, 176, 98, 23, 'DF')
    pdf.set_font("Helvetica", "B", 7.5)
    pdf.set_xy(187, 178)
    pdf.cell(94, 4, limpar_texto_pdf(f"Cliente: {cliente or 'Nao informado'}"))
    pdf.set_font("Helvetica", "", 7)
    pdf.set_xy(187, 183)
    pdf.cell(94, 4, limpar_texto_pdf(f"Resp. Tec.: {responsavel or 'Nao informado'} | Reg: {registro or '-'}"))
    pdf.set_xy(187, 188)
    pdf.cell(94, 4, limpar_texto_pdf(f"Padrao: {padrao['tipo']} ({padrao['disjuntor']}A) | NBR 5410"))
    pdf.set_xy(187, 193)
    pdf.cell(94, 4, limpar_texto_pdf(f"Total circuitos: {len(circuitos)} (ver memorial)"))

    return bytes(pdf.output())

def _carregar_fonte(tamanho, bold=False):
    candidatos = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
    ]
    for path in candidatos:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, tamanho)
            except Exception:
                pass
    return ImageFont.load_default()

def gerar_jpg_quadro_ilustrado(cliente, responsavel, circuitos, padrao, protecao):
    """Quadro elétrico ilustrado em JPG com visual próximo ao exemplo da esquerda e dados do projeto."""
    W, H = 1600, 1080
    img = Image.new("RGB", (W, H), "#f3f4f6")
    draw = ImageDraw.Draw(img)

    f_title = _carregar_fonte(24, bold=True)
    f_sub = _carregar_fonte(15, bold=False)
    f_sec = _carregar_fonte(16, bold=True)
    f_sm = _carregar_fonte(13, bold=False)
    f_sm_b = _carregar_fonte(13, bold=True)

    # Cabeçalho superior
    draw.rectangle([0, 0, W, 76], fill="#0f172a")
    draw.text((28, 14), "DIAGRAMA DETALHADO — RB SERVIÇOS ELÉTRICOS E AUTOMAÇÃO RESIDENCIAL", fill="#ffffff", font=f_title)
    draw.text((28, 46), f"Cliente: {cliente or 'Não informado'}  |  Padrão: {padrao['tipo']} ({padrao['disjuntor']}A)  |  Resp.: {responsavel or 'Não informado'}", fill="#94a3b8", font=f_sub)

    # Entrada superior (Fases marrom/laranja, Neutro azul, Terra verde)
    draw.rectangle([330, 76, 405, 165], fill="#c2410c", outline="#7c2d12", width=3)
    draw.text((312, 112), "ENTRADA", fill="#0f172a", font=f_sm_b)
    for idx, cor in enumerate(["#9a3412", "#ea580c", "#0284c7", "#16a34a"]):
        x_f = 344 + idx * 16
        draw.line([(x_f, 76), (x_f, 235)], fill=cor, width=6)

    # Caixa externa do QGD
    draw.rounded_rectangle([190, 165, 860, 985], radius=22, fill="#dbe2ea", outline="#334155", width=5)
    draw.rounded_rectangle([212, 187, 838, 963], radius=14, fill="#e2e8f0", outline="#64748b", width=2)

    # Trilho DIN 1: Geral + IDR
    draw.rectangle([240, 235, 810, 395], fill="#cbd5e1", outline="#475569", width=2)
    draw.text((246, 206), f"CHAVE GERAL {padrao['disjuntor']}A ({padrao['polos_short']})", fill="#0f172a", font=f_sec)
    draw.text((535, 206), f"IDR {protecao['idr_amperagem']}A / 30mA", fill="#0f172a", font=f_sec)

    # Disjuntor Geral (vermelho)
    draw.rectangle([265, 255, 455, 375], fill="#f8fafc", outline="#0f172a", width=3)
    draw.rectangle([305, 295, 415, 335], fill="#dc2626", outline="#7f1d1d", width=2)
    draw.text((318, 306), "GERAL", fill="#ffffff", font=f_sm_b)

    # IDR (amarelo/preto)
    draw.rectangle([525, 255, 785, 375], fill="#f8fafc", outline="#0f172a", width=3)
    draw.rectangle([565, 282, 635, 315], fill="#facc15", outline="#854d0e", width=2)
    draw.rectangle([665, 282, 745, 345], fill="#1e293b")
    draw.text((572, 332), "DR 30mA", fill="#0f172a", font=f_sm_b)

    # Barramento de Fase (cobre)
    draw.rectangle([240, 445, 810, 482], fill="#d97706", outline="#78350f", width=3)
    draw.text((26, 454), "BARRA FASE", fill="#78350f", font=f_sec)

    # Trilho DIN 2: MCBs
    draw.rectangle([240, 540, 810, 710], fill="#cbd5e1", outline="#475569", width=2)
    mostrados = circuitos[:9]
    n = max(len(mostrados), 1)
    larg_total = 540
    larg_mcb = larg_total // n
    for i, c in enumerate(mostrados):
        x0 = 255 + i * larg_mcb
        x1 = x0 + larg_mcb - 8
        cor_topo = "#f59e0b" if c['tensao'] == 220 else "#0284c7"
        draw.line([(x0 + (x1 - x0)//2, 482), (x0 + (x1 - x0)//2, 555)], fill=cor_topo, width=4)
        draw.rectangle([x0, 555, x1, 695], fill="#ffffff", outline="#0f172a", width=2)
        draw.rectangle([x0, 555, x1, 578], fill=cor_topo)
        draw.rectangle([x0 + 8, 615, x1 - 8, 645], fill="#1e293b")
        draw.text((x0 + 6, 584), f"C{c['numero']}", fill="#0f172a", font=f_sm_b)
        draw.text((x0 + 6, 662), f"{c['disjuntor']}A", fill="#0f172a", font=f_sm_b)

    # Barras inferiores: Neutro e Terra
    draw.rectangle([245, 845, 510, 892], fill="#0ea5e9", outline="#0369a1", width=3)
    draw.text((305, 902), "BARRA DE NEUTRO (AZUL)", fill="#0369a1", font=f_sm_b)
    draw.rectangle([545, 845, 805, 892], fill="#22c55e", outline="#15803d", width=3)
    draw.text((595, 902), "BARRA DE TERRA (PE)", fill="#15803d", font=f_sm_b)

    # Fiação interna esquemática
    draw.line([(360, 375), (360, 445)], fill="#c2410c", width=5)
    draw.line([(310, 695), (310, 845)], fill="#0284c7", width=4)
    draw.line([(680, 695), (680, 845)], fill="#16a34a", width=4)

    # Coluna direita: Cargas agrupadas
    draw.text((925, 178), "CARGAS E CIRCUITOS AGRUPADOS (CONFORME PROJETO)", fill="#0f172a", font=f_sec)
    for i, c in enumerate(circuitos[:8]):
        y_box = 225 + i * 92
        cor_f = "#ea580c" if c['tensao'] == 220 else "#0284c7"
        draw.line([(860, y_box + 26), (925, y_box + 26)], fill=cor_f, width=5)
        if c['tensao'] == 127:
            draw.line([(860, y_box + 38), (925, y_box + 38)], fill="#0284c7", width=4)
        draw.line([(860, y_box + 50), (925, y_box + 50)], fill="#16a34a", width=4)

        draw.rounded_rectangle([925, y_box, 1560, y_box + 72], radius=10, fill="#ffffff", outline="#475569", width=2)
        draw.rectangle([925, y_box, 942, y_box + 72], fill=cor_f)
        nome_c = c['nome'][:52]
        draw.text((958, y_box + 12), f"C{c['numero']} — {nome_c}", fill="#0f172a", font=f_sm_b)
        draw.text((958, y_box + 40), f"{c['tensao']}V  |  {c['bitola']} mm²  |  {c['polos_short']} {c['disjuntor']}A  |  {c['dr']}", fill="#475569", font=f_sm)

    draw.text((28, 1032), "Esquema ilustrativo para apoio à montagem. Validar sempre o Diagrama Unifilar (PDF) e a ABNT NBR 5410.", fill="#475569", font=f_sub)

    out = BytesIO()
    img.save(out, format="JPEG", quality=93)
    return out.getvalue()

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

def gerar_word_profissional(cliente, obra, responsavel, registro, concessionaria, circuitos, padrao, inc_padrao, protecao, resumo_disj, resumo_cabos, cabos_por_cor):
    doc = Document()
    for section in doc.sections:
        section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Inches(0.7)

    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(10.5)
    style.font.color.rgb = RGBColor(30, 41, 59)

    tbl_header = doc.add_table(rows=1, cols=1)
    tbl_header.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell_h = tbl_header.cell(0, 0)
    cell_h.width = Inches(7.1)
    set_cell_background(cell_h, "0F172A")
    set_cell_margins(cell_h, top=180, bottom=180, left=200, right=200)
    p_h1 = cell_h.paragraphs[0]
    p_h1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_h1 = p_h1.add_run("RB — SERVIÇOS ELÉTRICOS E AUTOMAÇÃO RESIDENCIAL\n")
    r_h1.bold = True; r_h1.font.size = Pt(14); r_h1.font.color.rgb = RGBColor(255, 255, 255)
    r_h2 = p_h1.add_run("Memorial Descritivo e Lista de Materiais • ABNT NBR 5410")
    r_h2.font.size = Pt(10); r_h2.font.color.rgb = RGBColor(56, 189, 248)
    doc.add_paragraph()

    tbl_info = doc.add_table(rows=2, cols=2)
    tbl_info.style = 'Table Grid'
    dados_info = [
        ("CLIENTE / PROPRIETÁRIO:", cliente if cliente else "Não informado", "CONCESSIONÁRIA / NORMA:", concessionaria),
        ("ENDEREÇO DA OBRA:", obra if obra else "Não informado", "RESPONSÁVEL TÉCNICO:", f"{responsavel} (Reg: {registro})")
    ]
    for r_idx, (k1, v1, k2, v2) in enumerate(dados_info):
        c0, c1 = tbl_info.cell(r_idx, 0), tbl_info.cell(r_idx, 1)
        c0.width = c1.width = Inches(3.55)
        for c, k, v in [(c0, k1, v1), (c1, k2, v2)]:
            set_cell_background(c, "F8FAFC"); set_cell_margins(c, 90, 90, 120, 120)
            p = c.paragraphs[0]
            rk = p.add_run(f"{k}\n"); rk.bold = True; rk.font.size = Pt(8.5); rk.font.color.rgb = RGBColor(2, 132, 199)
            p.add_run(v).bold = True

    if inc_padrao:
        h1 = doc.add_heading("1. PADRÃO DE ENTRADA E PROTEÇÃO GERAL DO QUADRO (QGD)", level=2)
        h1.runs[0].font.color.rgb = RGBColor(15, 23, 42)
        p_pad = doc.add_paragraph()
        p_pad.add_run("Critério de Atendimento: ").bold = True; p_pad.add_run(f"{padrao['tipo']} ({padrao['motivo']})\n")
        p_pad.add_run("Demanda Máxima Diversificada: ").bold = True; p_pad.add_run(f"{padrao['demanda_kva']:.2f} kVA\n")
        p_pad.add_run("Disjuntor Geral de Entrada: ").bold = True; p_pad.add_run(f"{padrao['disjuntor']} A — Modelo {padrao['polos_geral']} (Curva C)\n")
        p_pad.add_run("Condutores do Ramal de Entrada: ").bold = True; p_pad.add_run(f"Cabo de Cobre Isolado 0,6/1kV seção {padrao['cabo']} mm²\n")
        p_pad.add_run("Proteção Contra Surtos (DPS): ").bold = True; p_pad.add_run(f"{protecao['qtd_dps']} unidades Classe II (45kA / 275V)\n")
        p_pad.add_run("Proteção Diferencial Residual (IDR Geral): ").bold = True; p_pad.add_run(f"1 unidade {protecao['idr_polos']} de {protecao['idr_amperagem']} A — Sensibilidade 30 mA")

    h2 = doc.add_heading("2. QUADRO DE DISTRIBUIÇÃO E CIRCUITOS TERMINAIS (NBR 5410)", level=2)
    h2.runs[0].font.color.rgb = RGBColor(15, 23, 42)
    tbl_circ = doc.add_table(rows=1, cols=7)
    tbl_circ.style = 'Table Grid'
    col_widths = [Inches(0.55), Inches(2.35), Inches(0.65), Inches(0.75), Inches(0.85), Inches(1.15), Inches(0.80)]
    headers_w = ["Circ.", "Descrição / Ambiente", "Tensão", "Potência", "Condutor", "Disjuntor DIN", "Proteção DR"]
    for i, title in enumerate(headers_w):
        cell = tbl_circ.rows[0].cells[i]; cell.width = col_widths[i]
        set_cell_background(cell, "0F172A"); set_cell_margins(cell, 90, 90, 80, 80)
        p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(title); r.bold = True; r.font.size = Pt(9); r.font.color.rgb = RGBColor(255, 255, 255)

    for idx, circ in enumerate(circuitos):
        row = tbl_circ.add_row()
        bg = "F1F5F9" if idx % 2 == 1 else "FFFFFF"
        valores = [f"C{circ['numero']}", circ['nome'], f"{circ['tensao']} V", f"{circ['potencia']:.0f} VA",
                   f"{circ['bitola']} mm²", f"{circ['disjuntor']}A ({circ['polos_desc']})",
                   "OBRIGATÓRIO" if "OBRIG" in circ['dr'] else "Opcional"]
        for i, val in enumerate(valores):
            cell = row.cells[i]; cell.width = col_widths[i]
            set_cell_background(cell, bg); set_cell_margins(cell, 70, 70, 80, 80)
            p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.LEFT if i == 1 else WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(val); r.font.size = Pt(9)
            if i in [0, 4, 5]: r.bold = True

    h3 = doc.add_heading("3. LISTA DE MATERIAIS PARA COMPRA E EXECUÇÃO EM OBRA", level=2)
    h3.runs[0].font.color.rgb = RGBColor(15, 23, 42)
    p_nota = doc.add_paragraph("Condutores separados por cor (Fase, Neutro e Terra/PE) com +10% de margem de corte:")
    p_nota.runs[0].italic = True; p_nota.runs[0].font.size = Pt(9.5)

    tbl_mat = doc.add_table(rows=1, cols=3)
    tbl_mat.style = 'Table Grid'
    w_mat = [Inches(1.5), Inches(4.4), Inches(1.2)]
    for i, t in enumerate(["Categoria", "Especificação Técnica do Material", "Quantidade"]):
        c = tbl_mat.rows[0].cells[i]; c.width = w_mat[i]
        set_cell_background(c, "0284C7"); set_cell_margins(c, 80, 80, 100, 100)
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i != 1 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(t); r.bold = True; r.font.size = Pt(9); r.font.color.rgb = RGBColor(255, 255, 255)

    itens_materiais = []
    if inc_padrao:
        itens_materiais.append(("Padrão de Entrada", f"Disjuntor Geral {padrao['polos_geral']} DIN/Caixa Moldada {padrao['disjuntor']} A", "1 un."))
        itens_materiais.append(("Padrão de Entrada", f"Cabo de Cobre Isolado 0,6/1kV — Seção {padrao['cabo']} mm² (Ramal)", "15,0 m"))
    itens_materiais.append(("Proteção QGD", "Dispositivo de Proteção contra Surtos (DPS) Classe II 45kA / 275V", f"{protecao['qtd_dps']} un."))
    itens_materiais.append(("Proteção QGD", f"Interruptor Diferencial Residual (IDR) {protecao['idr_polos']} {protecao['idr_amperagem']}A / 30mA", "1 un."))

    for (amp, polos), qtd in sorted(resumo_disj.items()):
        tipo_p = "Bipolar (2P)" if polos == 2 else "Monopolar (1P)"
        itens_materiais.append(("Disjuntores DIN", f"Disjuntor Termomagnético {tipo_p} Curva C — {amp} A", f"{qtd} un."))

    for bitola, cores in sorted(cabos_por_cor.items()):
        for chave, nome_cor in [("F", "Fase"), ("N", "Neutro"), ("T", "Terra (PE)")]:
            metros_c = math.ceil(cores[chave] * 1.10)
            if metros_c > 0:
                itens_materiais.append(("Condutores", f"Cabo Flexível Anti-chama 450/750V — {bitola} mm² ({nome_cor})", f"{metros_c} m"))

    for idx, (cat, spec, qtd) in enumerate(itens_materiais):
        row = tbl_mat.add_row()
        bg = "F8FAFC" if idx % 2 == 1 else "FFFFFF"
        for i, val in enumerate([cat, spec, qtd]):
            c = row.cells[i]; c.width = w_mat[i]
            set_cell_background(c, bg); set_cell_margins(c, 65, 65, 100, 100)
            p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i != 1 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(val); r.font.size = Pt(9)
            if i == 2: r.bold = True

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
    st.download_button("📤 Exportar Arquivo de Projeto", data=json_string, file_name="projeto_rb_eletrica.json", mime="application/json", use_container_width=True)
    arquivo_importado = st.file_uploader("📥 Carregar Projeto Salvo", type=["json"])
    if arquivo_importado is not None:
        try:
            dados_carregados = json.load(arquivo_importado)
            st.session_state.comodos = dados_carregados
            contagem = {}
            for c in dados_carregados:
                if 'nome' in c:
                    nome_puro = c['nome'].rsplit(' ', 1)[0]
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
st.markdown(f"""
    <div class="hero-banner">
        <div class="brand-lockup">
            {LOGO_RB_SVG}
            <div>
                <h1 class="hero-title">RIBEIRO<span>SERVIÇOS ELÉTRICOS E AUTOMAÇÃO RESIDENCIAL</span></h1>
                <p class="hero-subtitle">Dimensionamento Executivo, Memorial Descritivo e Diagrama Unifilar Automatizado</p>
            </div>
        </div>
        <div class="nbr-badge">✔ 100% CONFORME ABNT NBR 5410</div>
    </div>
""", unsafe_allow_html=True)

with st.expander("📋 DADOS DO CLIENTE, RESPONSÁVEL TÉCNICO E PADRÃO DE ENTRADA", expanded=True):
    c_cli1, c_cli2 = st.columns(2)
    nome_cliente = c_cli1.text_input("Nome do Cliente / Proprietário", placeholder="Ex: João Silva")
    endereco_obra = c_cli2.text_input("Endereço Completo da Obra", placeholder="Ex: Av. Atlântica, 1050 - Conceição da Barra/ES")
    c_prof1, c_prof2, c_prof3 = st.columns([1.2, 0.8, 1.2])
    nome_responsavel = c_prof1.text_input("Responsável Técnico", placeholder="Ex: Thiago Henrique")
    registro_tecnico = c_prof2.text_input("Registro (CREA / CFT)", placeholder="Ex: 506325")
    estado_origem = c_prof3.selectbox("Concessionária Local:", [
        "Espírito Santo (ES) - EDP ES", "São Paulo (SP) - ENEL SP", "São Paulo (SP) - CPFL Paulista",
        "Rio de Janeiro (RJ) - LIGHT", "Rio de Janeiro (RJ) - ENEL RJ"
    ])
    c_pad1, c_pad2 = st.columns([1, 1.5])
    inclui_padrao_entrada = c_pad1.checkbox("Incluir Padrão de Entrada no Laudo", value=True)
    opcao_forcada_padrao = c_pad2.selectbox("Critério de Seleção do Padrão de Entrada:", [
        "Automático Inteligente (Promove para Bifásico se houver carga 220V)",
        "Forçar Padrão Bifásico (Recomendado p/ equipamentos 220V)",
        "Forçar Padrão Trifásico"
    ])

st.markdown("---")

# ==============================================================================
# 7. CADASTRO DE AMBIENTES E CARGAS + RESULTADOS
# ==============================================================================
col_cadastro, col_projeto = st.columns([1.15, 1.45], gap="large")

with col_cadastro:
    st.markdown("### 📐 Cadastro de Ambientes e Cargas")
    opcoes_comodos = ["Sala", "Sala de Estar", "Quarto", "Suíte", "Corredor", "Banheiro", "Cozinha", "Área de Serviço", "Garagem", "Escritório", "Varanda"]
    nome_c = st.selectbox("Ambiente:", opcoes_comodos)
    idx_tipo = 1 if nome_c in ["Cozinha", "Área de Serviço", "Banheiro"] else 0
    tipo_c = st.radio("Classificação NBR 5410:", ["Área Seca", "Área Úmida/Molhada"], index=idx_tipo, horizontal=True)
    possui_suite = st.checkbox("Possui Banheiro Integrado (Suíte)", value=(nome_c == "Suíte"))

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
    equip_sugestao = st.selectbox("Selecione o Equipamento Dedicado:", [
        "Nenhum / Selecione...", "Chuveiro Elétrico", "Ar Condicionado", "Lava e Seca",
        "Forno Elétrico", "Micro-ondas Grande", "Torneira Elétrica", "Outro (Manual)"
    ])
    opcoes_potencia, fp_sugerido, tensao_sugerida, mostrar_manual = [0], 1.0, 220, False
    if equip_sugestao == "Chuveiro Elétrico": opcoes_potencia, fp_sugerido, tensao_sugerida = [4400, 5500, 6800, 7500], 1.0, 220
    elif equip_sugestao == "Ar Condicionado": opcoes_potencia, fp_sugerido, tensao_sugerida = [900, 1200, 1600, 2200], 0.80, 220
    elif equip_sugestao == "Lava e Seca": opcoes_potencia, fp_sugerido, tensao_sugerida = [2000, 2500, 3000], 0.85, 220
    elif equip_sugestao == "Forno Elétrico": opcoes_potencia, fp_sugerido, tensao_sugerida = [1500, 2200, 3500], 1.0, 220
    elif equip_sugestao == "Micro-ondas Grande": opcoes_potencia, fp_sugerido, tensao_sugerida = [1200, 1500, 1800], 0.90, 127
    elif equip_sugestao == "Torneira Elétrica": opcoes_potencia, fp_sugerido, tensao_sugerida = [3500, 4500, 5500], 1.0, 220
    elif equip_sugestao == "Outro (Manual)": mostrar_manual = True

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
            st.session_state.tues_temporarias.append({
                "equipamento": nome_tue, "potencia_w": w_tue,
                "potencia_va": w_tue / fp_tue, "tensao": v_tue, "fp": fp_tue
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
        is_molhada = "Úmida" in tipo_c
        area_calc = larg_c * comp_c
        per_calc = 2 * (larg_c + comp_c)
        va_ilum = 100 if area_calc <= 6 else 100 + (math.floor((area_calc - 6) / 4) * 60)
        va_tugs_quarto, va_tugs_banheiro = 0, 0
        if possui_suite:
            va_tugs_quarto = max(1, math.ceil(per_calc / 5)) * 100
            va_tugs_banheiro = 600
            is_molhada = False
        else:
            if is_molhada:
                q_tugs = max(1, math.ceil(per_calc / 3.5))
                va_tugs_quarto = (3 * 600) + ((q_tugs - 3) * 100) if q_tugs > 3 else q_tugs * 600
            else:
                va_tugs_quarto = max(1, math.ceil(per_calc / 5)) * 100

        st.session_state.comodos_contagem[nome_c] = st.session_state.comodos_contagem.get(nome_c, 0) + 1
        st.session_state.comodos.append({
            "nome": f"{nome_c} {st.session_state.comodos_contagem[nome_c]}", "molhada": is_molhada,
            "largura": larg_c, "comprimento": comp_c, "area": area_calc, "perimetro": per_calc,
            "tensao": tensao_c, "distancia": dist_c, "va_ilum": va_ilum, "va_tugs": va_tugs_quarto,
            "agrupados": agrup_c, "is_suite": possui_suite, "va_banheiro": va_tugs_banheiro,
            "tues": list(st.session_state.tues_temporarias)
        })
        st.session_state.tues_temporarias = []
        st.rerun()

    if c_btn2.button("🗑️ Limpar Tudo", use_container_width=True):
        st.session_state.comodos = []
        st.session_state.tues_temporarias = []
        st.session_state.comodos_contagem = {}
        st.rerun()

with col_projeto:
    st.markdown("### 📊 Engenharia e Quadro de Distribuição (QGD)")
    if not st.session_state.comodos:
        st.info("👈 Cadastre o primeiro ambiente ao lado para gerar automaticamente o dimensionamento elétrico, o memorial em Word, o diagrama unifilar em PDF e o quadro ilustrado em JPG.")
    else:
        circuitos, c_num = [], 1
        for v in (127, 220):
            ilum_comodos = [c for c in st.session_state.comodos if c['tensao'] == v]
            if ilum_comodos:
                circuitos.append({"numero": c_num, "nome": f"Iluminação Geral ({v}V)", "potencia": sum(c['va_ilum'] for c in ilum_comodos),
                                  "tensao": v, "tipo": "ILUM", "dr": "RECOMENDADO", "distancia": max(c['distancia'] for c in ilum_comodos),
                                  "agrupados": max(c['agrupados'] for c in ilum_comodos)})
                c_num += 1
        for v in (127, 220):
            for u in [c for c in st.session_state.comodos if c['tensao'] == v and c['molhada']]:
                circuitos.append({"numero": c_num, "nome": f"TUGs Área Molhada - {u['nome']}", "potencia": u['va_tugs'],
                                  "tensao": v, "tipo": "TUG", "dr": "OBRIGATÓRIO (DR)", "distancia": u['distancia'], "agrupados": u['agrupados']})
                c_num += 1
            for s in [c for c in st.session_state.comodos if c['tensao'] == v and c['is_suite']]:
                circuitos.append({"numero": c_num, "nome": f"TUG Banheiro - {s['nome']}", "potencia": s['va_banheiro'],
                                  "tensao": v, "tipo": "TUG", "dr": "OBRIGATÓRIO (DR)", "distancia": s['distancia'], "agrupados": s['agrupados']})
                c_num += 1
            secas = [{"nome": c['nome'], "va_tugs": c['va_tugs'], "distancia": c['distancia'], "agrupados": c['agrupados']}
                     for c in st.session_state.comodos if c['tensao'] == v and not c['molhada']]
            c_nome, c_va, c_dist, c_agrup = [], 0, 0, 1
            limite = 1200 if v == 127 else 2500
            for s in secas:
                if c_va + s['va_tugs'] <= limite:
                    c_nome.append(s['nome']); c_va += s['va_tugs']; c_dist = max(c_dist, s['distancia']); c_agrup = max(c_agrup, s['agrupados'])
                else:
                    if c_va > 0:
                        circuitos.append({"numero": c_num, "nome": f"TUGs Secas ({', '.join(c_nome)})", "potencia": c_va,
                                          "tensao": v, "tipo": "TUG", "dr": "RECOMENDADO", "distancia": c_dist, "agrupados": c_agrup})
                        c_num += 1
                    c_nome, c_va, c_dist, c_agrup = [s['nome']], s['va_tugs'], s['distancia'], s['agrupados']
            if c_va > 0:
                circuitos.append({"numero": c_num, "nome": f"TUGs Secas ({', '.join(c_nome)})", "potencia": c_va,
                                  "tensao": v, "tipo": "TUG", "dr": "RECOMENDADO", "distancia": c_dist, "agrupados": c_agrup})
                c_num += 1
        for c in st.session_state.comodos:
            for t in c['tues']:
                circuitos.append({"numero": c_num, "nome": f"TUE - {t['equipamento']} ({c['nome']})", "potencia": t['potencia_va'],
                                  "potencia_w": t['potencia_w'], "tensao": t['tensao'], "tipo": "TUE", "dr": "OBRIGATÓRIO (DR)",
                                  "distancia": c['distancia'], "agrupados": c['agrupados']})
                c_num += 1

        pot_ilum_tug_w = sum(circ['potencia'] * 0.8 for circ in circuitos if circ['tipo'] != "TUE")
        pot_tue_w = sum(circ.get('potencia_w', circ['potencia']) for circ in circuitos if circ['tipo'] == "TUE")
        fd_ilum = 0.86 if pot_ilum_tug_w <= 1000 else 0.75 if pot_ilum_tug_w <= 2000 else 0.52 if pot_ilum_tug_w <= 5000 else 0.40 if pot_ilum_tug_w <= 8000 else 0.35
        num_tues = len([circ for circ in circuitos if circ['tipo'] == "TUE"])
        fd_tue = 1.0 if num_tues <= 1 else 0.84 if num_tues == 2 else 0.76 if num_tues == 3 else 0.68 if num_tues == 4 else 0.55
        demanda_kva = (((pot_ilum_tug_w * fd_ilum) + (pot_tue_w * fd_tue)) / 0.92) / 1000

        if "ENEL SP" in estado_origem or "CPFL" in estado_origem: lim_mono, lim_bi = 12.0, 25.0
        elif "LIGHT" in estado_origem or "ENEL RJ" in estado_origem: lim_mono, lim_bi = 10.0, 20.0
        else: lim_mono, lim_bi = 15.0, 30.0

        tem_carga_220 = any(c['tensao'] == 220 for c in circuitos)
        if "Forçar Padrão Trifásico" in opcao_forcada_padrao or demanda_kva > lim_bi:
            padrao = {"tipo": "Trifásico", "disjuntor": 63, "cabo": 25.0, "demanda_kva": demanda_kva, "polos_geral": "Tripolar (3P)", "polos_short": "3P", "motivo": "Demanda/Seleção"}
            config_protecao = {"qtd_dps": 4, "dps_v": "275V", "idr_polos": "Tetrapolar (4P)", "idr_amperagem": 63}
        elif "Forçar Padrão Bifásico" in opcao_forcada_padrao or demanda_kva > lim_mono or tem_carga_220:
            dj_bi = 63 if demanda_kva > 15.0 else 50
            padrao = {"tipo": "Bifásico", "disjuntor": dj_bi, "cabo": 16.0 if dj_bi == 50 else 25.0, "demanda_kva": demanda_kva, "polos_geral": "Bipolar (2P)", "polos_short": "2P", "motivo": "Carga 220V ou demanda"}
            config_protecao = {"qtd_dps": 3, "dps_v": "275V", "idr_polos": "Tetrapolar / Bipolar 2P", "idr_amperagem": 63}
        else:
            padrao = {"tipo": "Monofásico", "disjuntor": 40, "cabo": 10.0, "demanda_kva": demanda_kva, "polos_geral": "Monopolar (1P)", "polos_short": "1P", "motivo": "Demanda 127V"}
            config_protecao = {"qtd_dps": 2, "dps_v": "275V", "idr_polos": "Bipolar (Fase + Neutro)", "idr_amperagem": 40}

        resumo_disjuntores = {}
        resumo_cabos = {1.5: 0.0, 2.5: 0.0, 4.0: 0.0, 6.0: 0.0, 10.0: 0.0, 16.0: 0.0}
        cabos_por_cor = {bit: {"F": 0.0, "N": 0.0, "T": 0.0} for bit in [1.5, 2.5, 4.0, 6.0, 10.0, 16.0]}

        for circ in circuitos:
            circ['corrente'] = circ['potencia'] / circ['tensao']
            f_agrup = 1.0 if circ['agrupados'] == 1 else 0.80 if circ['agrupados'] == 2 else 0.70 if circ['agrupados'] == 3 else 0.65
            b_final = 1.5 if circ['tipo'] == "ILUM" else 2.5
            while True:
                cap_base = {1.5: 17.5, 2.5: 24.0, 4.0: 32.0, 6.0: 41.0, 10.0: 57.0, 16.0: 76.0}[b_final]
                cap_corrigida = cap_base * f_agrup
                pct = ((2.0 * 0.0178 * circ['distancia'] * circ['corrente']) / b_final / circ['tensao']) * 100.0
                if circ['corrente'] <= cap_corrigida and pct <= 4.0:
                    circ['bitola'], circ['queda_tensao'], circ['iz_corrigida'] = b_final, pct, cap_corrigida
                    break
                secoes_superiores = {1.5: 2.5, 2.5: 4.0, 4.0: 6.0, 6.0: 10.0, 10.0: 16.0}
                b_final = secoes_superiores.get(b_final, 16.0)
                if b_final == 16.0:
                    circ['bitola'], circ['queda_tensao'], circ['iz_corrigida'] = 16.0, pct, cap_corrigida
                    break

            dj_adequado = next((d for d in [10, 16, 20, 25, 32, 40, 50, 63] if d >= circ['corrente']), 63)
            num_polos = 2 if circ['tensao'] == 220 else 1
            circ['disjuntor'], circ['polos'] = dj_adequado, num_polos
            circ['polos_short'] = "2P" if num_polos == 2 else "1P"
            circ['polos_desc'] = "Bipolar" if num_polos == 2 else "Monopolar"
            resumo_disjuntores[(dj_adequado, num_polos)] = resumo_disjuntores.get((dj_adequado, num_polos), 0) + 1
            resumo_cabos[circ['bitola']] += circ['distancia'] * 3.0

            dist = circ['distancia']
            bit = circ['bitola']
            if circ['tipo'] == "ILUM":
                cabos_por_cor[bit]["F"] += dist * (2 if num_polos == 2 else 1)
                cabos_por_cor[bit]["N"] += dist if circ['tensao'] == 127 else 0.0
                cabos_por_cor[bit]["T"] += dist * 0.5
            else:
                cabos_por_cor[bit]["F"] += dist * (2 if num_polos == 2 else 1)
                cabos_por_cor[bit]["N"] += dist if circ['tensao'] == 127 else 0.0
                cabos_por_cor[bit]["T"] += dist

        k1, k2, k3, k4 = st.columns(4)
        k1.markdown(f'<div class="kpi-card"><div class="kpi-label">Padrão Entrada</div><div class="kpi-value">{padrao["tipo"]}</div><div class="kpi-sub">Cabo {padrao["cabo"]} mm²</div></div>', unsafe_allow_html=True)
        k2.markdown(f'<div class="kpi-card"><div class="kpi-label">Demanda Total</div><div class="kpi-value">{demanda_kva:.2f} kVA</div><div class="kpi-sub">{estado_origem.split("-")[-1].strip()}</div></div>', unsafe_allow_html=True)
        k3.markdown(f'<div class="kpi-card"><div class="kpi-label">Disjuntor Geral</div><div class="kpi-value">{padrao["disjuntor"]} A</div><div class="kpi-sub">{padrao["polos_geral"]}</div></div>', unsafe_allow_html=True)
        k4.markdown(f'<div class="kpi-card"><div class="kpi-label">Circuitos QGD</div><div class="kpi-value">{len(circuitos)}</div><div class="kpi-sub">+ Reservas</div></div>', unsafe_allow_html=True)

        d_aba, mat_aba, v_aba = st.tabs(["🗂️ Quadro de Circuitos (QGD)", "📦 Lista de Materiais", "🏠 Ambientes Salvos"])
        with d_aba:
            for circ in circuitos:
                cls = "circuit-card circuit-card-220" if circ['tensao'] == 220 else "circuit-card"
                st.markdown(f'<div class="{cls}"><div class="circuit-header"><span class="circuit-title">C{circ["numero"]} — {circ["nome"]}</span><span class="badge-{"220" if circ["tensao"]==220 else "127"}">{circ["tensao"]}V ({circ["polos_short"]})</span></div><div style="font-size:13px;color:#cbd5e1;"><b>Cabo:</b> {circ["bitola"]} mm² | <b>Disjuntor:</b> {circ["disjuntor"]} A ({circ["polos_desc"]}) | <b>ΔV:</b> {circ["queda_tensao"]:.2f}%</div></div>', unsafe_allow_html=True)
        with mat_aba:
            for bit, cores in sorted(cabos_por_cor.items()):
                fm, nm, tm = math.ceil(cores["F"]*1.1), math.ceil(cores["N"]*1.1), math.ceil(cores["T"]*1.1)
                if fm + nm + tm > 0:
                    st.write(f"• **{bit} mm²:** Fase **{fm} m** | Neutro **{nm} m** | Terra (PE) **{tm} m** *(+10%)*")
        with v_aba:
            for idx, co in enumerate(st.session_state.comodos):
                with st.expander(f"📍 {co['nome'].upper()} ({co['area']:.1f} m²)"):
                    st.write(f"Iluminação: {co['va_ilum']} VA | TUGs: {co['va_tugs']} VA | Distância: {co['distancia']} m")
                    if st.button("Excluir Cômodo", key=f"del_c_{idx}"):
                        st.session_state.comodos.pop(idx); st.rerun()

        st.markdown("---")
        c_down1, c_down2, c_down3 = st.columns(3)
        dados_pdf = gerar_pdf_completo(nome_cliente, endereco_obra, nome_responsavel, registro_tecnico, estado_origem, circuitos, padrao, inclui_padrao_entrada, config_protecao)
        dados_word = gerar_word_profissional(nome_cliente, endereco_obra, nome_responsavel, registro_tecnico, estado_origem, circuitos, padrao, inclui_padrao_entrada, config_protecao, resumo_disjuntores, resumo_cabos, cabos_por_cor)
        dados_jpg = gerar_jpg_quadro_ilustrado(nome_cliente, nome_responsavel, circuitos, padrao, config_protecao)

        c_down1.download_button("📐 LAUDO + UNIFILAR (PDF)", data=dados_pdf, file_name="projeto_unifilar.pdf", mime="application/pdf", type="primary", use_container_width=True)
        c_down2.download_button("📝 MEMORIAL (WORD)", data=dados_word, file_name="memorial_eletrico.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
        c_down3.download_button("🖼️ QUADRO ILUSTRADO (JPG)", data=dados_jpg, file_name="quadro_eletrico_ilustrado.jpg", mime="image/jpeg", use_container_width=True)
