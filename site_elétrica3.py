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

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches

# ==============================================================================
# 1. CONFIGURAÇÃO DA PÁGINA E ESTILO
# ==============================================================================
st.set_page_config(
    page_title="Ribeiro Elétrica Pro | NBR 5410 (Sem Atalhos)",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
    html, body, [class*="css"] { font-family: 'Inter', sans-serif; }
    .main { background-color: #0b0f19; }
    .hero-banner {
        background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
        padding: 24px 30px; border-radius: 16px; margin-bottom: 18px;
        border: 1px solid #334155; border-left: 6px solid #0284c7;
        display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap;
    }
    .hero-title { margin: 0; font-size: 26px; font-weight: 800; color: #f8fafc; }
    .hero-title span { color: #38bdf8; }
    .hero-subtitle { margin: 4px 0 0 0; color: #94a3b8; font-size: 13px; }
    .nbr-badge {
        background-color: rgba(2, 132, 199, 0.15); color: #38bdf8;
        border: 1px solid #0284c7; padding: 7px 14px; border-radius: 999px;
        font-size: 12px; font-weight: 700;
    }
    .kpi-card {
        background-color: #111827; border: 1px solid #1f2937; border-radius: 12px;
        padding: 14px; text-align: center;
    }
    .kpi-label { color: #9ca3af; font-size: 11px; font-weight: 700; text-transform: uppercase; }
    .kpi-value { color: #f8fafc; font-size: 21px; font-weight: 800; margin-top: 4px; }
    .kpi-sub { color: #38bdf8; font-size: 11px; margin-top: 2px; }
    .circuit-card {
        background-color: #111827; border: 1px solid #1f2937; border-left: 4px solid #38bdf8;
        padding: 14px; border-radius: 10px; margin-bottom: 10px;
    }
    .circuit-card-220 { border-left: 4px solid #f59e0b; }
    .circuit-card-alerta { border: 1px solid #ef4444; border-left: 5px solid #ef4444; background-color: #1f1215; }
    .login-box {
        max-width: 420px; margin: 50px auto 16px auto;
        background: linear-gradient(145deg, #0f172a, #1e293b);
        padding: 32px; border-radius: 16px; border: 1px solid #334155; text-align: center;
    }
    </style>
""", unsafe_allow_html=True)

# ==============================================================================
# 2. AUTENTICAÇÃO
# ==============================================================================
if "autenticado" not in st.session_state:
    st.session_state.autenticado = False

if not st.session_state.autenticado:
    st.markdown("""
        <div class="login-box">
            <div style="font-size: 44px;">⚡</div>
            <h2 style="color: #fff; margin: 8px 0 4px 0;">RIBEIRO ELÉTRICA <span style="color:#38bdf8;">PRO</span></h2>
            <p style="color: #94a3b8; font-size: 13px;">Gestor Elétrico • Modo Conservador NBR 5410</p>
        </div>
    """, unsafe_allow_html=True)
    _, col_l, _ = st.columns([1, 1.2, 1])
    with col_l:
        senha = st.text_input("Senha de acesso:", type="password")
        if st.button("Entrar", use_container_width=True, type="primary"):
            if senha == "mudar123":
                st.session_state.autenticado = True
                st.rerun()
            else:
                st.error("Senha incorreta!")
    st.stop()

# ==============================================================================
# 3. ESTADO DA SESSÃO
# ==============================================================================
if "comodos" not in st.session_state:
    st.session_state.comodos = []
if "tues_temporarias" not in st.session_state:
    st.session_state.tues_temporarias = []
if "comodos_contagem" not in st.session_state:
    st.session_state.comodos_contagem = {}

# ==============================================================================
# 4. HELPERS DE TEXTO, UNIFILAR (PDF PAGINADO) E QUADRO ILUSTRADO (PNG)
# ==============================================================================
def limpar_pdf(txt):
    mapa = {
        "²": "2", "³": "3", "—": "-", "–": "-", "•": "-",
        "á": "a", "à": "a", "ã": "a", "â": "a", "Á": "A", "Ã": "A", "Â": "A",
        "é": "e", "ê": "e", "É": "E", "Ê": "E",
        "í": "i", "Í": "I", "ó": "o", "ô": "o", "õ": "o", "Ó": "O", "Ô": "O", "Õ": "O",
        "ú": "u", "ü": "u", "Ú": "U", "ç": "c", "Ç": "C", "°": "o"
    }
    for k, v in mapa.items():
        txt = txt.replace(k, v)
    return txt.encode("latin-1", "replace").decode("latin-1")

def desenhar_terra_pdf(pdf, x, y):
    pdf.set_draw_color(15, 23, 42)
    pdf.set_line_width(0.55)
    pdf.line(x, y, x, y + 4)
    pdf.line(x - 4.5, y + 4, x + 4.5, y + 4)
    pdf.line(x - 3.0, y + 6, x + 3.0, y + 6)
    pdf.line(x - 1.5, y + 8, x + 1.5, y + 8)

def desenhar_dj_pdf(pdf, x, y, polos=1):
    pdf.set_draw_color(15, 23, 42)
    pdf.set_line_width(0.5)
    pdf.ellipse(x - 1.2, y - 5.5, 2.4, 2.4)
    pdf.ellipse(x - 1.2, y + 3.1, 2.4, 2.4)
    pdf.line(x + 0.9, y - 4.3, x + 3.4, y - 1.6)
    pdf.line(x + 3.4, y - 1.6, x + 3.4, y + 1.6)
    pdf.line(x + 3.4, y + 1.6, x + 0.9, y + 4.3)
    if polos >= 1:
        pdf.line(x + 3.4, y - 0.8, x + 5.6, y - 0.8)
    if polos >= 2:
        pdf.line(x + 3.4, y + 1.2, x + 5.6, y + 1.2)

def gerar_pdf_unifilar_paginado(cliente, obra, responsavel, registro, concessionaria, circuitos, padrao, protecao, alertas):
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=False)

    por_pagina = 10
    total_paginas = max(1, math.ceil(len(circuitos) / por_pagina))

    for p_idx in range(total_paginas):
        pdf.add_page()
        bloco = circuitos[p_idx * por_pagina : (p_idx + 1) * por_pagina]

        pdf.set_draw_color(15, 23, 42)
        pdf.set_line_width(0.6)
        pdf.rect(8, 8, 281, 194)

        pdf.set_font("Helvetica", "B", 11)
        pdf.set_text_color(15, 23, 42)
        pdf.set_xy(14, 11)
        pdf.cell(240, 6, limpar_pdf(f"DIAGRAMA UNIFILAR RESIDENCIAL (NBR 5410) - {padrao['tipo'].upper()} | Prancha {p_idx+1}/{total_paginas}"))

        cx = 62
        pdf.set_line_width(0.55)
        pdf.line(cx, 17, cx, 24)
        pdf.set_font("Helvetica", "", 8.5)
        pdf.set_xy(cx + 9, 20)
        pdf.cell(50, 4, "Rede 127/220 V" if padrao["tipo"] != "Monofásico" else "Rede 127 V")

        r_med = 5.2
        pdf.ellipse(cx - r_med, 24, r_med * 2, r_med * 2)
        pdf.set_font("Helvetica", "B", 7)
        pdf.set_xy(cx - r_med, 27.3)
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

        desenhar_dj_pdf(pdf, cx, 48.5, polos=2 if padrao["tipo"] != "Monofásico" else 1)
        pdf.set_font("Helvetica", "B", 8.5)
        pdf.set_xy(cx + 8, 46.5)
        pdf.cell(65, 4.5, limpar_pdf(f"DG {padrao['polos_short']} {padrao['disjuntor']} A"))

        pdf.line(cx, 54, cx, 65)
        pdf.line(cx, 60, cx + 52, 60)
        pdf.line(cx + 52, 60, cx + 52, 67)
        pdf.rect(cx + 48.5, 67, 7, 11)
        pdf.line(cx + 47.2, 77, cx + 56.2, 68)
        desenhar_terra_pdf(pdf, cx + 52, 78)
        pdf.set_font("Helvetica", "B", 8)
        pdf.set_xy(cx + 58, 70.5)
        pdf.cell(55, 4, f"DPS classe II ({protecao['qtd_dps']}x)")

        desenhar_dj_pdf(pdf, cx, 70.5, polos=2 if padrao["tipo"] != "Monofásico" else 1)
        pdf.set_font("Helvetica", "B", 8.5)
        pdf.set_xy(cx + 8, 68.5)
        pdf.cell(75, 4.5, limpar_pdf(f"DR {protecao['idr_amperagem']} A 30 mA"))
        pdf.line(cx, 76, cx, 88)

        colunas_diag = list(bloco)
        if p_idx == total_paginas - 1:
            colunas_diag.append({
                "numero": len(circuitos) + 1, "nome": "Reserva",
                "tensao": 220 if padrao["tipo"] != "Monofásico" else 127,
                "disjuntor": 20, "polos": 2 if padrao["tipo"] != "Monofásico" else 1,
                "polos_short": "2P" if padrao["tipo"] != "Monofásico" else "1P",
                "bitola": None, "tipo": "RES", "alerta": False
            })

        n_cols = len(colunas_diag)
        x_min, x_max = 18, 278
        y_bar = 88
        pdf.set_line_width(1.1)
        pdf.line(x_min, y_bar, x_max, y_bar)

        esp = (x_max - x_min - 18) / max(n_cols - 1, 1)

        for i, c in enumerate(colunas_diag):
            xc = x_min + 9 + i * esp
            pdf.set_draw_color(15, 23, 42)
            pdf.set_line_width(0.5)
            pdf.line(xc, y_bar, xc, 100)
            desenhar_dj_pdf(pdf, xc, 105.5, polos=c["polos"])
            pdf.line(xc, 111, xc, 134)

            if c["tipo"] != "RES":
                pdf.line(xc - 2.5, 118, xc + 2.5, 118)
                pdf.line(xc - 2.5, 121, xc + 2.5, 121)
                pdf.line(xc, 125, xc + 2.8, 125)
                pdf.line(xc + 2.8, 125, xc + 2.8, 127.5)

            pdf.set_font("Helvetica", "B", 8.5)
            if c.get("alerta"):
                pdf.set_text_color(220, 38, 38)
            elif c["tipo"] != "RES":
                pdf.set_text_color(185, 28, 28)
            else:
                pdf.set_text_color(100, 116, 139)
            pdf.set_xy(xc - 13, 136)
            pdf.cell(26, 4.2, f"C{c['numero']}", align="C")

            pdf.set_text_color(15, 23, 42)
            pdf.set_font("Helvetica", "", 7)
            nome_c = limpar_pdf(c["nome"])
            if len(nome_c) > 22:
                nome_c = nome_c[:20] + ".."
            pdf.set_xy(xc - 14, 141)
            pdf.multi_cell(28, 3.3, nome_c, align="C")

            pdf.set_font("Helvetica", "", 7.5)
            pdf.set_xy(xc - 13, 151)
            pdf.cell(26, 4, f"{c['polos_short']} {c['disjuntor']} A", align="C")
            pdf.set_xy(xc - 13, 155.5)
            pdf.cell(26, 4, f"{c['bitola']} mm2" if c["bitola"] else "-", align="C")

        pdf.set_draw_color(15, 23, 42)
        pdf.set_line_width(1.1)
        pdf.line(18, 168, 265, 168)
        pdf.set_font("Helvetica", "B", 9)
        pdf.set_xy(267, 166)
        pdf.cell(15, 4, "PE")
        desenhar_terra_pdf(pdf, 34, 168)

        pdf.set_font("Helvetica", "I", 7)
        pdf.set_text_color(185, 28, 28) if alertas else pdf.set_text_color(71, 85, 105)
        pdf.set_xy(14, 177)
        status_txt = f"ATENCAO: {len(alertas)} alerta(s) normativo(s) no memorial." if alertas else "AVISO: Esquema de apoio. Nao substitui ART/TRT, vistoria em campo nem norma da concessionaria."
        pdf.multi_cell(165, 3.8, limpar_pdf(status_txt))

        pdf.set_fill_color(241, 245, 249)
        pdf.rect(185, 176, 98, 23, "DF")
        pdf.set_font("Helvetica", "B", 7.5)
        pdf.set_text_color(15, 23, 42)
        pdf.set_xy(187, 178)
        pdf.cell(94, 4, limpar_pdf(f"Cliente: {cliente or 'Nao informado'}"))
        pdf.set_font("Helvetica", "", 7)
        pdf.set_xy(187, 183)
        pdf.cell(94, 4, limpar_pdf(f"Obra: {(obra or 'Nao informado')[:46]}"))
        pdf.set_xy(187, 188)
        pdf.cell(94, 4, limpar_pdf(f"Resp.: {responsavel or 'Nao informado'} | Reg: {registro or '-'}"))
        pdf.set_xy(187, 193)
        pdf.cell(94, 4, limpar_pdf(f"{concessionaria} | Demanda: {padrao['demanda_kva']:.2f} kVA"))

    return bytes(pdf.output())

def gerar_png_quadro_ilustrado_paginado(cliente, responsavel, circuitos, padrao, protecao):
    """Gera PNG ilustrado sem omitir circuitos: cria painéis extras se houver > 8 circuitos."""
    por_painel = 8
    total_paineis = max(1, math.ceil(len(circuitos) / por_painel))
    fig, axes = plt.subplots(1, total_paineis, figsize=(13 * total_paineis, 8.5), dpi=160)
    if total_paineis == 1:
        axes = [axes]
    fig.patch.set_facecolor("#f8fafc")

    for p_idx, ax in enumerate(axes):
        bloco = circuitos[p_idx * por_painel : (p_idx + 1) * por_painel]
        ax.set_xlim(0, 100)
        ax.set_ylim(0, 70)
        ax.axis("off")

        ax.text(50, 67.5, f"DIAGRAMA ILUSTRADO DO QGD (Painel {p_idx+1}/{total_paineis})",
                ha="center", va="center", fontsize=12.5, fontweight="bold", color="#0f172a")
        ax.text(50, 64.8, f"Cliente: {cliente or 'Não informado'}  |  Padrão: {padrao['tipo']} ({padrao['disjuntor']}A)  |  Resp.: {responsavel or 'Não informado'}",
                ha="center", va="center", fontsize=8.5, color="#475569")

        ax.add_patch(patches.Rectangle((4, 59), 2.2, 1.5, facecolor="#c2410c"))
        ax.text(7, 59.7, "Fase (L)", fontsize=8, va="center", color="#0f172a", fontweight="bold")
        ax.add_patch(patches.Rectangle((15, 59), 2.2, 1.5, facecolor="#0284c7"))
        ax.text(18, 59.7, "Neutro (N)", fontsize=8, va="center", color="#0f172a", fontweight="bold")
        ax.add_patch(patches.Rectangle((27, 59), 2.2, 1.5, facecolor="#16a34a"))
        ax.text(30, 59.7, "Terra (PE)", fontsize=8, va="center", color="#0f172a", fontweight="bold")

        qgd = patches.FancyBboxPatch((22, 11), 43, 45, boxstyle="round,pad=0.6",
                                     linewidth=2.2, edgecolor="#334155", facecolor="#e2e8f0")
        ax.add_patch(qgd)

        ax.plot([30, 30], [56.5, 62], color="#c2410c", lw=3.2)
        if padrao["tipo"] != "Monofásico":
            ax.plot([32, 32], [56.5, 62], color="#ea580c", lw=2.5)
        ax.plot([34, 34], [56.5, 62], color="#0284c7", lw=3.0)
        ax.plot([57, 57], [56.5, 62], color="#16a34a", lw=3.0)

        ax.add_patch(patches.Rectangle((25, 41), 37, 10, facecolor="#cbd5e1", edgecolor="#64748b", lw=1))
        ax.add_patch(patches.Rectangle((25, 22), 37, 11, facecolor="#cbd5e1", edgecolor="#64748b", lw=1))

        ax.add_patch(patches.Rectangle((27, 42), 11, 8, facecolor="#ffffff", edgecolor="#0f172a", lw=1.4))
        ax.add_patch(patches.Rectangle((29.5, 44.5), 6, 3, facecolor="#dc2626"))
        ax.text(32.5, 51.8, f"DG {padrao['disjuntor']}A", ha="center", fontsize=7.5, fontweight="bold", color="#0f172a")

        ax.add_patch(patches.Rectangle((42, 42), 12, 8, facecolor="#ffffff", edgecolor="#0f172a", lw=1.4))
        ax.add_patch(patches.Rectangle((44.5, 46.5), 4, 2, facecolor="#facc15"))
        ax.text(48, 51.8, f"IDR {protecao['idr_amperagem']}A", ha="center", fontsize=7.5, fontweight="bold", color="#0f172a")

        ax.add_patch(patches.Rectangle((26, 36.2), 35, 2.2, facecolor="#d97706", edgecolor="#78350f", lw=1))
        ax.text(13, 37.3, "BARRAMENTO\nDE FASE", ha="center", va="center", fontsize=7, fontweight="bold", color="#78350f")
        ax.plot([21.5, 26], [37.3, 37.3], color="#78350f", lw=1)

        ax.plot([32.5, 32.5, 42, 42], [42, 39.8, 39.8, 42], color="#c2410c", lw=1.8)
        ax.plot([34, 34, 46, 46], [56.5, 54.5, 54.5, 50], color="#0284c7", lw=1.8)
        ax.plot([48, 48, 48], [42, 38.4, 38.4], color="#c2410c", lw=2.0)

        n_mcbs = max(len(bloco), 1)
        larg_mcb = 34.0 / n_mcbs
        for idx, c in enumerate(bloco):
            x0 = 26.5 + idx * larg_mcb
            cor_mcb = "#fee2e2" if c.get("alerta") else ("#fef3c7" if c["tensao"] == 220 else "#ffffff")
            ax.add_patch(patches.Rectangle((x0, 23), larg_mcb - 0.6, 9, facecolor=cor_mcb, edgecolor="#0f172a", lw=1))
            ax.text(x0 + (larg_mcb - 0.6) / 2, 29.8, f"C{c['numero']}", ha="center", fontsize=6.5, fontweight="bold")
            ax.text(x0 + (larg_mcb - 0.6) / 2, 25.0, f"{c['disjuntor']}A", ha="center", fontsize=6.5, color="#0f172a")
            ax.plot([x0 + (larg_mcb - 0.6) / 2, x0 + (larg_mcb - 0.6) / 2], [36.2, 32], color="#d97706", lw=1.3)

        ax.add_patch(patches.Rectangle((26, 13.5), 16, 2.5, facecolor="#38bdf8", edgecolor="#0369a1", lw=1))
        ax.text(34, 12.1, "BARRA NEUTRO", ha="center", fontsize=6.5, fontweight="bold", color="#0369a1")

        ax.add_patch(patches.Rectangle((45, 13.5), 16, 2.5, facecolor="#4ade80", edgecolor="#15803d", lw=1))
        ax.text(53, 12.1, "BARRA TERRA (PE)", ha="center", fontsize=6.5, fontweight="bold", color="#15803d")
        ax.plot([57, 57, 53, 53], [56.5, 55.2, 16, 16], color="#16a34a", lw=1.5, alpha=0.75)

        ax.text(82, 57.5, "CIRCUITOS DESTE PAINEL", ha="center", fontsize=9, fontweight="bold", color="#0f172a")
        for idx, c in enumerate(bloco):
            y_box = 50.5 - idx * 5.6
            edge = "#dc2626" if c.get("alerta") else "#94a3b8"
            ax.add_patch(patches.FancyBboxPatch((69, y_box - 1.8), 26, 4.0, boxstyle="round,pad=0.25",
                                                 facecolor="#ffffff", edgecolor=edge, lw=1.1))
            nome_c = c["nome"]
            if len(nome_c) > 26:
                nome_c = nome_c[:24] + ".."
            ax.text(82, y_box + 0.2, f"C{c['numero']}: {nome_c} ({c['bitola']}mm²)",
                    ha="center", va="center", fontsize=6.7, color="#0f172a", fontweight="bold")
            cor_f = "#ea580c" if c["tensao"] == 220 else "#c2410c"
            ax.plot([65.5, 69], [y_box + 0.7, y_box + 0.7], color=cor_f, lw=1.6)
            if c["tensao"] == 127:
                ax.plot([65.5, 69], [y_box + 0.0, y_box + 0.0], color="#0284c7", lw=1.3)
            ax.plot([65.5, 69], [y_box - 0.7, y_box - 0.7], color="#16a34a", lw=1.3)

        ax.text(50, 3.5, "Esquema ilustrativo de apoio. Não substitui projeto executivo, ART/TRT nem norma da concessionária.",
                ha="center", va="center", fontsize=7.5, style="italic", color="#64748b")

    buf = BytesIO()
    plt.tight_layout()
    plt.savefig(buf, format="png", dpi=160, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    return buf.getvalue()

# ==============================================================================
# 5. WORD (.DOCX) COM CABOS SEPARADOS (F / N / PE) E ALERTAS DE CONFORMIDADE
# ==============================================================================
def set_cell_bg(cell, hex_color):
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shd)

def set_cell_pad(cell, top=70, bottom=70, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for k, v in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        el = OxmlElement(f"w:{k}")
        el.set(qn("w:w"), str(v))
        el.set(qn("w:type"), "dxa")
        tcMar.append(el)
    tcPr.append(tcMar)

def gerar_word_conservador(cliente, obra, responsavel, registro, concessionaria, circuitos, padrao, inc_padrao, protecao, resumo_disj, cabos_cor, alertas, memoria_demanda):
    doc = Document()
    for s in doc.sections:
        s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Inches(0.65)

    tbl_h = doc.add_table(rows=1, cols=1)
    tbl_h.alignment = WD_TABLE_ALIGNMENT.CENTER
    ch = tbl_h.cell(0, 0)
    set_cell_bg(ch, "0F172A")
    set_cell_pad(ch, 160, 160, 180, 180)
    ph = ch.paragraphs[0]
    ph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = ph.add_run("MEMORIAL DESCRITIVO E MEMÓRIA DE CÁLCULO ELÉTRICO\n")
    r1.bold = True; r1.font.size = Pt(14); r1.font.color.rgb = RGBColor(255, 255, 255)
    r2 = ph.add_run("ABNT NBR 5410 • Sem Simplificações de Demanda • Cabos Separados (F / N / PE)")
    r2.font.size = Pt(9.5); r2.font.color.rgb = RGBColor(56, 189, 248)

    doc.add_paragraph()

    tbl_info = doc.add_table(rows=2, cols=2)
    tbl_info.style = "Table Grid"
    info_rows = [
        (f"Cliente: {cliente or 'Não informado'}", f"Concessionária: {concessionaria}"),
        (f"Endereço: {obra or 'Não informado'}", f"Responsável: {responsavel or 'Não informado'} | Reg.: {registro or '-'}")
    ]
    for i, (a, b) in enumerate(info_rows):
        for j, txt in enumerate([a, b]):
            c = tbl_info.cell(i, j)
            set_cell_bg(c, "F8FAFC")
            set_cell_pad(c, 80, 80, 110, 110)
            c.paragraphs[0].add_run(txt).bold = True

    if alertas:
        doc.add_heading("ALERTAS DE CONFORMIDADE E REVISÃO OBRIGATÓRIA", level=2)
        for al in alertas:
            p = doc.add_paragraph()
            r = p.add_run(f"• {al}")
            r.bold = True
            r.font.color.rgb = RGBColor(185, 28, 28)

    if inc_padrao:
        doc.add_heading("1. Padrão de Entrada e Memória de Demanda", level=2)
        p = doc.add_paragraph()
        p.add_run(f"Tipo: {padrao['tipo']} ({padrao['motivo']}) | Demanda: {padrao['demanda_kva']:.2f} kVA\n")
        p.add_run(f"Fatores aplicados: fd_ilum/TUG = {memoria_demanda['fd_ilum']} | fd_TUE = {memoria_demanda['fd_tue']} | cos(phi) = 0,92\n")
        p.add_run(f"Disjuntor Geral: {padrao['disjuntor']} A ({padrao['polos_geral']}) | Ramal: {padrao['cabo']} mm²\n")
        p.add_run(f"Proteção QGD: {protecao['qtd_dps']}x DPS Classe II (45kA/275V) + 1x IDR {protecao['idr_polos']} {protecao['idr_amperagem']}A (30mA)")

    doc.add_heading("2. Quadro de Circuitos Terminais", level=2)
    tbl_c = doc.add_table(rows=1, cols=7)
    tbl_c.style = "Table Grid"
    for i, t in enumerate(["Circ.", "Descrição / Agrupamento", "Tensão", "Ib (A)", "Cabo", "Disjuntor", "ΔV (%)"]):
        c = tbl_c.rows[0].cells[i]
        set_cell_bg(c, "0F172A"); set_cell_pad(c, 70, 70, 65, 65)
        r = c.paragraphs[0].add_run(t); r.bold = True; r.font.size = Pt(8.5); r.font.color.rgb = RGBColor(255, 255, 255)

    for idx, circ in enumerate(circuitos):
        row = tbl_c.add_row()
        bg = "FEE2E2" if circ.get("alerta") else ("F1F5F9" if idx % 2 else "FFFFFF")
        vals = [f"C{circ['numero']}", circ["nome"], f"{circ['tensao']}V", f"{circ['corrente']:.1f}",
                f"{circ['bitola']} mm²", f"{circ['disjuntor']}A ({circ['polos_short']})", f"{circ['queda_tensao']:.2f}%"]
        for i, v in enumerate(vals):
            c = row.cells[i]
            set_cell_bg(c, bg); set_cell_pad(c, 55, 55, 65, 65)
            r = c.paragraphs[0].add_run(v); r.font.size = Pt(8.5)
            if i in (0, 4, 5): r.bold = True

    doc.add_heading("3. Lista de Materiais (Cabos Separados por Cor + 10% Margem)", level=2)
    tbl_m = doc.add_table(rows=1, cols=3)
    tbl_m.style = "Table Grid"
    for i, t in enumerate(["Categoria", "Especificação Técnica", "Quantidade"]):
        c = tbl_m.rows[0].cells[i]
        set_cell_bg(c, "0284C7"); set_cell_pad(c, 70, 70, 85, 85)
        r = c.paragraphs[0].add_run(t); r.bold = True; r.font.size = Pt(8.5); r.font.color.rgb = RGBColor(255, 255, 255)

    itens = []
    if inc_padrao:
        itens.append(("Entrada", f"Disjuntor Geral {padrao['polos_geral']} {padrao['disjuntor']}A", "1 un."))
        itens.append(("Entrada", f"Cabo Cobre 0,6/1kV {padrao['cabo']} mm² (Ramal - validar com concessionária)", "15 m"))
    itens.append(("Proteção", "DPS Classe II 45kA / 275V", f"{protecao['qtd_dps']} un."))
    itens.append(("Proteção", f"IDR {protecao['idr_polos']} {protecao['idr_amperagem']}A / 30mA", "1 un."))

    for (amp, polos), qtd in sorted(resumo_disj.items()):
        p_txt = "Bipolar (2P)" if polos == 2 else "Monopolar (1P)"
        itens.append(("Disjuntores", f"Disjuntor DIN {p_txt} Curva C {amp}A", f"{qtd} un."))

    for bit, cores in sorted(cabos_cor.items()):
        for cor_nome, label_cor in [("F", "Fase"), ("N", "Neutro"), ("T", "Terra (PE)")]:
            metros_margem = math.ceil(cores[cor_nome] * 1.10)
            if metros_margem > 0:
                itens.append(("Condutores", f"Cabo Flexível 750V {bit} mm² — {label_cor}", f"{metros_margem} m"))

    for idx, (cat, spec, qtd) in enumerate(itens):
        row = tbl_m.add_row()
        bg = "F8FAFC" if idx % 2 else "FFFFFF"
        for i, v in enumerate([cat, spec, qtd]):
            c = row.cells[i]
            set_cell_bg(c, bg); set_cell_pad(c, 50, 50, 85, 85)
            r = c.paragraphs[0].add_run(v); r.font.size = Pt(8.5)
            if i == 2: r.bold = True

    out = BytesIO()
    doc.save(out)
    return out.getvalue()

# ==============================================================================
# 6. SIDEBAR (BACKUP JSON)
# ==============================================================================
with st.sidebar:
    st.markdown("### 💾 Backup (.JSON)")
    st.download_button(
        "📤 Exportar Projeto",
        data=json.dumps(st.session_state.comodos, indent=4),
        file_name="projeto_eletrico.json",
        mime="application/json",
        use_container_width=True
    )
    up = st.file_uploader("📥 Importar Projeto", type=["json"])
    if up is not None:
        try:
            dados = json.load(up)
            st.session_state.comodos = dados
            st.sidebar.success("Projeto carregado!")
        except Exception:
            st.sidebar.error("Erro ao ler JSON.")
    if st.button("🔒 Sair", use_container_width=True):
        st.session_state.autenticado = False
        st.rerun()

# ==============================================================================
# 7. CABEÇALHO E DADOS DO PROJETO
# ==============================================================================
st.markdown("""
    <div class="hero-banner">
        <div>
            <h1 class="hero-title">⚡ RIBEIRO ELÉTRICA <span>PRO</span></h1>
            <p class="hero-subtitle">Modo Conservador • Demanda Escalonada • Cabos Separados (F/N/PE) • Diagramas Paginados</p>
        </div>
        <div class="nbr-badge">NBR 5410 • SEM ATALHOS</div>
    </div>
""", unsafe_allow_html=True)

with st.expander("👤 Dados do Cliente, Responsável e Padrão de Entrada", expanded=True):
    c1, c2 = st.columns(2)
    nome_cliente = c1.text_input("Nome do Cliente", placeholder="Ex: João")
    endereco_obra = c2.text_input("Endereço da Obra", placeholder="Ex: Av. Atlântica")
    p1, p2, p3 = st.columns([1.2, 0.8, 1.2])
    nome_responsavel = p1.text_input("Responsável Técnico", placeholder="Ex: Eng. Thiago Henrique")
    registro_tecnico = p2.text_input("Registro", placeholder="Ex: 506325")
    estado_origem = p3.selectbox("Concessionária", [
        "Espírito Santo (ES) - EDP ES", "São Paulo (SP) - ENEL SP",
        "São Paulo (SP) - CPFL Paulista", "Rio de Janeiro (RJ) - LIGHT", "Rio de Janeiro (RJ) - ENEL RJ"
    ])
    e1, e2 = st.columns([1, 1.5])
    inclui_padrao_entrada = e1.checkbox("Incluir Padrão de Entrada", value=True)
    opcao_forcada_padrao = e2.selectbox("Critério do Padrão", [
        "Automático Inteligente (Promove p/ Bifásico se houver 220V)",
        "Forçar Padrão Bifásico",
        "Forçar Padrão Trifásico"
    ])

# ==============================================================================
# 8. CADASTRO E CÁLCULO CONSERVADOR
# ==============================================================================
col_cad, col_res = st.columns([1.15, 1.45], gap="large")

with col_cad:
    st.markdown("### 📝 Cadastrar Cômodo")
    opcoes_comodos = ["Sala", "Sala de Estar", "Quarto", "Suíte", "Corredor", "Banheiro", "Cozinha", "Área de Serviço", "Garagem", "Escritório", "Varanda"]
    nome_c = st.selectbox("Ambiente:", opcoes_comodos)
    tipo_c = st.radio("Classificação:", ["Área Seca", "Área Úmida/Molhada"], index=1 if nome_c in ["Cozinha", "Área de Serviço", "Banheiro"] else 0, horizontal=True)
    possui_suite = st.checkbox("Possui Banheiro Integrado (Suíte)?", value=(nome_c == "Suíte"))

    d1, d2, d3 = st.columns(3)
    larg_c = d1.number_input("Largura (m):", min_value=0.5, value=3.0, step=0.1)
    comp_c = d2.number_input("Comprimento (m):", min_value=0.5, value=4.0, step=0.1)
    dist_c = d3.number_input("Distância QGD (m):", min_value=1.0, value=15.0, step=1.0)

    t1, t2 = st.columns(2)
    tensao_c = t1.selectbox("Tensão Base (Ilum/TUGs)", (127, 220))
    agrup_c = t2.number_input("Circuitos Agrupados", min_value=1, value=2, step=1)

    equip = st.selectbox("Carga Dedicada (TUE):", [
        "Nenhum", "Chuveiro Elétrico", "Ar Condicionado", "Lava e Seca", "Forno Elétrico", "Torneira Elétrica", "Outro"
    ])
    w_tue, v_tue, fp_tue, nome_tue = 0, 220, 1.0, equip
    if equip == "Chuveiro Elétrico":
        w_tue = st.selectbox("Potência (W):", [4400, 5500, 6800, 7500]); v_tue = 220; fp_tue = 1.0
    elif equip == "Ar Condicionado":
        w_tue = st.selectbox("Potência (W):", [900, 1200, 1600, 2200]); v_tue = 220; fp_tue = 0.8
    elif equip == "Lava e Seca":
        w_tue = st.selectbox("Potência (W):", [2000, 2500, 3000]); v_tue = 220; fp_tue = 0.85
    elif equip == "Forno Elétrico":
        w_tue = st.selectbox("Potência (W):", [1500, 2200, 3500]); v_tue = 220; fp_tue = 1.0
    elif equip == "Torneira Elétrica":
        w_tue = st.selectbox("Potência (W):", [3500, 4500, 5500]); v_tue = 220; fp_tue = 1.0
    elif equip == "Outro":
        nome_tue = st.text_input("Nome TUE:", value="Equipamento")
        w_tue = st.number_input("Potência (W):", min_value=0, value=1500, step=100)
        v_tue = st.selectbox("Tensão TUE:", (220, 127))
        fp_tue = st.number_input("FP:", min_value=0.1, max_value=1.0, value=0.9)

    if equip != "Nenhum" and st.button("➕ Vincular TUE", use_container_width=True):
        st.session_state.tues_temporarias.append({
            "equipamento": nome_tue, "potencia_w": w_tue,
            "potencia_va": w_tue / fp_tue, "tensao": v_tue, "fp": fp_tue
        })
        st.toast("TUE vinculada!")

    for tu in st.session_state.tues_temporarias:
        st.caption(f"• {tu['equipamento']}: {tu['potencia_w']}W ({tu['tensao']}V)")

    b1, b2 = st.columns([1.6, 1])
    if b1.button("💾 SALVAR CÔMODO", type="primary", use_container_width=True):
        area = larg_c * comp_c
        per = 2 * (larg_c + comp_c)
        va_ilum = 100 if area <= 6 else 100 + math.floor((area - 6) / 4) * 60
        is_molhada = ("Úmida" in tipo_c) and not possui_suite
        if possui_suite:
            va_tugs = max(1, math.ceil(per / 5)) * 100
            va_ban = 600
        elif is_molhada:
            q = max(1, math.ceil(per / 3.5))
            va_tugs = (3 * 600 + (q - 3) * 100) if q > 3 else q * 600
            va_ban = 0
        else:
            va_tugs = max(1, math.ceil(per / 5)) * 100
            va_ban = 0

        st.session_state.comodos_contagem[nome_c] = st.session_state.comodos_contagem.get(nome_c, 0) + 1
        st.session_state.comodos.append({
            "nome": f"{nome_c} {st.session_state.comodos_contagem[nome_c]}",
            "molhada": is_molhada, "is_suite": possui_suite,
            "area": area, "perimetro": per, "tensao": tensao_c, "distancia": dist_c,
            "va_ilum": va_ilum, "va_tugs": va_tugs, "va_banheiro": va_ban,
            "agrupados": agrup_c, "tues": list(st.session_state.tues_temporarias)
        })
        st.session_state.tues_temporarias = []
        st.rerun()

    if b2.button("🗑️ Limpar", use_container_width=True):
        st.session_state.comodos = []
        st.session_state.tues_temporarias = []
        st.session_state.comodos_contagem = {}
        st.rerun()

with col_res:
    st.markdown("### 📊 Quadro, Materiais e Diagramas")
    if not st.session_state.comodos:
        st.info("Adicione ao menos um cômodo para calcular os circuitos e liberar os downloads.")
    else:
        circuitos, c_num = [], 1
        for v in (127, 220):
            cs = [c for c in st.session_state.comodos if c["tensao"] == v]
            if cs:
                circuitos.append({"numero": c_num, "nome": f"Iluminação ({v}V)", "potencia": sum(c["va_ilum"] for c in cs),
                                  "tensao": v, "tipo": "ILUM", "dr": "RECOMENDADO",
                                  "distancia": max(c["distancia"] for c in cs), "agrupados": max(c["agrupados"] for c in cs)})
                c_num += 1
        for v in (127, 220):
            for u in [c for c in st.session_state.comodos if c["tensao"] == v and c["molhada"]]:
                circuitos.append({"numero": c_num, "nome": f"TUGs Molhada - {u['nome']}", "potencia": u["va_tugs"],
                                  "tensao": v, "tipo": "TUG", "dr": "OBRIGATÓRIO (DR)",
                                  "distancia": u["distancia"], "agrupados": u["agrupados"]})
                c_num += 1
            for s in [c for c in st.session_state.comodos if c["tensao"] == v and c["is_suite"]]:
                circuitos.append({"numero": c_num, "nome": f"TUG Banheiro - {s['nome']}", "potencia": s["va_banheiro"],
                                  "tensao": v, "tipo": "TUG", "dr": "OBRIGATÓRIO (DR)",
                                  "distancia": s["distancia"], "agrupados": s["agrupados"]})
                c_num += 1
            secas = [{"nome": c["nome"], "va_tugs": c["va_tugs"], "distancia": c["distancia"], "agrupados": c["agrupados"]}
                     for c in st.session_state.comodos if c["tensao"] == v and not c["molhada"]]
            nomes, va_acc, dist_m, agr_m = [], 0, 0, 1
            lim_grp = 1200 if v == 127 else 2500
            for s in secas:
                if va_acc + s["va_tugs"] <= lim_grp:
                    nomes.append(s["nome"]); va_acc += s["va_tugs"]
                    dist_m = max(dist_m, s["distancia"]); agr_m = max(agr_m, s["agrupados"])
                else:
                    if va_acc > 0:
                        circuitos.append({"numero": c_num, "nome": f"TUGs Agrupadas ({', '.join(nomes)})", "potencia": va_acc,
                                          "tensao": v, "tipo": "TUG", "dr": "RECOMENDADO", "distancia": dist_m, "agrupados": agr_m})
                        c_num += 1
                    nomes, va_acc, dist_m, agr_m = [s["nome"]], s["va_tugs"], s["distancia"], s["agrupados"]
            if va_acc > 0:
                circuitos.append({"numero": c_num, "nome": f"TUGs Agrupadas ({', '.join(nomes)})", "potencia": va_acc,
                                  "tensao": v, "tipo": "TUG", "dr": "RECOMENDADO", "distancia": dist_m, "agrupados": agr_m})
                c_num += 1
        for c in st.session_state.comodos:
            for t in c["tues"]:
                circuitos.append({"numero": c_num, "nome": f"TUE - {t['equipamento']} ({c['nome']})", "potencia": t["potencia_va"],
                                  "potencia_w": t["potencia_w"], "tensao": t["tensao"], "tipo": "TUE", "dr": "OBRIGATÓRIO (DR)",
                                  "distancia": c["distancia"], "agrupados": c["agrupados"]})
                c_num += 1

        # Faixas escalonadas restauradas do código original
        pot_base_w = sum(c["potencia"] * 0.8 for c in circuitos if c["tipo"] != "TUE")
        pot_tue_w = sum(c.get("potencia_w", c["potencia"]) for c in circuitos if c["tipo"] == "TUE")
        if pot_base_w <= 1000: fd_ilum = 0.86
        elif pot_base_w <= 2000: fd_ilum = 0.75
        elif pot_base_w <= 5000: fd_ilum = 0.52
        elif pot_base_w <= 8000: fd_ilum = 0.40
        else: fd_ilum = 0.35

        num_tues = len([c for c in circuitos if c["tipo"] == "TUE"])
        if num_tues <= 1: fd_tue = 1.0
        elif num_tues == 2: fd_tue = 0.84
        elif num_tues == 3: fd_tue = 0.76
        elif num_tues == 4: fd_tue = 0.68
        else: fd_tue = 0.55

        demanda_kva = ((pot_base_w * fd_ilum) + (pot_tue_w * fd_tue)) / 0.92 / 1000
        memoria_demanda = {"fd_ilum": fd_ilum, "fd_tue": fd_tue}

        if "ENEL SP" in estado_origem or "CPFL" in estado_origem:
            lim_mono, lim_bi = 12.0, 25.0
        elif "LIGHT" in estado_origem or "ENEL RJ" in estado_origem:
            lim_mono, lim_bi = 10.0, 20.0
        else:
            lim_mono, lim_bi = 15.0, 30.0

        tem_220 = any(c["tensao"] == 220 for c in circuitos)
        if "Trifásico" in opcao_forcada_padrao or demanda_kva > lim_bi:
            padrao = {"tipo": "Trifásico", "disjuntor": 63, "cabo": 25.0, "demanda_kva": demanda_kva, "polos_geral": "Tripolar (3P)", "polos_short": "3P", "motivo": "Demanda/Seleção"}
            protecao = {"qtd_dps": 4, "idr_polos": "Tetrapolar (4P)", "idr_amperagem": 63}
        elif "Bifásico" in opcao_forcada_padrao or tem_220 or demanda_kva > lim_mono:
            dj_bi = 63 if demanda_kva > 15.0 else 50
            cabo_bi = 25.0 if dj_bi == 63 else 16.0
            padrao = {"tipo": "Bifásico", "disjuntor": dj_bi, "cabo": cabo_bi, "demanda_kva": demanda_kva, "polos_geral": "Bipolar (2P)", "polos_short": "2P", "motivo": "Carga 220V ou demanda"}
            protecao = {"qtd_dps": 3, "idr_polos": "Bipolar/Tetrapolar", "idr_amperagem": 63}
        else:
            padrao = {"tipo": "Monofásico", "disjuntor": 40, "cabo": 10.0, "demanda_kva": demanda_kva, "polos_geral": "Monopolar (1P)", "polos_short": "1P", "motivo": "Demanda 127V"}
            protecao = {"qtd_dps": 2, "idr_polos": "Bipolar (F+N)", "idr_amperagem": 40}

        resumo_disj = {}
        cabos_cor = {b: {"F": 0.0, "N": 0.0, "T": 0.0} for b in [1.5, 2.5, 4.0, 6.0, 10.0, 16.0]}
        alertas = []

        if protecao["idr_amperagem"] < padrao["disjuntor"]:
            alertas.append(f"IDR ({protecao['idr_amperagem']}A) menor que o Disjuntor Geral ({padrao['disjuntor']}A): revisar coordenação/proteção.")

        for circ in circuitos:
            circ["corrente"] = circ["potencia"] / circ["tensao"]
            f_agr = 1.0 if circ["agrupados"] == 1 else 0.8 if circ["agrupados"] == 2 else 0.7 if circ["agrupados"] == 3 else 0.65
            bit = 1.5 if circ["tipo"] == "ILUM" else 2.5
            aprovado = False
            for cand in [1.5, 2.5, 4.0, 6.0, 10.0, 16.0]:
                if cand < bit: continue
                cap = {1.5: 17.5, 2.5: 24.0, 4.0: 32.0, 6.0: 41.0, 10.0: 57.0, 16.0: 76.0}[cand] * f_agr
                qv = (2.0 * 0.0178 * circ["distancia"] * circ["corrente"]) / cand
                pct = (qv / circ["tensao"]) * 100.0
                bit = cand
                circ["queda_tensao"] = pct
                circ["iz_corrigida"] = cap
                if circ["corrente"] <= cap and pct <= 4.0:
                    aprovado = True
                    break

            circ["alerta"] = not aprovado
            if not aprovado:
                alertas.append(f"C{circ['numero']} ({circ['nome']}): fora de critério (Ib={circ['corrente']:.1f}A, Iz={circ['iz_corrigida']:.1f}A, ΔV={circ['queda_tensao']:.2f}%).")

            dj = next((d for d in [10, 16, 20, 25, 32, 40, 50, 63] if d >= circ["corrente"]), 63)
            polos = 2 if circ["tensao"] == 220 else 1
            circ["disjuntor"] = dj; circ["polos"] = polos; circ["polos_short"] = "2P" if polos == 2 else "1P"
            resumo_disj[(dj, polos)] = resumo_disj.get((dj, polos), 0) + 1

            dist = circ["distancia"]
            cabos_cor[bit]["F"] += dist * (2 if polos == 2 else 1)
            cabos_cor[bit]["N"] += dist if circ["tensao"] == 127 else 0.0
            cabos_cor[bit]["T"] += dist * (0.5 if circ["tipo"] == "ILUM" else 1.0)

        if alertas:
            st.error("⚠️ **Alertas de Conformidade Detectados:**\n" + "\n".join(f"- {a}" for a in alertas))

        k1, k2, k3 = st.columns(3)
        k1.markdown(f'<div class="kpi-card"><div class="kpi-label">Padrão</div><div class="kpi-value">{padrao["tipo"]}</div><div class="kpi-sub">DG {padrao["disjuntor"]}A ({padrao["polos_short"]})</div></div>', unsafe_allow_html=True)
        k2.markdown(f'<div class="kpi-card"><div class="kpi-label">Demanda</div><div class="kpi-value">{demanda_kva:.2f} kVA</div><div class="kpi-sub">fd {fd_ilum}/{fd_tue}</div></div>', unsafe_allow_html=True)
        k3.markdown(f'<div class="kpi-card"><div class="kpi-label">Alertas</div><div class="kpi-value">{len(alertas)}</div><div class="kpi-sub">{len(circuitos)} circuitos</div></div>', unsafe_allow_html=True)

        aba1, aba2 = st.tabs(["🗂️ Circuitos", "📦 Cabos (F / N / PE)"])
        with aba1:
            for c in circuitos:
                cls = "circuit-card circuit-card-alerta" if c.get("alerta") else ("circuit-card circuit-card-220" if c["tensao"] == 220 else "circuit-card")
                st.markdown(f'<div class="{cls}"><b>C{c["numero"]} — {c["nome"]}</b><br><span style="color:#cbd5e1;font-size:13px;">{c["tensao"]}V • {c["bitola"]} mm² • {c["disjuntor"]}A ({c["polos_short"]}) • ΔV {c["queda_tensao"]:.2f}% • {c["dr"]}</span></div>', unsafe_allow_html=True)
        with aba2:
            for bit, cores in sorted(cabos_cor.items()):
                f_m, n_m, t_m = math.ceil(cores["F"]*1.1), math.ceil(cores["N"]*1.1), math.ceil(cores["T"]*1.1)
                if f_m + n_m + t_m > 0:
                    st.write(f"• **{bit} mm²:** Fase **{f_m} m** | Neutro **{n_m} m** | Terra (PE) **{t_m} m** *(+10% margem)*")

        st.markdown("---")
        d1, d2, d3 = st.columns(3)
        pdf_bytes = gerar_pdf_unifilar_paginado(nome_cliente, endereco_obra, nome_responsavel, registro_tecnico, estado_origem, circuitos, padrao, protecao, alertas)
        docx_bytes = gerar_word_conservador(nome_cliente, endereco_obra, nome_responsavel, registro_tecnico, estado_origem, circuitos, padrao, inclui_padrao_entrada, protecao, resumo_disj, cabos_cor, alertas, memoria_demanda)
        png_bytes = gerar_png_quadro_ilustrado_paginado(nome_cliente, nome_responsavel, circuitos, padrao, protecao)

        d1.download_button("📐 Unifilar (PDF)", data=pdf_bytes, file_name="diagrama_unifilar.pdf", mime="application/pdf", type="primary", use_container_width=True)
        d2.download_button("📝 Memorial (Word)", data=docx_bytes, file_name="memorial_eletrico.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
        d3.download_button("🖼️ Quadro Ilustrado (PNG)", data=png_bytes, file_name="quadro_eletrico_ilustrado.png", mime="image/png", use_container_width=True)
