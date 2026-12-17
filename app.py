import io
import os
import re
import glob
import json
import base64
from datetime import date, datetime
from copy import deepcopy
import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor, Mm
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from PIL import Image

MESES = list(("", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"))
def fmt_extenso(d): return f"{d.day:02d} de {MESES[d.month]}, {d.year}"
def fmt_barra(d): return d.strftime("%d/%m/%Y")

ARQ_BASE_ATIVOS = "base_pontos_subestacao.json"

TERMOVISORES_DB = {
    "Guide": {
        "Série H": list(("H6", "H4", "H3", "H2")),
        "Série PS / C / D / MobIR": list(("PS800", "PS600", "PS400", "C640", "C400", "D384", "MobIR 2T"))
    },
    "FLIR": {
        "Série T (Subestações)": list(("T1020", "T865", "T840", "T560", "T540", "T530")),
        "Série Exx (Preditiva)": list(("E96", "E86", "E76", "E54")),
        "Série Ex / Cx / TG": list(("E8 XT", "E6 XT", "E5 XT", "C5", "TG297"))
    },
    "FLUKE": {
        "Série TiX / Ti": list(("TiX580", "TiX501", "Ti480 PRO", "Ti400+", "Ti300+")),
        "Série TiS / PTi": list(("TiS75+", "TiS60+", "TiS55+", "TiS20+", "PTi120"))
    },
    "HIKMICRO": {
        "Série SP / G / M / B": list(("SP120", "SP60", "SP40", "G61", "G41", "M60", "M31", "B21LS"))
    },
    "Testo": {
        "Série 880 / 870 / 860": list(("testo 890", "testo 883", "testo 872s", "testo 871s", "testo 868s"))
    },
    "Fotric": {
        "Série P / 340 / H": list(("P7", "P5", "P4", "348A", "346A", "H6", "H3"))
    },
    "InfiRay": {
        "Série M / C / P": list(("M600", "M200A", "C210", "C200+", "P2 Pro"))
    },
    "Seek Thermal": {
        "Série Shot / Reveal": list(("ShotPRO", "RevealPRO", "CompactPRO"))
    },
    "Sonel": {
        "Série KT": list(("KT-650", "KT-560", "KT-256", "KT-128"))
    },
    "Outra Marca (Digitar)": {
        "Personalizado": list(("Outro (digitar)",))
    }
}

BASE_ATIVOS_PADRAO = {
    "RMT": list(("POLO A", "POLO B", "POLO C", "BUCHA ENTRADA", "BUCHA SAÍDA", "TANQUE PRINCIPAL")),
    "Disjuntor": list(("POLO A - SUPERIOR", "POLO A - INFERIOR", "POLO B - SUPERIOR", "POLO B - INFERIOR", "POLO C - SUPERIOR", "POLO C - INFERIOR")),
    "Chave Seccionadora": list(("FASE A", "FASE B", "FASE C", "MANDÍBULA / FACA", "ARTICULAÇÃO")),
    "TC": list(("FASE A - P1", "FASE A - P2", "FASE B - P1", "FASE B - P2", "FASE C - P1", "FASE C - P2")),
    "TP": list(("FASE A", "FASE B", "FASE C", "TOPO DA BUCHA")),
    "Para-raios": list(("FASE A", "FASE B", "FASE C", "BASE / CONTADOR")),
    "Transformador": list(("BUCHA AT H1", "BUCHA AT H2", "BUCHA AT H3", "BUCHA BT X1/X2/X3", "COMUTADOR (OLTC)", "RADIADORES"))
}

def carregar_base_ativos():
    if os.path.exists(ARQ_BASE_ATIVOS):
        try:
            with open(ARQ_BASE_ATIVOS, "r", encoding="utf-8") as f:
                salvo = json.load(f)
                base = BASE_ATIVOS_PADRAO.copy()
                base.update(salvo)
                return base
        except Exception:
            pass
    return BASE_ATIVOS_PADRAO.copy()

def salvar_base_ativos(base):
    with open(ARQ_BASE_ATIVOS, "w", encoding="utf-8") as f:
        json.dump(base, f, ensure_ascii=False, indent=2)

def classificar_temperatura(t_med, t_ref):
    delta = round(t_med - t_ref, 1)
    if t_med > 120.0:
        return delta, "Emergência", "FF4B4B"
    elif delta > 45.0:
        return delta, "Urgência", "FF6B6B"
    elif delta >= 15.0:
        return delta, "Atenção", "FFE699"
    else:
        return delta, "Aprovado", "C6EFCE"
def auditar_laudo_tempo_real(meta, registros, confirmados):
    alertas = list()
    if not meta.get("projeto") or not meta.get("local"):
        alertas.append("ERRO: Projeto ou Local da Inspeção não preenchido.")
    if not registros:
        alertas.append("AVISO: Nenhuma imagem térmica foi carregada ainda.")
    for c in confirmados:
        if c["t_med"] <= c["t_ref"]:
            alertas.append(f"ATENÇÃO ({c['nome_arq']}): A temperatura medida ({c['t_med']:.1f}°C) está menor ou igual à referência ({c['t_ref']:.1f}°C).")
        if c["t_med"] > 250.0 or c["t_med"] < 0.0:
            alertas.append(f"ERRO ({c['nome_arq']}): Temperatura medida ({c['t_med']:.1f}°C) fora da faixa operacional normal.")
        if not c.get("ponto_plan") or not c.get("equip_plan"):
            alertas.append(f"ERRO ({c['nome_arq']}): Falta definir o Equipamento ou o Ponto Inspecionado.")
    if meta.get("val_term_obj") and meta["val_term_obj"] < date.today():
        alertas.append(f"ERRO CRÍTICO: Calibração do Termovisor VENCIDA em {fmt_barra(meta['val_term_obj'])}!")
    if not meta.get("dados_th", "").strip():
        alertas.append("AVISO: Dados de calibração do Termohigrômetro estão em branco.")
    m_val = re.search(r"VAL:\s*(\d{2}/\d{2}/\d{4})", meta.get("dados_th", ""))
    if m_val:
        try:
            dt_val = datetime.strptime(m_val.group(1), "%d/%m/%Y").date()
            if dt_val < date.today():
                alertas.append(f"ERRO CRÍTICO: Certificado do Termohigrômetro VENCIDO em {m_val.group(1)}!")
        except Exception:
            pass
    return alertas

def obter_logo_voltalia():
    for arq in glob.glob("*.*"):
        if any(k in arq.lower() for k in ("logo", "icone", "voltalia")) and arq.lower().endswith((".png", ".jpg", ".jpeg", ".webp")):
            with open(arq, "rb") as f:
                return f.read()
    if os.path.exists("Relatório padrão.docx"):
        doc_tmp = Document("Relatório padrão.docx")
        candidatos = list()
        for part in doc_tmp.part.related_parts.values():
            if "image" in getattr(part, "content_type", ""):
                try:
                    im = Image.open(io.BytesIO(part.blob))
                    w, h = im.size
                    if w > 120 and h > 40 and (w / float(h)) < 6.0:
                        candidatos.append((w * h, part.blob))
                except Exception:
                    pass
        if candidatos:
            candidatos.sort(key=lambda x: x[0])
            return candidatos[0][1]
    return None

logo_bytes = obter_logo_voltalia()
icone_bytes = None
for arq_ic in glob.glob("**/*.*", recursive=True):
    if arq_ic.lower().endswith((".png", ".jpg", ".jpeg", ".webp")):
        try:
            im_t = Image.open(arq_ic)
            w_t, h_t = im_t.size
            if 0.8 <= (w_t / float(h_t)) <= 1.25:
                icone_bytes = open(arq_ic, "rb").read()
                break
        except Exception:
            pass
st.set_page_config(page_title="Voltalia | O&M Termografia", page_icon=io.BytesIO(icone_bytes) if icone_bytes else "⚡", layout="wide")

b64_logo = base64.b64encode(logo_bytes).decode() if logo_bytes else ""
bg_css = f"""
[data-testid="stAppViewContainer"]::before {{
    content: "";
    position: fixed;
    top: 55%; left: 50%;
    width: 520px; height: 240px;
    transform: translate(-50%, -50%);
    background-image: url("data:image/png;base64,{b64_logo}");
    background-repeat: no-repeat;
    background-position: center;
    background-size: contain;
    opacity: 0.05;
    pointer-events: none;
    z-index: 0;
}}
""" if b64_logo else ""

st.markdown(f"""
<style>
    {bg_css}
    [data-testid="stAppViewContainer"] {{ background-color: #F4F7FA; }}
    .header-voltalia {{
        background: linear-gradient(135deg, #00205B 0%, #00338D 100%);
        padding: 20px 28px;
        border-radius: 12px;
        border-bottom: 5px solid #00A9E0;
        box-shadow: 0 4px 14px rgba(0, 32, 91, 0.15);
        display: flex;
        align-items: center;
        justify-content: space-between;
        margin-bottom: 20px;
    }}
    .header-voltalia h1 {{ color: #FFFFFF; font-size: 1.65rem; margin: 0; font-weight: 700; }}
    .header-voltalia p {{ color: #84BD00; font-size: 0.92rem; margin: 4px 0 0 0; font-weight: 600; }}
    .badge-norma {{ background: rgba(255,255,255,0.12); color: #E0F2FE; padding: 6px 14px; border-radius: 20px; font-size: 0.82rem; border: 1px solid rgba(0,169,224,0.4); }}
    .stButton > button[kind="primary"] {{
        background: linear-gradient(90deg, #00205B 0%, #0055B8 100%);
        border: none; color: white; font-weight: 600; padding: 0.6rem 1.2rem; border-radius: 8px;
    }}
    .stButton > button[kind="primary"]:hover {{
        background: linear-gradient(90deg, #00A9E0 0%, #84BD00 100%);
        color: #00205B;
    }}
    h3 {{ color: #00205B !important; border-left: 4px solid #84BD00; padding-left: 10px; }}
</style>
""", unsafe_allow_html=True)

logo_html = f'<img src="data:image/png;base64,{b64_logo}" style="height: 46px; background: white; padding: 6px 12px; border-radius: 8px; margin-right: 18px;">' if b64_logo else ""
st.markdown(f"""
<div class="header-voltalia">
    <div style="display: flex; align-items: center;">
        {logo_html}
        <div>
            <h1>Portal de Análise Termográfica — O&M</h1>
            <p>SOLAR • WIND • HYDRO • BIOMASS • STORAGE</p>
        </div>
    </div>
    <div class="badge-norma">Padrão CRP-TEM-035-01-AA-BR</div>
</div>
""", unsafe_allow_html=True)
base_ativos = carregar_base_ativos()

aba1, aba2, aba3, aba4 = st.tabs([
    "📝 1. Dados & Relatório (.docx)",
    "✅ 2. Confirmar Pontos & Auditoria",
    "👁️ 3. Pré-visualização & Download",
    "🧠 4. Base de Ativos"
])

with aba1:
    st.subheader("Capa e Aprovação")
    c_cap1, c_cap2 = st.columns(2)
    op_proj = c_cap1.selectbox("Projeto (Capa)", list(("Subestação Carcará", "Subestação Amazonas", "Bay de Mossoró II", "Outro (digitar abaixo)")))
    projeto = c_cap1.text_input("Digite o Projeto", value="") if op_proj == "Outro (digitar abaixo)" else op_proj
    dt_capa_obj = c_cap2.date_input("Data (Capa)", value=date.today(), format="DD/MM/YYYY")
    data_capa = fmt_extenso(dt_capa_obj)

    c1, c2, c3 = st.columns(list((2, 2, 1.3)))
    elab_nome = c1.text_input("Elaborado por (Nome)", value="Reu Bem Costa")
    val_nome = c1.text_input("Validado por (Nome)", value="Pedro Lopes")
    aprov_nome = c1.text_input("Aprovado por (Nome)", value="Vantuil Martins")
    elab_func = c2.text_input("Elaborado por (Função)", value="Técnico de O&M")
    val_func = c2.text_input("Validado por (Função)", value="Técnico Referencia")
    aprov_func = c2.text_input("Aprovado por (Função)", value="Coordenador de O&M")
    elab_data = fmt_barra(c3.date_input("Data (Elaborado)", value=dt_capa_obj, format="DD/MM/YYYY"))
    val_data = fmt_barra(c3.date_input("Data (Validado)", value=dt_capa_obj, format="DD/MM/YYYY"))
    aprov_data = fmt_barra(c3.date_input("Data (Aprovado)", value=dt_capa_obj, format="DD/MM/YYYY"))

    st.subheader("Dados da Inspeção (Tópicos 3 a 6)")
    c_eq1, c_eq2, c_eq3, c_eq4 = st.columns(list((1.1, 1.2, 1.1, 1)))
    marca_sel = c_eq1.selectbox("3. Fabricante", list(TERMOVISORES_DB.keys()), key="m_capa")
    marca_term = c_eq1.text_input("Digite o Fabricante:", value="", key="m_txt") if marca_sel == "Outra Marca (Digitar)" else marca_sel
    linhas_disp = list(TERMOVISORES_DB[marca_sel].keys())
    linha_term = c_eq2.selectbox("Linha / Série", linhas_disp, key="l_capa")
    modelos_disp = TERMOVISORES_DB[marca_sel][linha_term] + (list() if "Outro (digitar)" in TERMOVISORES_DB[marca_sel][linha_term] else list(("Outro (digitar)",)))
    mod_sel = c_eq3.selectbox("Modelo", modelos_disp, key="mod_capa")
    modelo_term = c_eq3.text_input("Digite o Modelo:", value="", key="mod_txt") if mod_sel == "Outro (digitar)" else mod_sel
    geracao = c_eq4.text_input("5. Geração Ativa", value="88 MW Geral")

    c_cal1, c_cal2, c_cal3 = st.columns(list((1.2, 1, 1)))
    cert_term = c_cal1.text_input("Nº Série / Certificado Calibração (Termovisor)", value="CERT-TERM-2026")
    dt_cal_term = c_cal2.date_input("Data de Calibração (Termovisor)", value=date(2026, 1, 8), format="DD/MM/YYYY")
    dt_val_term = c_cal3.date_input("Validade da Calibração (Termovisor)", value=date(2027, 1, 8), format="DD/MM/YYYY")

    c_loc1, c_loc2 = st.columns(list((2, 1)))
    locais_lista = list((
        "RMT DE MARAL", "RMT DE VILA PARÁ", "RMT DE VAMCRUZ",
        "PATIO DE AMAZONAS", "PATIO DE CARCARÁ", "PATIO DE FILGUEIRAS",
        "RMT DE VILA ACRE", "BAY DE MOSSORÓ II", "Outro (digitar abaixo)"
    ))
    op_local = c_loc1.selectbox("4. Local da Inspeção", locais_lista)
    local_insp = c_loc1.text_input("Digite o Local", value="") if op_local == "Outro (digitar abaixo)" else op_local
    uma_por_folha = c_loc2.checkbox("1 foto + tabela por folha", value=True)

    descricao = st.text_area(
        "6. Descrição da Atividade",
        value=f"Inspeção termográfica realizada no dia {fmt_barra(dt_capa_obj)}, na {projeto} – {local_insp}, conforme Instrução Operacional O&M-OPI-018-01-BR-BR."
    )

    st.subheader("Termohigrômetro e Relatório Pronto do Termovisor (.docx)")
    c_th1, c_th2 = st.columns(2)
    t_ref = c_th1.number_input("Temperatura Ambiente / Referência TRef (°C)", value=24.5, step=0.1, format="%.1f")
    dados_th = c_th1.text_area("Dados do Termohigrômetro (Considerações Finais)", value="TERMOHIGROMETRO\nCAL: 08/01/2026\nVAL: 08/01/2027\nCOD: TH 4 04\nCERT: LT-037.26", height=115)
    foto_th = c_th2.file_uploader("Foto do Termohigrômetro (.jpg / .png)", type=list(("jpg", "jpeg", "png")))
    arquivo_termovisor = c_th2.file_uploader("Relatório bruto (.docx) exportado do Termovisor (Guide / FLIR / Fluke)", type=list(("docx",)))

    txt_equip_completo = f"Fabricante: {marca_term}\nModelo: {modelo_term}\nCertificado / Série: {cert_term}\nCalibração: {fmt_barra(dt_cal_term)} | Validade: {fmt_barra(dt_val_term)}"
    st.session_state["meta"] = {
        "projeto": projeto, "data_capa": data_capa, "equip": txt_equip_completo,
        "local": local_insp, "geracao": geracao, "descricao": descricao, "uma_por_folha": uma_por_folha,
        "t_ref": t_ref, "dados_th": dados_th, "val_term_obj": dt_val_term,
        "aprov": list((list(("Elaborado por", elab_nome, elab_func, elab_data)), list(("Validado por", val_nome, val_func, val_data)), list(("Aprovado por", aprov_nome, aprov_func, aprov_data))))
    }
    if foto_th:
        st.session_state["foto_th_bytes"] = foto_th.getvalue()

    analisar_btn = st.button("🔍 Ler Relatório .docx do Termovisor", type="primary", use_container_width=True)
def extrair_blocos_termovisor(bytes_docx, temp_ref):
    doc_bruto = Document(io.BytesIO(bytes_docx))
    elementos = list()
    for ch in doc_bruto.element.body:
        tag = ch.tag.split('}')[-1]
        if tag == 'sectPr':
            continue
        cp = deepcopy(ch)
        if tag == 'tbl':
            tpr = cp.find(qn('w:tblPr'))
            if tpr is not None and tpr.find(qn('w:tblpPr')) is not None:
                tpr.remove(tpr.find(qn('w:tblpPr')))
            for tr in cp.findall(qn('w:tr')):
                trp = tr.find(qn('w:trPr')) or OxmlElement('w:trPr')
                if tr.find(qn('w:trPr')) is None:
                    tr.insert(0, trp)
                if trp.find(qn('w:cantSplit')) is None:
                    trp.append(OxmlElement('w:cantSplit'))
            elementos.append(("tbl", cp))
        elif tag == 'p' and any(e.tag.endswith(('blip', 'imagedata')) for e in cp.iter()):
            elementos.append(("img", cp))

    grupos, atual = list(), list()
    for tp, el in elementos:
        txt_el = "".join(t.text for t in el.iter(qn('w:t')) if t.text)
        if tp == "tbl" and "Tabela de informações do arquivo" in txt_el and atual:
            grupos.append(atual)
            atual = list()
        atual.append((tp, el))
    if atual:
        grupos.append(atual)

    registros = list()
    for idx, gr in enumerate(grupos):
        nome_arq = f"Registro_{idx+1}"
        temps = list()
        img_bytes = None
        for tp, el in gr:
            if not img_bytes:
                for sub in el.iter():
                    rid = sub.get(qn('r:embed')) or sub.get(qn('r:id'))
                    if rid and rid in doc_bruto.part.related_parts:
                        part = doc_bruto.part.related_parts[rid]
                        if 'image' in getattr(part, 'content_type', '') and len(part.blob) > 5000:
                            img_bytes = part.blob
                            break
            if tp == "tbl":
                for ln in el.findall(qn('w:tr')):
                    cels = list(("".join(t.text for t in c.iter(qn('w:t')) if t.text).strip() for c in ln.findall(qn('w:tc'))))
                    if len(cels) >= 2 and "Nome do arquivo" in cels[0]:
                        nome_arq = cels[1]
                    if len(cels) >= 2 and re.match(r'^(P|Sp|Spot|Bx)\s*\d+$', cels[0], re.I):
                        m = re.search(r'([-+]?\d+[.,]\d+|\d+)', cels[1])
                        if m:
                            val = float(m.group(1).replace(',', '.'))
                            temps.append((cels[0].upper(), val))
        if temps:
            ponto_max, t_max = max(temps, key=lambda x: x[1])
        else:
            ponto_max, t_max = "P1", temp_ref
        delta, status, cor = classificar_temperatura(t_max, temp_ref)
        registros.append({
            "id": f"docx_{idx}", "nome_arq": nome_arq, "temps": temps, "ponto_max": ponto_max,
            "t_med": t_max, "t_ref": temp_ref, "delta": delta, "status": status,
            "cor": cor, "img_bytes": img_bytes, "xml_grupo": gr
        })
    return bytes_docx, registros

if analisar_btn:
    if not arquivo_termovisor:
        aba1.error("Por favor, envie o arquivo .docx do termovisor antes de clicar neste botão.")
    else:
        with st.spinner("Lendo fotos e calculando temperaturas..."):
            raw_bytes, regs_docx = extrair_blocos_termovisor(arquivo_termovisor.getvalue(), t_ref)
            st.session_state["raw_termovisor"] = raw_bytes
            st.session_state["registros"] = regs_docx
            aba1.success(f"Leitura concluída! {len(regs_docx)} imagens extraídas. Avance para a Aba 2.")
def ajustar_tabela_original(tbl_xml):
    tblPr = tbl_xml.find(qn('w:tblPr'))
    if tblPr is not None and tblPr.find(qn('w:tblW')) is not None:
        tblPr.find(qn('w:tblW')).set(qn('w:w'), '9350')
        tblPr.find(qn('w:tblW')).set(qn('w:type'), 'dxa')
    linhas = tbl_xml.findall(qn('w:tr'))
    for idx_l, tr in enumerate(linhas):
        trPr = tr.find(qn('w:trPr'))
        if trPr is not None:
            for trH in trPr.findall(qn('w:trHeight')):
                trPr.remove(trH)
        for p_cel in tr.iter(qn('w:p')):
            pPr = p_cel.find(qn('w:pPr')) or OxmlElement('w:pPr')
            if p_cel.find(qn('w:pPr')) is None:
                p_cel.insert(0, pPr)
            sp = pPr.find(qn('w:spacing')) or OxmlElement('w:spacing')
            if pPr.find(qn('w:spacing')) is None:
                pPr.append(sp)
            sp.set(qn('w:before'), '15')
            sp.set(qn('w:after'), '15')
            if idx_l < len(linhas) - 1 and pPr.find(qn('w:keepNext')) is None:
                pPr.append(OxmlElement('w:keepNext'))

def extrair_blob_da_celula(el_xml, orig):
    if orig is None:
        return None
    for sub in el_xml.iter():
        for attr in (qn('r:embed'), qn('r:id')):
            oid = sub.get(attr)
            if oid and oid in orig.part.related_parts:
                part = orig.part.related_parts[oid]
                if 'image' in getattr(part, 'content_type', '') and len(part.blob) > 5000:
                    return part.blob
    return None

def ins_p(doc, el_xml, txt="", quebra=False, negrito=False, colar_proximo=False):
    p = doc.add_paragraph()
    p._p.getparent().remove(p._p)
    el_xml.addnext(p._p)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(2)
    if colar_proximo:
        p.paragraph_format.keep_with_next = True
    if quebra:
        br = OxmlElement('w:br')
        br.set(qn('w:type'), 'page')
        p.add_run()._r.append(br)
    elif txt:
        r = p.add_run(txt)
        r.bold = negrito
        r.font.size = Pt(10.5)
        r.font.color.rgb = RGBColor(30, 41, 59)
    return p._p

def ins_foto_pura(doc, el_xml, blob_bytes, altura_mm=68, colar_proximo=True):
    p = doc.add_paragraph()
    p._p.getparent().remove(p._p)
    el_xml.addnext(p._p)
    p.alignment = 1
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    if colar_proximo:
        p.paragraph_format.keep_with_next = True
    run = p.add_run()
    try:
        run.add_picture(io.BytesIO(blob_bytes), height=Mm(altura_mm))
    except Exception:
        buf = io.BytesIO()
        Image.open(io.BytesIO(blob_bytes)).save(buf, format="PNG")
        buf.seek(0)
        run.add_picture(buf, height=Mm(altura_mm))
    return p._p

def gerar_word_final(confirmados, texto_conc_final):
    m = st.session_state["meta"]
    doc_bruto = Document(io.BytesIO(st.session_state["raw_termovisor"])) if st.session_state.get("raw_termovisor") else None
    doc_final = Document("Relatório padrão.docx")
    for p_el in doc_final.element.body.iter(qn('w:p')):
        runs = list(p_el.findall(qn('w:r')))
        if not runs:
            continue
        txt = "".join(t.text for r in runs for t in r.findall(qn('w:t')) if t.text)
        for ant, nov in list((("local da termografia", m["projeto"]), ("00 de Mes, Ano", m["data_capa"]))):
            if ant in txt:
                txt = txt.replace(ant, nov)
                rPr = runs[0].find(qn('w:rPr'))
                if rPr is not None and rPr.find(qn('w:color')) is not None:
                    rPr.find(qn('w:color')).set(qn('w:val'), '1E293B')
                for r in runs[1:]:
                    p_el.remove(r)
                ts = list(runs[0].findall(qn('w:t')))
                for t in ts[1:]:
                    runs[0].remove(t)
                if ts:
                    ts[0].text = txt
    for tb in doc_final.tables:
        for ln in tb.rows:
            if len(ln.cells) >= 4:
                rot = ln.cells[0].text.strip().lower()
                for idx_r, chave in enumerate(list(("elaborado por", "validado por", "aprovado por"))):
                    if chave in rot:
                        for c_i in range(1, 4):
                            p = ln.cells[c_i].paragraphs[0]
                            al = p.alignment
                            p.clear()
                            p.alignment = al
                            r = p.add_run(m["aprov"][idx_r][c_i])
                            r.font.size = Pt(10)
                            r.font.color.rgb = RGBColor(30, 41, 59)
    todos_p = list(doc_final.paragraphs) + list((p for tb in doc_final.tables for ln in tb.rows for cl in ln.cells for p in cl.paragraphs))
    for p in todos_p:
        if "\t" in p.text or "Pág" in p.text:
            continue
        tit = p.text.strip().upper()
        if "DADOS DO EQUIPAMENTO" in tit:
            ins_p(doc_final, p._p, m["equip"])
        elif "LOCAL DA INSPE" in tit:
            ins_p(doc_final, p._p, m["local"])
        elif "GERA" in tit and "ATIVA" in tit:
            ins_p(doc_final, p._p, m["geracao"])
        elif "DESCRI" in tit and "ATIVIDADE" in tit:
            ins_p(doc_final, p._p, m["descricao"])
        elif "TERMOGRAFIA" in tit and len(tit) < 35:
            cur = p._p
            for idx, reg in enumerate(st.session_state.get("registros", list())):
                if idx > 0 and m["uma_por_folha"]:
                    cur = ins_p(doc_final, cur, quebra=True)
                itens_gr = reg["xml_grupo"]
                for idx_el, (_, el) in enumerate(itens_gr):
                    eh_ultimo = (idx_el == len(itens_gr) - 1)
                    blob_foto = extrair_blob_da_celula(el, doc_bruto)
                    if blob_foto is not None:
                        cur = ins_foto_pura(doc_final, cur, blob_foto, altura_mm=65, colar_proximo=(not eh_ultimo))
                    elif el.tag.endswith('tbl'):
                        txt_cel = "".join(t.text for t in el.iter(qn('w:t')) if t.text).strip()
                        if txt_cel:
                            cp = deepcopy(el)
                            ajustar_tabela_original(cp)
                            cur.addnext(cp)
                            cur = ins_p(doc_final, cp, "", colar_proximo=(not eh_ultimo))
        elif "CONSIDERA" in tit and "FINAIS" in tit:
            cur = ins_p(doc_final, p._p, texto_conc_final)
            if confirmados:
                cur = ins_p(doc_final, cur, "")
                tb_res = doc_final.add_table(rows=1, cols=6)
                tb_res.style = "Table Grid"
                cab = list(("Equipamento", "Ponto Inspecionado", "TMed (°C)", "TRef / TAmb (°C)", "ΔT (°C)", "Classificação"))
                for i_c, h_txt in enumerate(cab):
                    cel = tb_res.rows[0].cells[i_c]
                    cel.text = h_txt
                    cel._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="4472C4"/>'))
                    for run in cel.paragraphs[0].runs:
                        run.bold = True
                        run.font.color.rgb = RGBColor(255, 255, 255)
                        run.font.size = Pt(9.5)
                for item in confirmados:
                    row = tb_res.add_row().cells
                    vals = list((item["equip_plan"], item["ponto_plan"], f"{item['t_med']:.1f}".replace('.', ','), f"{item['t_ref']:.1f}".replace('.', ','), f"{item['delta']:.1f}".replace('.', ','), item["status"]))
                    for i_c, v_txt in enumerate(vals):
                        row[i_c].text = v_txt
                        bg = item["cor"] if i_c == 5 else "D9E1F2"
                        row[i_c]._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg}"/>'))
                        for run in row[i_c].paragraphs[0].runs:
                            run.font.size = Pt(9.5)
                            if i_c == 5:
                                run.bold = True
                tb_res._tbl.getparent().remove(tb_res._tbl)
                cur.addnext(tb_res._tbl)
                cur = ins_p(doc_final, tb_res._tbl, "")
            if m["dados_th"].strip():
                cur = ins_p(doc_final, cur, m["dados_th"], negrito=True)
            if st.session_state.get("foto_th_bytes"):
                p_th = doc_final.add_paragraph()
                p_th._p.getparent().remove(p_th._p)
                cur.addnext(p_th._p)
                p_th.add_run().add_picture(io.BytesIO(st.session_state["foto_th_bytes"]), width=Mm(95))
    buf = io.BytesIO()
    doc_final.save(buf)
    return buf.getvalue()
with aba2:
    regs = st.session_state.get("registros", list())
    if not regs:
        st.info("Envie o arquivo .docx do termovisor na Aba 1 primeiro.")
    else:
        suspeitos = list((r for r in regs if r["status"] != "Aprovado"))
        st.subheader(f"Análise Térmica: {len(suspeitos)} ponto(s) acima do limite de {len(regs)} imagem(ns)")
        confirmados_lista = list()
        pontos_padrao = list(("POLO A", "POLO B", "POLO C", "BUCHA ENTRADA", "BUCHA SAÍDA", "TANQUE PRINCIPAL", "FASE A", "FASE B", "FASE C", "Outro (digitar)"))

        for r in regs:
            if r["status"] == "Aprovado":
                continue
            with st.container(border=True):
                c_img, c_dados = st.columns(list((1, 2)))
                if r["img_bytes"]:
                    c_img.image(r["img_bytes"], caption=r["nome_arq"], use_container_width=True)
                temps_str = " | ".join(list((f"{p}: {v:.1f}°C" for p, v in r["temps"])))
                c_dados.markdown(f"**Arquivo:** `{r['nome_arq']}`  \n**Leituras:** {temps_str}")

                c_t1, c_t2 = c_dados.columns(2)
                t_med_edit = c_t1.number_input("TMed Real no Ativo (°C)", value=float(r["t_med"]), step=0.1, key=f"tm_{r['id']}")
                delta_ed, status_ed, cor_ed = classificar_temperatura(t_med_edit, r["t_ref"])
                c_t2.markdown(f"**ΔT:** `{delta_ed:.1f}°C` | **Status:** **{status_ed}**")

                incluir = c_dados.checkbox(f"✅ Confirmar ponto quente em {r['nome_arq']}", value=True, key=f"chk_{r['id']}")
                c_e1, c_e2, c_e3 = c_dados.columns(list((1.3, 1.1, 1.3)))
                nome_ativo_limpo = os.path.splitext(r["nome_arq"])[0].strip()
                eq_final = c_e1.text_input("Ativo (Nome do Arquivo)", value=nome_ativo_limpo, key=f"eqs_{r['id']}")
                pt_sel = c_e2.selectbox("Polo / Fase", pontos_padrao, key=f"pts_{r['id']}")
                val_pt_def = "" if pt_sel == "Outro (digitar)" else f"{r['ponto_max']} - {pt_sel}"
                pt_final = c_e3.text_input("Ponto na Planilha", value=val_pt_def, key=f"pt_{r['id']}")

                if incluir:
                    item_ok = r.copy()
                    item_ok.update({"t_med": t_med_edit, "delta": delta_ed, "status": status_ed, "cor": cor_ed, "equip_plan": eq_final or nome_ativo_limpo, "ponto_plan": pt_final or pt_sel})
                    confirmados_lista.append(item_ok)

        with st.expander("➕ Ver também fotos aprovadas (ΔT < 15°C) caso queira incluir alguma manualmente"):
            for r in regs:
                if r["status"] == "Aprovado":
                    c_a1, c_a2 = st.columns(list((1, 3)))
                    if r["img_bytes"]:
                        c_a1.image(r["img_bytes"], width=140)
                    if c_a2.checkbox(f"Incluir {r['nome_arq']} (TMed: {r['t_med']:.1f}°C | ΔT: {r['delta']:.1f}°C)", value=False, key=f"chk_ok_{r['id']}"):
                        item_ap = r.copy()
                        nome_ap = os.path.splitext(r["nome_arq"])[0].strip()
                        item_ap.update({"equip_plan": nome_ap, "ponto_plan": f"{r['ponto_max']} - POLO B"})
                        confirmados_lista.append(item_ap)
        st.subheader("Auditoria Automática em Tempo Real")
        erros_rt = auditar_laudo_tempo_real(st.session_state["meta"], regs, confirmados_lista)
        if erros_rt:
            for err in erros_rt:
                st.warning(err)
        else:
            st.success("✅ Auditoria aprovada: Nenhum erro técnico, temperatura inconsistente ou campo obrigatório faltando!")

        st.subheader("Texto das Considerações Finais (Tópico 8)")
        detalhes_txt = "; ".join(list((f"{c['equip_plan']} ({c['ponto_plan']} — TMed {c['t_med']:.1f}°C, ΔT {c['delta']:.1f}°C)" for c in confirmados_lista)))
        texto_sugerido = f"A inspeção termográfica realizada detectou sobretemperatura (pontos quentes) caracterizando anomalia térmica nos seguintes ativos: {detalhes_txt}. Recomenda-se intervenção corretiva para reavaliação de torque e integridade dos conectores." if confirmados_lista else "A inspeção termográfica foi concluída dentro dos parâmetros normais de operação, não sendo identificadas anomalias térmicas (ΔT < 15°C) nos componentes avaliados."
        texto_conc_editado = st.text_area("Revise ou edite o texto final:", value=texto_sugerido, height=100)

        st.session_state["confirmados_final"] = confirmados_lista
        st.session_state["texto_conc_final"] = texto_conc_editado
        st.session_state["docx_final"] = gerar_word_final(confirmados_lista, texto_conc_editado)
        st.download_button("📥 Baixar Relatório Final Atualizado (.docx)", data=st.session_state["docx_final"], file_name=f"Relatorio_{st.session_state['meta']['projeto'].replace(' ', '_')}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary", use_container_width=True)

with aba3:
    m = st.session_state["meta"]
    st.subheader("Pré-visualização em Tempo Real do Documento")
    erros_prev = auditar_laudo_tempo_real(m, st.session_state.get("registros", list()), st.session_state.get("confirmados_final", list()))
    if erros_prev:
        for ep in erros_prev:
            st.error(ep)
    else:
        st.success("✅ Relatório pronto e validado sem inconsistências!")
    st.markdown(f"**Projeto:** {m['projeto']} | **Data:** {m['data_capa']} | **Local:** {m['local']} | **Geração:** {m['geracao']}")
    if st.session_state.get("confirmados_final"):
        st.table(list(({"Equipamento": x["equip_plan"], "Ponto Inspecionado": x["ponto_plan"], "TMed (°C)": x["t_med"], "TRef (°C)": x["t_ref"], "ΔT (°C)": x["delta"], "Classificação": x["status"]} for x in st.session_state["confirmados_final"])))
    if "docx_final" in st.session_state:
        st.download_button("📥 Baixar Relatório Final (.docx)", data=st.session_state["docx_final"], file_name=f"Relatorio_{m['projeto'].replace(' ', '_')}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)

with aba4:
    st.subheader("Ensinar Novos Pontos por Ativo de Subestação")
    at_edit = st.selectbox("Equipamento:", list(base_ativos.keys()), key="at_teach")
    pts_atuais = base_ativos[at_edit]
    st.write("**Pontos cadastrados:**", ", ".join(pts_atuais))
    novo_pt = st.text_input("Novo ponto técnico para este equipamento:", placeholder="Ex: CONECTOR DE ATERRAMENTO / BUCHA X0")
    if st.button("+ Salvar Ponto na Base"):
        if novo_pt.strip() and novo_pt.strip().upper() not in pts_atuais:
            pts_atuais.append(novo_pt.strip().upper())
            base_ativos[at_edit] = pts_atuais
            salvar_base_ativos(base_ativos)
            st.success(f"Ponto '{novo_pt.strip().upper()}' aprendido para {at_edit}!")
            st.rerun()
