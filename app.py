import io
import os
import re
import glob
import base64
import zipfile
from datetime import date, datetime
from copy import deepcopy
import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor, Mm
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from PIL import Image, ImageDraw, ImageFont

MESES = list(("", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"))
def fmt_extenso(d): return f"{d.day:02d} de {MESES[d.month]}, {d.year}"
def fmt_barra(d): return d.strftime("%d/%m/%Y")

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
def gerar_ficha_campo_png(item, meta):
    im_ir = Image.open(io.BytesIO(item["img_bytes"])).convert("RGB")
    w_ir, h_ir = im_ir.size
    escala = max(1.0, 760.0 / float(w_ir))
    nw, nh = int(w_ir * escala), int(h_ir * escala)
    im_ir = im_ir.resize((nw, nh), Image.Resampling.LANCZOS)

    pad = 24
    topo_h = 128
    rodape_h = 118
    cw = nw + pad * 2
    ch = topo_h + nh + rodape_h + pad
    card = Image.new("RGB", (cw, ch), (248, 250, 252))
    draw = ImageDraw.Draw(card)

    cor_banner = {"Emergência": (220, 38, 38), "Urgência": (234, 88, 12), "Atenção": (202, 138, 4)}.get(item["status"], (22, 163, 74))
    draw.rectangle((0, 0, cw, 54), fill=(0, 32, 91))
    draw.rectangle((cw - 190, 0, cw, 54), fill=cor_banner)

    try:
        f_tit = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 20)
        f_sub = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 16)
        f_txt = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 15)
    except Exception:
        f_tit = f_sub = f_txt = ImageFont.load_default()

    draw.text((pad, 16), f"INSPEÇÃO DE CAMPO — {meta.get('projeto', '')}", fill=(255, 255, 255), font=f_tit)
    draw.text((cw - 172, 17), item["status"].upper(), fill=(255, 255, 255), font=f_sub)

    draw.text((pad, 66), f"Arquivo: {item['nome_arq']}   |   Local: {meta.get('local', '')}", fill=(30, 41, 59), font=f_sub)
    draw.text((pad, 92), f"Ativo: {item['equip_plan']}   |   Ponto Crítico: {item['ponto_plan']}", fill=(0, 51, 141), font=f_sub)

    card.paste(im_ir, (pad, topo_h))
    draw.rectangle((pad - 2, topo_h - 2, pad + nw + 2, topo_h + nh + 2), outline=cor_banner, width=3)

    y_rod = topo_h + nh + 14
    draw.rectangle((pad, y_rod, cw - pad, y_rod + 88), fill=(217, 225, 242), outline=(68, 114, 196), width=2)
    draw.text((pad + 14, y_rod + 12), f"TMed Máxima: {item['t_med']:.1f}°C ({item['ponto_max']})   |   TRef: {item['t_ref']:.1f}°C   |   ΔT: {item['delta']:.1f}°C", fill=(15, 23, 42), font=f_sub)
    leit_str = "  •  ".join(list((f"{p}: {v:.1f}°C" for p, v in item["temps"])))
    draw.text((pad + 14, y_rod + 46), f"Pontos na Foto: {leit_str}", fill=(51, 65, 85), font=f_txt)

    buf = io.BytesIO()
    card.save(buf, format="PNG")
    return buf.getvalue()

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
    .word-page {{
        background: #FFFFFF;
        padding: 28px 34px;
        border-radius: 8px;
        border: 1px solid #CBD5E1;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.08);
        margin-bottom: 18px;
        color: #1E293B;
    }}
    .word-sec-title {{ color: #00205B; font-weight: 700; font-size: 1.05rem; border-bottom: 2px solid #4472C4; padding-bottom: 4px; margin-top: 14px; margin-bottom: 8px; }}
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
aba1, aba2, aba3, aba4 = st.tabs([
    "📝 1. Dados & Relatório (.docx)",
    "✅ 2. Confirmar Pontos & Auditoria",
    "👁️ 3. Pré-visualização Word & Download",
    "📱 4. Pacote de Campo (Só Pontos Quentes)"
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
    if foto_th is not None:
        buf_th = io.BytesIO()
        Image.open(foto_th).convert("RGB").save(buf_th, format="PNG")
        st.session_state["foto_th_bytes"] = buf_th.getvalue()
    if st.session_state.get("foto_th_bytes"):
        c_th2.image(st.session_state["foto_th_bytes"], caption="Foto do Termohigrômetro carregada", width=180)

    arquivo_termovisor = c_th2.file_uploader("Relatório bruto (.docx) exportado do Termovisor (Guide / FLIR / Fluke)", type=list(("docx",)))

    txt_equip_completo = f"Fabricante: {marca_term}\nModelo: {modelo_term}\nCertificado / Série: {cert_term}\nCalibração: {fmt_barra(dt_cal_term)} | Validade: {fmt_barra(dt_val_term)}"
    st.session_state["meta"] = {
        "projeto": projeto, "data_capa": data_capa, "equip": txt_equip_completo,
        "local": local_insp, "geracao": geracao, "descricao": descricao, "uma_por_folha": uma_por_folha,
        "t_ref": t_ref, "dados_th": dados_th, "val_term_obj": dt_val_term,
        "aprov": list((list(("Elaborado por", elab_nome, elab_func, elab_data)), list(("Validado por", val_nome, val_func, val_data)), list(("Aprovado por", aprov_nome, aprov_func, aprov_data))))
    }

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
        info_arq_rows = list()
        info_obj_rows = list()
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
                txt_tb = "".join(t.text for t in el.iter(qn('w:t')) if t.text)
                eh_info_arq = "Tabela de informações do arquivo" in txt_tb
                for ln in el.findall(qn('w:tr')):
                    cels = list(("".join(t.text for t in c.iter(qn('w:t')) if t.text).strip() for c in ln.findall(qn('w:tc'))))
                    if eh_info_arq:
                        info_arq_rows.append(cels)
                    else:
                        info_obj_rows.append(cels)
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
            "cor": cor, "img_bytes": img_bytes, "xml_grupo": gr,
            "info_arq_rows": info_arq_rows, "info_obj_rows": info_obj_rows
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
def ajustar_tabela_original(tbl_xml, temp_ref=None):
    tblPr = tbl_xml.find(qn('w:tblPr'))
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl_xml.insert(0, tblPr)
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW')
        tblPr.append(tblW)
    tblW.set(qn('w:w'), '9350')
    tblW.set(qn('w:type'), 'dxa')

    borders = tblPr.find(qn('w:tblBorders'))
    if borders is not None:
        tblPr.remove(borders)
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="4472C4"/>'
        '<w:left w:val="single" w:sz="6" w:space="0" w:color="4472C4"/>'
        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="4472C4"/>'
        '<w:right w:val="single" w:sz="6" w:space="0" w:color="4472C4"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="8EA9DB"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="8EA9DB"/>'
        '</w:tblBorders>'
    ))

    linhas = tbl_xml.findall(qn('w:tr'))
    for idx_l, tr in enumerate(linhas):
        trPr = tr.find(qn('w:trPr'))
        if trPr is not None:
            for trH in trPr.findall(qn('w:trHeight')):
                trPr.remove(trH)
        eh_cabecalho = (idx_l == 0)
        cor_fundo = "4472C4" if eh_cabecalho else "D9E1F2"
        cor_texto = "FFFFFF" if eh_cabecalho else "1E293B"
        linha_alerta = False

        if not eh_cabecalho and temp_ref is not None:
            cels_txt = list(("".join(t.text for t in c.iter(qn('w:t')) if t.text).strip() for c in tr.findall(qn('w:tc'))))
            if len(cels_txt) >= 2 and re.match(r'^(P|Sp|Spot|Bx)\s*\d+$', cels_txt[0], re.I):
                m_t = re.search(r'([-+]?\d+[.,]\d+|\d+)', cels_txt[1])
                if m_t:
                    val_p = float(m_t.group(1).replace(',', '.'))
                    _, st_p, cor_p = classificar_temperatura(val_p, temp_ref)
                    if st_p != "Aprovado":
                        cor_fundo = cor_p
                        linha_alerta = True

        for tc in tr.findall(qn('w:tc')):
            tcPr = tc.find(qn('w:tcPr'))
            if tcPr is None:
                tcPr = OxmlElement('w:tcPr')
                tc.insert(0, tcPr)
            shd = tcPr.find(qn('w:shd'))
            if shd is not None:
                tcPr.remove(shd)
            tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{cor_fundo}"/>'))

        for p_cel in tr.iter(qn('w:p')):
            pPr = p_cel.find(qn('w:pPr')) or OxmlElement('w:pPr')
            if p_cel.find(qn('w:pPr')) is None:
                p_cel.insert(0, pPr)
            sp = pPr.find(qn('w:spacing')) or OxmlElement('w:spacing')
            if pPr.find(qn('w:spacing')) is None:
                pPr.append(sp)
            sp.set(qn('w:before'), '25')
            sp.set(qn('w:after'), '25')
            if idx_l < len(linhas) - 1 and pPr.find(qn('w:keepNext')) is None:
                pPr.append(OxmlElement('w:keepNext'))
            for r_el in p_cel.findall(qn('w:r')):
                rPr = r_el.find(qn('w:rPr'))
                if rPr is None:
                    rPr = OxmlElement('w:rPr')
                    r_el.insert(0, rPr)
                c_el = rPr.find(qn('w:color'))
                if c_el is None:
                    c_el = OxmlElement('w:color')
                    rPr.append(c_el)
                c_el.set(qn('w:val'), cor_texto)
                if (eh_cabecalho or linha_alerta) and rPr.find(qn('w:b')) is None:
                    rPr.append(OxmlElement('w:b'))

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
    buf = io.BytesIO()
    Image.open(io.BytesIO(blob_bytes)).convert("RGB").save(buf, format="PNG")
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
                            ajustar_tabela_original(cp, temp_ref=m["t_ref"])
                            cur.addnext(cp)
                            cur = ins_p(doc_final, cp, "", colar_proximo=(not eh_ultimo))
        elif "CONSIDERA" in tit and "FINAIS" in tit:
            p.paragraph_format.page_break_before = True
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
                cur = ins_p(doc_final, cur, m["dados_th"], negrito=True, colar_proximo=True)
            foto_th_salva = st.session_state.get("foto_th_bytes")
            if foto_th_salva:
                cur = ins_foto_pura(doc_final, cur, foto_th_salva, altura_mm=65, colar_proximo=False)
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
        opcoes_polo = list(("POLO A", "POLO B", "POLO C", "Outro (digitar)"))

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
                c_e1, c_e2 = c_dados.columns(list((1.3, 1)))
                nome_ativo_limpo = os.path.splitext(r["nome_arq"])[0].strip()
                eq_final = c_e1.text_input("Ativo (Nome do Arquivo)", value=nome_ativo_limpo, key=f"eqs_{r['id']}")
                pt_sel = c_e2.selectbox("Ponto na Planilha", opcoes_polo, key=f"pts_{r['id']}")
                pt_final = c_e2.text_input("Digite o Ponto:", value="", key=f"pt_{r['id']}") if pt_sel == "Outro (digitar)" else pt_sel

                if incluir:
                    item_ok = r.copy()
                    item_ok.update({"t_med": t_med_edit, "delta": delta_ed, "status": status_ed, "cor": cor_ed, "equip_plan": eq_final or nome_ativo_limpo, "ponto_plan": pt_final})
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
                        item_ap.update({"equip_plan": nome_ap, "ponto_plan": "POLO A"})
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
    st.subheader("Pré-visualização do Relatório Word Voltalia (Padrão CRP-TEM-035-01-AA-BR)")
    erros_prev = auditar_laudo_tempo_real(m, st.session_state.get("registros", list()), st.session_state.get("confirmados_final", list()))
    if erros_prev:
        for ep in erros_prev:
            st.error(ep)
    else:
        st.success("✅ Relatório pronto e validado sem inconsistências!")

    if "docx_final" in st.session_state:
        st.download_button("📥 Baixar Relatório Final (.docx)", data=st.session_state["docx_final"], file_name=f"Relatorio_{m['projeto'].replace(' ', '_')}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary", use_container_width=True)

    st.markdown(f"""
    <div class="word-page">
        <div style="display:flex; justify-content:space-between; align-items:center; border-bottom:3px solid #00205B; padding-bottom:10px; margin-bottom:14px;">
            <div>{logo_html}</div>
            <div style="text-align:right; font-size:0.85rem; color:#475569;"><strong>RELATÓRIO DE INSPEÇÃO TERMOGRÁFICA</strong><br>CRP-TEM-035-01-AA-BR</div>
        </div>
        <h2 style="text-align:center; color:#00205B; margin:12px 0;">{m['projeto']}</h2>
        <p style="text-align:center; color:#475569; font-weight:600; margin-bottom:18px;">{m['data_capa']}</p>
        <table style="width:100%; border-collapse:collapse; font-size:0.88rem; margin-bottom:18px;">
            <tr style="background:#4472C4; color:white;"><th style="padding:6px; border:1px solid #8EA9DB;">Etapa</th><th style="padding:6px; border:1px solid #8EA9DB;">Nome</th><th style="padding:6px; border:1px solid #8EA9DB;">Função</th><th style="padding:6px; border:1px solid #8EA9DB;">Data</th></tr>
            <tr style="background:#D9E1F2;"><td style="padding:6px; border:1px solid #8EA9DB;"><strong>{m['aprov'][0][0]}</strong></td><td style="padding:6px; border:1px solid #8EA9DB;">{m['aprov'][0][1]}</td><td style="padding:6px; border:1px solid #8EA9DB;">{m['aprov'][0][2]}</td><td style="padding:6px; border:1px solid #8EA9DB;">{m['aprov'][0][3]}</td></tr>
            <tr style="background:#FFFFFF;"><td style="padding:6px; border:1px solid #8EA9DB;"><strong>{m['aprov'][1][0]}</strong></td><td style="padding:6px; border:1px solid #8EA9DB;">{m['aprov'][1][1]}</td><td style="padding:6px; border:1px solid #8EA9DB;">{m['aprov'][1][2]}</td><td style="padding:6px; border:1px solid #8EA9DB;">{m['aprov'][1][3]}</td></tr>
            <tr style="background:#D9E1F2;"><td style="padding:6px; border:1px solid #8EA9DB;"><strong>{m['aprov'][2][0]}</strong></td><td style="padding:6px; border:1px solid #8EA9DB;">{m['aprov'][2][1]}</td><td style="padding:6px; border:1px solid #8EA9DB;">{m['aprov'][2][2]}</td><td style="padding:6px; border:1px solid #8EA9DB;">{m['aprov'][2][3]}</td></tr>
        </table>
        <div class="word-sec-title">3. DADOS DO EQUIPAMENTO</div>
        <p style="white-space:pre-line; font-size:0.92rem;">{m['equip']}</p>
        <div class="word-sec-title">4. LOCAL DA INSPEÇÃO</div>
        <p style="font-size:0.92rem;">{m['local']}</p>
        <div class="word-sec-title">5. GERAÇÃO ATIVA</div>
        <p style="font-size:0.92rem;">{m['geracao']}</p>
        <div class="word-sec-title">6. DESCRIÇÃO DA ATIVIDADE</div>
        <p style="font-size:0.92rem;">{m['descricao']}</p>
    </div>
    """, unsafe_allow_html=True)

    for idx_r, reg in enumerate(st.session_state.get("registros", list())):
        with st.container(border=True):
            st.markdown(f"**Folha de Termografia #{idx_r + 1} — `{reg['nome_arq']}`**")
            if reg.get("info_arq_rows"):
                st.table(reg["info_arq_rows"])
            if reg.get("img_bytes"):
                c_sp1, c_mid, c_sp2 = st.columns(list((1, 2, 1)))
                c_mid.image(reg["img_bytes"], use_container_width=True)
            if reg.get("info_obj_rows"):
                st.table(reg["info_obj_rows"])

    st.markdown('<div class="word-page"><div class="word-sec-title">8. CONSIDERAÇÕES FINAIS (Folha Individual Final)</div>', unsafe_allow_html=True)
    st.write(st.session_state.get("texto_conc_final", ""))
    if st.session_state.get("confirmados_final"):
        st.table(list(({"Equipamento": x["equip_plan"], "Ponto Inspecionado": x["ponto_plan"], "TMed (°C)": x["t_med"], "TRef (°C)": x["t_ref"], "ΔT (°C)": x["delta"], "Classificação": x["status"]} for x in st.session_state["confirmados_final"])))
    st.markdown(f"<p style='white-space:pre-line; font-weight:700; font-size:0.92rem;'>{m['dados_th']}</p></div>", unsafe_allow_html=True)
    if st.session_state.get("foto_th_bytes"):
        st.image(st.session_state["foto_th_bytes"], caption="Foto do Termohigrômetro (incluída ao final do Word)", width=260)

with aba4:
    st.subheader("Pacote de Campo — Somente Pontos Quentes (Pronto para Celular & Impressão)")
    confs_campo = st.session_state.get("confirmados_final", list())
    if not confs_campo:
        st.info("Nenhum ponto quente confirmado ainda. Confirme os pontos na Aba 2 para gerar as fichas de campo.")
    else:
        st.write(f"**{len(confs_campo)} equipamento(s) com anomalia térmica** prontos para enviar no WhatsApp da equipe ou imprimir:")
        zip_buf = io.BytesIO()
        fichas_geradas = list()
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for idx_c, item_c in enumerate(confs_campo):
                if item_c.get("img_bytes"):
                    png_ficha = gerar_ficha_campo_png(item_c, st.session_state["meta"])
                    nome_limpo_c = re.sub(r'[^\w\-]', '_', item_c["equip_plan"])
                    nome_png = f"{idx_c + 1:02d}_{nome_limpo_c}_{item_c['status']}.png"
                    zf.writestr(nome_png, png_ficha)
                    fichas_geradas.append((nome_png, png_ficha, item_c))

        st.download_button(
            "📦 Baixar Todas as Imagens de Campo (.ZIP para Celular)",
            data=zip_buf.getvalue(),
            file_name=f"Campo_Pontos_Quentes_{st.session_state['meta']['projeto'].replace(' ', '_')}.zip",
            mime="application/zip",
            type="primary",
            use_container_width=True
        )

        for nome_png, png_bytes, it_c in fichas_geradas:
            with st.container(border=True):
                c_f1, c_f2 = st.columns(list((1.6, 1)))
                c_f1.image(png_bytes, use_container_width=True)
                c_f2.markdown(f"**Ativo:** `{it_c['equip_plan']}`  \n**Ponto:** `{it_c['ponto_plan']}`  \n**Severidade:** **{it_c['status']}**  \n**TMed:** `{it_c['t_med']:.1f}°C` | **ΔT:** `{it_c['delta']:.1f}°C`")
                c_f2.download_button(f"📲 Baixar Imagem ({nome_png})", data=png_bytes, file_name=nome_png, mime="image/png", key=f"dl_f_{nome_png}", use_container_width=True)
