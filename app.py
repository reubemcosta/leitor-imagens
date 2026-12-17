import io
import os
import re
import glob
import json
import base64
from datetime import date, datetime
from copy import deepcopy
import numpy as np
import matplotlib.cm as cm
import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor, Mm
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from PIL import Image, ImageDraw

MESES = list(("", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"))
def fmt_extenso(d): return f"{d.day:02d} de {MESES[d.month]}, {d.year}"
def fmt_barra(d): return d.strftime("%d/%m/%Y")

ARQ_BASE_ATIVOS = "base_pontos_subestacao.json"

BASE_ATIVOS_PADRAO = {
    "RMT": list(("POLO A", "POLO B", "POLO C", "BUCHA ENTRADA", "BUCHA SAÍDA", "TANQUE PRINCIPAL")),
    "Chave Seccionadora": list(("FACA / MANDÍBULA - FASE A", "FACA / MANDÍBULA - FASE B", "FACA / MANDÍBULA - FASE C", "TERMINAL ENTRADA", "TERMINAL SAÍDA", "ARTICULAÇÃO")),
    "Disjuntor": list(("BUCHA SUPERIOR - FASE A", "BUCHA SUPERIOR - FASE B", "BUCHA SUPERIOR - FASE C", "CONECTOR INFERIOR", "CÂMARA DE EXTINÇÃO")),
    "TC (Transformador de Corrente)": list(("TERMINAL PRIMÁRIO P1 - FASE A", "TERMINAL PRIMÁRIO P1 - FASE B", "TERMINAL PRIMÁRIO P1 - FASE C", "TERMINAL P2", "ISOLADOR SUPERIOR")),
    "TP (Transformador de Potencial)": list(("CONECTOR AT - FASE A", "CONECTOR AT - FASE B", "CONECTOR AT - FASE C", "TOPO DA BUCHA", "TANQUE / BASE")),
    "Transformador": list(("BUCHA AT H1", "BUCHA AT H2", "BUCHA AT H3", "BUCHA BT X1/X2/X3", "COMUTADOR (OLTC)", "RADIADORES")),
    "Barramento / Conexões": list(("GRAMPO DE CONEXÃO - FASE A", "GRAMPO DE CONEXÃO - FASE B", "GRAMPO DE CONEXÃO - FASE C", "ISOLADOR DE PEDESTAL"))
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
def processar_editor_termografico(img_bytes, paleta_nome, t_min_esc, t_max_esc, pontos_cfg, box_cfg):
    im_orig = Image.open(io.BytesIO(img_bytes)).convert("RGB")
    arr_orig = np.array(im_orig, dtype=float)
    lum = (0.299 * arr_orig[:, :, 0] + 0.587 * arr_orig[:, :, 1] + 0.114 * arr_orig[:, :, 2]) / 255.0
    matriz_temp = t_min_esc + lum * (t_max_esc - t_min_esc)

    mapa_cores = {
        "Ironbow (Ferro - FLIR/Guide)": "inferno",
        "Rainbow (Arco-íris - Fluke)": "jet",
        "White Hot (Branco Quente)": "gray",
        "Hot Metal (Lava)": "hot"
    }
    if paleta_nome == "Original da Câmera":
        im_edit = im_orig.copy()
    else:
        cmap = cm.get_cmap(mapa_cores.get(paleta_nome, "inferno"))
        rgba = (cmap(lum) * 255).astype(np.uint8)
        im_edit = Image.fromarray(rgba[:, :, :3])

    h, w = lum.shape
    largura_barra = 68
    canvas = Image.new("RGB", (w + largura_barra, h), (15, 23, 42))
    canvas.paste(im_edit, (0, 0))
    draw = ImageDraw.Draw(canvas)

    grad = np.linspace(1.0, 0.0, max(10, h - 40)).reshape(-1, 1)
    cmap_bar = cm.get_cmap(mapa_cores.get(paleta_nome, "inferno"))
    bar_rgb = (cmap_bar(np.repeat(grad, 18, axis=1))[:, :, :3] * 255).astype(np.uint8)
    canvas.paste(Image.fromarray(bar_rgb), (w + 10, 20))
    draw.text((w + 8, 4), f"{t_max_esc:.1f}°", fill="#FFFFFF")
    draw.text((w + 8, h - 16), f"{t_min_esc:.1f}°", fill="#FFFFFF")

    leituras_finais = list()
    if box_cfg and box_cfg.get("ativa"):
        bx1 = int(min(box_cfg["x1"], box_cfg["x2"]) * w)
        bx2 = int(max(box_cfg["x1"], box_cfg["x2"]) * w)
        by1 = int(min(box_cfg["y1"], box_cfg["y2"]) * h)
        by2 = int(max(box_cfg["y1"], box_cfg["y2"]) * h)
        if bx2 > bx1 + 4 and by2 > by1 + 4:
            sub_t = matriz_temp[by1:by2, bx1:bx2]
            t_bx_max = round(float(np.max(sub_t)), 1)
            t_bx_avg = round(float(np.mean(sub_t)), 1)
            idx_max = np.unravel_index(np.argmax(sub_t), sub_t.shape)
            hx, hy = bx1 + int(idx_max[1]), by1 + int(idx_max[0])
            draw.rectangle((bx1, by1, bx2, by2), outline="#00E5FF", width=2)
            draw.polygon([(hx, hy - 7), (hx - 6, hy + 5), (hx + 6, hy + 5)], fill="#FF2A2A", outline="#FFFFFF")
            draw.text((bx1 + 4, max(2, by1 - 14)), f"Bx1 Max:{t_bx_max:.1f}°C Med:{t_bx_avg:.1f}°C", fill="#00E5FF")
            leituras_finais.append(("Bx1 (Max)", t_bx_max))

    cores_pts = list(("#00FF00", "#FFFF00", "#FF3B3B"))
    for idx, pt in enumerate(pontos_cfg):
        px = int(pt["x"] * w)
        py = int(pt["y"] * h)
        x_a, x_b = max(0, px - 3), min(w, px + 4)
        y_a, y_b = max(0, py - 3), min(h, py + 4)
        t_pixel = round(float(np.mean(matriz_temp[y_a:y_b, x_a:x_b])), 1)
        t_usar = pt["temp_manual"] if pt.get("usar_manual") else t_pixel
        cor = cores_pts[idx % len(cores_pts)]
        r = max(9, int(min(w, h) * 0.022))
        draw.ellipse((px - r, py - r, px + r, py + r), outline=cor, width=3)
        draw.line((px - r - 6, py, px + r + 6, py), fill=cor, width=2)
        draw.line((px, py - r - 6, px, py + r + 6), fill=cor, width=2)
        draw.text((px + r + 6, py - r), f"{pt['cod']}: {t_usar:.1f}°C", fill=cor)
        leituras_finais.append((pt["cod"], t_usar))

    out = io.BytesIO()
    canvas.save(out, format="PNG")
    return out.getvalue(), leituras_finais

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
    opacity: 0.06;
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

USUARIOS_OM = {
    "reubem": {"senha": "voltalia2026", "nome": "Reu Bem Costa", "funcao": "Técnico de O&M"},
    "pedro": {"senha": "pedro2026", "nome": "Pedro Lopes", "funcao": "Técnico Referencia"},
    "vantuil": {"senha": "vantuil2026", "nome": "Vantuil Martins", "funcao": "Coordenador de O&M"},
    "equipe": {"senha": "om2026", "nome": "Inspetor O&M", "funcao": "Técnico de O&M"}
}

if "voltalia_user" not in st.session_state:
    st.session_state["voltalia_user"] = None

if not st.session_state["voltalia_user"]:
    c_l1, c_l2, c_l3 = st.columns(list((1, 1.2, 1)))
    with c_l2:
        with st.container(border=True):
            st.subheader("Acesso Restrito — Equipe O&M")
            u_login = st.text_input("Usuário:", placeholder="Ex: reubem").strip().lower()
            s_login = st.text_input("Senha:", type="password")
            if st.button("Entrar no Portal", type="primary", use_container_width=True):
                if u_login in USUARIOS_OM and s_login == USUARIOS_OM[u_login]["senha"]:
                    st.session_state["voltalia_user"] = USUARIOS_OM[u_login]
                    st.rerun()
                else:
                    st.error("Usuário ou senha incorretos.")
    st.stop()
usuario_atual = st.session_state["voltalia_user"]
base_ativos = carregar_base_ativos()

aba1, aba_fotos, aba2, aba3, aba4 = st.tabs([
    "📝 1. Dados & Relatório Termovisor (.docx)",
    "📸 2. Editor Termográfico (FLIR/Guide/Fluke)",
    "✅ 3. Confirmar Pontos & Auditoria",
    "👁️ 4. Pré-visualização Tempo Real & Download",
    "🧠 5. Base de Ativos"
])

with aba1:
    st.subheader("Capa e Aprovação")
    c_cap1, c_cap2 = st.columns(2)
    op_proj = c_cap1.selectbox("Projeto (Capa)", list(("Subestação Carcará", "Subestação Amazonas", "Bay de Mossoró II", "Outro (digitar abaixo)")))
    projeto = c_cap1.text_input("Digite o Projeto", value="") if op_proj == "Outro (digitar abaixo)" else op_proj
    dt_capa_obj = c_cap2.date_input("Data (Capa)", value=date.today(), format="DD/MM/YYYY")
    data_capa = fmt_extenso(dt_capa_obj)

    c1, c2, c3 = st.columns(list((2, 2, 1.3)))
    elab_nome = c1.text_input("Elaborado por (Nome)", value=usuario_atual["nome"])
    val_nome = c1.text_input("Validado por (Nome)", value="Pedro Lopes")
    aprov_nome = c1.text_input("Aprovado por (Nome)", value="Vantuil Martins")
    elab_func = c2.text_input("Elaborado por (Função)", value=usuario_atual["funcao"])
    val_func = c2.text_input("Validado por (Função)", value="Técnico Referencia")
    aprov_func = c2.text_input("Aprovado por (Função)", value="Coordenador de O&M")
    elab_data = fmt_barra(c3.date_input("Data (Elaborado)", value=dt_capa_obj, format="DD/MM/YYYY"))
    val_data = fmt_barra(c3.date_input("Data (Validado)", value=dt_capa_obj, format="DD/MM/YYYY"))
    aprov_data = fmt_barra(c3.date_input("Data (Aprovado)", value=dt_capa_obj, format="DD/MM/YYYY"))

    st.subheader("Dados da Inspeção (Tópicos 3 a 6)")
    c_eq1, c_eq2, c_eq3 = st.columns(3)
    marca_term = c_eq1.selectbox("3. Fabricante do Termovisor", list(("Guide", "FLIR", "FLUKE", "Outro")))
    modelo_term = c_eq2.text_input("Modelo do Termovisor", value="H6")
    geracao = c_eq3.text_input("5. Geração Ativa", value="88 MW Geral")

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
    arquivo_termovisor = c_th2.file_uploader("Opção A: Relatório bruto (.docx) que sai pronto do Termovisor", type=list(("docx",)))

    st.session_state["meta"] = {
        "projeto": projeto, "data_capa": data_capa, "equip": f"Fabricante: {marca_term}\nModelo: {modelo_term}",
        "local": local_insp, "geracao": geracao, "descricao": descricao, "uma_por_folha": uma_por_folha,
        "t_ref": t_ref, "dados_th": dados_th,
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
                    if len(cels) >= 2 and re.match(r'^P\d+$', cels[0], re.I):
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
            "id": f"docx_{idx}", "origem": "docx", "nome_arq": nome_arq, "temps": temps, "ponto_max": ponto_max,
            "t_med": t_max, "t_ref": temp_ref, "delta": delta, "status": status,
            "cor": cor, "img_bytes": img_bytes, "xml_grupo": gr
        })
    return bytes_docx, registros

if analisar_btn:
    if not arquivo_termovisor:
        aba1.error("Por favor, envie o arquivo .docx do termovisor antes de clicar neste botão.")
    else:
        with st.spinner("Lendo fotos e calculando temperaturas do .docx..."):
            raw_bytes, regs_docx = extrair_blocos_termovisor(arquivo_termovisor.getvalue(), t_ref)
            st.session_state["raw_termovisor"] = raw_bytes
            anteriores_fotos = list((r for r in st.session_state.get("registros", list()) if r.get("origem") == "foto_direta"))
            st.session_state["registros"] = regs_docx + anteriores_fotos
            aba1.success(f"Leitura concluída! {len(regs_docx)} imagens extraídas do .docx.")
with aba_fotos:
    st.subheader("Editor Termográfico Integrado (FLIR • Guide • Fluke)")
    st.write("Suba fotos térmicas da planta, aplique paletas térmicas, calibre a escala e posicione pontos (`P1`, `P2`, `P3`) ou área de inspeção (`Bx1`) em tempo real:")

    c_fab1, c_fab2, c_fab3 = st.columns(3)
    fab_foto = c_fab1.selectbox("Termovisor da Foto:", list(("Guide (H6 / MobIR)", "FLIR (Exx / T-Series)", "Fluke (TiS / Ti480)")))
    paleta_sel = c_fab2.selectbox("Paleta Térmica:", list(("Original da Câmera", "Ironbow (Ferro - FLIR/Guide)", "Rainbow (Arco-íris - Fluke)", "White Hot (Branco Quente)", "Hot Metal (Lava)")))
    novas_fotos = c_fab3.file_uploader("Carregar Fotos Térmicas (.jpg / .png):", type=list(("jpg", "jpeg", "png")), accept_multiple_files=True, key="up_editor")

    if novas_fotos:
        for f_idx, f_up in enumerate(novas_fotos):
            with st.container(border=True):
                c_ed_esq, c_ed_dir = st.columns(list((1.25, 1)))
                b_orig = f_up.getvalue()

                with c_ed_esq:
                    st.markdown(f"### Editando: `{f_up.name}` ({fab_foto.split()[0]})")
                    ce1, ce2 = st.columns(2)
                    eq_foto = ce1.selectbox("Ativo da Subestação:", list(base_ativos.keys()), key=f"ed_eq_{f_idx}")
                    pts_sug = base_ativos.get(eq_foto, list(("POLO B",)))
                    pt_nome_foto = ce2.selectbox("Componente Principal:", pts_sug, key=f"ed_pt_{f_idx}")

                    sc1, sc2 = st.columns(2)
                    t_min_bar = sc1.number_input("Escala Mín. da Foto (°C):", value=float(t_ref), step=0.5, key=f"sc_min_{f_idx}")
                    t_max_bar = sc2.number_input("Escala Máx. da Foto (°C):", value=float(t_ref + 40.0), step=0.5, key=f"sc_max_{f_idx}")

                    usar_box = st.checkbox("Ativar Caixa de Área Térmica (Bx1 - detecta ponto mais quente na área)", value=True, key=f"bx_on_{f_idx}")
                    box_cfg = {"ativa": False}
                    if usar_box:
                        bx_c1, bx_c2, bx_c3, bx_c4 = st.columns(4)
                        box_cfg = {
                            "ativa": True,
                            "x1": bx_c1.slider("Bx X1%", 0, 100, 25, key=f"bx1_{f_idx}") / 100.0,
                            "y1": bx_c2.slider("Bx Y1%", 0, 100, 20, key=f"by1_{f_idx}") / 100.0,
                            "x2": bx_c3.slider("Bx X2%", 0, 100, 75, key=f"bx2_{f_idx}") / 100.0,
                            "y2": bx_c4.slider("Bx Y2%", 0, 100, 75, key=f"by2_{f_idx}") / 100.0
                        }

                    pontos_cfg = list()
                    for p_i in range(3):
                        with st.expander(f"Configurar Ponto P{p_i + 1}", expanded=(p_i < 2)):
                            pc1, pc2, pc3, pc4 = st.columns(list((1, 1, 1.1, 1.2)))
                            px_val = pc1.slider("X%", 0, 100, 35 + p_i * 15, key=f"px_{f_idx}_{p_i}") / 100.0
                            py_val = pc2.slider("Y%", 0, 100, 45, key=f"py_{f_idx}_{p_i}") / 100.0
                            man_on = pc3.checkbox("Digitar °C", value=False, key=f"mn_{f_idx}_{p_i}")
                            man_t = pc4.number_input("Temp °C", value=float(t_ref + 10.0), step=0.1, key=f"mt_{f_idx}_{p_i}", disabled=(not man_on))
                            pontos_cfg.append({"cod": f"P{p_i + 1}", "x": px_val, "y": py_val, "usar_manual": man_on, "temp_manual": man_t})

                img_editada_bytes, leituras = processar_editor_termografico(b_orig, paleta_sel, t_min_bar, t_max_bar, pontos_cfg, box_cfg)
                p_max_cod, t_max_f = max(leituras, key=lambda x: x[1]) if leituras else ("P1", t_ref)
                delta_f, status_f, cor_f = classificar_temperatura(t_max_f, t_ref)

                with c_ed_dir:
                    st.image(img_editada_bytes, caption=f"Termograma Editado — Máx: {t_max_f:.1f}°C ({p_max_cod}) | ΔT: {delta_f:.1f}°C", use_container_width=True)
                    st.info(f"**Diagnóstico:** {status_f} | **TMed:** {t_max_f:.1f}°C | **ΔT:** {delta_f:.1f}°C")
                    if st.button(f"➕ Incluir '{f_up.name}' Editada no Relatório", key=f"add_ed_{f_idx}", type="primary", use_container_width=True):
                        reg_novo = {
                            "id": f"ed_{f_up.name}_{f_idx}",
                            "origem": "foto_direta",
                            "nome_arq": f_up.name,
                            "temps": leituras,
                            "ponto_max": p_max_cod,
                            "t_med": t_max_f,
                            "t_ref": t_ref,
                            "delta": delta_f,
                            "status": status_f,
                            "cor": cor_f,
                            "img_bytes": img_editada_bytes,
                            "xml_grupo": list(),
                            "eq_sugerido": eq_foto,
                            "pt_sugerido": f"{p_max_cod} - {pt_nome_foto}"
                        }
                        lista_atual = list((r for r in st.session_state.get("registros", list()) if r["id"] != reg_novo["id"]))
                        lista_atual.append(reg_novo)
                        st.session_state["registros"] = lista_atual
                        st.success(f"Imagem editada '{f_up.name}' enviada para o relatório em tempo real!")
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
                if not itens_gr and reg.get("img_bytes"):
                    cur = ins_foto_pura(doc_final, cur, reg["img_bytes"], altura_mm=66, colar_proximo=True)
                    leit_txt = " | ".join(list((f"{pt}: {vl:.1f}°C" for pt, vl in reg["temps"])))
                    cur = ins_p(doc_final, cur, f"Arquivo: {reg['nome_arq']} | {leit_txt} | TRef: {reg['t_ref']:.1f}°C | ΔT: {reg['delta']:.1f}°C ({reg['status']})", negrito=True, colar_proximo=False)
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
        st.info("Envie o .docx na Aba 1 ou edite fotos na Aba 2 primeiro.")
    else:
        suspeitos = list((r for r in regs if r["status"] != "Aprovado"))
        st.subheader(f"Análise Térmica: {len(suspeitos)} ponto(s) acima do limite de {len(regs)} imagem(ns)")
        confirmados_lista = list()
        lista_nomes_ativos = list(base_ativos.keys())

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
                c_e1, c_e2, c_e3 = c_dados.columns(list((1.2, 1.3, 1.2)))
                idx_eq_def = lista_nomes_ativos.index(r["eq_sugerido"]) if r.get("eq_sugerido") in lista_nomes_ativos else 0
                eq_sel = c_e1.selectbox("Ativo", lista_nomes_ativos, index=idx_eq_def, key=f"eqs_{r['id']}")
                pts_do_ativo = base_ativos.get(eq_sel, list(("POLO B",)))
                pt_sel = c_e2.selectbox("Ponto Sugerido", pts_do_ativo + list(("Outro (digitar)",)), key=f"pts_{r['id']}")
                val_pt_def = r.get("pt_sugerido") if r.get("pt_sugerido") else ("" if pt_sel == "Outro (digitar)" else f"{r['ponto_max']} - {pt_sel}")
                pt_final = c_e3.text_input("Ponto na Planilha", value=val_pt_def, key=f"pt_{r['id']}")

                if incluir:
                    confirmados_lista.append({**r, "t_med": t_med_edit, "delta": delta_ed, "status": status_ed, "cor": cor_ed, "equip_plan": eq_sel, "ponto_plan": pt_final or pt_sel})

        with st.expander("➕ Ver também fotos aprovadas (ΔT < 15°C) caso queira incluir alguma manualmente"):
            for r in regs:
                if r["status"] == "Aprovado":
                    c_a1, c_a2 = st.columns(list((1, 3)))
                    if r["img_bytes"]:
                        c_a1.image(r["img_bytes"], width=140)
                    if c_a2.checkbox(f"Incluir {r['nome_arq']} (TMed: {r['t_med']:.1f}°C | ΔT: {r['delta']:.1f}°C)", value=False, key=f"chk_ok_{r['id']}"):
                        confirmados_lista.append({**r, "equip_plan": "RMT", "ponto_plan": f"{r['ponto_max']} - POLO B"})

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
