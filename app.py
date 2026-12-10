import io
import re
from datetime import date
from copy import deepcopy
import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor, Mm
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from PIL import Image

MESES = ["", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
def fmt_extenso(d): return f"{d.day:02d} de {MESES[d.month]}, {d.year}"
def fmt_barra(d): return d.strftime("%d/%m/%Y")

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

st.set_page_config(page_title="Gerador de Relatório Termográfico", page_icon="🌡️", layout="wide")
st.title("🌡️ Gerador de Relatório Termográfico — O&M")

aba1, aba2, aba3 = st.tabs(["📝 1. Dados e Uploads", "✅ 2. Confirmar Pontos Quentes", "👁️ 3. Pré-visualização e Download"])

with aba1:
    st.subheader("Capa e Aprovação")
    c_cap1, c_cap2 = st.columns(2)
    op_proj = c_cap1.selectbox("Projeto (Capa)", ["Subestação Carcará", "Subestação Amazonas", "Bay de Mossoró II", "Outro (digitar abaixo)"])
    projeto = c_cap1.text_input("Digite o Projeto", value="") if op_proj == "Outro (digitar abaixo)" else op_proj
    dt_capa_obj = c_cap2.date_input("Data (Capa)", value=date.today(), format="DD/MM/YYYY")
    data_capa = fmt_extenso(dt_capa_obj)

    c1, c2, c3 = st.columns([2, 2, 1.3])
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
    c_eq1, c_eq2, c_eq3 = st.columns(3)
    marca_term = c_eq1.selectbox("3. Fabricante do Termovisor", ["Guide", "FLIR", "FLUKE", "Outro"])
    modelo_term = c_eq2.text_input("Modelo do Termovisor", value="H6")
    geracao = c_eq3.text_input("5. Geração Ativa", value="88 MW Geral")

    c_loc1, c_loc2 = st.columns([2, 1])
    locais_lista = [
        "RMT DE MARAL", "RMT DE VILA PARÁ", "RMT DE VAMCRUZ",
        "PATIO DE AMAZONAS", "PATIO DE CARCARÁ", "PATIO DE FILGUEIRAS",
        "RMT DE VILA ACRE", "BAY DE MOSSORÓ II", "Outro (digitar abaixo)"
    ]
    op_local = c_loc1.selectbox("4. Local da Inspeção", locais_lista)
    local_insp = c_loc1.text_input("Digite o Local", value="") if op_local == "Outro (digitar abaixo)" else op_local
    uma_por_folha = c_loc2.checkbox("1 foto + tabela por folha", value=True)

    descricao = st.text_area(
        "6. Descrição da Atividade",
        value=f"Inspeção termográfica realizada no dia {fmt_barra(dt_capa_obj)}, na {projeto} – {local_insp}, conforme Instrução Operacional O&M-OPI-018-01-BR-BR."
    )

    st.subheader("Termohigrômetro e Arquivos")
    c_th1, c_th2 = st.columns(2)
    t_ref = c_th1.number_input("Temperatura Ambiente / Referência TRef (°C)", value=24.5, step=0.1, format="%.1f")
    dados_th = c_th1.text_area("Dados do Termohigrômetro (Considerações Finais)", value="TERMOHIGROMETRO\nCAL: 08/01/2026\nVAL: 08/01/2027\nCOD: TH 4 04\nCERT: LT-037.26", height=115)
    foto_th = c_th2.file_uploader("Foto do Termohigrômetro (.jpg / .png)", type=["jpg", "jpeg", "png"])
    arquivo_termovisor = c_th2.file_uploader("Relatório bruto (.docx) que sai do Termovisor", type=["docx"])

    analisar_btn = st.button("🔍 1. Ler Termovisor e Conferir Pontos", type="primary", use_container_width=True)

def extrair_blocos_termovisor(bytes_docx, temp_ref):
    doc_bruto = Document(io.BytesIO(bytes_docx))
    elementos = []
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

    grupos, atual = [], []
    for tp, el in elementos:
        txt_el = "".join(t.text for t in el.iter(qn('w:t')) if t.text)
        if tp == "tbl" and "Tabela de informações do arquivo" in txt_el and atual:
            grupos.append(atual)
            atual = []
        atual.append((tp, el))
    if atual:
        grupos.append(atual)

    registros = []
    for idx, gr in enumerate(grupos):
        nome_arq = f"Registro_{idx+1}"
        temps = []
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
                    cels = ["".join(t.text for t in c.iter(qn('w:t')) if t.text).strip() for c in ln.findall(qn('w:tc'))]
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
            "id": idx, "nome_arq": nome_arq, "temps": temps, "ponto_max": ponto_max,
            "t_med": t_max, "t_ref": temp_ref, "delta": delta, "status": status,
            "cor": cor, "img_bytes": img_bytes, "xml_grupo": gr
        })
    return bytes_docx, registros

if analisar_btn:
    if not arquivo_termovisor:
        aba1.error("Por favor, envie o arquivo .docx do termovisor antes de continuar.")
    else:
        with st.spinner("Lendo fotos e calculando temperaturas..."):
            raw_bytes, regs = extrair_blocos_termovisor(arquivo_termovisor.getvalue(), t_ref)
            st.session_state["raw_termovisor"] = raw_bytes
            st.session_state["registros"] = regs
            st.session_state["foto_th_bytes"] = foto_th.getvalue() if foto_th else None
            st.session_state["meta"] = {
                "projeto": projeto, "data_capa": data_capa, "equip": f"Fabricante: {marca_term}\nModelo: {modelo_term}",
                "local": local_insp, "geracao": geracao, "descricao": descricao, "uma_por_folha": uma_por_folha,
                "t_ref": t_ref, "dados_th": dados_th,
                "aprov": [["Elaborado por", elab_nome, elab_func, elab_data], ["Validado por", val_nome, val_func, val_data], ["Aprovado por", aprov_nome, aprov_func, aprov_data]]
            }
            aba1.success(f"Leitura concluída! {len(regs)} imagens analisadas. Clique na aba '✅ 2. Confirmar Pontos Quentes' acima.")

def reg_img(blob, doc):
    try:
        r = doc.add_paragraph().add_run()
        sh = r.add_picture(io.BytesIO(blob))
        rid = sh._inline.graphic.graphicData.pic.blipFill.blip.embed
        r._r.getparent().getparent().remove(r._r.getparent())
        return rid
    except Exception:
        buf = io.BytesIO()
        Image.open(io.BytesIO(blob)).save(buf, format="PNG")
        buf.seek(0)
        r = doc.add_paragraph().add_run()
        sh = r.add_picture(buf)
        rid = sh._inline.graphic.graphicData.pic.blipFill.blip.embed
        r._r.getparent().getparent().remove(r._r.getparent())
        return rid

def transferir_imgs(el_xml, orig, dest):
    mapa = {}
    for el in el_xml.iter():
        for attr in (qn('r:embed'), qn('r:id')):
            oid = el.get(attr)
            if oid and oid in orig.part.related_parts:
                part = orig.part.related_parts[oid]
                if 'image' in getattr(part, 'content_type', ''):
                    if oid not in mapa:
                        mapa[oid] = reg_img(part.blob, dest)
                    el.set(attr, mapa[oid])

def ins_p(doc, el_xml, txt="", quebra=False, negrito=False):
    p = doc.add_paragraph()
    p._p.getparent().remove(p._p)
    el_xml.addnext(p._p)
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

def gerar_word_final(confirmados, texto_conc_final):
    m = st.session_state["meta"]
    doc_bruto = Document(io.BytesIO(st.session_state["raw_termovisor"]))
    doc_final = Document("Relatório padrão.docx")

    for p_el in doc_final.element.body.iter(qn('w:p')):
        runs = list(p_el.findall(qn('w:r')))
        if not runs:
            continue
        txt = "".join(t.text for r in runs for t in r.findall(qn('w:t')) if t.text)
        for ant, nov in [("local da termografia", m["projeto"]), ("00 de Mes, Ano", m["data_capa"])]:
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
                for idx_r, chave in enumerate(["elaborado por", "validado por", "aprovado por"]):
                    if chave in rot:
                        for c_i in range(1, 4):
                            p = ln.cells[c_i].paragraphs[0]
                            al = p.alignment
                            p.clear()
                            p.alignment = al
                            r = p.add_run(m["aprov"][idx_r][c_i])
                            r.font.size = Pt(10)
                            r.font.color.rgb = RGBColor(30, 41, 59)

    todos_p = list(doc_final.paragraphs) + [p for tb in doc_final.tables for ln in tb.rows for cl in ln.cells for p in cl.paragraphs]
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
            for idx, reg in enumerate(st.session_state["registros"]):
                if idx > 0 and m["uma_por_folha"]:
                    cur = ins_p(doc_final, cur, quebra=True)
                for _, el in reg["xml_grupo"]:
                    cp = deepcopy(el)
                    transferir_imgs(cp, doc_bruto, doc_final)
                    cur.addnext(cp)
                    cur = ins_p(doc_final, cp, "")
        elif "CONSIDERA" in tit and "FINAIS" in tit:
            cur = ins_p(doc_final, p._p, texto_conc_final)
            if confirmados:
                cur = ins_p(doc_final, cur, "")
                tb_res = doc_final.add_table(rows=1, cols=6)
                tb_res.style = "Table Grid"
                cab = ["Equipamento", "Ponto Inspecionado", "TMed (°C)", "TRef / TAmb (°C)", "ΔT (°C)", "Classificação"]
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
                    vals = [item["equip_plan"], item["ponto_plan"], f"{item['t_med']:.1f}".replace('.', ','), f"{item['t_ref']:.1f}".replace('.', ','), f"{item['delta']:.1f}".replace('.', ','), item["status"]]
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
    if "registros" not in st.session_state:
        st.info("Envie o relatório do termovisor na aba '📝 1. Dados e Uploads' primeiro.")
    else:
        regs = st.session_state["registros"]
        suspeitos = [r for r in regs if r["status"] != "Aprovado"]
        st.subheader(f"Análise Térmica: {len(suspeitos)} ponto(s) acima do limite encontrados de {len(regs)} fotos")
        st.write("Confira cada foto abaixo. Marque apenas os pontos que realmente apresentam anomalia na estrutura:")

        confirmados_lista = []
        for r in regs:
            if r["status"] == "Aprovado":
                continue
            with st.container(border=True):
                c_img, c_dados = st.columns([1, 2])
                if r["img_bytes"]:
                    c_img.image(r["img_bytes"], caption=r["nome_arq"], use_container_width=True)
                temps_str = " | ".join([f"{p}: {v:.1f}°C" for p, v in r["temps"]])
                c_dados.markdown(f"**Arquivo:** `{r['nome_arq']}`  \n**Leituras:** {temps_str}  \n**Maior Temp ($T_{{Med}}$):** `{r['t_med']:.1f}°C` ({r['ponto_max']}) | **$\Delta T$:** `{r['delta']:.1f}°C` | **Classificação:** **{r['status']}**")
                incluir = c_dados.checkbox(f"✅ Confirmar ponto quente em {r['nome_arq']}", value=True, key=f"chk_{r['id']}")
                c_e1, c_e2 = c_dados.columns(2)
                eq_p = c_e1.text_input("Equipamento (na planilha)", value="RMT", key=f"eq_{r['id']}")
                pt_p = c_e2.text_input("Ponto Inspecionado (ex: POLO B)", value=f"{r['ponto_max']} - POLO B", key=f"pt_{r['id']}")
                if incluir:
                    confirmados_lista.append({**r, "equip_plan": eq_p, "ponto_plan": pt_p})

        with st.expander("➕ Ver também fotos aprovadas (ΔT < 15°C) caso queira incluir alguma manualmente"):
            for r in regs:
                if r["status"] == "Aprovado":
                    c_a1, c_a2 = st.columns([1, 3])
                    if r["img_bytes"]:
                        c_a1.image(r["img_bytes"], width=140)
                    inc_manual = c_a2.checkbox(f"Incluir {r['nome_arq']} (TMed: {r['t_med']:.1f}°C | ΔT: {r['delta']:.1f}°C)", value=False, key=f"chk_ok_{r['id']}")
                    if inc_manual:
                        confirmados_lista.append({**r, "equip_plan": "RMT", "ponto_plan": f"{r['ponto_max']} - POLO B"})

        st.subheader("Texto das Considerações Finais (Tópico 8)")
        if confirmados_lista:
            nomes_estruturas = ", ".join([c["nome_arq"] for c in confirmados_lista])
            texto_sugerido = f"A inspeção termográfica realizada detectou sobretemperatura (pontos quentes) caracterizando anomalia térmica nas conexões/componentes localizados nas estruturas: {nomes_estruturas}. Recomenda-se intervenção corretiva para reavaliação de torque e integridade dos conectores."
        else:
            texto_sugerido = "A inspeção termográfica foi concluída dentro dos parâmetros normais de operação, não sendo identificadas anomalias térmicas (ΔT < 15°C) nos componentes avaliados."

        texto_conc_editado = st.text_area("Revise ou edite o texto final antes de gerar o Word:", value=texto_sugerido, height=100)

        if st.button("🚀 2. Confirmar e Gerar Relatório Word (.docx)", type="primary", use_container_width=True):
            with st.spinner("Gerando relatório final com planilha e termohigrômetro..."):
                docx_bytes = gerar_word_final(confirmados_lista, texto_conc_editado)
                st.session_state["docx_final"] = docx_bytes
                st.session_state["confirmados_final"] = confirmados_lista
                st.session_state["texto_conc_final"] = texto_conc_editado
                st.success("Relatório gerado com sucesso! Vá na aba '👁️ 3. Pré-visualização e Download' ou baixe abaixo.")

        if "docx_final" in st.session_state:
            st.download_button("📥 Baixar Relatório Final (.docx)", data=st.session_state["docx_final"], file_name=f"Relatorio_{st.session_state['meta']['projeto'].replace(' ', '_')}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)

def reg_img(blob, doc):
    try:
        r = doc.add_paragraph().add_run()
        sh = r.add_picture(io.BytesIO(blob))
        rid = sh._inline.graphic.graphicData.pic.blipFill.blip.embed
        r._r.getparent().getparent().remove(r._r.getparent())
        return rid
    except Exception:
        buf = io.BytesIO()
        Image.open(io.BytesIO(blob)).save(buf, format="PNG")
        buf.seek(0)
        r = doc.add_paragraph().add_run()
        sh = r.add_picture(buf)
        rid = sh._inline.graphic.graphicData.pic.blipFill.blip.embed
        r._r.getparent().getparent().remove(r._r.getparent())
        return rid

def ajustar_tamanho_imagem_e_tabela(el_xml, altura_max_emu=2592000):
    """Ajusta a foto para 72mm de altura (2592000 EMUs) e compacta as tabelas para caberem na mesma folha."""
    # Redimensiona proporcionalmente qualquer imagem dentro do bloco
    for ext_el in list(el_xml.iter(qn('wp:extent'))) + list(el_xml.iter(qn('a:ext'))):
        cx = ext_el.get('cx')
        cy = ext_el.get('cy')
        if cx and cy and int(cy) > 100000:
            w_orig, h_orig = int(cx), int(cy)
            if h_orig > altura_max_emu:
                escala = altura_max_emu / float(h_orig)
                ext_el.set('cx', str(int(w_orig * escala)))
                ext_el.set('cy', str(int(altura_max_emu)))

    # Se for tabela, ajusta largura total para 165mm e mantém todas as linhas juntas na mesma folha
    if el_xml.tag.endswith('tbl'):
        tblPr = el_xml.find(qn('w:tblPr'))
        if tblPr is not None:
            tblW = tblPr.find(qn('w:tblW'))
            if tblW is not None:
                tblW.set(qn('w:w'), '9350')
                tblW.set(qn('w:type'), 'dxa')
        linhas = el_xml.findall(qn('w:tr'))
        for idx_l, tr in enumerate(linhas):
            for p_cel in tr.iter(qn('w:p')):
                pPr = p_cel.find(qn('w:pPr'))
                if pPr is None:
                    pPr = OxmlElement('w:pPr')
                    p_cel.insert(0, pPr)
                sp = pPr.find(qn('w:spacing'))
                if sp is None:
                    sp = OxmlElement('w:spacing')
                    pPr.append(sp)
                sp.set(qn('w:before'), '20')
                sp.set(qn('w:after'), '20')
                if idx_l < len(linhas) - 1 and pPr.find(qn('w:keepNext')) is None:
                    pPr.append(OxmlElement('w:keepNext'))

def transferir_imgs(el_xml, orig, dest):
    mapa = {}
    for el in el_xml.iter():
        for attr in (qn('r:embed'), qn('r:id')):
            oid = el.get(attr)
            if oid and oid in orig.part.related_parts:
                part = orig.part.related_parts[oid]
                if 'image' in getattr(part, 'content_type', ''):
                    if oid not in mapa:
                        mapa[oid] = reg_img(part.blob, dest)
                    el.set(attr, mapa[oid])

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

def gerar_word_final(confirmados, texto_conc_final):
    m = st.session_state["meta"]
    doc_bruto = Document(io.BytesIO(st.session_state["raw_termovisor"]))
    doc_final = Document("Relatório padrão.docx")

    for p_el in doc_final.element.body.iter(qn('w:p')):
        runs = list(p_el.findall(qn('w:r')))
        if not runs:
            continue
        txt = "".join(t.text for r in runs for t in r.findall(qn('w:t')) if t.text)
        for ant, nov in [("local da termografia", m["projeto"]), ("00 de Mes, Ano", m["data_capa"])]:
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
                for idx_r, chave in enumerate(["elaborado por", "validado por", "aprovado por"]):
                    if chave in rot:
                        for c_i in range(1, 4):
                            p = ln.cells[c_i].paragraphs[0]
                            al = p.alignment
                            p.clear()
                            p.alignment = al
                            r = p.add_run(m["aprov"][idx_r][c_i])
                            r.font.size = Pt(10)
                            r.font.color.rgb = RGBColor(30, 41, 59)

    todos_p = list(doc_final.paragraphs) + [p for tb in doc_final.tables for ln in tb.rows for cl in ln.cells for p in cl.paragraphs]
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
            for idx, reg in enumerate(st.session_state["registros"]):
                if idx > 0 and m["uma_por_folha"]:
                    cur = ins_p(doc_final, cur, quebra=True)
                itens_gr = reg["xml_grupo"]
                for idx_el, (_, el) in enumerate(itens_gr):
                    cp = deepcopy(el)
                    transferir_imgs(cp, doc_bruto, doc_final)
                    ajustar_tamanho_imagem_e_tabela(cp, altura_max_emu=2592000)
                    cur.addnext(cp)
                    eh_ultimo = (idx_el == len(itens_gr) - 1)
                    cur = ins_p(doc_final, cp, "", colar_proximo=(not eh_ultimo))
        elif "CONSIDERA" in tit and "FINAIS" in tit:
            cur = ins_p(doc_final, p._p, texto_conc_final)
            if confirmados:
                cur = ins_p(doc_final, cur, "")
                tb_res = doc_final.add_table(rows=1, cols=6)
                tb_res.style = "Table Grid"
                cab = ["Equipamento", "Ponto Inspecionado", "TMed (°C)", "TRef / TAmb (°C)", "ΔT (°C)", "Classificação"]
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
                    vals = [item["equip_plan"], item["ponto_plan"], f"{item['t_med']:.1f}".replace('.', ','), f"{item['t_ref']:.1f}".replace('.', ','), f"{item['delta']:.1f}".replace('.', ','), item["status"]]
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
