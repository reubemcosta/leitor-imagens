import io
from datetime import date
from copy import deepcopy
import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

MESES = ["", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
def fmt_extenso(d): return f"{d.day:02d} de {MESES[d.month]}, {d.year}"
def fmt_barra(d): return d.strftime("%d/%m/%Y")

st.set_page_config(page_title="Gerador de Relatório Termográfico", page_icon="🌡️", layout="centered")
st.title("🌡️ Gerador de Relatório Termográfico")
aba_form, aba_previa = st.tabs(["📝 Preencher Relatório", "👁️ Pré-visualização"])

with aba_form:
    st.subheader("1. Informações da Capa")
    c_cap1, c_cap2 = st.columns(2)
    op_proj = c_cap1.selectbox("Projeto (Capa)", ["SUBESTAÇÃO CARCARA", "AMAZONAS", "Outro (digitar abaixo)"])
    projeto = c_cap1.text_input("Digite o nome do Projeto", value="") if op_proj == "Outro (digitar abaixo)" else op_proj
    dt_capa_obj = c_cap2.date_input("Data (Capa)", value=date.today(), format="DD/MM/YYYY")
    data_capa = fmt_extenso(dt_capa_obj)

    st.subheader("2. Tabela de Aprovação (Capa)")
    c1, c2, c3 = st.columns([2, 2, 1.4])
    elab_nome = c1.text_input("Elaborado por (Nome)", value="Reu Bem Costa")
    val_nome = c1.text_input("Validado por (Nome)", value="Pedro Lopes")
    aprov_nome = c1.text_input("Aprovado por (Nome)", value="Vantuil Martins")
    elab_func = c2.text_input("Elaborado por (Função)", value="Técnico de O&M")
    val_func = c2.text_input("Validado por (Função)", value="Técnico Referencia")
    aprov_func = c2.text_input("Aprovado por (Função)", value="Coordenador de O&M")
    elab_data = fmt_barra(c3.date_input("Data (Elaborado)", value=dt_capa_obj, format="DD/MM/YYYY"))
    val_data = fmt_barra(c3.date_input("Data (Validado)", value=dt_capa_obj, format="DD/MM/YYYY"))
    aprov_data = fmt_barra(c3.date_input("Data (Aprovado)", value=dt_capa_obj, format="DD/MM/YYYY"))

    st.subheader("3. Dados Técnicos da Inspeção")
    c_tec1, c_tec2 = st.columns(2)
    equipamento = c_tec1.text_input("3. Dados do Equipamento", value="Linha de Transmissão")
    geracao = c_tec1.text_input("5. Geração Ativa", value="170 MW")
    op_local = c_tec2.selectbox("4. Local da Inspeção", ["Subestação de Carcará", "Subestação de Amazonas", "Outro (digitar abaixo)"])
    local_insp = c_tec2.text_input("Digite o Local da Inspeção", value="") if op_local == "Outro (digitar abaixo)" else op_local
    uma_por_folha = c_tec2.checkbox("Colocar cada foto + tabela em uma folha separada", value=True)
    descricao = st.text_area("6. Descrição da Atividade", value="Inspeção termográfica realizada nos componentes elétricos conforme instrução operacional O&M-OPI-018-01-BR-BR, utilizando câmera termográfica.")
    consideracoes = st.text_area("8. Considerações Finais", value="Inspeção termográfica concluída. Os registros fotográficos e respectivas tabelas de medição encontram-se detalhados na seção 7 deste relatório.")

    st.subheader("4. Arquivo do Termovisor")
    arquivo_termovisor = st.file_uploader("Selecione o relatório (.docx) que sai do termovisor", type=["docx"])
    gerar = st.button("🚀 Gerar Relatório e Atualizar Pré-visualização", type="primary", use_container_width=True)
def substituir_texto_xml(el_xml, antigo, novo):
    for p_el in el_xml.iter(qn('w:p')):
        runs = list(p_el.findall(qn('w:r')))
        if not runs: continue
        txt = "".join(t.text for r in runs for t in r.findall(qn('w:t')) if t.text)
        if antigo in txt:
            rPr = runs[0].find(qn('w:rPr'))
            if rPr is not None and rPr.find(qn('w:color')) is not None:
                rPr.find(qn('w:color')).set(qn('w:val'), '1E293B')
            for r in runs[1:]: p_el.remove(r)
            ts = list(runs[0].findall(qn('w:t')))
            for t in ts[1:]: runs[0].remove(t)
            if ts: ts[0].text = txt.replace(antigo, novo)

def atualizar_celula(celula, texto):
    if celula.paragraphs:
        p = celula.paragraphs[0]
        al = p.alignment
        p.clear()
        p.alignment = al
        r = p.add_run(texto)
        r.font.size = Pt(10)
        r.font.color.rgb = RGBColor(30, 41, 59)
    else: celula.text = texto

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

def transferir_imgs(el_xml, orig, dest, lista_previa):
    mapa = {}
    for el in el_xml.iter():
        for attr in (qn('r:embed'), qn('r:id')):
            oid = el.get(attr)
            if oid and oid in orig.part.related_parts:
                part = orig.part.related_parts[oid]
                if 'image' in getattr(part, 'content_type', ''):
                    if oid not in mapa:
                        mapa[oid] = reg_img(part.blob, dest)
                        lista_previa.append(part.blob)
                    el.set(attr, mapa[oid])

def ins_p(doc, el_xml, txt="", quebra=False):
    p = doc.add_paragraph()
    p._p.getparent().remove(p._p)
    el_xml.addnext(p._p)
    if quebra:
        br = OxmlElement('w:br')
        br.set(qn('w:type'), 'page')
        p.add_run()._r.append(br)
    elif txt:
        r = p.add_run(txt)
        r.font.size = Pt(10.5)
        r.font.color.rgb = RGBColor(30, 41, 59)
    return p._p

def processar():
    doc_bruto = Document(arquivo_termovisor)
    doc_final = Document("Relatório padrão.docx")
    substituir_texto_xml(doc_final.element.body, "local da termografia", projeto)
    substituir_texto_xml(doc_final.element.body, "00 de Mes, Ano", data_capa)
    for tb in doc_final.tables:
        for ln in tb.rows:
            if len(ln.cells) >= 4:
                rot = ln.cells[0].text.strip().lower()
                if "elaborado por" in rot:
                    atualizar_celula(ln.cells[1], elab_nome); atualizar_celula(ln.cells[2], elab_func); atualizar_celula(ln.cells[3], elab_data)
                elif "validado por" in rot:
                    atualizar_celula(ln.cells[1], val_nome); atualizar_celula(ln.cells[2], val_func); atualizar_celula(ln.cells[3], val_data)
                elif "aprovado por" in rot:
                    atualizar_celula(ln.cells[1], aprov_nome); atualizar_celula(ln.cells[2], aprov_func); atualizar_celula(ln.cells[3], aprov_data)
    elementos, lista_previa = [], []
    for ch in doc_bruto.element.body:
        tag = ch.tag.split('}')[-1]
        if tag == 'sectPr': continue
        cp = deepcopy(ch)
        transferir_imgs(cp, doc_bruto, doc_final, lista_previa)
        if tag == 'tbl':
            tpr = cp.find(qn('w:tblPr'))
            if tpr is not None and tpr.find(qn('w:tblpPr')) is not None: tpr.remove(tpr.find(qn('w:tblpPr')))
            for tr in cp.findall(qn('w:tr')):
                trp = tr.find(qn('w:trPr')) or OxmlElement('w:trPr')
                if tr.find(qn('w:trPr')) is None: tr.insert(0, trp)
                if trp.find(qn('w:cantSplit')) is None: trp.append(OxmlElement('w:cantSplit'))
            elementos.append(("tbl", cp))
        elif tag == 'p' and any(e.tag.endswith(('blip', 'imagedata')) for e in cp.iter()):
            elementos.append(("img", cp))
    grupos, atual = [], []
    for tp, el in elementos:
        if tp == "tbl" and "Tabela de informações do arquivo" in "".join(t.text for t in el.iter(qn('w:t')) if t.text) and atual:
            grupos.append(atual); atual = []
        atual.append((tp, el))
    if atual: grupos.append(atual)
    todos_p = list(doc_final.paragraphs) + [p for tb in doc_final.tables for ln in tb.rows for cl in ln.cells for p in cl.paragraphs]
    for p in todos_p:
        if "\t" in p.text or "Pág" in p.text: continue
        tit = p.text.strip().upper()
        if "DADOS DO EQUIPAMENTO" in tit: ins_p(doc_final, p._p, equipamento)
        elif "LOCAL DA INSPE" in tit: ins_p(doc_final, p._p, local_insp)
        elif "GERA" in tit and "ATIVA" in tit: ins_p(doc_final, p._p, geracao)
        elif "DESCRI" in tit and "ATIVIDADE" in tit: ins_p(doc_final, p._p, descricao)
        elif "TERMOGRAFIA" in tit and len(tit) < 35:
            cur = p._p
            for idx, gr in enumerate(grupos):
                if idx > 0 and uma_por_folha: cur = ins_p(doc_final, cur, quebra=True)
                for _, el in gr: cur.addnext(el); cur = ins_p(doc_final, el, "")
        elif "CONSIDERA" in tit and "FINAIS" in tit: ins_p(doc_final, p._p, consideracoes)
    buf = io.BytesIO()
    doc_final.save(buf)
    st.session_state["doc_pronto"] = buf.getvalue()
    st.session_state["nome_arq"] = f"Relatorio_{projeto.replace(' ', '_')}.docx"
    st.session_state["previa_dados"] = {
        "projeto": projeto, "data": data_capa, "equip": equipamento, "local": local_insp,
        "geracao": geracao, "desc": descricao, "conc": consideracoes, "imgs": lista_previa, "qtd": len(grupos),
        "tabela": [["Elaborado por", elab_nome, elab_func, elab_data], ["Validado por", val_nome, val_func, val_data], ["Aprovado por", aprov_nome, aprov_func, aprov_data]]
    }

if gerar:
    if not arquivo_termovisor:
        aba_form.error("Envie o arquivo .docx do termovisor antes de gerar.")
    else:
        with st.spinner("Processando fotos, tabelas e montando o relatório..."):
            processar()
            aba_form.success("Relatório pronto! Confira na aba '👁️ Pré-visualização' ou baixe abaixo.")

if "doc_pronto" in st.session_state:
    aba_form.download_button("📥 Baixar Relatório Final (.docx)", data=st.session_state["doc_pronto"], file_name=st.session_state["nome_arq"], mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)

with aba_previa:
    if "previa_dados" not in st.session_state:
        st.info("Preencha os dados na aba '📝 Preencher Relatório' e clique em 'Gerar Relatório' para visualizar aqui.")
    else:
        d = st.session_state["previa_dados"]
        st.subheader("Capa e Aprovação")
        st.markdown(f"**Projeto:** {d['projeto']}  \n**Data:** {d['data']}")
        st.table({"Etapa": [r[0] for r in d["tabela"]], "Nome": [r[1] for r in d["tabela"]], "Função": [r[2] for r in d["tabela"]], "Data": [r[3] for r in d["tabela"]]})
        st.subheader("Tópicos Preenchidos")
        st.markdown(f"**3. Dados do Equipamento:** {d['equip']}  \n**4. Local da Inspeção:** {d['local']}  \n**5. Geração Ativa:** {d['geracao']}")
        st.markdown(f"**6. Descrição da Atividade:**  \n{d['desc']}")
        st.markdown(f"**8. Considerações Finais:**  \n{d['conc']}")
        st.subheader(f"7. Termografia ({d['qtd']} registros / {len(d['imgs'])} imagens)")
        cols = st.columns(2)
        for i, img_bytes in enumerate(d["imgs"]):
            cols[i % 2].image(img_bytes, caption=f"Registro {i+1}", use_container_width=True)
        st.download_button("📥 Baixar Relatório Final (.docx)", data=st.session_state["doc_pronto"], file_name=st.session_state["nome_arq"], mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
