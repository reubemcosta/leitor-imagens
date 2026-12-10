import io
from copy import deepcopy
import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

st.set_page_config(page_title="Gerador de Relatório Termográfico", page_icon="🌡️", layout="centered")

st.title("🌡️ Gerador de Relatório Termográfico")
st.write("Preencha todos os campos do relatório abaixo e envie o arquivo gerado pelo termovisor.")

with st.form("form_relatorio"):
    st.subheader("1. Informações da Capa")
    col1, col2 = st.columns(2)
    with col1:
        projeto = st.text_input("Projeto (Capa)", value="Amazonas")
    with col2:
        data_capa = st.text_input("Data (Capa)", value="10 de Dezembro, 2026")

    st.subheader("2. Tabela de Aprovação (Capa)")
    c1, c2, c3 = st.columns([2, 2, 1.3])
    with c1:
        elab_nome = st.text_input("Elaborado por (Nome)", value="Reu Bem Costa")
        val_nome = st.text_input("Validado por (Nome)", value="Pedro Lopes")
        aprov_nome = st.text_input("Aprovado por (Nome)", value="Vantuil Martins")
    with c2:
        elab_func = st.text_input("Elaborado por (Função)", value="Técnico de O&M")
        val_func = st.text_input("Validado por (Função)", value="Técnico Referencia")
        aprov_func = st.text_input("Aprovado por (Função)", value="Coordenador de O&M")
    with c3:
        elab_data = st.text_input("Data (Elaborado)", value="10/12/2026")
        val_data = st.text_input("Data (Validado)", value="10/12/2026")
        aprov_data = st.text_input("Data (Aprovado)", value="10/12/2026")

    st.subheader("3. Dados Técnicos da Inspeção")
    col3, col4 = st.columns(2)
    with col3:
        equipamento = st.text_input("3. Dados do Equipamento", value="Linha de Transmissão")
        geracao = st.text_input("5. Geração Ativa", value="170 MW")
    with col4:
        local_insp = st.text_input("4. Local da Inspeção", value="Amazonas")
        uma_por_folha = st.checkbox("Colocar cada foto + tabela em uma folha separada", value=True)

    descricao = st.text_area(
        "6. Descrição da Atividade",
        value="Inspeção termográfica realizada nos componentes elétricos conforme instrução operacional O&M-OPI-018-01-BR-BR, utilizando câmera termográfica."
    )
    consideracoes = st.text_area(
        "8. Considerações Finais",
        value="Inspeção termográfica concluída. Os registros fotográficos e respectivas tabelas de medição encontram-se detalhados na seção 7 deste relatório."
    )

    st.subheader("4. Arquivo do Termovisor")
    arquivo_termovisor = st.file_uploader("Selecione o relatório (.docx) que sai do termovisor", type=["docx"])
    gerar = st.form_submit_button("Gerar Relatório Final (.docx)", use_container_width=True)


# --- FUNÇÕES DE PROCESSAMENTO ---
def substituir_texto_em_elemento(elemento_xml, antigo, novo):
    """Substitui texto mesmo se o Word tiver dividido a frase em vários trechos (runs) ou caixas de texto."""
    for p_el in elemento_xml.iter(qn('w:p')):
        runs = list(p_el.findall(qn('w:r')))
        if not runs:
            continue
        texto_completo = "".join(t.text for r in runs for t in r.findall(qn('w:t')) if t.text)
        if antigo in texto_completo:
            texto_atualizado = texto_completo.replace(antigo, novo)
            # Mantém o primeiro run com cor preta limpa e remove os demais
            primeiro_run = runs[0]
            rPr = primeiro_run.find(qn('w:rPr'))
            if rPr is not None:
                cor = rPr.find(qn('w:color'))
                if cor is not None:
                    cor.set(qn('w:val'), '1E293B')
            for r in runs[1:]:
                p_el.remove(r)
            ts = list(primeiro_run.findall(qn('w:t')))
            for t in ts[1:]:
                primeiro_run.remove(t)
            if ts:
                ts[0].text = texto_atualizado
            else:
                t_novo = OxmlElement('w:t')
                t_novo.text = texto_atualizado
                primeiro_run.append(t_novo)


def atualizar_celula_tabela(celula, novo_texto):
    if celula.paragraphs:
        p = celula.paragraphs[0]
        alinhamento = p.alignment
        p.clear()
        p.alignment = alinhamento
        run = p.add_run(novo_texto)
        run.font.size = Pt(10)
        run.font.color.rgb = RGBColor(30, 41, 59)
    else:
        celula.text = novo_texto


def registrar_imagem_no_destino(blob_bytes, doc_destino):
    try:
        run_temp = doc_destino.add_paragraph().add_run()
        inline_shape = run_temp.add_picture(io.BytesIO(blob_bytes))
        rid = inline_shape._inline.graphic.graphicData.pic.blipFill.blip.embed
        p_temp = run_temp._r.getparent()
        p_temp.getparent().remove(p_temp)
        return rid
    except Exception:
        buf = io.BytesIO()
        Image.open(io.BytesIO(blob_bytes)).save(buf, format="PNG")
        buf.seek(0)
        run_temp = doc_destino.add_paragraph().add_run()
        inline_shape = run_temp.add_picture(buf)
        rid = inline_shape._inline.graphic.graphicData.pic.blipFill.blip.embed
        p_temp = run_temp._r.getparent()
        p_temp.getparent().remove(p_temp)
        return rid


def transferir_imagens_do_xml(elemento_xml, doc_origem, doc_destino):
    mapa_rids = {}
    for el in elemento_xml.iter():
        for attr in (qn('r:embed'), qn('r:id')):
            old_rid = el.get(attr)
            if old_rid and old_rid in doc_origem.part.related_parts:
                rel_part = doc_origem.part.related_parts[old_rid]
                if 'image' in getattr(rel_part, 'content_type', ''):
                    if old_rid not in mapa_rids:
                        mapa_rids[old_rid] = registrar_imagem_no_destino(rel_part.blob, doc_destino)
                    el.set(attr, mapa_rids[old_rid])


def impedir_quebra_tabela(tbl_xml):
    for tr in tbl_xml.findall(qn('w:tr')):
        trPr = tr.find(qn('w:trPr'))
        if trPr is None:
            trPr = OxmlElement('w:trPr')
            tr.insert(0, trPr)
        if trPr.find(qn('w:cantSplit')) is None:
            trPr.append(OxmlElement('w:cantSplit'))


def inserir_paragrafo_apos(doc, elemento_xml, texto="", negrito=False, quebra_pagina=False):
    p_novo = doc.add_paragraph()
    p_novo._p.getparent().remove(p_novo._p)
    elemento_xml.addnext(p_novo._p)
    if quebra_pagina:
        run_br = p_novo.add_run()
        br = OxmlElement('w:br')
        br.set(qn('w:type'), 'page')
        run_br._r.append(br)
    elif texto:
        run = p_novo.add_run(texto)
        run.bold = negrito
        run.font.size = Pt(10.5)
        run.font.color.rgb = RGBColor(30, 41, 59)
    return p_novo._p


if gerar:
    if not arquivo_termovisor:
        st.error("Por favor, envie o arquivo .docx do termovisor antes de gerar.")
    else:
        with st.spinner("Montando o relatório da Voltalia..."):
            doc_bruto = Document(arquivo_termovisor)
            doc_final = Document("Relatório padrão.docx")

            # 1. Preenche Projeto e Data na Capa (inclusive se estiverem em caixas de texto)
            substituir_texto_em_elemento(doc_final.element.body, "local da termografia", projeto)
            substituir_texto_em_elemento(doc_final.element.body, "00 de Mes, Ano", data_capa)

            # 2. Preenche a Tabela de Aprovação da Capa
            for tabela in doc_final.tables:
                for linha in tabela.rows:
                    if len(linha.cells) >= 4:
                        rotulo = linha.cells[0].text.strip().lower()
                        if "elaborado por" in rotulo:
                            atualizar_celula_tabela(linha.cells[1], elab_nome)
                            atualizar_celula_tabela(linha.cells[2], elab_func)
                            atualizar_celula_tabela(linha.cells[3], elab_data)
                        elif "validado por" in rotulo:
                            atualizar_celula_tabela(linha.cells[1], val_nome)
                            atualizar_celula_tabela(linha.cells[2], val_func)
                            atualizar_celula_tabela(linha.cells[3], val_data)
                        elif "aprovado por" in rotulo:
                            atualizar_celula_tabela(linha.cells[1], aprov_nome)
                            atualizar_celula_tabela(linha.cells[2], aprov_func)
                            atualizar_celula_tabela(linha.cells[3], aprov_data)

            # 3. Extrai fotos e tabelas do termovisor
            elementos = []
            for child in doc_bruto.element.body:
                tag = child.tag.split('}')[-1]
                if tag == 'sectPr':
                    continue
                copia = deepcopy(child)
                transferir_imagens_do_xml(copia, doc_bruto, doc_final)
                if tag == 'tbl':
                    tblPr = copia.find(qn('w:tblPr'))
                    if tblPr is not None and tblPr.find(qn('w:tblpPr')) is not None:
                        tblPr.remove(tblPr.find(qn('w:tblpPr')))
                    impedir_quebra_tabela(copia)
                    elementos.append(("tbl", copia))
                elif tag == 'p':
                    tem_img = any(el.tag.endswith(('blip', 'imagedata')) for el in copia.iter())
                    if tem_img:
                        elementos.append(("img", copia))

            grupos = []
            grupo_atual = []
            for tipo, xml_el in elementos:
                if tipo == "tbl":
                    texto_tbl = "".join(t.text for t in xml_el.iter(qn('w:t')) if t.text)
                    if "Tabela de informações do arquivo" in texto_tbl and grupo_atual:
                        grupos.append(grupo_atual)
                        grupo_atual = []
                grupo_atual.append((tipo, xml_el))
            if grupo_atual:
                grupos.append(grupo_atual)

            # 4. Preenche os tópicos 3 a 8
            todos_paragrafos = list(doc_final.paragraphs)
            for tabela in doc_final.tables:
