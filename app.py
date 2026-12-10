import io
from copy import deepcopy
import streamlit as st
from docx import Document
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

st.set_page_config(page_title="Gerador de Relatório Termográfico", page_icon="🌡️", layout="centered")

st.title("🌡️ Gerador de Relatório Termográfico")
st.write("Preencha os dados da inspeção e envie o arquivo Word gerado pelo termovisor.")

with st.form("form_relatorio"):
    col1, col2 = st.columns(2)
    with col1:
        projeto = st.text_input("Projeto (Capa)", value="Subestação / Usina")
        data_capa = st.text_input("Data (Capa)", value="10 de Dezembro, 2026")
        equipamento = st.text_input("3. Dados do Equipamento", value="Equipamentos de Alta/Média Tensão e Conexões")
    with col2:
        local_insp = st.text_input("4. Local da Inspeção", value="Subestação Elevadora")
        geracao = st.text_input("5. Geração Ativa", value="Operação Normal (100%)")
        uma_por_folha = st.checkbox("Colocar cada foto + tabela em uma folha separada", value=True)

    descricao = st.text_area(
        "6. Descrição da Atividade",
        value="Inspeção termográfica realizada nos componentes elétricos conforme instrução operacional O&M-OPI-018-01-BR-BR, utilizando câmera termográfica."
    )
    consideracoes = st.text_area(
        "8. Considerações Finais",
        value="Inspeção termográfica concluída. Os registros fotográficos e respectivas tabelas de medição encontram-se detalhados na seção 7 deste relatório."
    )

    arquivo_termovisor = st.file_uploader("Selecione o relatório (.docx) que sai do termovisor", type=["docx"])
    gerar = st.form_submit_button("Gerar Relatório Final (.docx)", use_container_width=True)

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
        p_novo.add_run().add_break()
        p_novo.runs[0]._r.clear()
        br = OxmlElement('w:br')
        br.set(qn('w:type'), 'page')
        p_novo.runs[0]._r.append(br)
    elif texto:
        run = p_novo.add_run(texto)
        run.bold = negrito
        run.font.size = Pt(10)
    return p_novo._p

if gerar:
    if not arquivo_termovisor:
        st.error("Por favor, envie o arquivo .docx do termovisor antes de gerar.")
    else:
        with st.spinner("Montando o relatório da Voltalia..."):
            doc_bruto = Document(arquivo_termovisor)
            doc_final = Document("Relatório padrão.docx")

            for p in doc_final.paragraphs:
                if "local da termografia" in p.text:
                    p.text = p.text.replace("local da termografia", projeto)
                if "00 de Mes, Ano" in p.text:
                    p.text = p.text.replace("00 de Mes, Ano", data_capa)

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

            todos_paragrafos = list(doc_final.paragraphs)
            for tabela in doc_final.tables:
                for linha in tabela.rows:
                    for celula in linha.cells:
                        todos_paragrafos.extend(celula.paragraphs)

            for p in todos_paragrafos:
                if "\t" in p.text or "Pág" in p.text:
                    continue
                titulo = p.text.strip().upper()
                if "DADOS DO EQUIPAMENTO" in titulo:
                    inserir_paragrafo_apos(doc_final, p._p, equipamento)
                elif "LOCAL DA INSPE" in titulo:
                    inserir_paragrafo_apos(doc_final, p._p, local_insp)
                elif "GERA" in titulo and "ATIVA" in titulo:
                    inserir_paragrafo_apos(doc_final, p._p, geracao)
                elif "DESCRI" in titulo and "ATIVIDADE" in titulo:
                    inserir_paragrafo_apos(doc_final, p._p, descricao)
                elif "TERMOGRAFIA" in titulo and len(titulo) < 35:
                    cursor_xml = p._p
                    for idx, grupo in enumerate(grupos):
                        if idx > 0 and uma_por_folha:
                            cursor_xml = inserir_paragrafo_apos(doc_final, cursor_xml, quebra_pagina=True)
                        for _, xml_el in grupo:
                            cursor_xml.addnext(xml_el)
                            cursor_xml = xml_el
                            cursor_xml = inserir_paragrafo_apos(doc_final, cursor_xml, "")
                elif "CONSIDERA" in titulo and "FINAIS" in titulo:
                    inserir_paragrafo_apos(doc_final, p._p, consideracoes)

            saida_buffer = io.BytesIO()
            doc_final.save(saida_buffer)
            saida_buffer.seek(0)

            st.success(f"Relatório gerado com sucesso! ({len(grupos)} registros organizados)")
            st.download_button(
                label="📥 Baixar Relatório Final (.docx)",
                data=saida_buffer,
                file_name=f"Relatorio_Termografico_{projeto.replace(' ', '_')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
