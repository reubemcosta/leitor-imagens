import glob
import io
from copy import deepcopy
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from PIL import Image

arquivos_docx = glob.glob('imagens/*.docx')
if not arquivos_docx:
    raise FileNotFoundError("Nenhum arquivo .docx do termovisor encontrado na pasta imagens.")

caminho_termovisor = arquivos_docx[0]
doc_bruto = Document(caminho_termovisor)
doc_final = Document("Relatório padrão.docx")

def transferir_imagens_do_xml(elemento_xml, doc_origem, doc_destino):
    """Encontra qualquer imagem dentro do bloco/tabela e registra no documento final."""
    for el in elemento_xml.iter():
        for attr in (qn('r:embed'), qn('r:id')):
            old_rid = el.get(attr)
            if old_rid and old_rid in doc_origem.part.related_parts:
                rel_part = doc_origem.part.related_parts[old_rid]
                if 'image' in getattr(rel_part, 'content_type', ''):
                    try:
                        _, new_rid = doc_destino.part.get_or_add_image_part(io.BytesIO(rel_part.blob))
                    except Exception:
                        # Converte para PNG caso seja formato especial
                        buf = io.BytesIO()
                        Image.open(io.BytesIO(rel_part.blob)).save(buf, format="PNG")
                        buf.seek(0)
                        _, new_rid = doc_destino.part.get_or_add_image_part(buf)
                    el.set(attr, new_rid)

# Extrai na ordem exata todos os blocos (fotos e tabelas) do arquivo do termovisor
blocos_xml = []
for child in doc_bruto.element.body:
    tag = child.tag.split('}')[-1]
    if tag == 'sectPr':
        continue
    
    copia = deepcopy(child)
    transferir_imagens_do_xml(copia, doc_bruto, doc_final)
    
    if tag == 'tbl':
        # Remove posicionamento flutuante para as tabelas ficarem alinhadas uma abaixo da outra
        tblPr = copia.find(qn('w:tblPr'))
        if tblPr is not None:
            tblpPr = tblPr.find(qn('w:tblpPr'))
            if tblpPr is not None:
                tblPr.remove(tblpPr)
        blocos_xml.append(copia)
    elif tag == 'p':
        tem_texto = any(t.text and t.text.strip() for t in copia.iter(qn('w:t')))
        tem_img = any(True for _ in copia.iter(qn('a:blip'))) or any(True for _ in copia.iter(qn('v:imagedata')))
        if tem_texto or tem_img:
            blocos_xml.append(copia)

def inserir_paragrafo_apos(elemento_xml, texto="", negrito=False):
    p_novo = doc_final.add_paragraph()
    p_novo._p.getparent().remove(p_novo._p)
    elemento_xml.addnext(p_novo._p)
    if texto:
        run = p_novo.add_run(texto)
        run.bold = negrito
        run.font.size = Pt(10)
    return p_novo._p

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
        inserir_paragrafo_apos(p._p, "Equipamentos de Alta/Média Tensão e Conexões da Subestação.")
    elif "LOCAL DA INSPE" in titulo:
        inserir_paragrafo_apos(p._p, "Subestação / Área Operacional (conforme registros termográficos).")
    elif "GERA" in titulo and "ATIVA" in titulo:
        inserir_paragrafo_apos(p._p, "Operação Normal durante a coleta.")
    elif "DESCRI" in titulo and "ATIVIDADE" in titulo:
        inserir_paragrafo_apos(p._p, "Inspeção termográfica realizada nos componentes elétricos conforme instrução operacional O&M-OPI-018-01-BR-BR, utilizando câmera termográfica.")
    elif "TERMOGRAFIA" in titulo and len(titulo) < 35:
        cursor_xml = p._p
        for bloco in blocos_xml:
            cursor_xml.addnext(bloco)
            cursor_xml = bloco
            cursor_xml = inserir_paragrafo_apos(cursor_xml, "")
    elif "CONSIDERA" in titulo and "FINAIS" in titulo:
        inserir_paragrafo_apos(p._p, "Inspeção termográfica concluída. Os registros fotográficos e respectivas tabelas de medição encontram-se detalhados na seção 7 deste relatório.")

doc_final.save("Relatorio_Final.docx")
