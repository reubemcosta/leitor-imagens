import glob
import os
import shutil
from copy import deepcopy
from docx import Document
from docx.shared import Mm, Pt
from docx.oxml.ns import qn

arquivos_docx = glob.glob('imagens/*.docx')
if not arquivos_docx:
    raise FileNotFoundError("Nenhum arquivo .docx do termovisor encontrado na pasta imagens.")

caminho_termovisor = arquivos_docx[0]
doc_bruto = Document(caminho_termovisor)

os.makedirs("temp_imgs", exist_ok=True)
itens_ordenados = []
contador_img = 0

# Percorre o corpo do arquivo do termovisor na ordem exata (parágrafos com foto e tabelas)
for child in doc_bruto.element.body:
    tag = child.tag.split('}')[-1]
    
    # Se for parágrafo, verifica se contém imagem embutida (blip)
    if tag == 'p':
        blips = child.findall('.//' + qn('a:blip'))
        for blip in blips:
            rId = blip.get(qn('r:embed'))
            if rId and rId in doc_bruto.part.related_parts:
                part = doc_bruto.part.related_parts[rId]
                # Ignora imagens muito pequenas (ícones/logos minúsculos)
                if len(part.blob) > 15000:
                    contador_img += 1
                    ext = part.partname.split('.')[-1]
                    img_path = os.path.join("temp_imgs", f"foto_{contador_img:03d}.{ext}")
                    with open(img_path, "wb") as f:
                        f.write(part.blob)
                    itens_ordenados.append({"tipo": "imagem", "caminho": img_path})
                    
    # Se for tabela, guarda a cópia limpa (sem flutuação sobre o texto)
    elif tag == 'tbl':
        tbl_copia = deepcopy(child)
        tblPr = tbl_copia.find(qn('w:tblPr'))
        if tblPr is not None:
            tblpPr = tblPr.find(qn('w:tblpPr'))
            if tblpPr is not None:
                tblPr.remove(tblpPr)
        itens_ordenados.append({"tipo": "tabela", "xml": tbl_copia})

# Remove eventuais imagens que venham antes da primeira tabela de dados (ex: logotipo no cabeçalho)
while itens_ordenados and itens_ordenados[0]["tipo"] == "imagem" and len(itens_ordenados) > 1 and itens_ordenados[1]["tipo"] == "imagem":
    itens_ordenados.pop(0)

doc_final = Document("Relatório padrão.docx")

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
        for item in itens_ordenados:
            if item["tipo"] == "imagem":
                cursor_xml = inserir_paragrafo_apos(cursor_xml, "")
                p_img = doc_final.add_paragraph()
                p_img._p.getparent().remove(p_img._p)
                cursor_xml.addnext(p_img._p)
                p_img.add_run().add_picture(item["caminho"], width=Mm(85))
                cursor_xml = p_img._p
            elif item["tipo"] == "tabela":
                cursor_xml.addnext(item["xml"])
                cursor_xml = item["xml"]
                cursor_xml = inserir_paragrafo_apos(cursor_xml, "")
    elif "CONSIDERA" in titulo and "FINAIS" in titulo:
        inserir_paragrafo_apos(p._p, "Inspeção termográfica concluída. Os registros fotográficos e respectivas tabelas de medição encontram-se detalhados na seção 7 deste relatório.")

doc_final.save("Relatorio_Final.docx")
shutil.rmtree("temp_imgs", ignore_errors=True)
