import glob
import os
import zipfile
import shutil
from copy import deepcopy
from docx import Document
from docx.shared import Mm, Pt
from PIL import Image

arquivos_docx = glob.glob('imagens/*.docx')
if not arquivos_docx:
    raise FileNotFoundError("Nenhum arquivo .docx do termovisor encontrado na pasta imagens.")

caminho_termovisor = arquivos_docx[0]
doc_bruto = Document(caminho_termovisor)

# Extrai apenas as fotos termográficas (ignorando prints achatados de tabela/Excel)
os.makedirs("temp_imgs", exist_ok=True)
imagens_extraidas = []
with zipfile.ZipFile(caminho_termovisor, 'r') as z:
    for nome_zip in sorted(z.namelist()):
        if nome_zip.startswith("word/media/"):
            destino = os.path.join("temp_imgs", os.path.basename(nome_zip))
            with open(destino, "wb") as f:
                f.write(z.read(nome_zip))
            try:
                with Image.open(destino) as im:
                    largura, altura = im.size
                    proporcao = largura / float(altura)
                    # Fotos de termovisor são próximas de 4:3 ou 16:9 (proporção < 2.2)
                    if proporcao < 2.2:
                        imagens_extraidas.append(destino)
            except Exception:
                pass

# Agrupa cada foto com suas tabelas originais do arquivo do termovisor
tabelas_brutas = doc_bruto.tables
blocos = []
for idx, img_path in enumerate(imagens_extraidas):
    t1 = tabelas_brutas[idx * 2] if (idx * 2) < len(tabelas_brutas) else None
    t2 = tabelas_brutas[idx * 2 + 1] if (idx * 2 + 1) < len(tabelas_brutas) else None
    blocos.append({
        "img_path": img_path,
        "tabela_info": t1,
        "tabela_temp": t2
    })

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

def inserir_tabela_apos(elemento_xml, tabela_origem):
    if tabela_origem is None:
        return elemento_xml
    tbl_copia = deepcopy(tabela_origem._tbl)
    elemento_xml.addnext(tbl_copia)
    return tbl_copia

todos_paragrafos = list(doc_final.paragraphs)
for tabela in doc_final.tables:
    for linha in tabela.rows:
        for celula in linha.cells:
            todos_paragrafos.extend(celula.paragraphs)

achou_termografia = False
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
        achou_termografia = True
        cursor_xml = p._p
        for item in blocos:
            # Insere a foto termográfica (largura 85mm para caber bem na página)
            p_img = doc_final.add_paragraph()
            p_img._p.getparent().remove(p_img._p)
            cursor_xml.addnext(p_img._p)
            p_img.add_run().add_picture(item["img_path"], width=Mm(85))
            cursor_xml = p_img._p
            
            # Copia exatamente as tabelas originais do termovisor logo abaixo da foto
            cursor_xml = inserir_tabela_apos(cursor_xml, item["tabela_info"])
            cursor_xml = inserir_paragrafo_apos(cursor_xml, "")
            cursor_xml = inserir_tabela_apos(cursor_xml, item["tabela_temp"])
            cursor_xml = inserir_paragrafo_apos(cursor_xml, "")
    elif "CONSIDERA" in titulo and "FINAIS" in titulo:
        inserir_paragrafo_apos(p._p, "Inspeção termográfica concluída. Os registros fotográficos e respectivas tabelas de medição encontram-se detalhados na seção 7 deste relatório.")

doc_final.save("Relatorio_Final.docx")
shutil.rmtree("temp_imgs", ignore_errors=True)
