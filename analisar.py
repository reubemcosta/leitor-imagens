import glob
import os
import zipfile
import shutil
from docx import Document
from docx.shared import Mm, Pt
from google import genai
from PIL import Image

client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
MODELO_IA = "gemini-3.1-flash-lite"

arquivos_docx = glob.glob('imagens/*.docx')
if not arquivos_docx:
    raise FileNotFoundError("Nenhum arquivo .docx do termovisor encontrado na pasta imagens.")

caminho_termovisor = arquivos_docx[0]
doc_bruto = Document(caminho_termovisor)

os.makedirs("temp_imgs", exist_ok=True)
imagens_extraidas = []
with zipfile.ZipFile(caminho_termovisor, 'r') as z:
    for nome_zip in sorted(z.namelist()):
        if nome_zip.startswith("word/media/"):
            destino = os.path.join("temp_imgs", os.path.basename(nome_zip))
            with open(destino, "wb") as f:
                f.write(z.read(nome_zip))
            imagens_extraidas.append(destino)

tabelas = doc_bruto.tables
blocos = []
for i in range(0, len(tabelas), 2):
    if i + 1 < len(tabelas):
        t_info = tabelas[i]
        t_temp = tabelas[i + 1]
        
        nome_arq = t_info.rows[1].cells[1].text.strip() if len(t_info.rows) > 1 else f"Imagem_{i}"
        data_insp = t_info.rows[3].cells[1].text.strip() if len(t_info.rows) > 3 else ""
        
        leituras = []
        for linha in t_temp.rows[2:]:
            celulas = [c.text.strip() for c in linha.cells]
            if len(celulas) >= 2 and celulas[0]:
                leituras.append(f"{celulas[0]}: {celulas[1]}")
        
        img_path = imagens_extraidas[len(blocos)] if len(blocos) < len(imagens_extraidas) else None
        blocos.append({
            "arquivo": nome_arq,
            "data": data_insp,
            "leituras": " | ".join(leituras),
            "img_path": img_path
        })

# Caso alguma imagem tenha ficado sem par de tabela, garante que todas entrem
if not blocos and imagens_extraidas:
    for idx, img_p in enumerate(imagens_extraidas):
        blocos.append({
            "arquivo": f"Termografia_{idx+1}",
            "data": "",
            "leituras": "Verificar na imagem",
            "img_path": img_p
        })

itens_analisados = []
resumo_geral = []

for b in blocos:
    if not b["img_path"]:
        continue
    img = Image.open(b["img_path"])
    
    prompt = (
        f"Você é um técnico de O&M analisando uma termografia de subestação/usina solar (Voltalia, O&M-OPI-018-01-BR-BR). "
        f"Arquivo: {b['arquivo']}. Temperaturas registradas: {b['leituras']}. "
        f"Identifique o componente visível, avalie o aquecimento comparando os pontos e classifique a severidade (Normal, Atenção ou Urgente). "
        f"Responda em no máximo 3 linhas diretas e técnicas."
    )
    
    try:
        resp = client.models.generate_content(
            model=MODELO_IA,
            contents=[img, prompt]
        )
        diag = resp.text.strip()
    except Exception as e:
        diag = f"Análise indisponível ({e})"
        
    resumo_geral.append(f"- {b['arquivo']} ({b['leituras']}): {diag}")
    itens_analisados.append({**b, "diagnostico": diag})

prompt_conclusao = (
    "Com base nos resultados da inspeção termográfica abaixo, escreva um parágrafo objetivo "
    "para 'CONSIDERAÇÕES FINAIS' destacando os pontos críticos (Urgente/Atenção) e recomendações de manutenção:\n\n"
    + "\n".join(resumo_geral)
)

try:
    texto_conclusao = client.models.generate_content(
        model=MODELO_IA,
        contents=prompt_conclusao
    ).text.strip()
except Exception:
    texto_conclusao = "Inspeção termográfica concluída. Verificar pontos com elevação térmica detalhados na seção 7."

doc_final = Document("Relatório padrão.docx")

def inserir_apos(paragrafo, texto, negrito=False):
    novo_p = paragrafo.insert_paragraph_before("")
    paragrafo._p.addnext(novo_p._p)
    run = novo_p.add_run(texto)
    run.bold = negrito
    run.font.size = Pt(10)
    return novo_p

# Coleta todos os parágrafos (do corpo e dentro de tabelas, ignorando o índice)
todos_paragrafos = list(doc_final.paragraphs)
for tabela in doc_final.tables:
    for linha in tabela.rows:
        for celula in linha.cells:
            todos_paragrafos.extend(celula.paragraphs)

achou_termografia = False
for p in todos_paragrafos:
    # Ignora linhas do sumário/índice que terminam com número de página ou têm tabulação
    if "\t" in p.text or "Pág" in p.text:
        continue
    titulo = p.text.strip().upper()
    if "DADOS DO EQUIPAMENTO" in titulo:
        inserir_apos(p, "Equipamentos de Alta/Média Tensão e Conexões da Subestação.")
    elif "LOCAL DA INSPE" in titulo:
        inserir_apos(p, "Subestação / Área Operacional (conforme registros termográficos).")
    elif "GERA" in titulo and "ATIVA" in titulo:
        inserir_apos(p, "Operação Normal durante a coleta.")
    elif "DESCRI" in titulo and "ATIVIDADE" in titulo:
        inserir_apos(p, "Inspeção termográfica realizada nos componentes elétricos conforme instrução operacional O&M-OPI-018-01-BR-BR, visando identificar anomalias térmicas e pontos quentes.")
    elif "TERMOGRAFIA" in titulo and len(titulo) < 35:
        achou_termografia = True
        cursor = p
        for item in itens_analisados:
            cursor = inserir_apos(cursor, f"Arquivo: {item['arquivo']} | Data: {item['data']}", negrito=True)
            p_img = cursor.insert_paragraph_before("")
            cursor._p.addnext(p_img._p)
            p_img.add_run().add_picture(item["img_path"], width=Mm(110))
            cursor = p_img
            cursor = inserir_apos(cursor, f"Leituras: {item['leituras']}")
            cursor = inserir_apos(cursor, f"Diagnóstico: {item['diagnostico']}\n")
    elif "CONSIDERA" in titulo and "FINAIS" in titulo:
        inserir_apos(p, texto_conclusao)

# Garantia extra: se o título 7 estiver em caixa de texto especial, adiciona as fotos no final do documento
if not achou_termografia:
    doc_final.add_heading("7. TERMOGRAFIA (ANEXOS EXTRAÍDOS)", level=1)
    for item in itens_analisados:
        doc_final.add_paragraph(f"Arquivo: {item['arquivo']} | Data: {item['data']}").runs[0].bold = True
        doc_final.add_picture(item["img_path"], width=Mm(110))
        doc_final.add_paragraph(f"Leituras: {item['leituras']}")
        doc_final.add_paragraph(f"Diagnóstico: {item['diagnostico']}\n")

doc_final.save("Relatorio_Final.docx")
shutil.rmtree("temp_imgs", ignore_errors=True)
