import glob
import os
import zipfile
import shutil
from docx import Document
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm
from google import genai
from PIL import Image

client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])

# Procura o arquivo Word exportado pelo termovisor dentro da pasta 'imagens'
arquivos_docx = glob.glob('imagens/*.docx')
if not arquivos_docx:
    raise FileNotFoundError("Nenhum arquivo .docx do termovisor encontrado na pasta imagens.")

caminho_termovisor = arquivos_docx[0]
doc_bruto = Document(caminho_termovisor)

# Extrai todas as imagens embutidas no arquivo do termovisor
os.makedirs("temp_imgs", exist_ok=True)
imagens_extraidas = []
with zipfile.ZipFile(caminho_termovisor, 'r') as z:
    for nome_zip in sorted(z.namelist()):
        if nome_zip.startswith("word/media/"):
            destino = os.path.join("temp_imgs", os.path.basename(nome_zip))
            with open(destino, "wb") as f:
                f.write(z.read(nome_zip))
            imagens_extraidas.append(destino)

# Lê os blocos de tabelas (informações do arquivo + temperaturas P1/P2/P3)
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

doc_final = DocxTemplate("Relatório padrão.docx")
itens_render = []
resumo_geral = []

for b in blocos:
    if not b["img_path"]:
        continue
    img = Image.open(b["img_path"])
    
    prompt = (
        f"Você é um técnico de O&M analisando uma termografia de subestação/usina solar (Voltalia, O&M-OPI-018-01-BR-BR). "
        f"Arquivo: {b['arquivo']}. Temperaturas registradas: {b['leituras']}. "
        f"Identifique o componente visível (ex: seccionadora, isolador, cabo, polo, conexão), "
        f"avalie o aquecimento comparando os pontos e classifique a severidade (Normal, Atenção ou Urgente). "
        f"Responda em no máximo 3 linhas diretas e técnicas para constar no relatório."
    )
    
    try:
        resp = client.models.generate_content(
            model='gemini-2.5-flash',
            contents=[img, prompt]
        )
        diag = resp.text.strip()
    except Exception as e:
        diag = f"Análise indisponível ({e})"
        
    resumo_geral.append(f"- {b['arquivo']} ({b['leituras']}): {diag}")
    itens_render.append({
        "arquivo": b["arquivo"],
        "data": b["data"],
        "leituras": b["leituras"],
        "diagnostico": diag,
        "foto": InlineImage(doc_final, b["img_path"], width=Mm(115))
    })

# Gera a descrição da atividade e as considerações finais automaticamente
prompt_conclusao = (
    "Com base nos resultados da inspeção termográfica abaixo, escreva: "
    "1) Um parágrafo curto para 'DESCRIÇÃO DA ATIVIDADE' e "
    "2) Um parágrafo objetivo para 'CONSIDERAÇÕES FINAIS' destacando os pontos críticos (Urgente/Atenção) e recomendações de manutenção.\n\n"
    + "\n".join(resumo_geral)
)
resp_geral = client.models.generate_content(
    model='gemini-2.5-flash',
    contents=prompt_conclusao
).text.strip()

contexto = {
    "equipamento": "Equipamentos de Alta/Média Tensão (Subestação)",
    "local": "Local da Termografia (Subestação)",
    "geracao": "Operação Normal",
    "descricao_atividade": "Inspeção termográfica realizada nos componentes da subestação conforme instrução operacional O&M-OPI-018-01-BR-BR, utilizando câmera termográfica para identificação de pontos quentes.",
    "itens": itens_render,
    "consideracoes_finais": resp_geral
}

doc_final.render(contexto)
doc_final.save("Relatorio_Final.docx")
shutil.rmtree("temp_imgs", ignore_errors=True)
