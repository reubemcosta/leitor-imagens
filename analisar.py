import glob
import os
from google import genai
from PIL import Image
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm

# Conecta com a IA usando a chave salva no GitHub
client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])

# Pega todas as imagens da pasta 'imagens'
extensoes = ('*.jpg', '*.jpeg', '*.png', '*.webp')
arquivos = []
for ext in extensoes:
    arquivos.extend(glob.glob(f'imagens/{ext}'))
    arquivos.extend(glob.glob(f'imagens/{ext.upper()}'))
arquivos = sorted(list(set(arquivos)))

doc = DocxTemplate("modelo.docx")
itens = []

for caminho in arquivos:
    nome = os.path.basename(caminho)
    img = Image.open(caminho)
    
    # Instrução para a IA analisar a imagem
    prompt = (
        "Você é um especialista técnico. Analise esta imagem de forma clara, "
        "objetiva e profissional para um relatório corporativo. "
        "Descreva o que aparece, leituras/valores visíveis (como temperaturas ou dados) "
        "e eventuais anomalias ou observações importantes. Use tópicos curtos."
    )
    
    try:
        resposta = client.models.generate_content(
            model='gemini-2.5-flash',
            contents=[img, prompt]
        )
        texto_analise = resposta.text.strip()
    except Exception as erro:
        texto_analise = f"Erro ao analisar com IA: {erro}"

    # Prepara a foto com 120mm de largura para caber bem no Word
    foto_word = InlineImage(doc, caminho, width=Mm(120))
    
    itens.append({
        'nome': nome,
        'foto': foto_word,
        'analise': texto_analise
    })

# Gera o Word final preenchido
doc.render({'itens': itens})
doc.save("Relatorio_Final.docx")
