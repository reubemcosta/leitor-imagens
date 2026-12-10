import glob
import os
from PIL import Image
import pytesseract

arquivos = glob.glob('imagens/*.*')

with open('relatorio.md', 'w', encoding='utf-8') as relatorio:
    relatorio.write('# Relatório de Leitura de Imagens\n\n')
    
    for caminho in arquivos:
        nome = os.path.basename(caminho)
        try:
            texto = pytesseract.image_to_string(Image.open(caminho), lang='por')
            relatorio.write(f'## Arquivo: {nome}\n')
            relatorio.write(f'```\n{texto.strip()}\n```\n\n')
        except Exception as erro:
            relatorio.write(f'## Arquivo: {nome}\nErro ao ler: {erro}\n\n')
