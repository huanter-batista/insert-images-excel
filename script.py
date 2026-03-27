import os
from openpyxl import load_workbook
from openpyxl.drawing.image import Image

caminho_arquivo = "planilha.xlsx"
nome_da_aba = "COMPARTILHAR"
pasta_imagens = "evidencias/compartilhados"
coluna_insercao = "B"
altura_celula = 500

if not os.path.exists(caminho_arquivo):
    print(f"Erro: O arquivo {caminho_arquivo} não foi encontrado.")
    exit()

wb = load_workbook(caminho_arquivo)

if nome_da_aba in wb.sheetnames:
    ws = wb[nome_da_aba]
else:
    print(f"Erro: A aba '{nome_da_aba}' não existe. Abas encontradas: {wb.sheetnames}")
    exit()

imagens = sorted(
    [
        f
        for f in os.listdir(pasta_imagens)
        if f.lower().endswith((".png", ".jpg", ".jpeg"))
    ]
)

print(f"Inserindo {len(imagens)} imagens na aba '{nome_da_aba}'...")

for i, nome_img in enumerate(imagens):
    img_path = os.path.join(pasta_imagens, nome_img)

    try:
        img = Image(img_path)

        # Dimensões da imagem
        img.width = 500
        img.height = 500

        if i == 0:
            i = 1

        linha = i + 1
        celula = f"{coluna_insercao}{linha}"

        ws.add_image(img, celula)
        ws.row_dimensions[linha].height = altura_celula

    except Exception as e:
        print(f"Erro ao processar {nome_img}: {e}")

arquivo_final = "planilha_atualizada.xlsx"
wb.save(arquivo_final)

print(f"Sucesso! Arquivo salvo como: {arquivo_final}")
