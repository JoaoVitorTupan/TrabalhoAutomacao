import os
import pandas as pd
from openpyxl import load_workbook

def processar_arquivos():
    caminho_pasta_xlsx = 'C:/Users/rafae/Downloads/vendas_por_periodo_R00/Source'
    
    if not os.path.exists(caminho_pasta_xlsx):
        raise FileNotFoundError(f"O caminho especificado '{caminho_pasta_xlsx}' não foi encontrado.")

    caminho_pasta_consolidado = os.path.join(os.path.dirname(caminho_pasta_xlsx), 'Consolidado')
    os.makedirs(caminho_pasta_consolidado, exist_ok=True)

    arquivos = [arquivo for arquivo in os.listdir(caminho_pasta_xlsx) if arquivo.lower().endswith('.xlsx')]
    
    if not arquivos:
        print("Nenhum arquivo .xlsx foi encontrado na pasta.")
        return

    dfs = []  
    contagem_total_linhas = 0

    for arquivo in arquivos:
        caminho_arquivo = os.path.join(caminho_pasta_xlsx, arquivo)
        
        try:
            nome_arquivo = os.path.splitext(arquivo)[0]
            wb = load_workbook(caminho_arquivo)
            ws = wb.active

            ws.insert_cols(1)
            ws.cell(row=1, column=1).value = "Nome do Arquivo"
            
            for linha in range(2, ws.max_row + 1):
                ws.cell(row=linha, column=1).value = nome_arquivo
            
            wb.save(caminho_arquivo)

            df = pd.read_excel(caminho_arquivo, engine='openpyxl')
            dfs.append(df)
            
            num_linhas = len(df)
            contagem_total_linhas += num_linhas

            print(f"Arquivo processado: {arquivo} | Linhas: {num_linhas}")

        except Exception as e:
            print(f"Erro ao processar o arquivo {arquivo}: {e}")

    if dfs:
        df_consolidado = pd.concat(dfs, ignore_index=True)
        caminho_arquivo_consolidado = os.path.join(caminho_pasta_consolidado, 'consolidado.xlsx')
        df_consolidado.to_excel(caminho_arquivo_consolidado, index=False, engine='openpyxl')

        print(f"\nProcesso concluído! Total de linhas consolidadas: {contagem_total_linhas}")
        print(f"Arquivo consolidado salvo em: {caminho_arquivo_consolidado}")
    else:
        print("Nenhum arquivo foi consolidado.")

if __name__ == "__main__":
    processar_arquivos()
