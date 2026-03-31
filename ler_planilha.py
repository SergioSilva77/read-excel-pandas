import pandas as pd

def ler_planilha(nome_arquivo='exemplo.xlsx'):
    """
    Lê os dados da planilha Excel e os exibe.
    """
    try:
        # Carregar o DataFrame do arquivo Excel
        # engine='openpyxl' é recomendado para arquivos .xlsx
        df = pd.read_excel(nome_arquivo, engine='openpyxl')
        
        print(f"Conteúdo da planilha '{nome_arquivo}':")
        print(df)
        
    except FileNotFoundError:
        print(f"Erro: O arquivo '{nome_arquivo}' não foi encontrado.")

if __name__ == "__main__":
    ler_planilha()
