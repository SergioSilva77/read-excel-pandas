import pandas as pd

def ler_todas_abas(nome_arquivo='exemplo.xlsx'):
    """
    Lê o conteúdo de todas as abas presentes no Excel e exibe na tela.
    """
    try:
        # Carregar todas as abas (sheet_name=None retorna um dicionário)
        planilhas = pd.read_excel(nome_arquivo, sheet_name=None, engine='openpyxl')
        
        print(f"Lendo todas as abas de '{nome_arquivo}':")
        for nome_aba, df_conteudo in planilhas.items():
            print(f"\n--- Conteúdo da Aba: {nome_aba} ---")
            print(df_conteudo)
            
    except FileNotFoundError:
        print(f"Erro: O arquivo '{nome_arquivo}' não foi encontrado.")

if __name__ == "__main__":
    ler_todas_abas()
