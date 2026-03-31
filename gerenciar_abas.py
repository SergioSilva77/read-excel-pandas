import pandas as pd
from openpyxl import load_workbook

def criar_aba(nome_arquivo='exemplo.xlsx', nome_aba='Vendas'):
    """
    Cria uma nova aba (tab) no arquivo Excel existente sem sobrescrever os dados.
    """
    try:
        # Criar dados para a nova aba
        df_vendas = pd.DataFrame({
            'Data': ['2026-03-01', '2026-03-02'],
            'Produto': ['Notebook', 'Smartphone'],
            'Valor': [5000, 2500]
        })
        
        # Abrir o arquivo para adição de abas
        with pd.ExcelWriter(nome_arquivo, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df_vendas.to_excel(writer, sheet_name=nome_aba, index=False)
            
        print(f"Aba '{nome_aba}' adicionada com sucesso ao arquivo '{nome_arquivo}'!")
        
    except FileNotFoundError:
        print(f"Erro: O arquivo '{nome_arquivo}' não foi encontrado.")

def listar_abas(nome_arquivo='exemplo.xlsx'):
    """
    Lista todas as abas presentes no Excel.
    """
    try:
        # Carregar o workbook apenas para leitura de nomes de abas
        excel_file = pd.ExcelFile(nome_arquivo, engine='openpyxl')
        
        print(f"Abas encontradas em '{nome_arquivo}':")
        for nome in excel_file.sheet_names:
            print(f"- {nome}")
            
    except FileNotFoundError:
        print(f"Erro: O arquivo '{nome_arquivo}' não foi encontrado.")

if __name__ == "__main__":
    criar_aba()
    listar_abas()
