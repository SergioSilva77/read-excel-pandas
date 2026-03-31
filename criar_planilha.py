import pandas as pd

def criar_planilha(nome_arquivo='exemplo.xlsx'):
    """
    Cria uma nova planilha Excel com dados iniciais.
    """
    df = pd.DataFrame({
        'Nome': ['Ana', 'Bruno', 'Carlos'],
        'Idade': [25, 30, 35],
        'Cidade': ['São Paulo', 'Rio de Janeiro', 'Belo Horizonte']
    })
    
    # Salvar o DataFrame no arquivo Excel
    # engine='openpyxl' é necessário para arquivos .xlsx
    df.to_excel(nome_arquivo, index=False, engine='openpyxl')
    print(f"Planilha '{nome_arquivo}' criada com sucesso!")

if __name__ == "__main__":
    criar_planilha()
