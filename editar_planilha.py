import pandas as pd

def editar_planilha(nome_arquivo='exemplo.xlsx'):
    """
    Carrega, edita e salva uma planilha Excel existente.
    """
    try:
        # Carregar a planilha existente
        df = pd.read_excel(nome_arquivo, engine='openpyxl')
        
        # Criar novos dados
        nova_linha = pd.DataFrame([{
            'Nome': 'Daniela',
            'Idade': 28,
            'Cidade': 'Porto Alegre'
        }])
        
        # Concatenar os novos dados
        df_editado = pd.concat([df, nova_linha], ignore_index=True)
        
        # Salvar as alterações
        df_editado.to_excel(nome_arquivo, index=False, engine='openpyxl')
        print(f"Planilha '{nome_arquivo}' editada e salva com sucesso!")
        
    except FileNotFoundError:
        print(f"Erro: O arquivo '{nome_arquivo}' não foi encontrado.")

if __name__ == "__main__":
    editar_planilha()
