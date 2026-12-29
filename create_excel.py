import pandas as pd
import os

# Dados fictícios: substitua pelos seus clientes na planilha gerada (ela não vai para o Git)
data = [
    ["00000000000001", "EMPRESA EXEMPLO UM LTDA", 420.00, "Serviços de Contabilidade e Departamento Pessoal"],
    ["00000000000002", "EMPRESA EXEMPLO DOIS LTDA", 1300.00, "Serviços de Contabilidade e Departamento Pessoal"],
    ["00000000000003", "CONDOMINIO EXEMPLO", 3000.00, "Serviços de Contabilidade e Departamento Pessoal"]
]

df = pd.DataFrame(data, columns=["CNPJ", "Nome da empresa", "VALOR", "Discriminação dos Serviços"])
current_dir = os.path.dirname(os.path.abspath(__file__))
excel_path = os.path.join(current_dir, "clientes.xlsx")
df.to_excel(excel_path, index=False)
print(f"Arquivo clientes.xlsx criado com sucesso em: {excel_path}")
