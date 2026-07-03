import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# ==========================================
# 1. Leitura Auxiliar da DSV (Extração Rápida)
# ==========================================
arquivo_schenker = 'Copy of Lista FTEs Consolidada DSV - SCHENKER 24.04.xlsx'
dsv_df = pd.read_excel(arquivo_schenker, sheet_name='Employees')

# Limpando e preparando os dados da DSV
dsv_df['E-mail_clean'] = dsv_df['E-mail'].astype(str).str.lower().str.strip()
dsv_sub = dsv_df[['Full Name', 'E-mail_clean', 'Líder Direto', 'Manager', 'Status']].copy()
dsv_sub = dsv_sub.drop_duplicates(subset='E-mail_clean')
dsv_sub['OBS'] = np.where(dsv_sub['Status'].astype(str).str.lower().str.contains('active'), 'Ativo', 'Inativo')

# ==========================================
# 2. Carregando a Siguimoto com Openpyxl (Mantém Formatação)
# ==========================================
arquivo_siguimoto = '2022 ULTIMA ATUALIZAÇÃO HIERARQUIA.xlsx'
wb = load_workbook(arquivo_siguimoto) # Abre o arquivo original
ws = wb['USER LIST ATIVOS']           # Foca apenas na aba desejada

# Mapeamento do número da coluna no Excel (A=1, B=2, etc.)
col_map = {
    'Full Name': 4,       # Coluna D
    'EmailAddress': 5,    # Coluna E
    'Gestor': 7,          # Coluna G
    'Gerente': 8,         # Coluna H
    'BRANCH MANAGER': 9,  # Coluna I
    'Branch': 10,         # Coluna J
    'Dept': 11,           # Coluna K
    'OBS': 12             # Coluna L
}

# Criamos a cor Amarela padrão para usar no código
yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

# ==========================================
# 3. Mapeando quem já está na Siguimoto
# ==========================================
# O Excel muitas vezes acha que tem 1 milhão de linhas preenchidas por causa de formatações. 
# Precisamos descobrir qual é a última linha REAL com dados e guardar qual e-mail está em qual linha.
existing_emails = {}
real_max_row = 2

for row_idx in range(3, ws.max_row + 1):
    email_val = ws.cell(row=row_idx, column=col_map['EmailAddress']).value
    nome_val = ws.cell(row=row_idx, column=col_map['Full Name']).value
    
    # Se a linha não tem nem e-mail e nem nome, consideramos como o fim real da tabela
    if email_val is None and nome_val is None:
        break
        
    real_max_row = row_idx
    if email_val:
        email_clean = str(email_val).lower().strip()
        existing_emails[email_clean] = row_idx


# ==========================================
# 4. Atualizando Dados e Inserindo Novos (Pintando de Amarelo)
# ==========================================
new_row_idx = real_max_row + 1 # Onde começaremos a colocar os novos funcionários

for _, dsv_row in dsv_sub.iterrows():
    email = str(dsv_row['E-mail_clean'])
    if email == 'nan':
        continue
    
    if email in existing_emails:
        # ---- REGRA DE ATUALIZAÇÃO ----
        # Se a pessoa já existe na Siguimoto, achamos a linha dela e alteramos a célula específica
        row_idx = existing_emails[email]
        
        # Gestor
        cell_gestor = ws.cell(row=row_idx, column=col_map['Gestor'])
        dsv_gestor = str(dsv_row['Líder Direto']).strip()
        if str(cell_gestor.value).strip() != dsv_gestor and pd.notna(dsv_row['Líder Direto']):
            cell_gestor.value = dsv_row['Líder Direto']
            cell_gestor.fill = yellow_fill # Pinta SOMENTE a célula alterada
            
        # Gerente
        cell_gerente = ws.cell(row=row_idx, column=col_map['Gerente'])
        dsv_gerente = str(dsv_row['Manager']).strip()
        if str(cell_gerente.value).strip() != dsv_gerente and pd.notna(dsv_row['Manager']):
            cell_gerente.value = dsv_row['Manager']
            cell_gerente.fill = yellow_fill
            
        # Branch Manager
        cell_bm = ws.cell(row=row_idx, column=col_map['BRANCH MANAGER'])
        if str(cell_bm.value).strip() != 'Fausto':
            cell_bm.value = 'Fausto'
            cell_bm.fill = yellow_fill
            
        # Branch e Dept
        for col_name in ['Branch', 'Dept']:
            cell = ws.cell(row=row_idx, column=col_map[col_name])
            if str(cell.value).strip().upper() != 'CUS':
                cell.value = 'CUS'
                cell.fill = yellow_fill
                
        # OBS (Status)
        cell_obs = ws.cell(row=row_idx, column=col_map['OBS'])
        dsv_obs = str(dsv_row['OBS'])
        if str(cell_obs.value).strip() != dsv_obs:
            cell_obs.value = dsv_row['OBS']
            cell_obs.fill = yellow_fill
            
    else:
        # ---- REGRA DE INSERÇÃO ----
        # Se não existe na Siguimoto, jogamos lá no final e pintamos tudo de amarelo
        ws.cell(row=new_row_idx, column=col_map['Full Name'], value=dsv_row['Full Name']).fill = yellow_fill
        ws.cell(row=new_row_idx, column=col_map['EmailAddress'], value=dsv_row['E-mail_clean']).fill = yellow_fill
        ws.cell(row=new_row_idx, column=col_map['Gestor'], value=dsv_row['Líder Direto']).fill = yellow_fill
        ws.cell(row=new_row_idx, column=col_map['Gerente'], value=dsv_row['Manager']).fill = yellow_fill
        ws.cell(row=new_row_idx, column=col_map['BRANCH MANAGER'], value='Fausto').fill = yellow_fill
        ws.cell(row=new_row_idx, column=col_map['Branch'], value='CUS').fill = yellow_fill
        ws.cell(row=new_row_idx, column=col_map['Dept'], value='CUS').fill = yellow_fill
        ws.cell(row=new_row_idx, column=col_map['OBS'], value=dsv_row['OBS']).fill = yellow_fill
        
        new_row_idx += 1 # Prepara a próxima linha vazia

# ==========================================
# 5. Regra de Sinalização (Sumiu da Base mas é CUS)
# ==========================================
dsv_emails_set = set(dsv_sub['E-mail_clean'].tolist())
for email, row_idx in existing_emails.items():
    if email not in dsv_emails_set:
        cell_branch = ws.cell(row=row_idx, column=col_map['Branch'])
        cell_dept = ws.cell(row=row_idx, column=col_map['Dept'])
        
        # Se for um caso a ser analisado, pinta do começo até a coluna OBS de amarelo.
        if str(cell_branch.value).strip().upper() == 'CUS' or str(cell_dept.value).strip().upper() == 'CUS':
            for col in range(1, 13):
                ws.cell(row=row_idx, column=col).fill = yellow_fill

# ==========================================
# 6. Salvando o Arquivo
# ==========================================
nome_arquivo_saida = "Base_Siguimoto_Formatacao_Preservada.xlsx"
wb.save(nome_arquivo_saida)

print(f"Sucesso! Arquivo gerado: {nome_arquivo_saida}")