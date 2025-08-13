import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import locale
import os 
import sys

# --- ETAPA DE CONFIGURAÇÃO ---
try:
    locale.setlocale(locale.LC_TIME, 'pt_BR.UTF-8')
except locale.Error:
    locale.setlocale(locale.LC_TIME, 'Portuguese')

# --- DEFINIÇÃO DE NOMES E CAMINHOS ---
ENDERECO_DADOS = "c:/Users/FS RENTAL/Desktop/Iagoleal/www/AnaliseComercial/dados/COMERCIAL - contatos via wpp.xlsx"
PASTA_GRAFICOS = 'graficos'
ARQUIVO_RELATORIO = 'relatorio_analise.txt'

# --- NOMES DAS COLUNAS (JÁ NO PADRÃO LIMPO QUE SERÁ CRIADO) ---
# As variáveis agora guardam o nome que a coluna TERÁ APÓS a limpeza.
NOME_COLUNA_DATA = 'DATA'
NOME_COLUNA_ACOLHIMENTO = 'ACOLHIMENTO  REALIZADO'
NOME_COLUNA_PACIENTE = 'VIROU PACIENTE '
NOME_COLUNA_MOTIVO = 'MOTIVO DA DESISTÊNCIA'

# Guarda a saída padrão original (a tela do terminal)
stdout_original = sys.stdout 

# --- BLOCO PRINCIPAL DA ANÁLISE ---
try:
    # Cria a pasta de gráficos antes de tudo
    os.makedirs(PASTA_GRAFICOS, exist_ok=True)
    
    # Abre o arquivo de relatório em modo de escrita
    with open(ARQUIVO_RELATORIO, 'w', encoding='utf-8') as f:
        # Redireciona a saída para o arquivo de relatório
        sys.stdout = f
        
        print("="*50)
        print("RELATÓRIO DE ANÁLISE COMERCIAL")
        print(f"Gerado em: {pd.Timestamp.now().strftime('%d/%m/%Y às %H:%M:%S')}")
        print("="*50)

        # Lendo o arquivo UMA ÚNICA VEZ
        df = pd.read_excel(ENDERECO_DADOS)
        print("\n[+] Dados lidos com sucesso do arquivo Excel.")

        # LIMPEZA AUTOMÁTICA DOS NOMES DAS COLUNAS
        df.columns = df.columns.str.strip().str.replace('\n', ' ').str.upper().str.replace('?', '', regex=False)
        print("\n[+] Nomes de colunas limpos e padronizados:", list(df.columns))
        
        # PREPARAÇÃO DOS DADOS
        df[NOME_COLUNA_DATA] = pd.to_datetime(df[NOME_COLUNA_DATA], format='%d/%b', errors='coerce')
        df.dropna(subset=[NOME_COLUNA_DATA], inplace=True)
        df['ano_mes'] = df[NOME_COLUNA_DATA].dt.to_period('M')
        print("\n[+] Coluna de data processada.")

        # ANÁLISE NUMÉRICA
        print("\n--- 1. Total de Contatos por Mês ---")
        contatos_por_mes = df.groupby('ano_mes').size()
        print(contatos_por_mes)
        
        print("\n--- 2. Status do Acolhimento por Mês ---")
        acolhimento_por_mes = df.groupby('ano_mes')[NOME_COLUNA_ACOLHIMENTO].value_counts().unstack(fill_value=0)
        print(acolhimento_por_mes)
        
        print("\n--- 3. Conversão em Paciente por Mês ---")
        pacientes_por_mes = df.groupby('ano_mes')[NOME_COLUNA_PACIENTE].value_counts().unstack(fill_value=0)
        print(pacientes_por_mes)

        print("\n--- 4. Contagem Geral dos Motivos de Desistência ---")
        contagem_motivos = df[NOME_COLUNA_MOTIVO].value_counts()
        print(contagem_motivos)
        print("\n[+] Análises numéricas concluídas.")

    # Se tudo correu bem, restaura a saída e avisa o usuário no terminal
    sys.stdout = stdout_original
    print(f"Relatório de texto '{ARQUIVO_RELATORIO}' gerado com sucesso!")

    # GERAÇÃO DOS GRÁFICOS (ATUALIZADO)
    # GRÁFICO 1
    plt.figure(figsize=(10, 6)); 
    contatos_por_mes.plot(kind='bar', color='cornflowerblue'); 
    plt.title('Total de Contatos Recebidos por Mês'); 
    plt.xlabel('Mês/Ano'); plt.ylabel('Número de Contatos'); 
    plt.xticks(rotation=45, ha='right'); 
    plt.tight_layout(); 
    plt.savefig(os.path.join(PASTA_GRAFICOS, '01_total_contatos_mensal.png'), dpi=300); 
    plt.close()
    
    # GRÁFICO 2 (Atualizado para acolhimento)
    plt.figure(figsize=(10, 6)); 
    acolhimento_por_mes.plot(kind='bar', stacked=True, color=['lightgreen', 'tomato']); 
    plt.title('Status de Acolhimento por Mês'); 
    plt.xlabel('Mês/Ano'); plt.ylabel('Quantidade de Contatos'); 
    plt.xticks(rotation=45, ha='right'); 
    plt.legend(title='Acolhimento'); 
    plt.tight_layout(); 
    plt.savefig(os.path.join(PASTA_GRAFICOS, '02_status_acolhimento_mensal.png'), dpi=300); 
    plt.close()

    # GRÁFICO 3 (Atualizado para paciente)
    plt.figure(figsize=(10, 6)); 
    pacientes_por_mes.plot(kind='bar', stacked=True, color=['#33A1C9', '#F08080']); 
    plt.title('Conversão em Paciente por Mês'); 
    plt.xlabel('Mês/Ano'); plt.ylabel('Quantidade de Contatos'); 
    plt.xticks(rotation=45, ha='right'); 
    plt.legend(title='Virou Paciente?'); 
    plt.tight_layout(); 
    plt.savefig(os.path.join(PASTA_GRAFICOS, '03_conversao_paciente_mensal.png'), dpi=300); 
    plt.close()

    # GRÁFICO 4
    plt.figure(figsize=(10, 7)); 
    contagem_motivos.plot(kind='bar', color='skyblue'); 
    plt.title('Contagem Geral de Motivos de Desistência'); 
    plt.xlabel('Motivos'); plt.ylabel('Quantidade'); 
    plt.xticks(rotation=45, ha='right'); 
    plt.tight_layout(); 
    plt.savefig(os.path.join(PASTA_GRAFICOS, '04_contagem_geral_motivos.png'), dpi=300); 
    plt.close()
    
    print(f"Todos os 4 gráficos foram salvos na pasta '{PASTA_GRAFICOS}'.")
    print("\nAnálise completa!")

# Bloco 'except' corrigido e seguro
except Exception as e:
    sys.stdout = stdout_original
    print("--- OCORREU UM ERRO! ---")
    import traceback
    traceback.print_exc()