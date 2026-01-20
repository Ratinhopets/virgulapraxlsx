import os
import pandas as pd
import shutil

# --- CONFIGURAÇÕES ---
caminho_raiz = r'C:\Users\alexandre.souza\Desktop\Nova pasta'
pasta_backup = os.path.join(caminho_raiz, 'Backup_Originais')
pasta_saida_xlsx = os.path.join(caminho_raiz, 'Arquivos_XLSX')

def converter_na_forca_bruta():
    # 1. Cria as pastas necessárias
    if not os.path.exists(caminho_raiz):
        print(f"Erro: Pasta {caminho_raiz} não encontrada.")
        return

    if not os.path.exists(pasta_backup):
        os.makedirs(pasta_backup)
    
    if not os.path.exists(pasta_saida_xlsx):
        os.makedirs(pasta_saida_xlsx)

    arquivos = [f for f in os.listdir(caminho_raiz) if f.endswith('.txt')]
    print(f"Processando {len(arquivos)} arquivos com método de limpeza linha-a-linha...")
    print("-" * 50)

    for arquivo in arquivos:
        caminho_txt = os.path.join(caminho_raiz, arquivo)
        caminho_bkp = os.path.join(pasta_backup, arquivo)
        
        try:
            # A. Faz Backup
            shutil.copy2(caminho_txt, caminho_bkp)

            # B. Leitura e Limpeza Manual (O segredo está aqui)
            dados_limpos = []
            
            with open(caminho_txt, 'r', encoding='latin-1') as f:
                for linha in f:
                    # Remove espaços em branco do começo/fim (\n)
                    linha_tratada = linha.strip()
                    
                    # Se a linha terminar com ponto e vírgula, remove ele!
                    # Isso resolve o erro "Expected X fields, saw Y"
                    if linha_tratada.endswith(';'):
                        linha_tratada = linha_tratada[:-1]
                    
                    # Separa os dados em colunas
                    colunas = linha_tratada.split(';')
                    dados_limpos.append(colunas)

            # C. Cria o DataFrame a partir da lista limpa
            # dtype=str garante que zeros à esquerda não sumam
            df = pd.DataFrame(dados_limpos, dtype=str)

            # D. Substituição (Ponto por Vírgula)
            # Verifica se o DataFrame não está vazio
            if not df.empty:
                for col in df.columns:
                    # Tenta substituir apenas se for coluna de texto/string
                    try:
                        df[col] = df[col].str.replace('.', ',', regex=False)
                    except:
                        pass # Se não for texto, ignora

            # E. Salva como XLSX
            nome_xlsx = os.path.splitext(arquivo)[0] + '.xlsx'
            caminho_final = os.path.join(pasta_saida_xlsx, nome_xlsx)

            # header=False e index=False para manter a aparência original
            df.to_excel(caminho_final, index=False, header=False)

            print(f"Sucesso: {nome_xlsx}")

        except Exception as e:
            print(f"ERRO CRÍTICO no arquivo {arquivo}: {e}")

    print("-" * 50)
    print("Concluído. Verifique a pasta 'Arquivos_XLSX'.")

if __name__ == "__main__":
    converter_na_forca_bruta()
