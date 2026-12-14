import pandas as pd
import numpy as np
from pathlib import Path
from dateutil import parser
from openpyxl.styles import PatternFill, Border, Side, Font
from openpyxl.utils import get_column_letter

# Dicionário de meses para números
MESES = {
    'janeiro': '01',
    'fevereiro': '02',
    'março': '03',
    'abril': '04',
    'maio': '05',
    'junho': '06',
    'julho': '07',
    'agosto': '08',
    'setembro': '09',
    'outubro': '10',
    'novembro': '11',
    'dezembro': '12'
}

def formatar_valores(df):
    """Converte colunas de valores para numéricos sem alterar separadores"""
    for col in ['Crédito', 'Débito', 'Saldo']:
        if col in df.columns:
            try:
                # Verifica se já são numéricos, senão tenta converter
                if not np.issubdtype(df[col].dtype, np.number):
                    df[col] = pd.to_numeric(df[col], errors='coerce')
                
                # Zera valores muito pequenos
                df[col] = df[col].apply(lambda x: 0 if pd.notna(x) and abs(x) < 0.0001 else x)
            except Exception as e:
                print(f" Erro ao formatar coluna {col}: {e}")
                df[col] = np.nan
    return df

def carregar_depara(pasta_entrada):
    """Carrega a planilha de depara"""
    caminho_depara = pasta_entrada / "base_depara.xlsx"
    try:
        depara = pd.read_excel(caminho_depara)
        print(" Planilha de depara carregada com sucesso")
        return depara
    except Exception as e:
        print(f" Erro ao carregar planilha de depara: {e}")
        return None

def processar_descricao_itau(texto, depara):
    try:
        texto = str(texto).upper()
        termos = depara.iloc[:, 0].dropna().astype(str)

        # Busca o último termo contido no texto (semelhante ao PROCV reverso do Excel)
        termo_encontrado = ''
        for termo in termos:
            if termo.upper() in texto:
                termo_encontrado = termo.upper()
        return termo_encontrado if termo_encontrado else texto.strip()
    except Exception as e:
        print(f" Erro ao processar descrição Itaú: {e}")
        return texto


# def processar_descricao_itau(texto, depara):
    try:
        texto = str(texto).strip()
        for termo in depara.iloc[:, 0].dropna().astype(str):
            if termo.lower() in texto.lower():
                return termo  # texto encontrado da base
        return texto
    except Exception as e:
        print(f" Erro ao processar descrição Itaú: {e}")
        return texto

def normalizar(texto):
    return ' '.join(str(texto).upper().strip().split())  # Remove espaços duplos, padroniza

def processar_classificacao_itau(descricao, depara):
    try:
        desc_norm = normalizar(descricao)
        base = depara[[depara.columns[0], depara.columns[1]]].dropna()
        base[depara.columns[0]] = base[depara.columns[0]].apply(normalizar)
        match = base[base.iloc[:, 0] == desc_norm]
        if not match.empty:
            return match.iloc[0, 1]
        return ''
    except Exception as e:
        print(f" Erro ao processar classificação Itaú: {e}")
        return ''

def processar_itau(df, depara):
    print(f" Colunas encontradas em Itau: {df.columns.tolist()}")

    try:
        # Procurar linha onde a primeira célula é 'Data'
        idx_data = df[df.iloc[:, 0].astype(str).str.strip().str.upper() == "DATA"].index

        if not idx_data.empty:
            start_row = idx_data[0]
            df.columns = df.iloc[start_row]
            df = df.iloc[start_row + 1:].copy()
        else:
            # Se não encontrar "Data", começa da linha 9 como fallback
            df.columns = df.iloc[9]
            df = df.iloc[10:].copy()

        df = df.dropna(how='all')  # Remove linhas completamente vazias
        df['Data'] = pd.to_datetime(df['Data'], dayfirst=True, errors='coerce').dt.strftime('%d/%m/%Y')
        df['Crédito'] = df['Valor (R$)'].where(df['Valor (R$)'] > 0, 0)
        df['Débito'] = df['Valor (R$)'].where(df['Valor (R$)'] < 0, 0).abs()
        
        # Monta a descrição original completa
        df['Texto_Completo'] = df['Lançamento'].fillna('').str.upper().str.strip()

        # Descrição preliminar com base no depara (como no PROC do Excel)
        df['Descricao_Localizada'] = df['Texto_Completo'].apply(lambda x: processar_descricao_itau(x, depara))

        # Se for PIX TRANSF, forçamos EMPRESA MODELO ou padrão. Senão, usamos a localizada
        def descricao_final(row):
            if "PIX TRANSF" in row['Texto_Completo']:
             return "PIX TRANSF EMPRESA MODELO" if "EMPRESA MODELO" in row['Texto_Completo'] else "PIX TRANSF"
            return row['Descricao_Localizada']

        df['Descrição'] = df.apply(descricao_final, axis=1)

        # Classificação por PROCV exato
        df['Classif.FC'] = df['Descrição'].apply(lambda x: processar_classificacao_itau(x, depara))
        df['Saldo'] = pd.to_numeric(df['Saldo (R$)'], errors='coerce')
        df = df[['Data', 'Descrição', 'Crédito', 'Débito', 'Saldo', 'Classif.FC']]
        
        
        # Remover linhas após a última data válida
        if not df.empty:
            last_valid_idx = df[df['Data'] != ''].index.max()
            df = df.loc[:last_valid_idx]
        

        return formatar_valores(df)
    except Exception as e:
        print(f" Erro ao processar Itaú: {e}")
        return pd.DataFrame()

def processar_descricao_santander(texto, depara):
    try:
        texto = str(texto).strip()
        for termo in depara.iloc[:, 4].dropna().astype(str):
            if termo.lower() in texto.lower():
                return termo
        return texto
    except Exception as e:
        print(f" Erro ao processar descrição Santander: {e}")
        return texto

def processar_classificacao_santander(texto, depara):
    try:
        texto = str(texto).strip()
        for idx, termo in depara.iloc[:, 4].dropna().astype(str).items():
            if termo.lower() in texto.lower():
                return depara.iloc[idx, 5]
        return ''
    except Exception as e:
        print(f" Erro ao processar classificação Santander: {e}")
        return ''

def processar_santander(df, depara):
    print(f" Colunas encontradas em Santander: {df.columns.tolist()}")

    def tratar_data(texto):
        try:
            if pd.isna(texto):
                return ''
            texto = str(texto).strip()
            if ',' in texto:
                texto = texto.split(',')[1].strip()

            for mes, num in MESES.items():
                texto = texto.lower().replace(mes, num)

            texto = texto.replace(' de ', '/').replace(' ', '')
            data = parser.parse(texto, dayfirst=True)
            return data.strftime('%d/%m/%Y')
        except Exception as e:
            print(f" Erro ao tratar data '{texto}': {e}")
            return ''

    try:
        # ➤ Localizar linha que contém o cabeçalho real
        header_keywords = ["data", "descrição", "crédito (r$)", "débito (r$)"]
        for i, row in df.iterrows():
            row_normalized = row.astype(str).str.strip().str.lower().tolist()
            if all(keyword in row_normalized for keyword in header_keywords):
                df.columns = df.iloc[i]
                df = df.iloc[i + 1:].copy()
                break
        else:
            raise ValueError("Cabeçalho com colunas 'Data, Descrição, Crédito (R$), Débito (R$)' não encontrado.")

        df = df.dropna(how='all')

        # ➤ Tratar e formatar datas
        df['Data'] = df['Data'].astype(str).apply(tratar_data)

        # Manter colunas e renomear
        df['Crédito'] = pd.to_numeric(df['Crédito (R$)'], errors='coerce').fillna(0)
        df['Débito'] = pd.to_numeric(df['Débito (R$)'], errors='coerce').fillna(0)
        df['Saldo'] = df['Crédito'] - df['Débito']

        # Descrição (proc reverso tipo localizar)
        def localizar_descricao(texto):
            texto = str(texto).upper()
            termos = depara.iloc[:, 4].dropna().astype(str)
            termo_encontrado = ''
            for termo in termos:
                if termo.upper() in texto:
                    termo_encontrado = termo.upper()
            return termo_encontrado if termo_encontrado else texto.strip()

        df['Descricao_Original'] = df['Descrição'].astype(str)
        df['Descrição'] = df['Descricao_Original'].apply(localizar_descricao)

        # Classificação exata tipo PROCV
        def classificar_fc(descricao):
            descricao = descricao.strip().upper()
            base = depara[[depara.columns[4], depara.columns[5]]].dropna()
            base[depara.columns[4]] = base[depara.columns[4]].astype(str).str.upper().str.strip()
            match = base[base.iloc[:, 0] == descricao]
            if not match.empty:
                return match.iloc[0, 1]
            return ''

        df['Classif.FC'] = df['Descrição'].apply(classificar_fc)

        # Organizar colunas finais
        df = df[['Data', 'Descrição', 'Crédito', 'Débito', 'Saldo', 'Classif.FC']]

        # Remover linhas sem data e ordenar da mais antiga para mais recente
        df = df[df['Data'] != '']
        df['Data'] = pd.to_datetime(df['Data'], dayfirst=True, errors='coerce')
        df = df.sort_values(by='Data')  # crescente
        df['Data'] = df['Data'].dt.strftime('%d/%m/%Y')

        print(f" Santander processado com {len(df)} linhas.")
        return formatar_valores(df)

    except Exception as e:
        print(f" Erro ao processar Santander: {e}")
        return pd.DataFrame()


def processar_descricao_bb(texto, depara):
    """Processa a descrição para BB usando a base de depara"""
    try:
        if pd.isna(texto) or str(texto).strip() == '':
            return ''
        
        texto = str(texto).strip()
        # Procura o texto na coluna I da base depara e retorna a coluna J
        match = depara[depara.iloc[:, 8].astype(str).str.contains(texto, case=False, na=False)]
        if not match.empty:
            return match.iloc[0, 9]
        return texto
    except Exception as e:
        print(f" Erro ao processar descrição BB: {e}")
        return texto

def processar_classificacao_bb(texto, depara):
    """Processa a classificação para BB usando a base de depara"""
    try:
        if pd.isna(texto) or str(texto).strip() == '':
            return ''
        
        texto = str(texto).strip()
        # Procura o texto na coluna J da base depara e retorna a coluna K
        match = depara[depara.iloc[:, 9].astype(str).str.contains(texto, case=False, na=False)]
        if not match.empty:
            return match.iloc[0, 10]
        return ''
    except Exception as e:
        print(f" Erro ao processar classificação BB: {e}")
        return ''

def processar_bb(df, depara):
    print(f" Colunas encontradas em BB: {df.columns.tolist()}")

    # Função segura para converter valores com ponto como milhar e vírgula como decimal
    def converter_valor(valor):
        if pd.isna(valor):
            return np.nan
        valor_str = str(valor).strip().replace('.', '').replace(',', '.')
        try:
            return float(valor_str)
        except:
            return np.nan

    try:
        df = df.dropna(how='all')  # Remove linhas completamente vazias
        df['Data'] = pd.to_datetime(df['Data'], dayfirst=True, errors='coerce').dt.strftime('%d/%m/%Y')

        # Conversão correta e segura do valor
        df['Valor R$ '] = df['Valor R$ '].apply(converter_valor)

        # Identificar linhas de saldo (que contêm "S A L D O" no histórico)
        is_saldo = df['Historico'].str.contains('S A L D O', case=False, na=False)

        # Processar crédito e débito (apenas para não saldos)
        df['Crédito'] = np.where(
            is_saldo,
            np.nan,
            df.apply(lambda x: x['Valor R$ '] if x['Inf.'] == 'C' else 0, axis=1)
        )
        df['Débito'] = np.where(
            is_saldo,
            np.nan,
            df.apply(lambda x: x['Valor R$ '] if x['Inf.'] == 'D' else 0, axis=1).abs()
        )

        # Processar descrição usando a base de depara
        df['Descrição'] = df['Historico'].apply(lambda x: processar_descricao_bb(x, depara))

        # Adicionar classificação
        df['Classif.FC'] = df['Descrição'].apply(lambda x: processar_classificacao_bb(x, depara))

        # Processar saldo - pega o valor da linha que contém "S A L D O"
        df['Saldo'] = np.where(
            is_saldo,
            df['Valor R$ '],
            np.nan
        )

        # Selecionar colunas finais
        df = df[['Data', 'Descrição', 'Crédito', 'Débito', 'Saldo', 'Classif.FC']]

        # Remover linhas após a última data válida
        if not df.empty:
            last_valid_idx = df[df['Data'] != ''].index.max()
            df = df.loc[:last_valid_idx]

        return formatar_valores(df)
    except Exception as e:
        print(f" Erro ao processar BB: {e}")
        return pd.DataFrame()

termos_usd = ["CLIENTE MODELO", "FORNECEDOR EXEMPLO"]

def processar_usd(df, termos_depara, depara_completo):
    print(f" Colunas encontradas em Extrato_USD: {df.columns.tolist()}")

    # Verificação robusta das colunas necessárias
    required_columns = ['Value Date', 'Amount USD', 'Sender / Beneficiary', 'Description']
    missing_cols = [col for col in required_columns if col not in df.columns]
    if missing_cols:
        print(f" Colunas faltantes no extrato USD: {missing_cols}")
        return pd.DataFrame()

    def extrair_termo(texto):
        if pd.isna(texto) or str(texto).strip() == '':
            return ""
        texto = str(texto)
        termos_encontrados = [termo for termo in termos_depara if termo in texto]
        return termos_encontrados[-1] if termos_encontrados else ""

    try:
        df = df.copy()

        # Identificar linhas de saldo
        is_saldo = (
            (df['Sender / Beneficiary'].isna() | (df['Sender / Beneficiary'].astype(str).str.strip() == '')) &
            (df['Description'].isna() | (df['Description'].astype(str).str.strip() == ''))
        )

        # Converter e tratar colunas
        df['Termo_Extraido'] = df['Sender / Beneficiary'].apply(extrair_termo)
        df['Data'] = pd.to_datetime(df['Value Date'], errors='coerce').dt.strftime('%d/%m/%Y')
        df['Amount USD'] = pd.to_numeric(df['Amount USD'], errors='coerce')

        df['Crédito (R$)'] = np.where(is_saldo, np.nan, df['Amount USD'].where(df['Amount USD'] > 0, 0))
        df['Débito (R$)'] = np.where(is_saldo, np.nan, df['Amount USD'].where(df['Amount USD'] < 0, 0).abs())

        df['Descrição'] = np.where(
            is_saldo,
            'SALDO',
            df['Termo_Extraido'].astype(str) + ' ' + df['Description'].astype(str)
        )

        df['Saldo'] = np.where(is_saldo, df['Amount USD'], np.nan)
        df['Descrição'] = df['Descrição'].str.strip()

        # Selecionar colunas finais
        result_df = df[['Data', 'Descrição', 'Crédito (R$)', 'Débito (R$)', 'Saldo']].copy()
        result_df = result_df[result_df['Data'] != '']

        # Simular PROCV para preencher Classif.FC1 usando colunas N (13) e O (14)
        try:
            depara_usd = depara_completo[[depara_completo.columns[13], depara_completo.columns[14]]].dropna()
            depara_usd.columns = ['Chave', 'Resultado']

            # Normaliza os textos para evitar erros de comparação
            depara_usd['Chave'] = depara_usd['Chave'].astype(str).str.upper().str.strip()
            result_df['ChaveBusca'] = result_df['Descrição'].astype(str).str.upper().str.strip()

            # Aplica mapeamento
            mapa = dict(zip(depara_usd['Chave'], depara_usd['Resultado']))
            result_df['Classif.FC1'] = result_df['ChaveBusca'].map(mapa).fillna('')

            # Remove a coluna auxiliar
            result_df.drop(columns=['ChaveBusca'], inplace=True)

        except Exception as e:
            print(f" Erro ao aplicar Classif.FC1 via depara USD: {e}")
            result_df['Classif.FC1'] = ''

        return formatar_valores(result_df)

    except Exception as e:
        print(f" Erro ao processar USD: {e}")
        import traceback
        traceback.print_exc()
        return pd.DataFrame()

def aplicar_formato_excel(writer, df, sheet_name):
    try:
        workbook = writer.book
        worksheet = writer.sheets[sheet_name]
        
        # Estilos
        header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
        thin_border = Border(left=Side(style='thin'), 
                            right=Side(style='thin'), 
                            top=Side(style='thin'), 
                            bottom=Side(style='thin'))
        font = Font(name='Calibri', size=11)
        
        # Formato numérico para milhares com 2 decimais e R$
        money_format = '#,##0.00;[Red]-#,##0.00'
        
        # Aplicar formatação ao cabeçalho
        for col_num, value in enumerate(df.columns.values):
            cell = worksheet.cell(row=1, column=col_num+1)
            cell.fill = header_fill
            cell.font = font
            cell.border = thin_border
        
        # Aplicar formatação às células de dados
        for row in worksheet.iter_rows(min_row=2, max_row=worksheet.max_row, max_col=worksheet.max_column):
            for cell in row:
                cell.border = thin_border
                cell.font = font
                
                # Aplicar formato monetário para colunas de valores
                col_letter = get_column_letter(cell.column)
                if col_letter in ['C', 'D', 'E']:  # Colunas C, D, E (Crédito, Débito, Saldo)
                    if pd.isna(cell.value):
                        cell.value = None  # Limpar células vazias
                    elif isinstance(cell.value, (int, float)):
                        cell.number_format = money_format
        
        # Adicionar filtros
        worksheet.auto_filter.ref = worksheet.dimensions
        
        # Ajustar largura das colunas
        for i, col in enumerate(df.columns):
            # Largura baseada no conteúdo ou cabeçalho
            if df[col].dtype in [np.float64, np.int64]:
                # Para colunas numéricas, largura fixa para valores formatados
                column_len = 12
            else:
                column_len = max(df[col].astype(str).map(len).max(), len(col)) + 2
            worksheet.column_dimensions[get_column_letter(i+1)].width = column_len
            
    except Exception as e:
        print(f" Erro ao aplicar formatação Excel para {sheet_name}: {e}")

def identificar_e_processar(df, nome_arquivo, depara):
    try:
        nome_arquivo_lower = nome_arquivo.lower()
        if 'santander' in nome_arquivo_lower:
            return processar_santander(df, depara)
        elif 'itau' in nome_arquivo_lower:
            return processar_itau(df, depara)
        elif 'bb' in nome_arquivo_lower:
            return processar_bb(df, depara)
        elif 'usd' in nome_arquivo_lower:
         return processar_usd(df, termos_usd, depara)
        else:
            raise ValueError(f"Tipo de extrato não reconhecido: {nome_arquivo}")
    except Exception as e:
        print(f" Erro ao identificar e processar {nome_arquivo}: {e}")
        return pd.DataFrame()

def processar_arquivos(pasta_entrada, arquivos, depara):
    resultados = {}
    for arquivo in arquivos:
        try:
            print(f"\n Processando arquivo: {arquivo}")
            caminho = pasta_entrada / arquivo
            df = pd.read_excel(caminho)
            df_padronizado = identificar_e_processar(df, arquivo, depara)
            nome_banco = arquivo.split('_')[1].split('.')[0]
            resultados[nome_banco] = df_padronizado
            print(f" O DataFrame processado de {arquivo} possui {len(df_padronizado)} linhas.")
        except Exception as e:
            print(f" Erro ao processar {arquivo}: {e}")
            resultados[arquivo.split('_')[1].split('.')[0]] = pd.DataFrame()
    return resultados

#def salvar_consolidado(resultados, caminho_saida):
    try:
        caminho_saida.parent.mkdir(parents=True, exist_ok=True)
        resultados = {k: v for k, v in resultados.items() if not v.empty}
        
        if not resultados:
            print(" Todos os DataFrames estão vazios. Nenhum arquivo será salvo.")
            return
        
        with pd.ExcelWriter(caminho_saida, engine='openpyxl', mode='w') as writer:
            for nome_banco, df in resultados.items():
                df.to_excel(writer, sheet_name=nome_banco, index=False)
                aplicar_formato_excel(writer, df, nome_banco)
        
        print(f"\n Arquivo consolidado salvo em: {caminho_saida}")
    except Exception as e:
        print(f" Erro ao salvar consolidado: {e}")

def salvar_consolidado(resultados, caminho_saida):
    import gc
    try:
        caminho_saida.parent.mkdir(parents=True, exist_ok=True)
        resultados = {k: v for k, v in resultados.items() if not v.empty}

        if not resultados:
            print(" Todos os DataFrames estão vazios. Nenhum arquivo será salvo.")
            return

        print(f"\n Salvando consolidado em: {caminho_saida}")

        #with pd.ExcelWriter(caminho_saida, engine='openpyxl', mode='w') as writer:
        writer = pd.ExcelWriter(caminho_saida, engine='openpyxl', mode='w')
        for nome_banco, df in resultados.items():
                df.to_excel(writer, sheet_name=nome_banco, index=False)
                aplicar_formato_excel(writer, df, sheet_name=nome_banco)


        writer.close()     # Fecha manualmente
        del writer         # Deleta referência do writer
        gc.collect()       # Força o coletor de lixo a liberar recursos

        print(f" Arquivo salvo e liberado para edição.")
        
    except Exception as e:
        print(f" Erro ao salvar consolidado: {e}")


def main():
    try:
        PASTA_ENTRADA = Path(__file__).resolve().parent / "Extratos"
        ARQUIVO_SAIDA = PASTA_ENTRADA / "Consolidado" / "Extratos_Consolidados.xlsx"
        ARQUIVOS = [
            "Extrato_Santander.xlsx",
            "Extrato_Itau.xlsx",
            "Extrato_BB.xlsx",
            "Extrato_USD.xlsx"
        ]
        
        # Carregar base de depara
        depara = carregar_depara(PASTA_ENTRADA)
        if depara is None:
            print(" Continuando sem base de depara, algumas classificações podem ficar vazias")
        
        resultados = processar_arquivos(PASTA_ENTRADA, ARQUIVOS, depara)
        print("\nSalvando arquivo consolidado...")
        salvar_consolidado(resultados, ARQUIVO_SAIDA)
        print("\nProcessamento concluído!")
    except Exception as e:
        print(f" Erro no processamento principal: {e}")

if __name__ == "__main__":
    main()
