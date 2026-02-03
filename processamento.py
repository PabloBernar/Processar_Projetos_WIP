import pandas as pd
import openpyxl
import os
import glob
import subprocess
import sys
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# ==================== ETAPA 1: LIMPEZA DO ARQUIVO ====================

def limpar_arquivo_excel(caminho_entrada):
    """
    Remove caracteres especiais (= e ") das células PRESERVANDO vírgulas e pontos.
    """
    print("=" * 80)
    print("ETAPA 1: LIMPANDO ARQUIVO EXCEL")
    print("=" * 80)
    print(f"Lendo arquivo: {caminho_entrada}")

    # Carrega o workbook sem converter fórmulas
    wb = openpyxl.load_workbook(caminho_entrada, data_only=False)

    total_celulas_limpas = 0

    for sheet in wb.worksheets:
        print(f"Processando aba: {sheet.title}")

        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is not None:
                    valor = cell.value

                    # Se for string que começa com = ou contém ", limpa
                    if isinstance(valor, str):
                        # Verifica se precisa limpar
                        if valor.startswith('=') or '"' in valor:
                            # Remove apenas = do início e " das extremidades
                            novo_valor = valor

                            # Remove = do início
                            if novo_valor.startswith('='):
                                novo_valor = novo_valor[1:]

                            # Remove aspas das extremidades (mantém as do meio se houver)
                            if novo_valor.startswith('"') and novo_valor.endswith('"'):
                                novo_valor = novo_valor[1:-1]

                            # Atualiza apenas se mudou
                            if novo_valor != valor:
                                cell.value = novo_valor
                                total_celulas_limpas += 1

                    # NÃO força formato de texto - deixa o openpyxl decidir
                    # Isso evita problemas com conversão de números

    print(f"Total de células limpas: {total_celulas_limpas}")

    # Salva arquivo temporário limpo
    caminho_temp = caminho_entrada.replace('.xlsx', '_LIMPO_TEMP.xlsx')
    wb.save(caminho_temp)
    print(f"Arquivo limpo salvo temporariamente: {caminho_temp}\n")

    return caminho_temp


# ==================== ETAPA 2: PROCESSAMENTO DOS DADOS ====================

def limpar_valor(valor):
    """
    Converte string de valor monetário brasileiro para float.
    Ex: "2.027.384,40" -> 2027384.40
    Ex: "1993594,66" -> 1993594.66
    Ex: "2571,36" -> 2571.36
    """
    if pd.isna(valor) or valor == '':
        return 0.0

    # Se já for número, retorna
    if isinstance(valor, (int, float)):
        return float(valor)

    valor_str = str(valor).strip()

    if not valor_str or valor_str == '0':
        return 0.0

    # Conta quantos pontos e vírgulas tem
    num_pontos = valor_str.count('.')
    num_virgulas = valor_str.count(',')

    # Caso 1: Tem pontos E vírgulas (ex: "2.027.384,40")
    # Pontos são separadores de milhar, vírgula é decimal
    if num_pontos > 0 and num_virgulas > 0:
        valor_str = valor_str.replace('.', '').replace(',', '.')

    # Caso 2: Só tem vírgulas (ex: "1993594,66" ou "2.571,36")
    # Se tem mais de uma vírgula, impossível - retorna 0
    elif num_virgulas > 0:
        if num_virgulas > 1:
            print(f"Aviso: Valor com múltiplas vírgulas: '{valor}'. Retornando 0.")
            return 0.0
        # Se a vírgula está próxima do final (2 ou 3 casas), é decimal
        partes = valor_str.split(',')
        if len(partes[1]) <= 3:  # É decimal
            valor_str = valor_str.replace(',', '.')
        else:  # É separador de milhar (raro, mas possível)
            valor_str = valor_str.replace(',', '')

    # Caso 3: Só tem pontos (ex: "2571.36" ou "2.571")
    elif num_pontos > 0:
        # Se tem mais de um ponto, são separadores de milhar
        if num_pontos > 1:
            valor_str = valor_str.replace('.', '')
        # Se tem um ponto próximo do final, é decimal
        elif num_pontos == 1:
            partes = valor_str.split('.')
            if len(partes[1]) <= 3:  # É decimal
                pass  # Já está no formato correto
            else:  # É separador de milhar
                valor_str = valor_str.replace('.', '')

    try:
        resultado = float(valor_str)
        return resultado
    except ValueError:
        print(f"Aviso: Não foi possível converter '{valor}'. Retornando 0.")
        return 0.0


def extrair_complemento(texto):
    """
    Extrai o nome principal do projeto, removendo prefixos.
    """
    if pd.isna(texto):
        return ""

    texto = str(texto).strip()

    # Remove prefixos comuns
    prefixos_remover = ['IP ', 'VI.IP ', 'LUZ DE ', 'ILUMINA ']
    for prefixo in prefixos_remover:
        if texto.upper().startswith(prefixo.upper()):
            texto = texto[len(prefixo):].strip()

    # Pega a primeira palavra
    palavras = texto.split()
    if palavras:
        return palavras[0].upper()

    return texto.upper()


def processar_dados(caminho_entrada):
    """
    Processa o arquivo Excel limpo e gera o relatório de resultados.
    """
    print("=" * 80)
    print("ETAPA 2: PROCESSANDO DADOS")
    print("=" * 80)
    print(f"Lendo arquivo limpo: {caminho_entrada}")

    # Lê a planilha como string
    df = pd.read_excel(caminho_entrada, dtype=str)

    print(f"Total de linhas: {len(df)}")

    # Lista de colunas numéricas
    colunas_numericas = [
        'HONORARIOS', 'HONORARIOS FATURADO', 'HONORARIOS A FATURAR',
        'HONORARIOS RECEBIDOS LIQUIDO', 'VLR. DE DESP. A RECEBER DO CLIENTE',
        'VLR. DE DESP. PAGAS A FORN.', 'VLR. DE TRANSF. ENVIADAS',
        'VLR DE DEVOLUCAO DE ADTO', 'VALOR VENDIDO', 'VALOR DAS HORAS TRAB.'
    ]

    # Converte colunas numéricas
    for coluna in colunas_numericas:
        if coluna in df.columns:
            df[coluna] = df[coluna].apply(limpar_valor)

    # Processa cada linha
    resultados = []

    for idx, row in df.iterrows():
        # Usa a coluna CLIENTE diretamente
        cliente = str(row.get('CLIENTE', '')).strip().upper() if pd.notna(row.get('CLIENTE', '')) else ''

        honorarios = row.get('HONORARIOS', 0)
        honorarios_a_faturar = row.get('HONORARIOS A FATURAR', 0)
        honorarios_recebidos_liquido = row.get('HONORARIOS RECEBIDOS LIQUIDO', 0)

        # Calcula Total despesa do projeto
        # Total despesa = VLR. DE DESP. PAGAS A FORN. + VALOR DAS HORAS TRAB.
        desp_pagas_forn = row.get('VLR. DE DESP. PAGAS A FORN.', 0)
        valor_horas_trab = row.get('VALOR DAS HORAS TRAB.', 0)

        total_despesa = desp_pagas_forn + valor_horas_trab

        # Calcula Resultado líquido após despesas
        # Resultado líquido = HONORARIOS RECEBIDOS LIQUIDO - Total despesa do projeto
        resultado_liquido = honorarios_recebidos_liquido - total_despesa

        # Calcula Margem do projeto
        # Margem = Resultado líquido após despesas / HONORARIOS RECEBIDOS LIQUIDO
        if honorarios_recebidos_liquido > 0:
            margem = (resultado_liquido / honorarios_recebidos_liquido) * 100
        else:
            margem = 0.0

        print(f"\nLinha {idx + 1}: {cliente}")
        print(f"  Honorários: R$ {honorarios:,.2f}")
        print(f"  Honorários a Faturar: R$ {honorarios_a_faturar:,.2f}")
        print(f"  Honorários Recebidos Líquido: R$ {honorarios_recebidos_liquido:,.2f}")
        print(f"  Desp. Pagas a Forn.: R$ {desp_pagas_forn:,.2f}")
        print(f"  Valor Horas Trab.: R$ {valor_horas_trab:,.2f}")
        print(f"  Total Despesa: R$ {total_despesa:,.2f}")
        print(f"  Resultado Líquido: R$ {resultado_liquido:,.2f}")
        print(f"  Margem: {margem:.2f}%")

        resultados.append({
            'Cliente': cliente,
            'Honorários': honorarios,
            'Honorários a Faturar': honorarios_a_faturar,
            'Total despesa do projeto': total_despesa,
            'Resultado liquido após despesas.': resultado_liquido,
            'Margem projeto (%)': margem
        })

    # Cria DataFrame
    df_resultados = pd.DataFrame(resultados)

    # Adiciona linha de totais
    total_row = {
        'Cliente': '',
        'Honorários': df_resultados['Honorários'].sum(),
        'Honorários a Faturar': df_resultados['Honorários a Faturar'].sum(),
        'Total despesa do projeto': df_resultados['Total despesa do projeto'].sum(),
        'Resultado liquido após despesas.': df_resultados['Resultado liquido após despesas.'].sum(),
        'Margem projeto (%)': ''
    }

    df_resultados = pd.concat([df_resultados, pd.DataFrame([total_row])], ignore_index=True)

    return df_resultados


def formatar_excel(caminho_arquivo):
    """
    Aplica formatação profissional ao arquivo Excel.
    """
    print("\n" + "=" * 80)
    print("ETAPA 3: FORMATANDO ARQUIVO DE SAÍDA")
    print("=" * 80)

    wb = openpyxl.load_workbook(caminho_arquivo)
    ws = wb.active

    # Estilos
    header_fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
    header_font = Font(bold=True, size=11)
    header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    header_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    total_fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
    total_font = Font(bold=True, size=11)
    total_border = Border(top=Side(style='double'))

    align_right = Alignment(horizontal='right')

    # Formata cabeçalho
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = header_border

    # Largura das colunas
    ws.column_dimensions['A'].width = 25
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 22
    ws.column_dimensions['D'].width = 26
    ws.column_dimensions['E'].width = 32
    ws.column_dimensions['F'].width = 20

    # Formata valores
    for row in range(2, ws.max_row + 1):
        # Colunas monetárias (B, C, D, E)
        for col in ['B', 'C', 'D', 'E']:
            cell = ws[f'{col}{row}']
            if cell.value and isinstance(cell.value, (int, float)):
                cell.number_format = 'R$ #,##0.00'
                cell.alignment = align_right

        # Coluna de margem (F)
        cell_margem = ws[f'F{row}']
        if cell_margem.value and isinstance(cell_margem.value, (int, float)):
            cell_margem.number_format = '0.00"%"'
            cell_margem.alignment = align_right

    # Formata linha de totais
    ultima_linha = ws.max_row
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=ultima_linha, column=col)
        cell.fill = total_fill
        cell.font = total_font
        if col > 1 and col < 6:
            cell.border = total_border

    wb.save(caminho_arquivo)
    print("Formatação aplicada com sucesso!")


# ==================== FUNÇÃO PRINCIPAL ====================

def verificar_inicializacao():
    """
    Verifica se é a primeira execução comparando se as pastas base existem.
    Retorna True se for primeira execução, False caso contrário.
    """
    pasta_base = "01 - APRESENTAÇÃO SEMANAL"
    pasta_informacoes = os.path.join(pasta_base, "INFORMAÇÕES")
    pasta_resultados = os.path.join(pasta_base, "RESULTADOS")
    
    # Se as pastas já existem, não é primeira execução
    return not (os.path.exists(pasta_informacoes) and os.path.exists(pasta_resultados))


def instalar_dependencias():
    """
    Instala os pacotes necessários para o script.
    """
    print("\n" + "=" * 80)
    print(" INSTALANDO DEPENDÊNCIAS")
    print("=" * 80 + "\n")
    
    pacotes = ["pandas", "openpyxl"]
    
    for pacote in pacotes:
        print(f"📦 Instalando {pacote}...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", pacote, "-q"])
            print(f"✅ {pacote} instalado com sucesso!")
        except subprocess.CalledProcessError:
            print(f"❌ Erro ao instalar {pacote}")
            return False
    
    print("\n✅ Todas as dependências foram instaladas!\n")
    return True


def inicializar_estrutura():
    """
    Cria as pastas necessárias na primeira execução.
    """
    print("\n" + "=" * 80)
    print(" INICIALIZANDO ESTRUTURA DE PASTAS")
    print("=" * 80 + "\n")
    
    pasta_base = "01 - APRESENTAÇÃO SEMANAL"
    pasta_informacoes = os.path.join(pasta_base, "INFORMAÇÕES")
    pasta_resultados = os.path.join(pasta_base, "RESULTADOS")
    
    os.makedirs(pasta_informacoes, exist_ok=True)
    print(f"✅ Pasta criada: '{pasta_informacoes}'")
    
    os.makedirs(pasta_resultados, exist_ok=True)
    print(f"✅ Pasta criada: '{pasta_resultados}'")
    
    print("\n✅ Estrutura de pastas inicializada com sucesso!\n")


def main():
    """
    Executa todo o processo: limpeza, processamento e formatação.
    """
    print("\n" + "=" * 80)
    print(" PROCESSADOR DE PLANILHAS DE PROJETOS - VERSÃO INTEGRADA")
    print("=" * 80 + "\n")

    # Verifica se é primeira execução
    e_primeira_execucao = verificar_inicializacao()
    
    if e_primeira_execucao:
        print("🔍 Primeira execução detectada!\n")
        
        # Instala dependências
        if not instalar_dependencias():
            print("❌ Não foi possível instalar as dependências. Abortando...")
            return
        
        # Inicializa estrutura de pastas
        inicializar_estrutura()
    else:
        print("🔍 Modo de processamento (estrutura já inicializada)\n")

    # Define caminhos
    pasta_base = "01 - APRESENTAÇÃO SEMANAL"
    pasta_informacoes = os.path.join(pasta_base, "INFORMAÇÕES")
    pasta_resultados = os.path.join(pasta_base, "RESULTADOS")

    # Procura arquivo Excel
    arquivos_excel = glob.glob(os.path.join(pasta_informacoes, "*.xlsx"))

    if not arquivos_excel:
        print(f"❌ ERRO: Nenhum arquivo Excel encontrado em '{pasta_informacoes}'")
        return

    arquivo_original = arquivos_excel[0]
    print(f"📁 Arquivo encontrado: {os.path.basename(arquivo_original)}\n")

    try:
        # ETAPA 1: Limpar arquivo
        arquivo_limpo = limpar_arquivo_excel(arquivo_original)

        # ETAPA 2: Processar dados
        df_resultados = processar_dados(arquivo_limpo)

        # ETAPA 3: Salvar resultados
        arquivo_saida = os.path.join(pasta_resultados, "relatorio_resultados.xlsx")
        print(f"\nSalvando resultados em: {arquivo_saida}")
        df_resultados.to_excel(arquivo_saida, index=False, engine='openpyxl')

        # ETAPA 4: Formatar
        formatar_excel(arquivo_saida)

        # Limpa arquivo temporário
        if os.path.exists(arquivo_limpo):
            os.remove(arquivo_limpo)
            print(f"Arquivo temporário removido: {arquivo_limpo}")

        # Exibe resumo
        print("\n" + "=" * 80)
        print(" RESUMO DOS RESULTADOS")
        print("=" * 80)

        df_display = df_resultados.copy()

        # Formata para exibição
        for col in ['Honorários', 'Honorários a Faturar', 'Total despesa do projeto', 'Resultado liquido após despesas.']:
            df_display[col] = df_display[col].apply(
                lambda x: f"R$ {x:,.2f}".replace(',', '_').replace('.', ',').replace('_', '.')
                if pd.notna(x) and x != '' else ''
            )

        df_display['Margem projeto (%)'] = df_display['Margem projeto (%)'].apply(
            lambda x: f"{x:.2f}%".replace('.', ',')
            if pd.notna(x) and x != '' else ''
        )

        print(df_display.to_string(index=False))

        print("\n" + "=" * 80)
        print("✅ PROCESSAMENTO CONCLUÍDO COM SUCESSO!")
        print("=" * 80)
        print(f"\n📊 Arquivo salvo: {arquivo_saida}\n")

    except Exception as e:
        print(f"\n❌ ERRO ao processar planilha: {str(e)}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    main()
