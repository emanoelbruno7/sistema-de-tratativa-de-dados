import re
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Colunas REMOVIDAS do resultado final
# ---------------------------------------------------------------------------
COLUNAS_REMOVER = {
    'Romaneio', 'Situação',
    '% Taxa Retorno (Notas)', '% Taxa Retorno (Peso)',
    'Volume da Carga (m³)', 'Volume do Veículo (m³)', '% Ocup. Volume',
    'Filiais', 'Data de Saída', 'Data Início Romaneio', 'Data Fim Romaneio',
}

# Colunas que somam
COLUNAS_SOMA = [
    'Valor da Carga', 'Peso da Carga (kg)',
    'Qtd. Entregas (Clientes)', 'Qtd. Notas', 'Qtd. Pendentes',
    'Qtd. Notas Entregues', 'Qtd. Notas Devolvidas',
    'Notas Dev. Parcial', 'Notas Reentregues', 'Notas Canceladas',
]

# Ordem das colunas no resultado
ORDEM_COLUNAS = [
    'Motorista', 'Veículo', 'Carregamentos', 'Destino',
    'Valor da Carga', '% Ocup. Peso', '% Taxa de Entrega',
    'Peso da Carga (kg)', 'Peso do Veículo (kg)',
    'Qtd. Entregas (Clientes)', 'Qtd. Notas', 'Qtd. Pendentes',
    'Qtd. Notas Entregues', 'Qtd. Notas Devolvidas',
    'Notas Dev. Parcial', 'Notas Reentregues', 'Notas Canceladas',
    'Ajudante 1', 'Ajudante 2', 'Ajudante 3',
    'Data de Montagem',
]

LARGURAS_COLUNAS = {
    'Motorista': 38, 'Veículo': 35, 'Carregamentos': 50, 'Destino': 50,
    'Valor da Carga': 16, '% Ocup. Peso': 12, '% Taxa de Entrega': 15,
    'Peso da Carga (kg)': 15, 'Peso do Veículo (kg)': 17,
    'Qtd. Entregas (Clientes)': 14, 'Qtd. Notas': 11, 'Qtd. Pendentes': 13,
    'Qtd. Notas Entregues': 15, 'Qtd. Notas Devolvidas': 17,
    'Notas Dev. Parcial': 15, 'Notas Reentregues': 15, 'Notas Canceladas': 15,
    'Ajudante 1': 25, 'Ajudante 2': 25, 'Ajudante 3': 25, 'Data de Montagem': 18,
}

COLUNAS_TOTAIS = [
    'Valor da Carga', 'Peso da Carga (kg)',
    'Qtd. Entregas (Clientes)', 'Qtd. Notas', 'Qtd. Pendentes',
    'Qtd. Notas Entregues', 'Qtd. Notas Devolvidas',
    'Notas Dev. Parcial', 'Notas Reentregues', 'Notas Canceladas',
]

BORDA = Border(
    left=Side(style='thin', color='BFBFBF'),
    right=Side(style='thin', color='BFBFBF'),
    top=Side(style='thin', color='BFBFBF'),
    bottom=Side(style='thin', color='BFBFBF'),
)


# ---------------------------------------------------------------------------
# 1. Leitura
# ---------------------------------------------------------------------------

def parse_currency(val):
    if pd.isna(val):
        return 0.0
    s = re.sub(r'[^\d,]', '', str(val))
    s = s.replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return 0.0


def encontrar_header(path):
    for skip in range(0, 6):
        df = pd.read_excel(path, header=skip, nrows=1)
        if 'Motorista' in df.columns:
            return skip
    raise ValueError("Coluna 'Motorista' não encontrada. Verifique o arquivo.")


def carregar_dados(path):
    header_row = encontrar_header(path)
    df = pd.read_excel(path, header=header_row)
    df = df[df['Motorista'].notna()].copy()

    if df.empty:
        raise ValueError("Nenhuma linha de dados encontrada.")

    df['Valor da Carga'] = df['Valor da Carga'].apply(parse_currency)

    for col in COLUNAS_SOMA:
        if col in df.columns and col != 'Valor da Carga':
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

    return df


# ---------------------------------------------------------------------------
# 2. Agrupamento — por Motorista apenas
# ---------------------------------------------------------------------------

def agrupar(df):
    agg_dict = {}

    for col in df.columns:
        if col == 'Motorista':
            continue
        elif col in COLUNAS_SOMA:
            agg_dict[col] = 'sum'
        elif col == 'Carregamentos':
            # Concatena os números de carregamento
            agg_dict[col] = lambda x: ' | '.join(
                x.astype(str).str.replace('.0', '', regex=False).str.strip()
            )
        elif col == 'Destino':
            # Concatena os destinos
            agg_dict[col] = lambda x: ' | '.join(
                x.dropna().astype(str).str.strip()
            )
        elif col == 'Peso do Veículo (kg)':
            # Não soma — pega o maior valor (capacidade do veículo)
            agg_dict[col] = 'max'
        else:
            agg_dict[col] = 'first'

    grouped = df.groupby('Motorista', as_index=False).agg(agg_dict)

    # Recalcular percentuais
    def safe_pct(num, den):
        return (num / den.replace(0, float('nan')) * 100).round(2)

    grouped['% Ocup. Peso']      = safe_pct(grouped['Peso da Carga (kg)'],   grouped['Peso do Veículo (kg)'])
    grouped['% Taxa de Entrega'] = safe_pct(grouped['Qtd. Notas Entregues'], grouped['Qtd. Notas'])

    # Remove colunas indesejadas
    grouped = grouped.drop(columns=[c for c in COLUNAS_REMOVER if c in grouped.columns])

    # Reordena
    colunas_presentes = [c for c in ORDEM_COLUNAS if c in grouped.columns]
    grouped = grouped[colunas_presentes]
    grouped = grouped.sort_values('Motorista').reset_index(drop=True)

    return grouped


# ---------------------------------------------------------------------------
# 3. Geração do Excel
# ---------------------------------------------------------------------------

def gerar_excel(grouped, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Agrupado por Motorista"

    headers = list(grouped.columns)
    n_cols = len(headers)

    # Título
    ws.merge_cells(f'A1:{get_column_letter(n_cols)}1')
    ws['A1'] = 'Relatório de Ocupação e Retorno — Agrupado por Motorista'
    ws['A1'].font = Font(name='Arial', bold=True, size=12, color='FFFFFF')
    ws['A1'].fill = PatternFill('solid', start_color='1F4E79')
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 28

    # Cabeçalho
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col_idx, value=header)
        cell.font = Font(name='Arial', bold=True, size=9, color='FFFFFF')
        cell.fill = PatternFill('solid', start_color='2E75B6')
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = BORDA
    ws.row_dimensions[2].height = 40

    # Dados
    alt_colors = ['FFFFFF', 'F5F8FF']

    for row_idx, (_, row) in enumerate(grouped.iterrows(), 3):
        bg = alt_colors[(row_idx - 3) % 2]

        for col_idx, col in enumerate(headers, 1):
            val = row[col]
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.value = None if (pd.isna(val) or str(val) == 'nan') else val
            cell.font = Font(name='Arial', size=9)
            cell.fill = PatternFill('solid', start_color=bg)
            cell.border = BORDA

            if col == 'Valor da Carga':
                cell.number_format = 'R$ #,##0.00'
                cell.alignment = Alignment(horizontal='right')
            elif col in ('Peso da Carga (kg)', 'Peso do Veículo (kg)'):
                cell.number_format = '#,##0.00'
                cell.alignment = Alignment(horizontal='right')
            elif col.startswith('%'):
                if cell.value is not None:
                    cell.number_format = '0.00"%"'
                cell.alignment = Alignment(horizontal='right')
            elif col in ('Qtd. Entregas (Clientes)', 'Qtd. Notas', 'Qtd. Pendentes',
                         'Qtd. Notas Entregues', 'Qtd. Notas Devolvidas',
                         'Notas Dev. Parcial', 'Notas Reentregues', 'Notas Canceladas'):
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal='center')
            elif col in ('Carregamentos', 'Destino'):
                cell.alignment = Alignment(wrap_text=True, vertical='top')
            else:
                cell.alignment = Alignment(vertical='center')

    # Linha de totais
    total_row = len(grouped) + 3
    ws.cell(total_row, 1).value = 'TOTAL GERAL'
    ws.cell(total_row, 1).font = Font(name='Arial', bold=True, size=9, color='FFFFFF')
    ws.cell(total_row, 1).fill = PatternFill('solid', start_color='1F4E79')
    ws.cell(total_row, 1).alignment = Alignment(horizontal='center')
    ws.cell(total_row, 1).border = BORDA

    for col_idx, col in enumerate(headers, 1):
        cell = ws.cell(total_row, col_idx)
        col_letter = get_column_letter(col_idx)
        if col in COLUNAS_TOTAIS:
            cell.value = f'=SUM({col_letter}3:{col_letter}{total_row - 1})'
            cell.number_format = 'R$ #,##0.00' if col == 'Valor da Carga' else '#,##0.00'
            cell.alignment = Alignment(horizontal='right')
        cell.font = Font(name='Arial', bold=True, size=9, color='FFFFFF')
        cell.fill = PatternFill('solid', start_color='1F4E79')
        cell.border = BORDA

    # Larguras e filtros
    for col_idx, col in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = LARGURAS_COLUNAS.get(col, 18)

    ws.freeze_panes = 'A3'
    ws.auto_filter.ref = f'A2:{get_column_letter(n_cols)}2'

    wb.save(output_path)


# ---------------------------------------------------------------------------
# 4. Entry point
# ---------------------------------------------------------------------------

def processar_arquivo(entrada, saida):
    df = carregar_dados(entrada)
    grouped = agrupar(df)
    gerar_excel(grouped, saida)