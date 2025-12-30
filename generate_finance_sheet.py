import pandas as pd
import xlsxwriter
from datetime import datetime

def generate_excel():
    filename = 'controle_financeiro.xlsx'
    writer = pd.ExcelWriter(filename, engine='xlsxwriter')
    workbook = writer.book

    # --- 1. Aba de Lançamentos ---
    worksheet_lancamentos = workbook.add_worksheet('Lançamentos')

    # Headers
    headers = ['Data', 'Ano', 'Mês', 'Descrição', 'Categoria', 'Tipo', 'Valor', 'Saldo']

    # Dummy Data
    # Note: Value for Expenses is negative
    data = [
        [datetime(2023, 1, 1), 2023, 1, 'Saldo Inicial', 'Inicial', 'Entrada', 1000.00],
        [datetime(2023, 1, 5), 2023, 1, 'Salário', 'Trabalho', 'Entrada', 5000.00],
        [datetime(2023, 1, 10), 2023, 1, 'Aluguel', 'Moradia', 'Saída', -2000.00],
        [datetime(2023, 1, 15), 2023, 1, 'Supermercado', 'Alimentação', 'Saída', -800.00],
        [datetime(2023, 2, 1), 2023, 2, 'Freelance', 'Trabalho', 'Entrada', 1500.00],
        [datetime(2023, 2, 10), 2023, 2, 'Aluguel', 'Moradia', 'Saída', -2000.00],
        [datetime(2023, 2, 15), 2023, 2, 'Internet', 'Contas', 'Saída', -150.00],
    ]

    # Write headers
    header_format = workbook.add_format({'bold': True, 'bg_color': '#DCE6F1', 'border': 1})
    for col_num, header in enumerate(headers):
        worksheet_lancamentos.write(0, col_num, header, header_format)

    # Formats
    date_format = workbook.add_format({'num_format': 'dd/mm/yyyy'})
    money_format = workbook.add_format({'num_format': 'R$ #,##0.00'})

    # Write data and formulas
    # We will write the data rows, but for the calculated columns (Ano, Mês, Saldo) we write the formula.
    # Actually, for the initial data, we can write the values or the formulas.
    # To ensure the Table picks up the pattern, it's best to write the formula in every row.

    for row_num, row_data in enumerate(data, 1):
        # Data
        worksheet_lancamentos.write(row_num, 0, row_data[0], date_format)

        # Ano formula: =YEAR([@Data])
        # But we need to use cell references if we haven't created the table yet?
        # Actually, if we create the table *after* writing, we can use structured references if we know them,
        # but Excel resolves them only after the table exists.
        # Safest is to use A2 references for the first write, or just write the values for the dummy data
        # and let the user rely on the Table feature to propagate formulas for NEW rows.
        # HOWEVER, the user asked for "Saldo calculado linha a linha".
        # Let's try to write the formula using standard references which Excel will convert to structured refs
        # or keep as relative.

        # Ano: =YEAR(A2)
        worksheet_lancamentos.write_formula(row_num, 1, f'=YEAR(A{row_num+1})')
        # Mês: =MONTH(A2)
        worksheet_lancamentos.write_formula(row_num, 2, f'=MONTH(A{row_num+1})')

        worksheet_lancamentos.write(row_num, 3, row_data[3]) # Desc
        worksheet_lancamentos.write(row_num, 4, row_data[4]) # Cat
        worksheet_lancamentos.write(row_num, 5, row_data[5]) # Tipo
        worksheet_lancamentos.write(row_num, 6, row_data[6], money_format) # Valor

        # Saldo: Running total of 'Valor' (Col G)
        # Formula: =SUM($G$2:G2)
        worksheet_lancamentos.write_formula(row_num, 7, f'=SUM($G$2:G{row_num+1})', money_format)

    # Create Table
    worksheet_lancamentos.add_table(0, 0, len(data), len(headers)-1, {
        'columns': [{'header': h} for h in headers],
        'name': 'TabelaLancamentos',
        'style': 'TableStyleMedium9'
    })

    # Adjust column widths
    worksheet_lancamentos.set_column('A:A', 12) # Data
    worksheet_lancamentos.set_column('B:C', 6)  # Ano/Mes
    worksheet_lancamentos.set_column('D:D', 25) # Desc
    worksheet_lancamentos.set_column('E:F', 15) # Cat/Tipo
    worksheet_lancamentos.set_column('G:H', 15) # Valor/Saldo

    # --- 2. Aba de Indicadores (KPIs) ---
    worksheet_kpi = workbook.add_worksheet('Indicadores')

    # Styles
    title_format = workbook.add_format({'bold': True, 'font_size': 16, 'font_color': '#1F497D'})
    label_format = workbook.add_format({'bold': True, 'font_size': 12})
    value_format = workbook.add_format({'num_format': 'R$ #,##0.00', 'font_size': 12})
    percent_format = workbook.add_format({'num_format': '0.00%', 'font_size': 12})

    worksheet_kpi.write('B2', 'DASHBOARD FINANCEIRO', title_format)

    # KPI Box 1: Resumo Global
    worksheet_kpi.write('B4', 'RESUMO', label_format)

    worksheet_kpi.write('B5', 'Total de Entradas')
    worksheet_kpi.write_formula('C5', '=SUMIF(TabelaLancamentos[Tipo], "Entrada", TabelaLancamentos[Valor])', value_format)

    worksheet_kpi.write('B6', 'Total de Saídas')
    # Use ABS for display if desired, but user might want real negative sum.
    # Usually Total Expenses is a positive number representing outflow.
    # Let's stick to sum (negative).
    worksheet_kpi.write_formula('C6', '=SUMIF(TabelaLancamentos[Tipo], "Saída", TabelaLancamentos[Valor])', value_format)

    worksheet_kpi.write('B7', 'Resultado do Período')
    worksheet_kpi.write_formula('C7', '=C5+C6', value_format) # Net Result

    worksheet_kpi.write('B8', 'Saldo Final (Acumulado)')
    worksheet_kpi.write_formula('C8', '=SUM(TabelaLancamentos[Valor])', value_format)

    # KPI Box 2: Métricas (Margem, Média)
    worksheet_kpi.write('E4', 'MÉTRICAS', label_format)

    # Margem de Economia (Savings Rate) = (Entrada + Saída) / Entrada
    worksheet_kpi.write('E5', 'Margem de Economia')
    worksheet_kpi.write_formula('F5', '=IFERROR((C5+C6)/C5, 0)', percent_format)

    # Média Mensal de Entradas
    # We need to count unique months?
    # Simple approx: (Total Entradas) / (Count of distinct months)
    # Excel formula for unique count is tricky without recent dynamic arrays.
    # We can use (Max Date - Min Date) / 30 roughly?
    # Or just average of the positive values? No, that's average transaction.
    # Let's provide Average per Transaction for now, as "Average Monthly" requires Pivot or complex formula.
    # Wait, the user asked for "Estrutura preparada para margem, média mensal...".
    # I'll create a helper table for Monthly data to support charts and averages.

    # --- Helper Calculation Area (Hidden or Side) for Monthly Aggregation ---
    # We will put this in columns K, L, M... of KPIs tab or a separate hidden sheet.
    # Let's put it in columns K-M of 'Indicadores'

    worksheet_kpi.write('K4', 'Mês/Ano')
    worksheet_kpi.write('L4', 'Entradas')
    worksheet_kpi.write('M4', 'Saídas')
    worksheet_kpi.write('N4', 'Resultado')

    # Since we can't easily generate dynamic spill arrays compatible with all excel versions via xlsxwriter
    # (unless we assume Office 365), we will set up a Pivot Table-like structure or just leave it for the user to populate?
    # No, I should make it automatic if possible.
    # Best way: Use the 'Gráficos' requirement. Charts usually need a summary table.
    # I will create a static summary for the dummy months and leave instructions or formulas that try to cover a range.
    # Let's assume a range of months.

    months = ['01/2023', '02/2023', '03/2023', '04/2023', '05/2023', '06/2023']
    for i, m in enumerate(months):
        row = 4 + i + 1
        worksheet_kpi.write(row, 10, m) # K
        # Sumifs for that month/year
        # We have Mês and Ano columns in Table.
        # Month: int(m[:2]), Year: int(m[3:])
        mon = int(m[:2])
        yr = int(m[3:])

        # L: Entradas
        worksheet_kpi.write_formula(row, 11,
            f'=SUMIFS(TabelaLancamentos[Valor], TabelaLancamentos[Tipo], "Entrada", TabelaLancamentos[Mês], {mon}, TabelaLancamentos[Ano], {yr})', money_format)
        # M: Saídas
        worksheet_kpi.write_formula(row, 12,
            f'=ABS(SUMIFS(TabelaLancamentos[Valor], TabelaLancamentos[Tipo], "Saída", TabelaLancamentos[Mês], {mon}, TabelaLancamentos[Ano], {yr}))', money_format)
        # N: Resultado
        worksheet_kpi.write_formula(row, 13, f'=L{row+1}-M{row+1}', money_format)

    # Now calculate "Média Mensal" based on this helper table (K5:K10)
    # Ignore zeros?
    worksheet_kpi.write('E6', 'Média Mensal Entradas')
    worksheet_kpi.write_formula('F6', '=AVERAGEIF(L5:L10, ">0")', money_format)

    worksheet_kpi.write('E7', 'Média Mensal Saídas')
    worksheet_kpi.write_formula('F7', '=AVERAGEIF(M5:M10, ">0")', money_format)

    # --- 3. Aba de Gráficos ---
    worksheet_graficos = workbook.add_worksheet('Gráficos')

    # Chart 1: Evolução do Saldo (Line Chart)
    # Source: TabelaLancamentos
    chart_saldo = workbook.add_chart({'type': 'line'})
    chart_saldo.add_series({
        'name':       'Saldo Acumulado',
        'categories': '=TabelaLancamentos[Data]',
        'values':     '=TabelaLancamentos[Saldo]',
        'line':       {'color': '#4472C4', 'width': 2.25},
    })
    chart_saldo.set_title({'name': 'Evolução do Saldo ao Longo do Tempo'})
    chart_saldo.set_x_axis({'name': 'Data', 'date_axis': True})
    chart_saldo.set_y_axis({'name': 'Saldo (R$)', 'major_gridlines': {'visible': True}})
    chart_saldo.set_legend({'position': 'bottom'})

    worksheet_graficos.insert_chart('B2', chart_saldo, {'x_scale': 1.5, 'y_scale': 1.5})

    # Chart 2: Comparativo Entradas x Saídas (Column Chart)
    # Source: The helper table in Indicadores (L5:M10)
    # Or just the totals for the whole period?
    # User said: "Gráficos atualizados automaticamente conforme os lançamentos"
    # User said: "Comparativo Entradas × Saídas"
    # This could be total vs total, or monthly comparison. Monthly is more useful.
    # I'll use the helper table for a Monthly Comparison.

    chart_bar = workbook.add_chart({'type': 'column'})

    # Series 1: Entradas
    chart_bar.add_series({
        'name':       'Entradas',
        'categories': '=Indicadores!$K$5:$K$10',
        'values':     '=Indicadores!$L$5:$L$10',
        'fill':       {'color': '#70AD47'},
        'data_labels': {'value': False}
    })

    # Series 2: Saídas
    chart_bar.add_series({
        'name':       'Saídas',
        'categories': '=Indicadores!$K$5:$K$10',
        'values':     '=Indicadores!$M$5:$M$10',
        'fill':       {'color': '#C00000'},
        'data_labels': {'value': False}
    })

    chart_bar.set_title({'name': 'Comparativo Mensal: Entradas x Saídas'})
    chart_bar.set_x_axis({'name': 'Mês'})
    chart_bar.set_y_axis({'name': 'Valor (R$)', 'major_gridlines': {'visible': True}})
    chart_bar.set_legend({'position': 'bottom'})

    worksheet_graficos.insert_chart('B20', chart_bar, {'x_scale': 1.5, 'y_scale': 1.5})

    # Close
    writer.close()
    print(f"File '{filename}' created successfully.")

if __name__ == "__main__":
    generate_excel()
