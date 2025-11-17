#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def create_spreadsheet():
    wb = Workbook()
    ws = wb.active
    ws.title = "Análise de Fluxo de Caixa"

    # Estilos
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=12)
    subheader_fill = PatternFill(start_color="8EA9DB", end_color="8EA9DB", fill_type="solid")
    subheader_font = Font(bold=True, color="000000", size=11)
    alert_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
    alert_font = Font(bold=True, size=11)
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # Cabeçalho
    ws.merge_cells('A1:H1')
    ws['A1'] = 'ATIVIDADE PRÁTICA - RODADA 4: ESCOLHA DO PORTE DA EMPRESA'
    ws['A1'].font = Font(bold=True, size=14, color="FFFFFF")
    ws['A1'].fill = PatternFill(start_color="203764", end_color="203764", fill_type="solid")
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30

    # Informações do aluno
    ws['A3'] = 'Nome:'
    ws['A3'].font = Font(bold=True)
    ws.merge_cells('B3:D3')
    ws['B3'].border = border

    ws['E3'] = 'Turma:'
    ws['E3'].font = Font(bold=True)
    ws['F3'].border = border

    ws['G3'] = 'Grupo:'
    ws['G3'].font = Font(bold=True)
    ws['H3'].border = border

    # Seleção do grupo
    ws['A5'] = 'SELECIONE SEU GRUPO:'
    ws['A5'].font = Font(bold=True, size=12)
    ws.merge_cells('A5:B5')

    grupos = [
        ('A6', 'Grupo 1', 'Loja XYZ (Varejo)', 18000, 7000),
        ('A7', 'Grupo 2', 'Restaurante Bom Sabor', 32000, 12000),
        ('A8', 'Grupo 3', 'Academia Fit Life', 28000, 11000),
        ('A9', 'Grupo 4', 'Oficina AutoMec', 26000, 10000)
    ]

    for cell, nome, desc, vendas, custo in grupos:
        ws[cell] = nome
        ws[cell].font = Font(bold=True)
        col = cell[0]
        row = int(cell[1:])
        ws[f'{chr(ord(col)+1)}{row}'] = desc
        ws[f'{chr(ord(col)+2)}{row}'] = f'Vendas: R$ {vendas:,.2f}'
        ws[f'{chr(ord(col)+3)}{row}'] = f'Custo: R$ {custo:,.2f}'

    # Dados base - INSTRUÇÕES
    ws['A11'] = 'INSTRUÇÕES:'
    ws['A11'].font = Font(bold=True, size=12, color="FFFFFF")
    ws['A11'].fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
    ws.merge_cells('A11:H11')
    ws['A11'].alignment = Alignment(horizontal='center')

    ws['A12'] = '1. Preencha os valores de Vendas Mensais e Custo Mensal do seu grupo nas células B14 e B15'
    ws['A13'] = '2. Preencha os dados dos 4 FLUXOS DE CAIXA (linhas 21-24) com as informações das aulas anteriores'
    ws['A14'] = '3. Os cálculos de Saldo Mensal serão automáticos'
    ws['A15'] = '4. Analise os resultados e escolha o melhor fluxo na seção DECISÃO'

    # Dados de entrada
    ws['A17'] = 'DADOS DO SEU GRUPO:'
    ws['A17'].font = Font(bold=True, size=11)
    ws['A17'].fill = subheader_fill
    ws.merge_cells('A17:H17')

    ws['A18'] = 'Vendas Mensais:'
    ws['A18'].font = Font(bold=True)
    ws['B18'] = 0
    ws['B18'].number_format = 'R$ #,##0.00'
    ws['B18'].fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    ws['A19'] = 'Custo Mensal:'
    ws['A19'].font = Font(bold=True)
    ws['B19'] = 0
    ws['B19'].number_format = 'R$ #,##0.00'
    ws['B19'].fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # Tabela de análise dos 4 fluxos
    ws['A21'] = 'ANÁLISE DOS 4 FLUXOS DE CAIXA (PORTES)'
    ws['A21'].font = header_font
    ws['A21'].fill = header_fill
    ws.merge_cells('A21:H21')
    ws['A21'].alignment = Alignment(horizontal='center')

    # Cabeçalhos da tabela
    headers = ['Fluxo', 'Valor do Financiamento', 'Taxa Mensal (%)', 'Prazo (meses)',
               'Parcela Mensal', 'VP', 'VF', 'Saldo Mensal']
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=22, column=col)
        cell.value = header
        cell.font = subheader_font
        cell.fill = subheader_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border

    # Linhas para os 4 fluxos
    for row in range(23, 27):
        fluxo_num = row - 22
        ws.cell(row=row, column=1).value = f'Fluxo {fluxo_num}'
        ws.cell(row=row, column=1).font = Font(bold=True)
        ws.cell(row=row, column=1).alignment = Alignment(horizontal='center')

        # Campos para preenchimento
        for col in range(2, 6):
            cell = ws.cell(row=row, column=col)
            cell.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            cell.border = border
            if col == 2:  # Valor do Financiamento
                cell.number_format = 'R$ #,##0.00'
            elif col == 3:  # Taxa
                cell.number_format = '0.00%'
            elif col == 5:  # Parcela
                cell.number_format = 'R$ #,##0.00'

        # VP (coluna 6) - já deve ter sido calculado na aula 2
        vp_cell = ws.cell(row=row, column=6)
        vp_cell.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        vp_cell.number_format = 'R$ #,##0.00'
        vp_cell.border = border

        # VF (coluna 7) - já deve ter sido calculado na aula 3
        vf_cell = ws.cell(row=row, column=7)
        vf_cell.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        vf_cell.number_format = 'R$ #,##0.00'
        vf_cell.border = border

        # Saldo Mensal (coluna 8) - CALCULADO AUTOMATICAMENTE
        saldo_cell = ws.cell(row=row, column=8)
        saldo_cell.value = f'=B$18-B$19-E{row}'  # Vendas - Custo - Parcela
        saldo_cell.number_format = 'R$ #,##0.00'
        saldo_cell.border = border

    # Quadro de comparação
    ws['A28'] = 'COMPARAÇÃO DOS CENÁRIOS'
    ws['A28'].font = header_font
    ws['A28'].fill = header_fill
    ws.merge_cells('A28:D28')
    ws['A28'].alignment = Alignment(horizontal='center')

    comparacao_headers = ['Fluxo', 'VP', 'VF', 'Saldo Mensal']
    for col, header in enumerate(comparacao_headers, start=1):
        cell = ws.cell(row=29, column=col)
        cell.value = header
        cell.font = subheader_font
        cell.fill = subheader_fill
        cell.alignment = Alignment(horizontal='center')
        cell.border = border

    # Linhas de comparação com referências
    for row in range(30, 34):
        fluxo_num = row - 29
        source_row = row - 7  # Mapeia para as linhas 23-26

        ws.cell(row=row, column=1).value = f'Fluxo {fluxo_num}'
        ws.cell(row=row, column=1).font = Font(bold=True)
        ws.cell(row=row, column=1).alignment = Alignment(horizontal='center')
        ws.cell(row=row, column=1).border = border

        # VP
        vp_ref = ws.cell(row=row, column=2)
        vp_ref.value = f'=F{source_row}'
        vp_ref.number_format = 'R$ #,##0.00'
        vp_ref.border = border

        # VF
        vf_ref = ws.cell(row=row, column=3)
        vf_ref.value = f'=G{source_row}'
        vf_ref.number_format = 'R$ #,##0.00'
        vf_ref.border = border

        # Saldo Mensal
        saldo_ref = ws.cell(row=row, column=4)
        saldo_ref.value = f'=H{source_row}'
        saldo_ref.number_format = 'R$ #,##0.00'
        saldo_ref.border = border

    # Área de decisão
    ws['A36'] = 'DECISÃO FINAL'
    ws['A36'].font = Font(bold=True, size=12, color="FFFFFF")
    ws['A36'].fill = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")
    ws.merge_cells('A36:H36')
    ws['A36'].alignment = Alignment(horizontal='center')

    ws['A38'] = 'Fluxo escolhido (1, 2, 3 ou 4):'
    ws['A38'].font = Font(bold=True)
    ws['B38'].fill = PatternFill(start_color="00FF00", end_color="00FF00", fill_type="solid")
    ws['B38'].border = border

    ws['A40'] = 'JUSTIFICATIVA:'
    ws['A40'].font = Font(bold=True, size=11)
    ws.merge_cells('A40:H40')

    ws['A41'] = 'Com base nos seus cálculos, qual fluxo representa o melhor porte para a sua empresa começar o primeiro ano?'
    ws.merge_cells('A41:H41')
    ws['A41'].alignment = Alignment(wrap_text=True)

    ws['A42'] = 'Justifique considerando VP, VF e Saldo Mensal:'
    ws['A42'].font = Font(italic=True)
    ws.merge_cells('A42:H42')

    # Área de texto para justificativa
    for row in range(43, 48):
        ws.merge_cells(f'A{row}:H{row}')
        ws[f'A{row}'].fill = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
        ws[f'A{row}'].border = border
        ws[f'A{row}'].alignment = Alignment(vertical='top', wrap_text=True)
        ws.row_dimensions[row].height = 25

    ws['A49'] = 'Por que os outros cenários seriam mais arriscados?'
    ws['A49'].font = Font(italic=True)
    ws.merge_cells('A49:H49')

    # Área de texto para riscos
    for row in range(50, 54):
        ws.merge_cells(f'A{row}:H{row}')
        ws[f'A{row}'].fill = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
        ws[f'A{row}'].border = border
        ws[f'A{row}'].alignment = Alignment(vertical='top', wrap_text=True)
        ws.row_dimensions[row].height = 25

    # Critérios de pontuação
    ws['A56'] = 'CRITÉRIOS DE PONTUAÇÃO'
    ws['A56'].font = Font(bold=True, size=11, color="FFFFFF")
    ws['A56'].fill = PatternFill(start_color="7030A0", end_color="7030A0", fill_type="solid")
    ws.merge_cells('A56:C56')
    ws['A56'].alignment = Alignment(horizontal='center')

    criterios = [
        ('Acerto total da atividade', '6 pontos'),
        ('Justificativa coerente e baseada nos dados', '2 pontos'),
        ('Entrega no tempo-limite (até 30 minutos)', '2 pontos'),
        ('Entrega antecipada (em até 25 minutos)', '+1 bônus'),
        ('Melhor desempenho da rodada', '+2 bônus'),
        ('Erro nos cálculos e/ou ausência de justificativa', '-1 ponto (cada)')
    ]

    for idx, (criterio, pontos) in enumerate(criterios, start=57):
        ws[f'A{idx}'] = criterio
        ws[f'C{idx}'] = pontos
        ws[f'C{idx}'].alignment = Alignment(horizontal='right')
        ws[f'C{idx}'].font = Font(bold=True)

    # Ajustar largura das colunas
    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 15
    ws.column_dimensions['F'].width = 15
    ws.column_dimensions['G'].width = 15
    ws.column_dimensions['H'].width = 15

    # Salvar
    wb.save('/vercel/sandbox/Analise_Fluxo_Caixa_Rodada4.xlsx')
    print("Planilha criada com sucesso: Analise_Fluxo_Caixa_Rodada4.xlsx")

if __name__ == '__main__':
    create_spreadsheet()
