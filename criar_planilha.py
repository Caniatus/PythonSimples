#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script para criar uma planilha Excel de controle de intervalos de provas.
A planilha inclui:
- Nome do aluno
- Prova
- Primeiro intervalo com hora de saída
- Tempo de intervalo
- Hora de retorno
- Aviso piscante para chamar o aluno (via formatação condicional e VBA)
- Campo indicando se o aluno já finalizou todas as provas
- Observação
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule

def criar_planilha_controle_provas():
    # Criar workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Controle de Intervalos"
    
    # Definir cabeçalhos
    headers = [
        "Nome do Aluno",
        "Prova",
        "Hora de Saída (Intervalo)",
        "Tempo de Intervalo (min)",
        "Hora de Retorno",
        "Aviso - Chamar Aluno",
        "Finalizou Todas as Provas?",
        "Observação"
    ]
    
    # Estilo para cabeçalhos
    header_font = Font(bold=True, color="FFFFFF", size=12)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    # Bordas
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Adicionar cabeçalhos na linha 1
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
    
    # Ajustar largura das colunas
    column_widths = [25, 20, 18, 22, 18, 20, 25, 30]
    for i, width in enumerate(column_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    
    # Formatação condicional para o aviso piscante (coluna F)
    # Quando o valor for "SIM", a célula fica com fundo amarelo piscante
    # Nota: O efeito "piscante" real requer VBA, mas podemos criar formatação condicional
    # que destaca visualmente
    
    # Criar estilo de alerta
    alert_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    alert_font = Font(bold=True, color="FF0000", size=11)
    
    # Adicionar formatação condicional para coluna F (Aviso)
    # Se o valor for "SIM", aplica formatação de alerta
    ws.conditional_formatting.add(
        'F2:F1000',
        FormulaRule(
            formula=['OR(F2="SIM", F2="sim", F2="Sim")'],
            font=alert_font,
            fill=alert_fill
        )
    )
    
    # Formatação condicional para coluna G (Finalizou)
    # Se for "SIM", fica verde
    success_fill = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")
    success_font = Font(bold=True, color="006400")
    
    ws.conditional_formatting.add(
        'G2:G1000',
        FormulaRule(
            formula=['OR(G2="SIM", G2="sim", G2="Sim")'],
            font=success_font,
            fill=success_fill
        )
    )
    
    # Adicionar algumas linhas de exemplo
    example_data = [
        ["João Silva", "Matemática", "10:00", 15, "10:15", "NÃO", "NÃO", ""],
        ["Maria Santos", "Português", "10:30", 20, "10:50", "SIM", "NÃO", "Aguardando retorno"],
        ["Pedro Oliveira", "História", "", "", "", "NÃO", "SIM", "Finalizou todas as provas"],
    ]
    
    for row_idx, data in enumerate(example_data, start=2):
        for col_idx, value in enumerate(data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # Adicionar instruções sobre o aviso piscante
    ws2 = wb.create_sheet(title="Instruções")
    ws2['A1'] = "INSTRUÇÕES DE USO"
    ws2['A1'].font = Font(bold=True, size=14)
    
    instrucoes = [
        "",
        "1. Preencha os dados dos alunos na aba 'Controle de Intervalos':",
        "   - Nome do Aluno: Nome completo do estudante",
        "   - Prova: Disciplina/prova que está realizando",
        "   - Hora de Saída: Horário que o aluno saiu para o intervalo",
        "   - Tempo de Intervalo: Duração do intervalo em minutos",
        "   - Hora de Retorno: Horário previsto/real de retorno",
        "",
        "2. Coluna 'Aviso - Chamar Aluno':",
        "   - Digite 'SIM' quando precisar chamar o aluno de volta",
        "   - A célula ficará AMARELA com texto VERMELHO em destaque",
        "   - Para efeito PISCANTE real, habilite as macros (veja abaixo)",
        "",
        "3. Coluna 'Finalizou Todas as Provas?':",
        "   - Digite 'SIM' quando o aluno concluir todas as provas",
        "   - A célula ficará VERDE automaticamente",
        "",
        "4. Observação:",
        "   - Use para anotações adicionais sobre o aluno",
        "",
        "5. PARA ATIVAR O EFEITO PISCANTE (requer habilitar macros):",
        "   a) Pressione ALT + F11 para abrir o editor VBA",
        "   b) Insira um novo módulo",
        "   c) Cole o código VBA fornecido no arquivo separado",
        "   d) Salve o arquivo como '.xlsm' (habilitado para macros)",
        "   e) Execute a macro 'PiscarAvisos' quando necessário",
    ]
    
    for idx, texto in enumerate(instrucoes, start=2):
        ws2[f'A{idx}'] = texto
        ws2[f'A{idx}'].font = Font(size=11)
    
    ws2.column_dimensions['A'].width = 80
    
    # Salvar o arquivo
    filename = "/workspace/controle_intervalos_provas.xlsx"
    wb.save(filename)
    
    print(f"✓ Planilha criada com sucesso: {filename}")
    print("\nA planilha inclui:")
    print("  - Aba 'Controle de Intervalos' com todos os campos solicitados")
    print("  - Formatação condicional para destaque visual")
    print("  - Cores automáticas para avisos e conclusão de provas")
    print("  - Aba 'Instruções' com guia de uso")
    print("\nNota: O efeito 'piscante' requer VBA/macros.")
    print("      A formatação condicional já fornece destaque visual amarelo/vermelho.")
    
    return filename

if __name__ == "__main__":
    criar_planilha_controle_provas()
