' ============================================================
' CÓDIGO VBA PARA EFEITO PISCANTE NA PLANILHA EXCEL
' ============================================================
' Instruções:
' 1. Abra o Excel e pressione ALT + F11
' 2. No menu, clique em Inserir > Módulo
' 3. Cole este código no módulo
' 4. Salve o arquivo como .xlsm (habilitado para macros)
' 5. Execute a macro PiscarAvisos quando necessário
' ============================================================

Option Explicit

' Variável para controlar se o piscar está ativo
Public Piscando As Boolean

' ============================================================
' Macro principal que faz as células piscarem
' ============================================================
Sub PiscarAvisos()
    Dim ws As Worksheet
    Dim rng As Range
    Dim cell As Range
    Dim i As Integer
    Dim ultimaLinha As Long
    
    ' Define a planilha de controle
    Set ws = ThisWorkbook.Sheets("Controle de Intervalos")
    
    ' Encontra a última linha com dados na coluna A
    ultimaLinha = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ' Define o intervalo da coluna F (Aviso) a partir da linha 2
    Set rng = ws.Range("F2:F" & ultimaLinha)
    
    ' Verifica se já está piscando
    If Piscando Then
        MsgBox "O efeito piscante já está em execução!", vbInformation
        Exit Sub
    End If
    
    ' Ativa o modo piscante
    Piscando = True
    
    ' Loop para fazer piscar 5 vezes
    For i = 1 To 5
        ' Destaca as células com "SIM"
        For Each cell In rng
            If UCase(cell.Value) = "SIM" Then
                cell.Interior.Color = RGB(255, 0, 0) ' Vermelho
                cell.Font.Bold = True
            End If
        Next cell
        
        ' Pausa de 300ms
        Application.Wait Now + TimeValue("00:00:00.3")
        
        ' Remove o destaque
        For Each cell In rng
            If UCase(cell.Value) = "SIM" Then
                cell.Interior.Color = RGB(255, 255, 0) ' Amarelo
                cell.Font.Bold = True
            End If
        Next cell
        
        ' Pausa de 300ms
        Application.Wait Now + TimeValue("00:00:00.3")
    Next i
    
    ' Restaura a cor original (amarelo) para as células com "SIM"
    For Each cell In rng
        If UCase(cell.Value) = "SIM" Then
            cell.Interior.Color = RGB(255, 255, 0) ' Amarelo
        End If
    Next cell
    
    ' Finaliza o modo piscante
    Piscando = False
    
    MsgBox "Efeito piscante concluído!", vbInformation
End Sub

' ============================================================
' Macro para piscar continuamente (até ser interrompida)
' ============================================================
Sub PiscarContinuo()
    Dim ws As Worksheet
    Dim rng As Range
    Dim cell As Range
    Dim ultimaLinha As Long
    Dim contador As Integer
    
    ' Define a planilha de controle
    Set ws = ThisWorkbook.Sheets("Controle de Intervalos")
    
    ' Encontra a última linha com dados na coluna A
    ultimaLinha = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ' Define o intervalo da coluna F (Aviso) a partir da linha 2
    Set rng = ws.Range("F2:F" & ultimaLinha)
    
    ' Verifica se já está piscando
    If Piscando Then
        MsgBox "Clique em OK para parar o efeito piscante.", vbInformation
        Piscando = False
        Exit Sub
    End If
    
    ' Ativa o modo piscante
    Piscando = True
    
    contador = 0
    
    ' Loop contínuo (máximo 30 ciclos ou até ser interrompido)
    Do While Piscando And contador < 30
        ' Destaca as células com "SIM"
        For Each cell In rng
            If UCase(cell.Value) = "SIM" Then
                cell.Interior.Color = RGB(255, 0, 0) ' Vermelho
            End If
        Next cell
        
        Application.Wait Now + TimeValue("00:00:00.4")
        
        If Not Piscando Then Exit Do
        
        ' Remove o destaque
        For Each cell In rng
            If UCase(cell.Value) = "SIM" Then
                cell.Interior.Color = RGB(255, 255, 0) ' Amarelo
            End If
        Next cell
        
        Application.Wait Now + TimeValue("00:00:00.4")
        
        contador = contador + 1
    Loop
    
    ' Restaura a cor original
    For Each cell In rng
        If UCase(cell.Value) = "SIM" Then
            cell.Interior.Color = RGB(255, 255, 0) ' Amarelo
        End If
    Next cell
    
    Piscando = False
End Sub

' ============================================================
' Macro para destacar apenas uma célula específica
' ============================================================
Sub DestacarCelula(celula As String)
    Dim ws As Worksheet
    Dim targetCell As Range
    
    Set ws = ThisWorkbook.Sheets("Controle de Intervalos")
    Set targetCell = ws.Range(celula)
    
    ' Pisca a célula específica 3 vezes
    Dim i As Integer
    For i = 1 To 3
        targetCell.Interior.Color = RGB(255, 0, 0) ' Vermelho
        Application.Wait Now + TimeValue("00:00:00.3")
        targetCell.Interior.Color = RGB(255, 255, 0) ' Amarelo
        Application.Wait Now + TimeValue("00:00:00.3")
    Next i
End Sub

' ============================================================
' Auto-executar ao abrir a planilha (opcional)
' ============================================================
' Descomente as linhas abaixo se quiser que verifique automaticamente
' ao abrir o arquivo:
'
' Private Sub Workbook_Open()
'     Dim ws As Worksheet
'     Set ws = ThisWorkbook.Sheets("Controle de Intervalos")
'     MsgBox "Planilha de Controle de Intervalos aberta!" & vbCrLf & _
'            "Verifique a coluna 'Aviso - Chamar Aluno'." & vbCrLf & _
'            "Use ALT+F8 para executar a macro PiscarAvisos.", vbInformation
' End Sub
