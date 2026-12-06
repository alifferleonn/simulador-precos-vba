Attribute VB_Name = "ModuloSimulador"
Option Explicit

' Simulador de precos: calcula o preco final para atingir o lucro liquido alvo.
' Preco = CustoTotal / (1 - Imposto - Comissao - LucroAlvo)

Public Sub CalcularPrecos()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("Produtos")
    Dim ultima As Long, i As Long
    Dim custoTotal As Double, divisor As Double, preco As Double
    Dim ok As Long, erros As Long

    ultima = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Application.ScreenUpdating = False

    For i = 2 To ultima
        If Not IsNumeric(ws.Cells(i, 2).Value) Or IsEmpty(ws.Cells(i, 2).Value) Then
            ws.Cells(i, 10).Value = "Custo invalido"
            erros = erros + 1
        Else
            custoTotal = (Num(ws.Cells(i, 2).Value) + Num(ws.Cells(i, 3).Value)) * (1 + Num(ws.Cells(i, 4).Value))
            divisor = 1 - Num(ws.Cells(i, 5).Value) - Num(ws.Cells(i, 6).Value) - Num(ws.Cells(i, 7).Value)
            If divisor <= 0 Then
                ws.Cells(i, 8).ClearContents
                ws.Cells(i, 9).ClearContents
                ws.Cells(i, 10).Value = "Percentuais somam 100% ou mais"
                erros = erros + 1
            Else
                preco = Round(custoTotal / divisor, 2)
                ws.Cells(i, 8).Value = preco
                ws.Cells(i, 9).Value = Round(preco * (1 - Num(ws.Cells(i, 5).Value) - Num(ws.Cells(i, 6).Value)) - custoTotal, 2)
                ws.Cells(i, 10).Value = "OK"
                ok = ok + 1
            End If
        End If
    Next i

    Application.ScreenUpdating = True
    MsgBox ok & " produto(s) calculado(s), " & erros & " com erro.", vbInformation, "Simulador"
End Sub

' Importa um CSV (Produto;Custo;Frete;Tarifa;Imposto;Comissao;LucroAlvo) para a aba Produtos
Public Sub ImportarCSV()
    Dim caminho As Variant
    caminho = Application.GetOpenFilename("CSV (*.csv),*.csv", , "Selecione o CSV de produtos")
    If caminho = False Then Exit Sub

    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("Produtos")
    Dim f As Integer: f = FreeFile
    Dim linha As String, partes() As String, r As Long, c As Long

    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    Open CStr(caminho) For Input As #f
    Line Input #f, linha ' pula cabecalho
    Do While Not EOF(f)
        Line Input #f, linha
        If Len(Trim(linha)) > 0 Then
            partes = Split(linha, ";")
            ws.Cells(r, 1).Value = partes(0)
            For c = 1 To UBound(partes)
                If c <= 6 Then ws.Cells(r, c + 1).Value = Val(Replace(partes(c), ",", "."))
            Next c
            r = r + 1
        End If
    Loop
    Close #f
    CalcularPrecos
End Sub

' Cria a aba Relatorio com resumo e destaca produtos de menor lucro
Public Sub GerarRelatorio()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("Produtos")
    Dim rel As Worksheet, ultima As Long, i As Long, linhaRel As Long

    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("Relatorio").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set rel = ThisWorkbook.Worksheets.Add(After:=ws)
    rel.Name = "Relatorio"
    rel.Range("A1:D1").Value = Array("Produto", "Preco final", "Lucro liquido", "Margem liquida")
    rel.Range("A1:D1").Font.Bold = True

    ultima = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    linhaRel = 2
    For i = 2 To ultima
        If ws.Cells(i, 10).Value = "OK" Then
            rel.Cells(linhaRel, 1).Value = ws.Cells(i, 1).Value
            rel.Cells(linhaRel, 2).Value = ws.Cells(i, 8).Value
            rel.Cells(linhaRel, 3).Value = ws.Cells(i, 9).Value
            rel.Cells(linhaRel, 4).Value = ws.Cells(i, 9).Value / ws.Cells(i, 8).Value
            linhaRel = linhaRel + 1
        End If
    Next i

    rel.Range("B2:C" & linhaRel).NumberFormat = "R$ #,##0.00"
    rel.Range("D2:D" & linhaRel).NumberFormat = "0.0%"
    rel.Cells(linhaRel + 1, 1).Value = "Total de lucro liquido"
    rel.Cells(linhaRel + 1, 3).Formula = "=SUM(C2:C" & linhaRel - 1 & ")"
    rel.Cells(linhaRel + 1, 3).NumberFormat = "R$ #,##0.00"
    rel.Range("A" & linhaRel + 1 & ":C" & linhaRel + 1).Font.Bold = True
    rel.Columns("A:D").AutoFit
End Sub

' Le numero de uma celula independente do idioma do Excel (virgula ou ponto)
Private Function Num(ByVal v As Variant) As Double
    If IsNumeric(v) And Not IsEmpty(v) Then Num = CDbl(v) Else Num = 0
End Function
