Public Sub Bordero_Assessorias_Automatico()

    Dim BAuto As Workbook
    Dim BTodos As Worksheet, BBloqueios As Worksheet

    On Error GoTo TratarErro

    If CaminhoOFICIAL = "" Then
        CaminhoOFICIAL = DefinirCaminho()
    End If

    ApagaDados

    AbrirPlanilhas
      
    SepararClientes ws10

    CriarPlanilhasBordero wA, wB, ws10, wsNova

    CriarAbaTodos

    InicializarSessaoSAP

    TiraBloqs

    ApagaLC

    BaixarBoletos

    ColocarBloqs
    
    CriarAbaNFs wbA
    CriarAbaNFs wbB

    AjustarNFS wbA
    AjustarNFS wbB

    MsgBox "Borderôs criados e boletos baixados com sucesso! Adicione os arquivos de baixa na pasta correspondente.", vbInformation
    Exit Sub

TratarErro:
    MsgBox "Ocorreu um erro na etapa " & Err.Source & ": " & Err.Description, vbCritical
End Sub

Private Sub ApagaDados()

    Dim BAuto As Workbook, BTodos As Worksheet, BBloqueios As Worksheet

    Set BAuto = Workbooks("Borderôs Automaticos.xlsm")
    Set BTodos = BAuto.Sheets("TODOS")
    Set B = BAuto.Sheets("B")
    Set LCs = BAuto.Sheets("LCs")

    BTodos.Range("A1:D" & BTodos.Cells(BTodos.Rows.Count, "A").End(xlUp).Row).ClearContents
    LCs.Range("A1:A" & LCs.Cells(LCs.Rows.Count, "A").End(xlUp).Row).ClearContents
    B.Range("A1:A" & B.Cells(B.Rows.Count, "A").End(xlUp).Row).ClearContents

End Sub

Public Function DefinirCaminho() As String

    Dim posicao As Long
    Dim inicio As String

    posicao = InStr(1, ThisWorkbook.Path, "\Shared\", vbTextCompare)

    If posicao > 0 Then
        inicio = Left(ThisWorkbook.Path, posicao - 1)
        DefinirCaminho = inicio & "\Shared\"
    Else
        MsgBox "\Shared\ não encontrado no caminho.", vbCritical
        DefinirCaminho = ""
    End If

End Function

Public Sub AbrirPlanilhas()

    Dim caminho1 As String, caminho2 As String, caminho3 As String
    caminho1 = CaminhoOFICIAL & "Caminho\Planilha1.xlsx"
    caminho2 = CaminhoOFICIAL & "Caminho\Planilha2.xlsx"
    caminho3 = CaminhoOFICIAL & "Caminho\Planilha3.xlsx"

    If Dir(caminho1) <> "" Then
        Set w10 = Workbooks.Open(Filename:=caminho1, CorruptLoad:=xlRepairFile)
    Else
        MsgBox "Arquivo no encontrado: nome do arquivo 1"
        Exit Sub
    End If

    If Dir(caminho2) <> "" Then
        Set wA = Workbooks.Open(Filename:=caminho2, CorruptLoad:=xlRepairFile)
    Else
        MsgBox "Arquivo no encontrado: nome do arquivo 2"
        Exit Sub
    End If

    If Dir(caminho3) <> "" Then
        Set wB = Workbooks.Open(Filename:=caminho3, CorruptLoad:=xlRepairFile)
    Else
        MsgBox "Arquivo no encontrado: nome do arquivo 3"
        Exit Sub
    End If
    
     Set wsA = wA.Sheets("UM")
     Set ws10 = w10.Sheets("DOIS")
     Set wsB = wB.Sheets("TRÊS")
     
     wsA.Columns("AA").Insert Shift:=xlToRight
     wsB.Columns("AA").Insert Shift:=xlToRight
     
    
End Sub

Private Sub SepararClientes(ws10 As Worksheet)
    
    Dim dict As Object
    Dim ultimaLinha As Long, i As Long, linhaNova As Long
    Dim codigo As Variant
    Dim valor As Double, totalGeral As Double

    If Not w10 Is Nothing Then
        w10.Activate
        w10.Windows(1).Visible = True
    Else
        MsgBox "A planilha não est aberta.", vbCritical
        Exit Sub
    End If

    Set dict = CreateObject("Scripting.Dictionary")

    With ws10
        ultimaLinha = .Cells(.Rows.Count, "A").End(xlUp).Row
        For i = 2 To ultimaLinha

            codigo = .Cells(i, "A").Value
            valor = .Cells(i, "R").Value

             If IsNumeric(valor) And Not IsEmpty(codigo) Then
                If dict.exists(codigo) Then
                    dict(codigo) = dict(codigo) + valor
                Else
                    dict.Add codigo, valor
                End If
            
                 totalGeral = totalGeral + valor

            End If
        Next i
    End With

    Set wsNova = Sheets.Add(After:=Sheets(Sheets.Count))
    wsNova.Name = "Resumo"
    wsNova.Cells(1, 1).Value = "Codigo Cliente"
    wsNova.Cells(1, 2).Value = "Total"
    linhaNova = 2

    With wsNova
        For Each codigo In dict.Keys
            .Cells(linhaNova, 1).Value = codigo
            .Cells(linhaNova, 2).Value = dict(codigo)
            linhaNova = linhaNova + 1
        Next codigo
        .Cells(linhaNova, 1).Value = "Total Geral"
        .Cells(linhaNova, 2).Value = totalGeral
    End With

    AdicionarClientesAleatorios wsNova, ws10, totalGeral

End Sub

Private Sub AdicionarClientesAleatorios(wsNova As Worksheet, ws10 As Worksheet, totalGeral As Double)

    Dim BAuto As Workbook, BBorde As Worksheet
    Dim limite As Double, somaSelecionada As Double, clienteValor As Double
    Dim ultimaLinha As Long, indiceAleatorio As Long, i As Long
    Dim indicesDisponiveis As Collection
    
    Set BAuto = Workbooks("Borderôs Automaticos.xlsm")
    Set BBorde = BAuto.Sheets("Borderôs")
    
    porcentual = BBorde.Range("C3").Value
    
    With ws10
        ultimaLinha = .Cells(.Rows.Count, 1).End(xlUp).Row
        limite = totalGeral * porcentual
        somaSelecionada = 0

        Set indicesDisponiveis = New Collection

        For i = 2 To ultimaLinha - 1
            If .Cells(i, 1).Value <> "" And IsNumeric(.Cells(i, 2).Value) Then
                If .Cells(i, 2).Value > 0 Then
                indicesDisponiveis.Add i
                End If
            End If
        Next i

        Randomize

        Do While somaSelecionada < limite And indicesDisponiveis.Count > 0
            indiceAleatorio = indicesDisponiveis(Int(Rnd * indicesDisponiveis.Count) + 1)
            clienteValor = .Cells(indiceAleatorio, 2).Value
            If somaSelecionada + clienteValor <= limite Then
                somaSelecionada = somaSelecionada + clienteValor
                .Cells(indiceAleatorio, 1).Interior.Color = vbYellow
                .Cells(indiceAleatorio, 2).Interior.Color = vbYellow
             End If

            For i = 1 To indicesDisponiveis.Count
                If indicesDisponiveis(i) = indiceAleatorio Then
                    indicesDisponiveis.Remove i
                    Exit For
                End If
            Next i
        Loop
    End With
    
End Sub

Private Sub CriarPlanilhasBordero(wA As Workbook, wB As Workbook, ws10 As Worksheet, wsNova As Worksheet)

    Dim A As Worksheet, B As Worksheet
    Dim celulaResumo As Range, celulaInclusao As Range, celula As Range
    Dim corAmarela As Long, linhaA As Long, linhaB As Long, ultimaLinhaResumo As Long
    Dim caminhoDestino As String, caminhoCopia As String, nomeCliente As String, nome As String, nome1 As String
    Dim clientesAmarelos As Object

    Set wsNova = w10.Sheets("Resumo")
    wsNova.Columns("A").NumberFormat = "@"
    ws10.Columns("A").NumberFormat = "@"
    ultimaLinhaResumo = wsNova.Cells(wsNova.Rows.Count, "A").End(xlUp).Row

    For Each celula In wsNova.Range("A1:A" & ultimaLinhaResumo)
        If Not IsEmpty(celula.Value) Then celula.Value = CStr(celula.Value)
    Next celula

    caminhoDestino = CaminhoOFICIAL & "Caminho" & Format(Date, "mm.yyyy") & "\"
    caminhoCopia = CaminhoOFICIAL & "caminho\PlanilhaBase.xlsx"
    
    nome = "BorderôA" & Format(Date, "dd.mm") & ".xlsx"
    nome1 = "BorderôB" & Format(Date, "dd.mm") & ".xlsx"
    
    FileCopy caminhoCopia, caminhoDestino & nome
    FileCopy caminhoCopia, caminhoDestino & nome1
    
    Set wbA = Workbooks.Open(caminhoDestino & nome)
    Set wbB = Workbooks.Open(caminhoDestino & nome1)
   
    Set A = wbA.Sheets("NOME_DA_ABA")
    Set B = wbB.Sheets("NOME_DA_ABA")
   
    Set clientesAmarelos = CreateObject("Scripting.Dictionary")
    corAmarela = RGB(255, 255, 0)
    linhaA = A.Cells(A.Rows.Count, "A").End(xlUp).Row + 1
    linhaB = B.Cells(B.Rows.Count, "A").End(xlUp).Row + 1
   
    With wsNova
        For Each celulaResumo In .Range("A2:A" & ultimaLinhaResumo)
            If celulaResumo.Interior.Color = corAmarela Then
                If Not clientesAmarelos.exists(Trim(CStr(celulaResumo.Value))) Then
                    clientesAmarelos.Add Trim(CStr(celulaResumo.Value)), True
                End If
            End If
         Next celulaResumo
    End With

    With ws10
        For Each celulaInclusao In .Range("A2:A" & .Cells(.Rows.Count, "A").End(xlUp).Row)
            nomeCliente = Trim(CStr(celulaInclusao.Value))
                If nomeCliente <> "" Then
                     If clientesAmarelos.exists(nomeCliente) Then
                        celulaInclusao.EntireRow.Copy Destination:=A.Rows(linhaA)
                        linhaA = linhaA + 1
                     Else
                        celulaInclusao.EntireRow.Copy Destination:=B.Rows(linhaB)
                         linhaB = linhaB + 1
                    End If
                End If
        Next celulaInclusao
    End With
    
    
    Application.Wait Now + TimeValue("00:00:10")
    PreencherInclusao wbA, wA, A, wsA
    Application.Wait Now + TimeValue("00:00:10")
    PreencherInclusao wbB, wB, B, wsB
    Application.Wait Now + TimeValue("00:00:10")
    w10.Close SaveChanges:=False

End Sub

Private Sub PreencherInclusao(wbDestino As Workbook, WbOrigem As Workbook, wsDestino As Worksheet, wsOrigem As Worksheet)

    Dim ultimaLinhaOrigem As Long, ultimaLinhaDestino As Long, linhaAtual As Long

    If Not wbDestino Is Nothing Then
        wbDestino.Activate
        wbDestino.Windows(1).Visible = True
    Else
        MsgBox "A planilha não esta aberta.", vbCritical
        Exit Sub
    End If
    
    ultimaLinhaOrigem = wsOrigem.Cells(wsOrigem.Rows.Count, "A").End(xlUp).Row
    ultimaLinhaDestino = wsDestino.Cells(wsDestino.Rows.Count, "A").End(xlUp).Row + 1
    
    For linhaAtual = 2 To ultimaLinhaOrigem
        If Application.WorksheetFunction.CountA(wsOrigem.Rows(linhaAtual)) > 0 Then
            wsOrigem.Rows(linhaAtual).Copy Destination:=wsDestino.Rows(ultimaLinhaDestino)
            ultimaLinhaDestino = ultimaLinhaDestino + 1
        End If
    Next linhaAtual

   WbOrigem.Close SaveChanges:=False

End Sub

Private Sub CriarAbaTodos()

    Dim BAuto As Workbook
    Dim BTodos As Worksheet, Bretirar As Worksheet
    Dim Vis As Range
    Dim Ult As Long, ultM As Long, Ul As Long

    Set BAuto = Workbooks("Borderôs Automaticos.xlsm")
    Set BTodos = BAuto.Sheets("TODOS")
    Set Bretirar = BAuto.Sheets("Retirar")
    
    If A Is Nothing Then
        Set A = wbA.Sheets("NOME_DA_ABA")
    End If
    
    If B Is Nothing Then
        Set B = wbB.Sheets("NOME_DA_ABA")
    End If
    
    Application.Wait Now + TimeValue("00:00:20")
    
    A.Activate
    With A
         ultM = .Cells(.Rows.Count, "A").End(xlUp).Row
         .Range("AC2").FormulaLocal = "=PROCX(A2;'[Borderôs Automaticos.xlsm]Retirar'!$B:$B;'[Borderôs Automaticos.xlsm]Retirar'!$B:$B;""ERRO"")"
         .Range("AC2").AutoFill Destination:=Range("AC2:AC" & ultM)
         .Range("A1:AC" & ultM).AutoFilter Field:=29, Criteria1:="<>ERRO"
         
        On Error Resume Next
         Set Vis = .Range("A2:A" & ultM).SpecialCells(xlCellTypeVisible)
        On Error GoTo 0
        
        If Not Vis Is Nothing Then
            Vis.EntireRow.Delete
        End If

        If .AutoFilterMode Then .AutoFilter.ShowAllData
        .Range("AC2:AC" & ultM).ClearContents
    End With
    
   B.Activate
    With B
         ultM = .Cells(.Rows.Count, "A").End(xlUp).Row
         .Range("AC2").FormulaLocal = "=PROCX(A2;'[Borderôs Automaticos.xlsm]Retirar'!$B:$B;'[Borderôs Automaticos.xlsm]Retirar'!$B:$B;""ERRO"")"
         .Range("AC2").AutoFill Destination:=Range("AC2:AC" & ultM)
         .Range("A1:AC" & ultM).AutoFilter Field:=29, Criteria1:="<>ERRO"
   
        On Error Resume Next
         Set Vis = .Range("A2:A" & ultM).SpecialCells(xlCellTypeVisible)
        On Error GoTo 0

        If Not Vis Is Nothing Then
            Vis.EntireRow.Delete
        End If

        If .AutoFilterMode Then .AutoFilter.ShowAllData
        .Range("AC2:AC" & ultM).ClearContents
    End With
   
  
    A.Columns("A:A").Copy
    BTodos.Columns("A:A").PasteSpecial xlPasteAll
    A.Columns("N:N").Copy
    BTodos.Columns("B:B").PasteSpecial xlPasteAll
    A.Columns("T:T").Copy
    BTodos.Columns("C:C").PasteSpecial xlPasteAll
    Application.CutCopyMode = False
    
    With BTodos
        Ul = .Cells(.Rows.Count, "A").End(xlUp).Row
         .Range("D2:D" & Ul).Value = "A"
    End With

    Ult = BTodos.Cells(BTodos.Rows.Count, "A").End(xlUp).Row + 1
  
    B.Range("A2:A" & B.Cells(B.Rows.Count, "A").End(xlUp).Row).Copy
    BTodos.Range("A" & BTodos.Cells(BTodos.Rows.Count, "A").End(xlUp).Row + 1).PasteSpecial xlPasteAll
    B.Range("N2:N" & B.Cells(B.Rows.Count, "N").End(xlUp).Row).Copy
    BTodos.Range("B" & BTodos.Cells(BTodos.Rows.Count, "B").End(xlUp).Row + 1).PasteSpecial xlPasteAll
    B.Range("T2:T" & B.Cells(B.Rows.Count, "T").End(xlUp).Row).Copy
    BTodos.Range("C" & BTodos.Cells(BTodos.Rows.Count, "C").End(xlUp).Row + 1).PasteSpecial xlPasteAll
    Application.CutCopyMode = False
    
    With BTodos
        Ul = .Cells(.Rows.Count, "A").End(xlUp).Row
        .Range("D" & Ult & ":D" & Ul).Value = "B"
    End With
    
End Sub

Private Sub InicializarSessaoSAP()

    On Error Resume Next

    Set SapGuiAuto = GetObject("SAPGUI")
    If SapGuiAuto Is Nothing Then
        MsgBox "SAP não está aberto!"
        Exit Sub
    End If

    Set ATUAL = SapGuiAuto.GetScriptingEngine

    If ATUAL.Children.Count = 0 Then
        MsgBox "Nenhuma conexão SAP encontrada!"
        Exit Sub
    End If

    Set Connection = ATUAL.Children(0)

    If Connection.Children.Count = 0 Then
        MsgBox "Nenhuma sessão SAP aberta!"
        Exit Sub
    End If

    Set session = Connection.Children(0)

    On Error GoTo 0
   
End Sub

Private Sub TiraBloqs()

    Dim BAuto As Workbook, BTodos As Worksheet
    Dim NOME3 As String, CaminhoComp As String
    Dim ultim As Long

    Set BAuto = Workbooks("Borderôs Automaticos.xlsm")
    Set BTodos = BAuto.Sheets("TODOS")

    With session
        BTodos.Columns("A:A").Copy
        .findById("wnd[0]/tbar[0]/okcd").Text = "/Nfbl5h"
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/ctxtS_CCODE-LOW").Text = "4400"
        .findById("wnd[0]/usr/ctxtS_CCODE-LOW").caretPosition = 4
        .findById("wnd[0]/usr/btn%_S_CUST_%_APP_%-VALU_PUSH").press
        .findById("wnd[1]/tbar[0]/btn[16]").press
        .findById("wnd[1]/tbar[0]/btn[24]").press
        .findById("wnd[1]/tbar[0]/btn[8]").press
        .findById("wnd[0]/usr/ctxtP_LAYOUT").Text = "/F110"
        .findById("wnd[0]/tbar[1]/btn[8]").press
        BTodos.Columns("C:C").Copy
        .findById("wnd[0]/shellcont/shell").setCurrentCell -1, "XREF3"
        .findById("wnd[0]/shellcont/shell").firstVisibleColumn = "XREF3"
        .findById("wnd[0]/shellcont/shell").selectColumn "XREF3"
        .findById("wnd[0]/shellcont/shell").contextMenu
        .findById("wnd[0]/shellcont/shell").pressToolbarContextButton "&MB_FILTER"
        .findById("wnd[0]/shellcont/shell").selectContextMenuItem "&FILTER"
        .findById("wnd[1]/usr/ssub%_SUBSCREEN_FREESEL:SAPLSSEL:1105/btn%_%%DYN001_%_APP_%-VALU_PUSH").press
        .findById("wnd[2]/tbar[0]/btn[24]").press
        .findById("wnd[2]/tbar[0]/btn[8]").press
        .findById("wnd[1]/tbar[0]/btn[0]").press
    End With
    
    With BTodos
    ultim = .Cells(.Rows.Count, "A").End(xlUp).Row
    End With
    
    If Not Verificalinhas(BTodos, "A", ultim) Then Exit Sub
   
    NOME3 = "FBLCOMPILADA" & Format(Date, "dd.mm") & ".xlsx"
    CaminhoComp = CaminhoOFICIAL & "Caminho"

    With session
        .findById("wnd[0]/shellcont/shell").contextMenu
        .findById("wnd[0]/shellcont/shell").selectContextMenuItem "&XXL"
        .findById("wnd[1]/tbar[0]/btn[0]").press
        .findById("wnd[1]/usr/ctxtDY_PATH").Text = CaminhoComp
        .findById("wnd[1]/usr/ctxtDY_FILENAME").Text = NOME3
        .findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 11
        .findById("wnd[1]/tbar[0]/btn[11]").press
        .findById("wnd[0]/shellcont/shell").setCurrentCell -1, ""
        .findById("wnd[0]/shellcont/shell").SelectAll
        .findById("wnd[0]/shellcont/shell").pressToolbarButton "MASS_CHANGE"
        .findById("wnd[1]/usr/ctxt*BSEG-ZLSPR").Text = " "
        .findById("wnd[1]/usr/ctxt*BSEG-ZLSCH").Text = "D"
        .findById("wnd[1]/usr/ctxt*BSEG-MANSP").Text = " "
        .findById("wnd[1]/usr/ctxt*BSEG-DTWS1").Text = "02"
        .findById("wnd[1]/usr/ctxt*BSEG-DTWS1").SetFocus
        .findById("wnd[1]/usr/ctxt*BSEG-DTWS1").caretPosition = 0
        .findById("wnd[1]/tbar[0]/btn[0]").press
    End With

End Sub

Private Sub ApagaLC()

    Dim FBLCOMP As Workbook, wFBL As Worksheet, wsLC As Worksheet
    Dim ultimaLinha As Long, linhaAtual As Long, posatual As Long, linhatela As String
    Dim CaminhoCompi As String, statusSAP As String, NOME3 As String, CaminhoComp As String, valU As String
    Dim Z As Integer
 
    Set BAuto = Workbooks("Borderôs Automaticos.xlsm")
    Set BTodos = BAuto.Sheets("TODOS")
    
    NOME3 = "FBLCOMPILADA" & Format(Date, "dd.mm") & ".xlsx"
    CaminhoComp = CaminhoOFICIAL & "Caminho"
    
    CaminhoCompi = CaminhoComp & NOME3
 
    Set FBLCOMP = Workbooks.Open(CaminhoCompi)
    Set wFBL = FBLCOMP.Sheets("Sheet1")
    Set wsLC = BAuto.Sheets("LCs")

    wFBL.Columns("W:W").Copy
    wsLC.Columns("A:A").PasteSpecial xlPasteAll
    Application.CutCopyMode = False
    
    With wsLC
        ultimaLinha = .Cells(.Rows.Count, "A").End(xlUp).Row
        .Range("A1:A" & ultimaLinha).AutoFilter Field:=1, Criteria1:="="
        On Error Resume Next
        .Range("A2:A" & ultimaLinha).SpecialCells(xlCellTypeVisible).EntireRow.Delete
        On Error GoTo 0
        If .AutoFilterMode Then .AutoFilter.ShowAllData
    End With

    With session
        .findById("wnd[0]/tbar[0]/okcd").Text = "/nf-23"
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/sub:SAPMF05A:0131/radRF05A-XPOS1[2,0]").Select
        .findById("wnd[0]/usr/ctxtRF05A-AGKON").Text = "445101079"
        .findById("wnd[0]/usr/sub:SAPMF05A:0131/radRF05A-XPOS1[2,0]").SetFocus
        .findById("wnd[0]/usr/ctxtRF05A-AGUMS").Text = "R"
        .findById("wnd[0]/usr/sub:SAPMF05A:0131/radRF05A-XPOS1[2,0]").SetFocus
        .findById("wnd[0]").sendVKey 2
        .findById("wnd[0]/tbar[1]/btn[7]").press
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/sub:SAPMF05A:0710/radRF05A-XPOS1[2,0]").Select
        .findById("wnd[0]/usr/ctxtRF05A-AGKON").Text = ""
        .findById("wnd[0]/usr/sub:SAPMF05A:0710/radRF05A-XPOS1[2,0]").SetFocus
        .findById("wnd[0]").sendVKey 2
    End With
    
    wsLC.Activate
    ultimaLinha = wsLC.Cells(wsLC.Rows.Count, "A").End(xlUp).Row
    linhaAtual = 2

    Do While linhaAtual <= ultimaLinha
       With session
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[0,0]").Text = ActiveCell.Offset(1, 0).Value
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[1,0]").Text = ActiveCell.Offset(2, 0).Value
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[2,0]").Text = ActiveCell.Offset(3, 0).Value
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[3,0]").Text = ActiveCell.Offset(4, 0).Value
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[4,0]").Text = ActiveCell.Offset(5, 0).Value
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[5,0]").Text = ActiveCell.Offset(6, 0).Value
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[6,0]").Text = ActiveCell.Offset(7, 0).Value
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[7,0]").Text = ActiveCell.Offset(8, 0).Value
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[8,0]").Text = ActiveCell.Offset(9, 0).Value
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[9,0]").Text = ActiveCell.Offset(10, 0).Value
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[10,0]").Text = ActiveCell.Offset(11, 0).Value
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[11,0]").Text = ActiveCell.Offset(12, 0).Value
            .findById("wnd[0]/usr/sub:SAPMF05A:0731/txtRF05A-SEL01[12,0]").Text = ActiveCell.Offset(13, 0).Value
Tentativa:
            .findById("wnd[0]").sendVKey 0
            .findById("wnd[0]").sendVKey 0

            statusSAP = .findById("wnd[0]/sbar").Text

            If statusSAP = "Dados gravados; outros valores podem ser inseridos" Then
                linhaAtual = linhaAtual + 14
                ActiveCell.Offset(14, 0).Select
            ElseIf statusSAP = "N�o foi encontrado nenhum item de documento adequado; verificar" Then
                 GoTo Tentativa
            ElseIf InStr(statusSAP, "Conta") > 0 Then
                 GoTo Tentativa
            ElseIf statusSAP = "" Then
                 linhaAtual = linhaAtual + 14
                 ActiveCell.Offset(14, 0).Select
            End If
        End With

        If Trim(wsLC.Cells(linhaAtual, 1).Value) = "" Then Exit Do
    Loop
    
    session.findById("wnd[0]/tbar[1]/btn[16]").press
    
    
    aposatual = 0
 
    For Z = 0 To 500
     linhatela = Z Mod 10
        If Z > 0 And Z Mod 10 = 0 Then
            aposatual = aposatual + 10
        
            session.findById("wnd[0]/usr/tabsTS/tabpMAIN/ssubPAGE:SAPDF05X:6102/" & "tblSAPDF05XTC_6102").VerticalScrollbar.Position = aposatual
        End If

        With session

            On Error Resume Next
            valU = .findById("wnd[0]/usr/tabsTS/tabpMAIN/ssubPAGE:SAPDF05X:6102/" & "tblSAPDF05XTC_6102/txtDF05B-PSBET[7," & linhatela & "]").Text
            On Error GoTo 0


            If valU = "0" Then Exit For

            If Right(valU, 1) = "-" Then
                .findById("wnd[0]/usr/tabsTS/tabpMAIN/ssubPAGE:SAPDF05X:6102/" & "tblSAPDF05XTC_6102/txtDF05B-PSBET[7," & linhatela & "]").SetFocus
                .findById("wnd[0]").sendVKey 2

            End If

        End With

    Next Z
     
    session.findById("wnd[0]/tbar[0]/btn[11]").press
    

    With BTodos
        .Columns("A:A").Copy
        BAuto.Sheets("B").Columns("A:A").PasteSpecial xlPasteAll
        Application.CutCopyMode = False
        BAuto.Sheets("B").Range("A:A").RemoveDuplicates Columns:=1, Header:=xlNo
        BAuto.Sheets("B").Columns("A:A").Copy
    End With

End Sub

Private Sub BaixarBoletos()

    Dim BAuto As Workbook, wsB As Worksheet
    Dim CaminhoBoletos As String, textremessa As String, dta As String

    Set BAuto = Workbooks("Borderôs Automaticos.xlsm")
    Set wsC = BAuto.Sheets("C")
    
    wsC.Columns("A:A").Copy

    CaminhoBoletos = CaminhoOFICIAL & "Caminhos\Boletos\" & Format(Date, "dd.mm.yyyy")
    textremessa = "D" & Format(Date, "dd.mm") & ".TXT"
    
    Application.Wait Now + TimeValue("00:00:15")

    With session
        .findById("wnd[0]/tbar[0]/okcd").Text = "/NF110"
        .findById("wnd[0]").sendVKey 0

        dta = Format(Date, "dd.mm.yyyy")
   
        .findById("wnd[0]/usr/ctxtF110V-LAUFD").Text = dta
        .findById("wnd[0]/usr/ctxtF110V-LAUFI").Text = "NDBR9"
        .findById("wnd[0]/usr/ctxtF110V-LAUFI").SetFocus
        .findById("wnd[0]/usr/ctxtF110V-LAUFI").caretPosition = 5
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpPAR").Select
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpPAR/ssubSUBSCREEN_BODY:SAPF110V:0202/tblSAPF110VCTRL_FKTTAB/txtF110V-BUKLS[0,0]").Text = "4400"
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpPAR/ssubSUBSCREEN_BODY:SAPF110V:0202/tblSAPF110VCTRL_FKTTAB/ctxtF110V-ZWELS[1,0]").Text = "D"
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpPAR/ssubSUBSCREEN_BODY:SAPF110V:0202/tblSAPF110VCTRL_FKTTAB/ctxtF110V-NEDAT[2,0]").Text = "31122029"
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpPAR/ssubSUBSCREEN_BODY:SAPF110V:0202/tblSAPF110VCTRL_FKTTAB/ctxtF110V-NEDAT[2,0]").SetFocus
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpPAR/ssubSUBSCREEN_BODY:SAPF110V:0202/tblSAPF110VCTRL_FKTTAB/ctxtF110V-NEDAT[2,0]").caretPosition = 8
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpPAR/ssubSUBSCREEN_BODY:SAPF110V:0202/subSUBSCR_SEL:SAPF110V:7004/btn%_R_KUNNR_%_APP_%-VALU_PUSH").press
        .findById("wnd[1]/tbar[0]/btn[24]").press
        .findById("wnd[1]/tbar[0]/btn[8]").press
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpSEL").Select
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpSEL/ssubSUBSCREEN_BODY:SAPF110V:0203/sub:SAPF110V:0203/ctxtF110V-TEXT1[0,11]").SetFocus
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpSEL/ssubSUBSCREEN_BODY:SAPF110V:0203/sub:SAPF110V:0203/ctxtF110V-TEXT1[0,11]").caretPosition = 0
        .findById("wnd[0]").sendVKey 4
        .findById("wnd[1]/usr/lbl[1,6]").SetFocus
        .findById("wnd[1]/usr/lbl[1,6]").caretPosition = 10
        .findById("wnd[1]").sendVKey 2
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpSEL/ssubSUBSCREEN_BODY:SAPF110V:0203/sub:SAPF110V:0203/txtF110V-LIST1[1,11]").Text = "02"
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpSEL/ssubSUBSCREEN_BODY:SAPF110V:0203/sub:SAPF110V:0203/txtF110V-LIST1[1,11]").SetFocus
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpSEL/ssubSUBSCREEN_BODY:SAPF110V:0203/sub:SAPF110V:0203/txtF110V-LIST1[1,11]").caretPosition = 2
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpLOG").Select
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpLOG/ssubSUBSCREEN_BODY:SAPF110V:0204/chkF110V-XTRFA").Selected = True
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpLOG/ssubSUBSCREEN_BODY:SAPF110V:0204/chkF110V-XTRZE").Selected = True
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpLOG/ssubSUBSCREEN_BODY:SAPF110V:0204/chkF110V-XTRBL").Selected = True
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpLOG/ssubSUBSCREEN_BODY:SAPF110V:0204/chkF110V-XTRBL").SetFocus
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpPRI").Select
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpPRI/ssubSUBSCREEN_BODY:SAPF110V:0205/tblSAPF110VCTRL_DRPTAB/ctxtF110V-VARI1[1,1]").Text = "ITAU_BOLETO_02"
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpSTA").Select
        .findById("wnd[1]/usr/btnSPOP-OPTION1").press
        .findById("wnd[1]/tbar[0]/btn[0]").press
        .findById("wnd[0]/usr/tabsF110_TABSTRIP/tabpSTA").Select
        .findById("wnd[1]/usr/btnSPOP-OPTION1").press
        .findById("wnd[0]/tbar[1]/btn[13]").press
        .findById("wnd[1]/tbar[0]/btn[0]").press

        Application.Wait Now + TimeValue("00:00:35")

        .findById("wnd[0]/tbar[1]/btn[14]").press
        .findById("wnd[0]/tbar[1]/btn[7]").press
        .findById("wnd[1]/usr/chkF110V-XMITD").Selected = True
        .findById("wnd[1]/usr/chkF110V-XMITD").SetFocus
        .findById("wnd[1]/tbar[0]/btn[0]").press

        Application.Wait Now + TimeValue("00:00:35")

        .findById("wnd[0]/tbar[1]/btn[14]").press
        .findById("wnd[0]/tbar[1]/btn[14]").press

        UserForm3.Show vbModeless
        Do Until UserForm3.Visible = False
            DoEvents
        Loop
   
        .findById("wnd[0]/mbar/menu[3]/menu[6]/menu[0]").Select
        .findById("wnd[0]/usr/tblSAPMFDTAFDTA_CONTROL").getAbsoluteRow(0).Selected = True
        .findById("wnd[0]/usr/tblSAPMFDTAFDTA_CONTROL/txtREGUT-LAUFD[0,0]").SetFocus
        .findById("wnd[0]/usr/tblSAPMFDTAFDTA_CONTROL/txtREGUT-LAUFD[0,0]").caretPosition = 0
        .findById("wnd[0]/usr/btnDOWNLOAD").press
        .findById("wnd[1]").sendVKey 4
        .findById("wnd[2]/usr/ctxtDY_PATH").Text = CaminhoBoletos
        .findById("wnd[2]/usr/ctxtDY_FILENAME").Text = textremessa
        .findById("wnd[2]/usr/ctxtDY_FILENAME").caretPosition = 10
        .findById("wnd[2]/tbar[0]/btn[11]").press
        .findById("wnd[1]/tbar[0]/btn[0]").press
    End With
End Sub

Private Sub ColocarBloqs()

    Dim ultim As Long
    Dim c As Range
    Dim temValor As Boolean
    Dim wsFBL As Worksheet

    Set BAuto = Workbooks("Borderôs Automaticos.xlsm")
    Set BTodos = BAuto.Sheets("TODOS")

    NOME3 = "FBLCOMPILADA" & Format(Date, "dd.mm") & ".xlsx"
    CaminhoComp = CaminhoOFICIAL & "Caminho"
    CaminhoCompi = CaminhoComp & NOME3

    Set FBLCOMP = Workbooks.Open(CaminhoCompi)

    If FBLCOMP Is Nothing Then
        MsgBox "A planilha FBLCOMPILADA não está aberta.", vbCritical
        Exit Sub
    End If

    Set wsFBL = FBLCOMP.Sheets("Sheet1")

    With wsFBL
        ultim = .Cells(.Rows.Count, "A").End(xlUp).Row

        If .AutoFilterMode Then
            If .FilterMode Then .ShowAllData
        End If

        .Range("A1:AE" & ultim).AutoFilter Field:=20, Criteria1:="<>"

        temValor = False

        For Each c In .Range("T2:T" & ultim)
            If Not c.EntireRow.Hidden Then
                If Len(Trim(c.Value)) > 0 Then
                    temValor = True
                    Exit For
                End If
            End If
        Next c

        If Not temValor Then GoTo Finalizar1
    End With

    BAuto.Activate
    BTodos.Columns("A:A").Copy
    With session
        .findById("wnd[0]/tbar[0]/okcd").Text = "/Nfbl5h"
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/ctxtS_CCODE-LOW").Text = "4400"
        .findById("wnd[0]/usr/btn%_S_CUST_%_APP_%-VALU_PUSH").press
        .findById("wnd[1]/tbar[0]/btn[16]").press
        .findById("wnd[1]/tbar[0]/btn[24]").press
        .findById("wnd[1]/tbar[0]/btn[8]").press
        .findById("wnd[0]/usr/ctxtP_LAYOUT").Text = "/F110"
        .findById("wnd[0]/tbar[1]/btn[8]").press
    End With

    '================ BLOQUEIO M ================
    With wsFBL

        If .AutoFilterMode Then
            If .FilterMode Then .ShowAllData
        End If

        .Range("A1:AE" & ultim).AutoFilter Field:=20, Criteria1:="M"

        temValor = False

        For Each c In .Range("T2:T" & ultim)
            If Not c.EntireRow.Hidden Then
                If Len(Trim(c.Value)) > 0 Then
                    temValor = True
                    Exit For
                End If
            End If
        Next c

        If Not temValor Then GoTo Finalizar

        On Error Resume Next
        .Range("R2:R" & ultim).SpecialCells(xlCellTypeVisible).Copy
        On Error GoTo 0

    End With

    With session

        .findById("wnd[0]/shellcont/shell").setCurrentCell -1, "XREF3"
        .findById("wnd[0]/shellcont/shell").firstVisibleColumn = "XREF3"
        .findById("wnd[0]/shellcont/shell").selectColumn "XREF3"
        .findById("wnd[0]/shellcont/shell").contextMenu
        .findById("wnd[0]/shellcont/shell").pressToolbarContextButton "&MB_FILTER"
        .findById("wnd[0]/shellcont/shell").selectContextMenuItem "&FILTER"
        .findById("wnd[1]/usr/ssub%_SUBSCREEN_FREESEL:SAPLSSEL:1105/btn%_%%DYN001_%_APP_%-VALU_PUSH").press
        .findById("wnd[2]/tbar[0]/btn[24]").press
        .findById("wnd[2]/tbar[0]/btn[8]").press
        .findById("wnd[1]/tbar[0]/btn[0]").press

        If Not Verificalinhas(wsFBL, "R", ultim) Then Exit Sub

        .findById("wnd[0]/shellcont/shell").SelectAll
        .findById("wnd[0]/shellcont/shell").pressToolbarButton "MASS_CHANGE"
        .findById("wnd[1]/usr/ctxt*BSEG-ZLSPR").Text = "M"
        .findById("wnd[1]/tbar[0]/btn[0]").press

        .findById("wnd[0]/shellcont/shell").pressToolbarContextButton "&MB_FILTER"
        .findById("wnd[0]/shellcont/shell").selectContextMenuItem "&DELETE_FILTER"

    End With

Finalizar:

    '================ BLOQUEIO U ================
    With wsFBL

        If .AutoFilterMode Then
            If .FilterMode Then .ShowAllData
        End If

        .Range("A1:AE" & ultim).AutoFilter Field:=20, Criteria1:="U"

        temValor = False

        For Each c In .Range("T2:T" & ultim)
            If Not c.EntireRow.Hidden Then
                If Len(Trim(c.Value)) > 0 Then
                    temValor = True
                    Exit For
                End If
            End If
        Next c

        If Not temValor Then GoTo Finalizar1

        On Error Resume Next
        .Range("R2:R" & ultim).SpecialCells(xlCellTypeVisible).Copy
        On Error GoTo 0

    End With

    With session

        .findById("wnd[0]/shellcont/shell").setCurrentCell -1, "XREF3"
        .findById("wnd[0]/shellcont/shell").firstVisibleColumn = "XREF3"
        .findById("wnd[0]/shellcont/shell").selectColumn "XREF3"
        .findById("wnd[0]/shellcont/shell").contextMenu
        .findById("wnd[0]/shellcont/shell").pressToolbarContextButton "&MB_FILTER"
        .findById("wnd[0]/shellcont/shell").selectContextMenuItem "&FILTER"
        .findById("wnd[1]/usr/ssub%_SUBSCREEN_FREESEL:SAPLSSEL:1105/btn%_%%DYN001_%_APP_%-VALU_PUSH").press
        .findById("wnd[2]/tbar[0]/btn[24]").press
        .findById("wnd[2]/tbar[0]/btn[8]").press
        .findById("wnd[1]/tbar[0]/btn[0]").press

        If Not Verificalinhas(wsFBL, "R", ultim) Then Exit Sub

        .findById("wnd[0]/shellcont/shell").SelectAll
        .findById("wnd[0]/shellcont/shell").pressToolbarButton "MASS_CHANGE"
        .findById("wnd[1]/usr/ctxt*BSEG-ZLSPR").Text = "U"
        .findById("wnd[1]/tbar[0]/btn[0]").press

    End With

Finalizar1:

    FBLCOMP.Close SaveChanges:=False

End Sub

Private Sub CriarAbaNFs(Ori As Workbook)

    Dim wsInclusao As Worksheet, wsNF As Worksheet
    Dim Data As String, caminhoNF As String, nomeNF As String, caminhoNFS As String
    Dim Ult As Long

    If Ori Is Nothing Then
        MsgBox "Workbook de origem não encontrado.", vbCritical
        Exit Sub
    End If
    
    Set BAuto = Workbooks("Borderôs Automaticos.xlsm")
    Set BTodos = BAuto.Sheets("TODOS")
    Set wsInclusao = Ori.Sheets("NOME_DA_ABA")
    Set wsNF = Ori.Sheets("NOTA FISCAL")
    
    nomeNF = "NFS.XLSX"
    caminhoNF = CaminhoOFICIAL & "Caminhos\NFS"
    caminhoNFS = caminhoNF & "\" & nomeNF
    Data = Format(Date, "dd.mm.yyyy")

    wsInclusao.Columns("A:A").Copy Destination:=wsNF.Columns("A:A")
    wsInclusao.Columns("N:N").Copy Destination:=wsNF.Columns("B:B")

    With session
        .findById("wnd[0]/tbar[0]/okcd").Text = "/NZFI_NFE_REPORT"
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/tbar[1]/btn[17]").press
        .findById("wnd[1]/usr/txtENAME-LOW").Text = ""
        .findById("wnd[1]/usr/txtENAME-LOW").SetFocus
        .findById("wnd[1]/usr/txtENAME-LOW").caretPosition = 0
        .findById("wnd[1]/tbar[0]/btn[8]").press
        .findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").currentCellRow = 30
        .findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").firstVisibleRow = 12
        .findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").selectedRows = "30"
        .findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").doubleClickCurrentCell
        .findById("wnd[0]/usr/ctxtS_BRANCH-HIGH").Text = "9999"
        .findById("wnd[0]/usr/ctxtS_PSTDAT-LOW").Text = "01.02.2022"
        .findById("wnd[0]/usr/ctxtS_PSTDAT-HIGH").Text = Data
        .findById("wnd[0]/usr/txtS_NFENUM-LOW").SetFocus
        .findById("wnd[0]/usr/txtS_NFENUM-LOW").caretPosition = 0
        .findById("wnd[0]/usr/btn%_S_NFENUM_%_APP_%-VALU_PUSH").press

        BAuto.Sheets("TODOS").Columns("B:B").Copy

        .findById("wnd[1]/tbar[0]/btn[24]").press
        .findById("wnd[1]/tbar[0]/btn[8]").press
        .findById("wnd[0]/usr/ctxtS_PARID-LOW").SetFocus
        .findById("wnd[0]/usr/ctxtS_PARID-LOW").caretPosition = 0
        .findById("wnd[0]/usr/btn%_S_PARID_%_APP_%-VALU_PUSH").press
   
        BAuto.Sheets("TODOS").Columns("A:A").Copy

        .findById("wnd[1]/tbar[0]/btn[24]").press
        .findById("wnd[1]/tbar[0]/btn[8]").press
        .findById("wnd[0]/usr/ctxtP_LAYOUT").Text = "/BORDERO"
        .findById("wnd[0]/usr/txtS_AWTYP-LOW").Text = ""
        .findById("wnd[0]/usr/txtS_AWTYP-LOW").SetFocus
        .findById("wnd[0]/usr/txtS_AWTYP-LOW").caretPosition = 0
        .findById("wnd[0]/tbar[1]/btn[8]").press
        .findById("wnd[0]/usr/cntlGRID1/shellcont/shell").setCurrentCell 70, "ACCESS_KEY"
        .findById("wnd[0]/usr/cntlGRID1/shellcont/shell").selectedRows = "70"
        .findById("wnd[0]/usr/cntlGRID1/shellcont/shell").contextMenu
        .findById("wnd[0]/usr/cntlGRID1/shellcont/shell").selectContextMenuItem "&XXL"
        .findById("wnd[1]/tbar[0]/btn[0]").press
        .findById("wnd[1]/usr/ctxtDY_PATH").Text = caminhoNF
        .findById("wnd[1]/usr/ctxtDY_FILENAME").Text = nomeNF
        .findById("wnd[1]/usr/ctxtDY_PATH").caretPosition = 11
        .findById("wnd[1]/tbar[0]/btn[11]").press

    End With

    Set NF1 = Workbooks.Open(caminhoNFS)

    Ult = wsNF.Cells(wsNF.Rows.Count, "B").End(xlUp).Row

    wsNF.Range("D2").FormulaLocal = "=Procx(C2;[NFS.XLSX]Sheet1!$A:$A;[NFS.XLSX]Sheet1!$C:$C;""ND"")"
    wsNF.Range("D2").AutoFill Destination:=wsNF.Range("D2:D" & Ult)
    
    With wsNF.Range("D2:D" & Ult)
    .NumberFormat = "@"
        For Each cel In .Cells
            cel.Value = CStr(cel.Value)
        Next cel
        
    .NumberFormat = "General"
    End With

    NF1.Close SaveChanges:=False

End Sub

Private Sub AjustarNFS(Ori As Workbook)

    Dim MD As Workbook, wMD As Worksheet, wcMd As Worksheet, orin As Worksheet, wsCodigo As Worksheet
    Dim CaminhoData As String, caminhoNF As String, caminhoNFS As String, nomeNF As String, Data As String
    Dim Voir As Range, cel As Range
    Dim Ult As Long, LAST As Long

    If Ori Is Nothing Then
        MsgBox "Workbook de origem inválido.", vbCritical
        Exit Sub
    End If

    Set orin = Ori.Sheets("NOTA FISCAL")
    CaminhoData = CaminhoOFICIAL & "Caminhos\Data.xlsx"
    Set MD = Workbooks.Open(CaminhoData)
    Set wMD = MD.Sheets("Sheet1")
    Set wcMd = MD.Sheets("CODIGO")
    Set BAuto = Workbooks("Borderôs Automaticos.xlsm")
    Set BTodos = BAuto.Sheets("TODOS")
    
    orin.Activate
    With orin
        Ult = .Cells(.Rows.Count, "A").End(xlUp).Row
        .Range("D1") = "CHAVES"
        .Range("E2").FormulaLocal = "=Procx(A2;'[Data.xlsx]Sheet1'!$A:$A;'[Data.xlsx]Sheet1'!$H:$H)"
        .Range("E2").AutoFill Destination:=Range("E2:E" & Ult)
        If .AutoFilterMode Then .AutoFilter.ShowAllData
        .Range("A2:D2" & Ult).AutoFilter Field:=4, Criteria1:="=ND"
        Set cnpf = .Range("E2:E" & Ult).SpecialCells(xlCellTypeVisible)
        
        On Error Resume Next
        Set Voir = .Range("A2:A" & Ult).SpecialCells(xlCellTypeVisible)
        On Error GoTo 0
        
        If Voir Is Nothing Then GoTo PULAR

    End With

    Application.DisplayAlerts = False

        On Error Resume Next
         Ori.Sheets("CODIGO").Delete
        On Error GoTo 0
    
    Application.DisplayAlerts = True

        Set wsCodigo = Worksheets.Add
        wsCodigo.Name = "CODIGO"
    
       cnpf.Copy
       wsCodigo.Range("A1").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    wMD.Activate
    With wMD
        LAST = .Cells(.Rows.Count, "A").End(xlUp).Row
        .Range("P1").Value = "CODIGOS"
        .Range("P2").FormulaLocal = "=PROCX(H2;'[" & Ori.Name & "]CODIGO'!$A:$A;A:A;""ERRO"")"
        .Range("P2").AutoFill Destination:=Range("P2:P" & LAST)

         Application.Wait Now + TimeValue("00:00:03")

        If AutoFilterMode Then AutoFilter.ShowAllData
        .Range("A1:P" & LAST).AutoFilter Field:=16, Criteria1:="<>ERRO", Operator:=xlAnd, Criteria2:="<>Cliente"
   
        On Error Resume Next
        Set Voir = .Range("A2:A" & LAST).SpecialCells(xlCellTypeVisible)
        On Error GoTo 0
        
        If Voir Is Nothing Then GoTo PULAR

        Voir.Copy

    End With
     
    wcMd.Range("A1").PasteSpecial Paste:=xlPasteValues

    Application.CutCopyMode = False

    nomeNF = "NFS.XLSX"
    caminhoNF = CaminhoOFICIAL & "Caminhos\NFS"
    caminhoNFS = caminhoNF & "\" & nomeNF
    Data = Format(Date, "dd.mm.yyyy")
   
    With session
        .findById("wnd[0]/tbar[0]/okcd").Text = "/NZFI_NFE_REPORT"
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/tbar[1]/btn[17]").press
        .findById("wnd[1]/usr/txtENAME-LOW").Text = ""
        .findById("wnd[1]/usr/txtENAME-LOW").SetFocus
        .findById("wnd[1]/usr/txtENAME-LOW").caretPosition = 0
        .findById("wnd[1]/tbar[0]/btn[8]").press
        .findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").currentCellRow = 30
        .findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").firstVisibleRow = 12
        .findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").selectedRows = "30"
        .findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").doubleClickCurrentCell
        .findById("wnd[0]/usr/ctxtS_BRANCH-HIGH").Text = "9999"
        .findById("wnd[0]/usr/ctxtS_PSTDAT-LOW").Text = "01.02.2022"
        .findById("wnd[0]/usr/ctxtS_PSTDAT-HIGH").Text = Data
        .findById("wnd[0]/usr/txtS_NFENUM-LOW").SetFocus
        .findById("wnd[0]/usr/txtS_NFENUM-LOW").caretPosition = 0
        .findById("wnd[0]/usr/btn%_S_NFENUM_%_APP_%-VALU_PUSH").press
        
        BAuto.Sheets("TODOS").Columns("B:B").Copy
       
        .findById("wnd[1]/tbar[0]/btn[24]").press
        .findById("wnd[1]/tbar[0]/btn[8]").press
        .findById("wnd[0]/usr/ctxtS_PARID-LOW").SetFocus
        .findById("wnd[0]/usr/ctxtS_PARID-LOW").caretPosition = 0
        .findById("wnd[0]/usr/btn%_S_PARID_%_APP_%-VALU_PUSH").press

        wcMd.Columns("A:A").Copy

        .findById("wnd[1]/tbar[0]/btn[24]").press
        .findById("wnd[1]/tbar[0]/btn[8]").press
        .findById("wnd[0]/usr/ctxtP_LAYOUT").Text = "/BORDERO"
        .findById("wnd[0]/usr/txtS_AWTYP-LOW").Text = ""
        .findById("wnd[0]/usr/txtS_AWTYP-LOW").SetFocus
        .findById("wnd[0]/usr/txtS_AWTYP-LOW").caretPosition = 0
        .findById("wnd[0]/tbar[1]/btn[8]").press
        .findById("wnd[0]/usr/cntlGRID1/shellcont/shell").setCurrentCell 70, "ACCESS_KEY"
        .findById("wnd[0]/usr/cntlGRID1/shellcont/shell").selectedRows = "70"
        .findById("wnd[0]/usr/cntlGRID1/shellcont/shell").contextMenu
        .findById("wnd[0]/usr/cntlGRID1/shellcont/shell").selectContextMenuItem "&XXL"
        .findById("wnd[1]/tbar[0]/btn[0]").press
        .findById("wnd[1]/usr/ctxtDY_PATH").Text = caminhoNF
        .findById("wnd[1]/usr/ctxtDY_FILENAME").Text = nomeNF
        .findById("wnd[1]/usr/ctxtDY_PATH").caretPosition = 11
        .findById("wnd[1]/tbar[0]/btn[11]").press

    End With

    Set NF1 = Workbooks.Open(caminhoNFS)

    orin.Activate
    With orin
        Ult = .Cells(.Rows.Count, "A").End(xlUp).Row
        For Each cel In .Range("D2:D" & Ult).SpecialCells(xlCellTypeVisible)
            If cel.Value = "ND" Then
            cel.FormulaLocal = "=SEERRO(PROCX(C" & cel.Row & ";[NFS.XLSX]Sheet1!$A:$A;[NFS.XLSX]Sheet1!$C:$C);""#N/D"")"
            End If
        Next cel
  
        .Range("D2:D" & Ult).Value = .Range("D2:D" & Ult).Value
        
         If .AutoFilterMode Then
            If .FilterMode Then .ShowAllData
        End If
        
        .Columns("E:E").ClearContents

    End With

PULAR:
    Application.DisplayAlerts = False
        On Error Resume Next
         wsCodigo.Delete
        On Error GoTo 0

    Application.DisplayAlerts = True

    MD.Close SaveChanges:=False
    NF1.Close SaveChanges:=False
    Ori.Close SaveChanges:=True
    
End Sub

Private Function Verificalinhas(ws As Worksheet, coluna As String, ultimaLinha As Long) As Boolean

    Dim qtdExcel As Long, qtdSAP As Long
    Dim rng As Range
    Dim resposta As VbMsgBoxResult

    On Error Resume Next
    Set rng = ws.Range(coluna & "2:" & coluna & ultimaLinha).SpecialCells(xlCellTypeVisible)
    On Error GoTo 0

    If rng Is Nothing Then
        MsgBox "Não há dados para processar.", vbExclamation
        Verificalinhas = False
        Exit Function
    End If

    qtdExcel = rng.Count
    qtdSAP = session.findById("wnd[0]/shellcont/shell").RowCount

    If qtdExcel <> qtdSAP Then

        resposta = MsgBox("Quantidade Divergente!" & vbCrLf & vbCrLf & "Excel: " & qtdExcel & "linhas" & vbCrLf & "SAP: " & qtdSAP & "linhas" & vbCrLf & vbCrLf & "Deseja continuar?", vbCritical + vbYesNo, "Diverg�ncia de Linhas")
        If resposta = vbNo Then
            Verificalinhas = False
            Exit Function
        End If
    End If

    Verificalinhas = True
End Function
