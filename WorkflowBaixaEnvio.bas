Public Sub BAIXA()
 
    On Error GoTo TratarErro
    
    If CaminhoOFICIAL = "" Then
        CaminhoOFICIAL = DefinirCaminho()
    End If
    
    If CaminhoOFICIAL = "" Then Exit Sub
    
    InicializarSessaoSAP
    
    If session Is Nothing Then Exit Sub
    
    Base
    
    resposta = MsgBox("Borderô Pronto!" & vbCrLf & vbCrLf & "Deseja enviar?", vbCritical + vbYesNo, "Borderô Pronto!")
    If resposta = vbNo Then Exit Sub
    
    EnviarBorderôs
 
    MsgBox "Borderôs Enviados!"
    
    Exit Sub
    
TratarErro:

    MsgBox "Ocorreu um erro na etapa " & Err.Source & ": " & Err.Description, vbCritical
    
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

Private Sub Base()

    Dim BAuto As Workbook, wbDestino1 As Workbook, wbDestino2 As Workbook
    Dim BTodos As Worksheet, Bretirar As Worksheet
    Dim NOME3 As String, caminho0 As String, caminho3 As String, caminho1 As String, caminho2 As String, caminhoDestino As String, destino As String
    Dim DIAS As Long
    Dim Voir As Range
    
    Set BAuto = Workbooks("Borderôs Automaticos.xlsm")
    Set BTodos = BAuto.Sheets("TODOS")
    Set Bretirar = BAuto.Sheets("Retirar")
    
    NOME3 = "EXPORT" & ".xlsx"
    caminho3 = CaminhoOFICIAL & "Caminho"
    caminho0 = caminho3 & NOME3
    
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
        .findById("wnd[0]/shellcont/shell").setCurrentCell 11, "SGTXT"
        .findById("wnd[0]/shellcont/shell").contextMenu
        .findById("wnd[0]/shellcont/shell").selectContextMenuItem "&XXL"
        .findById("wnd[1]/tbar[0]/btn[0]").press
        .findById("wnd[1]/usr/ctxtDY_PATH").Text = caminho3
        .findById("wnd[1]/usr/ctxtDY_FILENAME").Text = NOME3
        .findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 11
        .findById("wnd[1]/tbar[0]/btn[11]").press
        
    End With
    
   Set FBL = Workbooks.Open(caminho0)
   Set wFBL = FBL.Sheets("Sheet1")
   
    For DIAS = 1 To 5
        destino = CaminhoOFICIAL & "Caminho" & Format(Date - DIAS, "mm.yyyy") & "\"
            If Dir(destino) <> "" Then
            caminhoDestino = destino
            Exit For
        End If
    Next DIAS

    For DIAS = 1 To 5
        nome = "BorderôA" & Format(Date - DIAS, "dd.mm") & ".xlsx"
        nome1 = "BorderôB" & Format(Date - DIAS, "dd.mm") & ".xlsx"
    
        caminho1 = destino & nome
        caminho2 = destino & nome1
    
        If Dir(caminho1) <> "" Then
            Set wbDestino1 = Workbooks.Open(caminho1)
        End If

        If Dir(caminho2) <> "" Then
            Set wbDestino2 = Workbooks.Open(caminho2)
        End If
        
         If Not wbDestino1 Is Nothing _
        And Not wbDestino2 Is Nothing Then Exit For
    
    Next DIAS
    
    If Not wbDestino1 Is Nothing Then
        Excluibaixados wbDestino1
    End If

    If Not wbDestino2 Is Nothing Then
        Excluibaixados wbDestino2
    End If
     
End Sub
    
Private Sub Excluibaixados(wbBordero As Workbook)

    Dim wsDestino As Worksheet
    Dim Ult As Long
    Dim Voir As Range

    Set wsDestino = wbBordero.Sheets("INCLUS�O")
    
    wsDestino.Activate
    With wsDestino
    
        Ult = .Cells(.Rows.Count, "A").End(xlUp).Row
        .Range("AC2").FormulaLocal = "=Procx(T2;[EXPORT.XLSX]Sheet1!$R:$R;[EXPORT.XLSX]Sheet1!$R:$R)"
        .Range("AC2").AutoFill Destination:=.Range("AC2:AC" & Ult), Type:=xlFillDefault
         If .AutoFilterMode Then .AutoFilter.ShowAllData
        .Range("A2:AC2" & Ult).AutoFilter Field:=29, Criteria1:="=#N/D"
        
      On Error Resume Next
         Set Voir = .Range("A2:A" & Ult).SpecialCells(xlCellTypeVisible)
      On Error GoTo 0
        If Voir Is Nothing Then GoTo 6
            .Range("A2:AC2" & Ult).AutoFilter Field:=27, Criteria1:="<>"
            
      On Error Resume Next
        Set Voir = .Range("A2:A" & Ult).SpecialCells(xlCellTypeVisible)
      On Error GoTo 0
        If Voir Is Nothing Then GoTo 9
            .Range("A2:A" & Ult).SpecialCells(xlCellTypeVisible).Copy
            .Range("AD2:AD" & Ult + 1).PasteSpecial Paste:=xlPasteValues
    9
         If .AutoFilterMode Then .AutoFilter.ShowAllData
            .Range("A2:AC2" & Ult).AutoFilter Field:=29, Criteria1:="=#N/D"
            .Range("A2:AB" & Ult).SpecialCells(xlCellTypeVisible).Delete
    6
         If .AutoFilterMode Then .AutoFilter.ShowAllData
            .Range("AC2:AC" & Ult).ClearContents
            .Range("A2:AC2" & Ult).AutoFilter Field:=28, Criteria1:="=0"
            
      On Error Resume Next
        Set Voir = .Range("A2:A" & Ult).SpecialCells(xlCellTypeVisible)
      On Error GoTo 0
       If Not Voir Is Nothing Then
        .Range("AB2:AB" & Ult).SpecialCells(xlCellTypeVisible).ClearContents
      End If
      
      If .AutoFilterMode Then .AutoFilter.ShowAllData
        .Range("A2:AC2" & Ult).AutoFilter Field:=28, Criteria1:="<>"
       On Error Resume Next
        Set Voir = .Range("A2:A" & Ult).SpecialCells(xlCellTypeVisible)
      On Error GoTo 0
      If Voir Is Nothing Then GoTo continue
        .Range("AB2:AB" & Ult).SpecialCells(xlCellTypeVisible).Value = "VivoVirtuoTm"
        
continue:
      If .AutoFilterMode Then .AutoFilter.ShowAllData
   End With
   wbBordero.Close SaveChanges:=True
End Sub

Private Sub EnviarBorderôs()
 
    Dim olApp As Object
    Dim olNs As Object
    Dim olFolder As Object
    
    Dim caminho1 As String, caminho2 As String, caminhoTudo As String
    Dim nomeA As String, nomeB As String
     
    Set olApp = CreateObject("Outlook.Application")
    Set olNs = olApp.GetNamespace("MAPI")
    Set olFolder = olNs.GetDefaultFolder(6)
    Set resposta = olApp.CreateItem(0)
    Set resposta1 = olApp.CreateItem(0)
   
   caminhoTudo = "Caminho" & Format(Date, "mm.yyyy") & "\"
    
    Dim time As Integer
    For time = 1 To 5
    
    nomeA = "BorderôA" & Format(Date - time, "dd.mm") & ".xlsx"
    nomeB = "BorderôB" & Format(Date - time, "dd.mm") & ".xlsx"
    
    caminho1 = caminhoTudo & nomeA
    caminho2 = caminhoTudo & nomeB
    If Dir(caminho1) <> "" And Dir(caminho2) <> "" Then
    Exit For
    End If
    Next time
    

    ' ============== CRIAR O E-MAIL A ==============
    Dim assinatura As String
    With resposta
    .display
    assinatura = .HTMLBody
    Application.Wait Now + TimeValue("00:00:01")
        .To = "e-mails de destino"
        .CC = "e-mails de cópia"
        .Subject = "Borderô A - " & Format(Date - time, "dd.mm.yyyy")
        .HTMLBody = "<p>Prezados," & "<p>Segue envio do borderô." & assinatura
        .Attachments.Add caminho1
        .Send
    End With
    
    DoEvents
    ' ============== CRIAR O E-MAIL B ==============
    With resposta1
        .display
        Application.Wait Now + TimeValue("00:00:01")
        .To = "e-mails de destino"
        .CC = "e-mails de cópia"
        .Subject = "Borderô B - " & Format(Date - time, "dd.mm.yyyy")
        .HTMLBody = "<p>Prezados," & "<p>Segue envio do borderô." & assinatura
        .Attachments.Add caminho2
        .Send
    End With

End Sub
