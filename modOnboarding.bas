Attribute VB_Name = "modOnboarding"
Option Explicit
' =====================================================================
'  Onboarding_Gestor v2.1  -  modulo unico (importe e rode InstalarBotoes)
' =====================================================================
Private Const HOME As String = "Home Onboarding"
Private Const R_FIRST As Long = 19
Private Const R_LAST As Long = 37
Private Const COL_ABA As Long = 7      ' G (oculta): nome da aba
Private Const COL_ST As Long = 3       ' C: status
Private Const COL_DT As Long = 4       ' D: data
Private Const COL_AP As Long = 8       ' H (oculta): aplica? (Sim/Nao)

Private Function HomeRow(ByVal abaNome As String) As Long
    Dim r As Long
    For r = R_FIRST To R_LAST
        If Worksheets(HOME).Cells(r, COL_ABA).Value = abaNome Then HomeRow = r: Exit Function
    Next r
End Function

' --- Botao ABRIR (Home): marca "Em Andamento" e abre a aba ---
Public Sub AbrirEtapa()
    Dim nome As String
    nome = Mid(Application.Caller, 4)
    If HomeRow(nome) = 0 Then Exit Sub
    If Worksheets(nome).Visible <> xlSheetVisible Then
        MsgBox "Esta etapa nao se aplica ao seu cargo.", vbInformation, "Onboarding"
        Exit Sub
    End If
    IniciarEtapa nome
    Worksheets(nome).Activate
    Worksheets(nome).Range("A1").Select
End Sub

Public Sub IniciarEtapa(ByVal abaNome As String)
    Dim r As Long: r = HomeRow(abaNome)
    If r = 0 Then Exit Sub
    With Worksheets(HOME)
        If .Cells(r, COL_ST).Value = "Não Iniciado" Then
            .Cells(r, COL_ST).Value = "Em Andamento"
            .Cells(r, COL_DT).Value = Date
        End If
    End With
End Sub

' --- Botao CONCLUIR ETAPA (cada aba) ---
Public Sub ConcluirEtapa()
    Dim ws As Worksheet, r As Long, n As Long, pend As Long, i As Long, msg As String
    Set ws = ActiveSheet
    r = HomeRow(ws.Name)
    If r = 0 Then Exit Sub
    ' itens de checklist (coluna M) ainda sem marcar
    If IsEmpty(ws.Range("O1").Value) Then
        For i = 1 To 300
            If ws.Cells(i, 13).Value = ChrW(9744) Then n = n + 1
        Next i
    Else
        pend = ws.Range("O1").Value      ' cursos obrigatorios pendentes
    End If
    If n > 0 Then msg = "Ainda ha " & n & " item(ns) do checklist sem marcar." & vbCrLf
    If pend > 0 Then msg = "Ainda ha " & pend & " curso(s) obrigatorio(s) nao concluido(s)." & vbCrLf
    If msg <> "" Then
        If MsgBox(msg & "Concluir a etapa mesmo assim?", vbYesNo + vbQuestion, "Concluir etapa") = vbNo Then Exit Sub
    End If
    With Worksheets(HOME)
        .Cells(r, COL_ST).Value = "Concluído"
        .Cells(r, COL_DT).Value = Date
    End With
    Worksheets(HOME).Activate
    Worksheets(HOME).Range("C9").Select
End Sub

Public Sub IrParaHome()
    Worksheets(HOME).Activate
End Sub

' --- Botao ATUALIZAR CARGO: mostra/oculta abas conforme a Config ---
Public Sub AplicarCargo()
    Dim h As Worksheet, cfg As Worksheet, r As Long, col As Variant, st As String, hr As Long
    Set h = Worksheets(HOME): Set cfg = Worksheets("Config")
    Application.ScreenUpdating = False
    col = Application.Match(h.Range("C9").Value, cfg.Range("C4:I4"), 0)
    For r = 5 To 40
        If cfg.Cells(r, 2).Value = "" Then Exit For
        st = "Sim"
        If Not IsError(col) Then st = cfg.Cells(r, 2 + col).Value
        On Error Resume Next
        Worksheets(cfg.Cells(r, 2).Value).Visible = IIf(st = "Não", xlSheetHidden, xlSheetVisible)
        On Error GoTo 0
        hr = HomeRow(cfg.Cells(r, 2).Value)
        If hr > 0 Then
            If st = "Não" Then
                h.Cells(hr, COL_ST).Value = "Não se aplica"
            ElseIf h.Cells(hr, COL_ST).Value = "Não se aplica" Then
                h.Cells(hr, COL_ST).Value = "Não Iniciado"
            End If
        End If
    Next r
    h.Activate
    Application.ScreenUpdating = True
End Sub

Public Sub MostrarTodasAbas()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets: ws.Visible = xlSheetVisible: Next ws
End Sub

' --- Botao NOVO COLABORADOR: zera tudo ---
Public Sub NovoColaborador()
    If MsgBox("Isso apaga os dados e o progresso. Continuar?", vbYesNo + vbExclamation, "Novo colaborador") = vbNo Then Exit Sub
    Dim ws As Worksheet, r As Long
    Application.ScreenUpdating = False
    MostrarTodasAbas
    With Worksheets(HOME)
        .Range("C5:C11").ClearContents
        For r = R_FIRST To R_LAST
            If .Cells(r, COL_ABA).Value <> "" Then .Cells(r, COL_ST).Value = "Não Iniciado": .Cells(r, COL_DT).ClearContents
        Next r
    End With
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> HOME And ws.Name <> "Config" And ws.Name <> "Lembrete Importante" And ws.Name <> "Dashboard" Then
            If IsEmpty(ws.Range("O1").Value) Then
                For r = 1 To 300
                    If ws.Cells(r, 13).Value = ChrW(9745) Then ws.Cells(r, 13).Value = ChrW(9744)
                Next r
            Else
                For r = 1 To 300
                    If ws.Cells(r, 10).Value = "Obrigatório" Or ws.Cells(r, 10).Value = "Opcional" Then
                        ws.Cells(r, 11).Value = "Não Iniciado": ws.Cells(r, 12).ClearContents
                    End If
                Next r
            End If
        End If
    Next ws
    Worksheets(HOME).Activate
    Application.ScreenUpdating = True
End Sub

' --- Ir para o Dashboard ---
Public Sub IrParaDashboard()
    Worksheets("Dashboard").Activate
End Sub

' =====================  INSTALACAO DOS BOTOES  =====================
Public Sub InstalarBotoes()
    Dim ws As Worksheet, shp As Shape, wsH As Worksheet, ConcArr As Object, k As Variant
    Set ConcArr = CreateObject("Scripting.Dictionary")
    ConcArr("Boas Vindas ao Bradesco") = "B24:E26"
    ConcArr("Onboarding Presencial") = "B26:E28"
    ConcArr("Acesso SF") = "B61:E63"
    ConcArr("Acordo de Horas") = "B21:E23"
    ConcArr("Treinamentos de Teletrabalho") = "B12:E14"
    ConcArr("Pedidos de Máquina") = "B41:E43"
    ConcArr("Equipamentos") = "B21:E23"
    ConcArr("Senha de Rede") = "B27:E29"
    ConcArr("Acesso VPN") = "B46:E48"
    ConcArr("Work Time") = "B20:E22"
    ConcArr("Treinamentos Obrigatórios") = "B17:E19"
    ConcArr("Treinamentos E2L") = "B64:E66"
    ConcArr("Tech Academy") = "B54:E56"
    For Each ws In ThisWorkbook.Worksheets
        For Each shp In ws.Shapes
            If shp.Type = msoAutoShape Then
                If Left(shp.Name, 4) = "btn_" Or Left(shp.Name, 3) = "go_" Then shp.Delete
            End If
        Next shp
    Next ws
    For Each k In ConcArr.Keys
        CriaBotao Worksheets(k), Worksheets(k).Range(ConcArr(k)), "btn_concluir", "CONCLUIR ETAPA " & ChrW(10004), RGB(46, 139, 87), "ConcluirEtapa"
    Next k
    CriaBotao Worksheets("Boas Vindas ao Bradesco"), Worksheets("Boas Vindas ao Bradesco").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Onboarding Presencial"), Worksheets("Onboarding Presencial").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Acesso SF"), Worksheets("Acesso SF").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Acordo de Horas"), Worksheets("Acordo de Horas").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Treinamentos de Teletrabalho"), Worksheets("Treinamentos de Teletrabalho").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Pedidos de Máquina"), Worksheets("Pedidos de Máquina").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Equipamentos"), Worksheets("Equipamentos").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Senha de Rede"), Worksheets("Senha de Rede").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Acesso VPN"), Worksheets("Acesso VPN").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Work Time"), Worksheets("Work Time").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Treinamentos Obrigatórios"), Worksheets("Treinamentos Obrigatórios").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Treinamentos E2L"), Worksheets("Treinamentos E2L").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Tech Academy"), Worksheets("Tech Academy").Range("L1:M1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    CriaBotao Worksheets("Dashboard"), Worksheets("Dashboard").Range("I1:J1"), "btn_home", ChrW(9664) & " HOME", RGB(163, 6, 34), "IrParaHome"
    Set wsH = Worksheets(HOME)
    CriaBotao wsH, wsH.Range("E19"), "go_Boas Vindas ao Bradesco", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("E20"), "go_Onboarding Presencial", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("E21"), "go_Acesso SF", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("E22"), "go_Acordo de Horas", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("E23"), "go_Treinamentos de Teletrabalho", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("E27"), "go_Pedidos de Máquina", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("E28"), "go_Equipamentos", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("E29"), "go_Senha de Rede", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("E30"), "go_Acesso VPN", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("E31"), "go_Work Time", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("E35"), "go_Treinamentos Obrigatórios", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("E36"), "go_Treinamentos E2L", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("E37"), "go_Tech Academy", "ABRIR " & ChrW(9654), RGB(204, 9, 47), "AbrirEtapa"
    CriaBotao wsH, wsH.Range("B39:C40"), "btn_novo", "NOVO COLABORADOR", RGB(89, 89, 89), "NovoColaborador"
    CriaBotao wsH, wsH.Range("D39:E40"), "btn_cargo", "ATUALIZAR CARGO", RGB(204, 9, 47), "AplicarCargo"
    CriaBotao wsH, wsH.Range("B42:E42"), "btn_dash", "VER DASHBOARD  " & ChrW(9654), RGB(30, 123, 52), "IrParaDashboard"
    CriaBotao Worksheets("Lembrete Importante"), Worksheets("Lembrete Importante").Range("L1:M1"), "btn_home", "TELA INICIAL " & ChrW(9654), RGB(163, 6, 34), "IrParaHome"
    wsH.Activate
    MsgBox "Botoes instalados! Salve o arquivo como .xlsm.", vbInformation, "Onboarding"
End Sub

Private Sub CriaBotao(ws As Worksheet, rng As Range, nome As String, texto As String, cor As Long, macro As String)
    Dim s As Shape
    Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, rng.Left + 1, rng.Top + 1, rng.Width - 2, rng.Height - 2)
    With s
        .Name = nome
        If Left(nome, 3) = "go_" Then .Name = nome
        .Fill.ForeColor.RGB = cor
        .Line.Visible = msoFalse
        .Shadow.Visible = msoFalse
        .OnAction = "'" & ThisWorkbook.Name & "'!" & macro
        .Placement = xlMove
        With .TextFrame2.TextRange
            .Text = texto
            .Font.Size = 12: .Font.Bold = msoTrue
            .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .ParagraphFormat.Alignment = msoAlignCenter
        End With
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
    End With
End Sub
