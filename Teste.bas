Attribute VB_Name = "Teste"
'*************************Gilmar Barbosa*****Autom Mecatrônica*********
'==============================================================================
' Testes automáticos (opcional; não é usado no dia a dia)
'
' Executado pelo script testes\testar.ps1 com Ferramentas > Macro, método
' Teste.main. Lê o pedido em %TEMP%\PontaEixo_teste.txt, sem abrir janela:
'
'   acao=inserir            usa a seleção atual: marca 1 = face cilíndrica,
'                           marca 2 = face da ponta, marca 4 = plano (opcional)
'   acao=editar             altera a feature "feature=<nome>"
'   Perfil=0  Tipo=0  S=12 ...  (mesmos nomes de ParamsPonta)
'
' Escreve o resultado em %TEMP%\PontaEixo_teste_saida.txt:
'   ok|<nome da feature>    ou    erro|<mensagem>
'==============================================================================
Option Explicit

Sub main()
    Dim swApp As SldWorks.SldWorks, swModel As SldWorks.ModelDoc2
    Dim pedido As Object, p As ParamsPonta, acao As String, res As String
    On Error GoTo Falha

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    Set pedido = LerPedido(Environ$("TEMP") & "\PontaEixo_teste.txt")
    acao = LCase$(Valor(pedido, "acao", "inserir"))

    If acao = "editar" Then
        res = Editar(swApp, swModel, Valor(pedido, "feature", ""), pedido)
    Else
        ParametrosPadrao p
        AplicarPedido pedido, p
        res = InserirPelaSelecao(swApp, swModel, p)
    End If
    Escrever res
    Exit Sub
Falha:
    Escrever "erro|VBA " & Err.Number & ": " & Err.Description
End Sub

Private Function InserirPelaSelecao(swApp As SldWorks.SldWorks, swModel As SldWorks.ModelDoc2, p As ParamsPonta) As String
    Dim swSel As SldWorks.SelectionMgr, face As Object, ponta As Object, plano As Object
    Dim swFeat As SldWorks.feature
    Set swSel = swModel.SelectionManager
    If swSel.GetSelectedObjectCount2(MARCA_FACE) > 0 Then Set face = swSel.GetSelectedObject6(1, MARCA_FACE)
    If swSel.GetSelectedObjectCount2(MARCA_PONTA) > 0 Then Set ponta = swSel.GetSelectedObject6(1, MARCA_PONTA)
    If swSel.GetSelectedObjectCount2(MARCA_PLANO) > 0 Then Set plano = swSel.GetSelectedObject6(1, MARCA_PLANO)
    Set swFeat = InserirFeature(swApp, swModel, face, ponta, plano, p, True)
    If swFeat Is Nothing Then
        InserirPelaSelecao = "erro|" & gUltimoErro
    Else
        InserirPelaSelecao = "ok|" & swFeat.Name
    End If
End Function

' Mesmo caminho da janela de edição: AccessSelections, novos parâmetros,
' ModifyDefinition e novo nome
Private Function Editar(swApp As SldWorks.SldWorks, swModel As SldWorks.ModelDoc2, ByVal nome As String, _
                        pedido As Object) As String
    Dim swFeat As SldWorks.feature, swData As SldWorks.MacroFeatureData, p As ParamsPonta
    Dim vObjs As Variant, vTypes As Variant, vMarks As Variant, vViews As Variant, vXf As Variant
    Dim face As Object, ponta As Object, plano As Object, i As Long, g As GeoPonta, msg As String

    Set swFeat = swModel.FeatureByName(nome)
    If swFeat Is Nothing Then Editar = "erro|feature '" & nome & "' não encontrada": Exit Function
    Set swData = swFeat.GetDefinition
    If Not swData.AccessSelections(swModel, Nothing) Then Editar = "erro|AccessSelections falhou": Exit Function
    LerParametros swData, p
    AplicarPedido pedido, p

    swData.GetSelections3 vObjs, vTypes, vMarks, vViews, vXf
    For i = 0 To UBound(vObjs)
        Select Case vMarks(i)
            Case MARCA_FACE: Set face = vObjs(i)
            Case MARCA_PONTA: Set ponta = vObjs(i)
            Case MARCA_PLANO: Set plano = vObjs(i)
        End Select
    Next
    msg = CalcularDeObjetos(face, ponta, plano, p, g)
    GravarParametros swData, p
    If Not swFeat.ModifyDefinition(swData, swModel, Nothing) Then Editar = "erro|ModifyDefinition falhou": Exit Function
    If msg = "" Then Renomear swFeat, g.Designacao
    Editar = "ok|" & swFeat.Name
End Function

Private Sub AplicarPedido(pedido As Object, p As ParamsPonta)
    If pedido.Exists("perfil") Then p.Perfil = CLng(Num(pedido("perfil")))
    If pedido.Exists("tipo") Then p.Tipo = CLng(Num(pedido("tipo")))
    If pedido.Exists("modo") Then p.Modo = CLng(Num(pedido("modo")))
    If pedido.Exists("s") Then p.S = Num(pedido("s"))
    If pedido.Exists("darco") Then p.DArco = Num(pedido("darco"))
    If pedido.Exists("l") Then p.L = Num(pedido("l"))
    If pedido.Exists("passante") Then p.Passante = CLng(Num(pedido("passante")))
    If pedido.Exists("angulo") Then p.Angulo = Num(pedido("angulo"))
    If pedido.Exists("canto") Then p.Canto = CLng(Num(pedido("canto")))
    If pedido.Exists("rcanto") Then p.RCanto = Num(pedido("rcanto"))
    If pedido.Exists("c") Then p.C = Num(pedido("c"))
    If pedido.Exists("angc") Then p.AngC = Num(pedido("angc"))
    If pedido.Exists("r") Then p.R = Num(pedido("r"))
    If pedido.Exists("forma") Then p.Forma = CLng(Num(pedido("forma")))
    If pedido.Exists("medida") Then p.Medida = Num(pedido("medida"))
    If pedido.Exists("t1") Then p.T1 = Num(pedido("t1"))
    If pedido.Exists("m") Then p.M = Num(pedido("m"))
    If pedido.Exists("prof") Then p.Prof = Num(pedido("prof"))
    If pedido.Exists("z") Then p.Z = CLng(Num(pedido("z")))
    If pedido.Exists("mao") Then p.Mao = CLng(Num(pedido("mao")))
    If pedido.Exists("repr") Then p.Repr = CLng(Num(pedido("repr")))
    If pedido.Exists("chanfro") Then p.Chanfro = CLng(Num(pedido("chanfro")))
End Sub

' Número com ponto decimal, qualquer que seja a configuração regional
Private Function Num(ByVal s As String) As Double
    Num = Val(Replace(s, ",", "."))
End Function

Private Function LerPedido(ByVal arq As String) As Object
    Dim d As Object, f As Integer, linha As String, k As Long
    Set d = CreateObject("Scripting.Dictionary")
    f = FreeFile
    Open arq For Input As #f
    Do While Not EOF(f)
        Line Input #f, linha
        k = InStr(linha, "=")
        If k > 1 Then d(LCase$(Trim$(Left$(linha, k - 1)))) = Trim$(Mid$(linha, k + 1))
    Loop
    Close #f
    Set LerPedido = d
End Function

Private Function Valor(d As Object, ByVal chave As String, ByVal padrao As String) As String
    If d.Exists(chave) Then Valor = d(chave) Else Valor = padrao
End Function

Private Sub Escrever(ByVal s As String)
    Dim f As Integer
    f = FreeFile
    Open Environ$("TEMP") & "\PontaEixo_teste_saida.txt" For Output As #f
    Print #f, s
    Close #f
End Sub
