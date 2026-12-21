Attribute VB_Name = "PontaEixo"
'*************************Gilmar Barbosa*****Autom Mecatrônica*********
'==============================================================================
' Macro Feature: Ponta de eixo / perfil de cubo
'
' Fase 1: quadrado DIN 79, sextavado e dois planos (medidas ISO 272 / DIN 475),
'         chanfro e raio DIN 250. Cada um no eixo (externo) ou no furo (interno).
' Fase 2: canal para anel elástico DIN 471 / 472, alívio de retífica DIN 509
'         (formas E e F) e furo de centro DIN 332-1 (formas A e B).
' Fase 3: estriado reto ISO 14 e estriado de evolvente DIN 5480 (30°).
' Fase 4: ponta cilíndrica DIN 748 e ponta cônica 1:10 (ISO/R 775).
' Fase 7: rosca por remoção de material (métrica, UNC/UNF, G, NPT e R/Rc),
'         com alívio ISO 4755 ou saída de rosca e chanfro de entrada.
'
' O SolidWorks chama swmRebuild a cada reconstrução e swmEditDefinition ao
' editar a feature na árvore. Unidades da API: metros e radianos.
' Os parâmetros ficam guardados na feature em mm e graus.
'==============================================================================
Option Explicit

Private Const MM As Double = 0.001
Private Const FOLGA As Double = 0.001          ' a ferramenta passa 1 mm além do material
Private Const TOL As Double = 0.0000001
Private Const TOLM As Double = 0.00001         ' 0,01 mm
Private Const DEPURAR As Boolean = False      ' True = grava %TEMP%\PontaEixo.log

' Marcas de seleção das referências guardadas na feature
Public Const MARCA_FACE As Long = 1           ' face cilíndrica
Public Const MARCA_PONTA As Long = 2          ' face plana da ponta
Public Const MARCA_PLANO As Long = 4          ' plano de orientação (opcional)

' Perfis
Public Const PERFIL_QUADRADO As Long = 0
Public Const PERFIL_SEXTAVADO As Long = 1
Public Const PERFIL_DOIS_PLANOS As Long = 2
Public Const PERFIL_CHANFRO As Long = 3
Public Const PERFIL_RAIO As Long = 4
Public Const PERFIL_ANEL As Long = 5          ' canal para anel elástico
Public Const PERFIL_ALIVIO As Long = 6        ' alívio de retífica (encosto)
Public Const PERFIL_CENTRO As Long = 7        ' furo de centro
Public Const PERFIL_ISO14 As Long = 8         ' estriado reto
Public Const PERFIL_DIN5480 As Long = 9       ' estriado de evolvente
Public Const PERFIL_DIN748 As Long = 10       ' ponta cilíndrica / cônica 1:10
Public Const PERFIL_ORING As Long = 11        ' canal de o-ring (IS 9975 / ISO 3601)
Public Const PERFIL_GAXETA As Long = 12       ' alojamento de gaxeta (ISO 5597)
Public Const PERFIL_CHAVETA As Long = 13      ' rasgo de chaveta (DIN 6885-1)
Public Const PERFIL_ROSCA As Long = 14        ' rosca (ISO 261, UNC/UNF, G, NPT, R/Rc)

' Janela de edição. A variável global mantém a página viva depois que
' swmEditDefinition retorna.
Public gPaginaEdicao As PaginaPonta

Public Type ParamsPonta
    Perfil As Long      ' PERFIL_xxx
    Tipo As Long        ' 0 = detectar, 1 = eixo, 2 = cubo
    Modo As Long        ' 0 = automático pela norma, 1 = manual
    S As Double         ' medida entre faces manual (mm)
    DArco As Double     ' dois planos no cubo: Ø dos arcos (mm); 0 = automático
    L As Double         ' comprimento a partir da ponta (mm); 0 = automático
    Passante As Long    ' cubo: 1 = até o fim do furo
    Angulo As Double    ' rotação em torno do eixo (graus)
    Canto As Long       ' cubo: 0 = padrão, 1 = raio de canto, 2 = alívio circular
    RCanto As Double    ' raio de canto ou Ø do alívio (mm)
    C As Double         ' chanfro: comprimento axial (mm)
    AngC As Double      ' chanfro: ângulo em relação ao eixo (graus)
    R As Double         ' raio da ponta (mm)
    Forma As Long       ' alívio: 0 = E, 1 = F; centro: 0 = A, 1 = B
    Medida As Double    ' alívio: r; centro: d (mm). Usado no modo manual
    T1 As Double        ' alívio: t1 da linha escolhida (mm)
    M As Double         ' anel, manual: largura do canal (mm)
    Prof As Double      ' anel, manual: profundidade do canal (mm)
    Z As Long           ' DIN 5480: número de dentes manual (0 = tabela)
    Mao As Long         ' rosca: 0 = direita, 1 = esquerda
    Repr As Long        ' rosca: 0 = completa (hélice), 1 = leve (sem hélice)
    Chanfro As Long     ' rosca: 1 = chanfro (eixo) ou escareado (furo) de entrada
End Type
' Fase 3: ISO 14 usa Forma (0 = série leve, 1 = média) e Medida (d da linha,
' no modo manual); DIN 5480 usa Medida (módulo, no modo manual) e Z.
' Os dois usam L, Passante e Angulo como o quadrado.
' DIN 748: Forma 0 = cilíndrica longa, 1 = cilíndrica curta, 2 = cônica longa,
' 3 = cônica curta, 4 = cônica longa sem pino, 5 = cônica curta sem pino;
' Medida = d1 no modo manual.
' Fase 5, o-ring: Forma 0 = canal radial (no eixo ou no furo), 1 = axial na
' face com pressão interna, 2 = axial com pressão externa; Medida = d1 e
' T1 = d2 do o-ring no modo manual; L = distância da ponta ao canal radial.
' Gaxeta: Forma 0/1/2 = comprimento L1 curto / L2 médio / L3 longo;
' Z = 0 menor S, 1 maior S; manual: Prof = S e M = L; L = distância da ponta.
' Fase 6, rasgo de chaveta: Forma 0 = fechado a uma distância C da ponta,
' 1 = fechado no meio da face, 2 = aberto na ponta (no cubo o rasgo sempre
' sai na ponta); L = comprimento (0 = preferido perto de 1,5 x d), no cubo
' só vale com Passante = 0; manual: M = largura b e Prof = profundidade t.
' Fase 7, rosca: Forma = sistema (Roscas.RS_xxx: 0 métrica grossa, 1 fina,
' 2 UNC, 3 UNF, 4 G, 5 NPT, 6 R/Rc); Modo 0 = medida pelo Ø, 1 = Z é o índice
' da medida na lista do sistema; L = comprimento útil (0 = automático);
' Passante = furo roscado em todo o comprimento; Canto (eixo) 0 = alívio
' ISO 4755, 1 = saída de rosca; Angulo = início da hélice; Mao, Repr, Chanfro.

' Para empacotar dois Long num Double (CreateBsplineCurve)
Private Type DuasLong
    A1 As Long
    A2 As Long
End Type
Private Type UmDouble
    D As Double
End Type

Public Type GeoPonta
    Origem() As Double  ' centro da ponta (no eixo, na face plana)
    W() As Double       ' direção do eixo, da ponta para dentro da peça
    U() As Double       ' direção radial de referência (já girada pelo ângulo)
    V() As Double       ' W x U
    R As Double         ' raio da face cilíndrica
    Disp As Double      ' comprimento da face a partir da ponta
    EhCubo As Boolean
    Perfil As Long
    NLados As Long      ' 4, 6 ou 2
    S As Double         ' medida entre faces
    E As Double         ' Ø que recorta os cantos no furo (0 = cantos vivos)
    L As Double         ' comprimento do perfil
    Passante As Boolean
    Canto As Long
    RC As Double        ' raio de canto ou Ø do alívio
    C As Double         ' chanfro: comprimento axial
    HC As Double        ' chanfro: profundidade radial
    RP As Double        ' raio da ponta
    Forma As Long
    AP As Double        ' anel: distância da ponta ao canal
    DF As Double        ' anel e alívio: raio do fundo do canal
    MW As Double        ' anel: largura m; alívio: largura f
    T1 As Double        ' alívio: profundidade no cilindro
    T2 As Double        ' alívio forma F: recuo na face
    RF As Double        ' alívio: raio do fundo
    DC As Double        ' centro: d do piloto
    DA As Double        ' centro: boca do cone de 60°
    DB As Double        ' centro forma B: boca do chanfro de 120°
    TC As Double        ' centro: profundidade até o fim do piloto
    NZ As Long          ' estriado: número de estrias / dentes
    DMin As Double      ' ISO 14: d; DIN 5480: d1 (referência)
    DMax As Double      ' ISO 14: D
    BW As Double        ' ISO 14: largura B
    MD As Double        ' DIN 5480: módulo
    XM As Double        ' DIN 5480: deslocamento do perfil
    RBase As Double     ' DIN 5480: raio de base
    Psi0 As Double      ' DIN 5480: meio ângulo do dente no primitivo
    RTopo As Double     ' DIN 5480: raio externo do dente do eixo (d3/2) ou do vão do cubo (d1/2)
    RPe As Double       ' DIN 5480: raio do pé do eixo (d4/2) ou do topo do cubo (d2/2)
    RPonta As Double    ' DIN 748: d1 / 2
    LCone As Double     ' DIN 748: comprimento do cone l2 (0 = cilíndrica)
    LPino As Double     ' DIN 748: comprimento do pino roscado l3 (0 = sem pino)
    RPino As Double     ' DIN 748: raio do pino (d3 / 2)
    RIn As Double       ' o-ring axial: raio interno do canal
    ' rosca (raios em s = 0; s cresce da ponta para dentro da peça)
    RSis As Long        ' sistema (Roscas.RS_xxx)
    RK As Long          ' índice da medida
    PR As Double        ' passo
    RMao As Long        ' 1 = direita, -1 = esquerda
    RLeve As Boolean    ' sem hélice
    RCham As Boolean    ' chanfro / escareado de entrada
    RAlfa As Double     ' meio ângulo do perfil (rad)
    RH As Double        ' altura radial do perfil da ferramenta (raiz até a crista)
    RW0 As Double       ' meia largura do fundo do perfil
    RE As Double        ' quanto a ferramenta passa da crista
    RRaiz0 As Double    ' raio da raiz (eixo: d3; furo: D) em s = 0
    RCrista0 As Double  ' raio da crista (eixo: d; furo: D1) em s = 0
    RCone As Double     ' variação do raio por unidade de s (cônicas: ±1/32)
    RReb As Double      ' raio do rebaixo (eixo) ou do alargamento (furo); 0 = não
    RSFim As Double     ' fim do trecho rebaixado / alargado
    RFim As Long        ' eixo: 0 = alívio ISO 4755, 1 = saída de rosca
    RDg As Double       ' alívio: raio do fundo dg/2
    RG1 As Double       ' alívio: g1
    RG2 As Double       ' alívio: g2
    Aviso As String     ' aviso para a janela (medida ajustada ao padrão)
    Designacao As String
End Type

'==============================================================================
' Callbacks da Macro Feature
'==============================================================================
Public Function swmRebuild(app As Variant, part As Variant, feature As Variant) As Variant
    Dim swApp As SldWorks.SldWorks
    Dim swFeat As SldWorks.feature
    Dim swData As SldWorks.MacroFeatureData
    Dim swFace As SldWorks.Face2, swPonta As SldWorks.Face2
    Dim swBody As SldWorks.Body2
    Dim p As ParamsPonta, g As GeoPonta
    Dim refN() As Double, temRef As Boolean, msg As String
    Dim vObjs As Variant, vTypes As Variant, vMarks As Variant, vViews As Variant, vXf As Variant
    Dim vEdit As Variant, vRes As Variant

    On Error GoTo Falha
    Log "rebuild: inicio"
    Set swApp = app
    Set swFeat = feature
    Set swData = swFeat.GetDefinition

    LerParametros swData, p
    swData.GetSelections3 vObjs, vTypes, vMarks, vViews, vXf
    msg = AnalisarSelecao(vObjs, vTypes, vMarks, swFace, swPonta, refN, temRef)
    If msg = "" Then msg = CalcularPonta(swFace, swPonta, refN, temRef, p, g)
    Log "rebuild: calc msg=[" & msg & "]"
    If msg <> "" Then swmRebuild = msg: Exit Function

    vEdit = swData.EditBodies
    If IsEmpty(vEdit) Then swmRebuild = "Corpo a ser cortado não encontrado.": Exit Function
    Set swBody = vEdit(0)

    msg = AplicarPerfil(swApp, g, swBody, vRes)
    Log "rebuild: aplicar msg=[" & msg & "]"
    If msg <> "" Then swmRebuild = msg: Exit Function

    AtribuirIds swData, vRes
    If UBound(vRes) = 0 Then
        Set swmRebuild = vRes(0)
    Else
        swData.EnableMultiBodyConsume = True
        swmRebuild = vRes
    End If
    Log "rebuild: ok"
    Exit Function

Falha:
    Log "rebuild: ERRO " & Err.Number & " " & Err.Description
    swmRebuild = "Ponta de eixo: " & Err.Description
End Function

Public Function swmEditDefinition(app As Variant, part As Variant, feature As Variant) As Variant
    Dim swModel As SldWorks.ModelDoc2
    Dim swFeat As SldWorks.feature
    Dim swData As SldWorks.MacroFeatureData

    swmEditDefinition = True
    Set swModel = part
    Set swFeat = feature
    Set swData = swFeat.GetDefinition

    If Not swData.AccessSelections(swModel, Nothing) Then
        MsgBox "Não foi possível editar a feature.", vbExclamation, "Ponta de eixo"
        Exit Function
    End If

    Set gPaginaEdicao = New PaginaPonta
    gPaginaEdicao.AbrirEdicao Application.SldWorks, swModel, swFeat, swData
End Function

Public Function swmSecurity(app As Variant, part As Variant, feature As Variant) As Variant
    swmSecurity = swMacroFeatureSecurityByDefault
End Function

' Diagnóstico: grava em %TEMP%\PontaEixo.log quando DEPURAR = True
Public Sub Log(ByVal txt As String)
    Dim f As Integer
    If Not DEPURAR Then Exit Sub
    On Error Resume Next
    f = FreeFile
    Open Environ$("TEMP") & "\PontaEixo.log" For Append As #f
    Print #f, Format$(Now, "hh:nn:ss") & "  " & txt
    Close #f
End Sub

'==============================================================================
' Parâmetros
'==============================================================================
Public Function NomesParametros() As Variant
    NomesParametros = Array("Perfil", "Tipo", "Modo", "S", "DArco", "L", "Passante", "Angulo", _
                            "Canto", "RCanto", "C", "AngC", "R", "Forma", "Medida", "T1", "M", "Prof", "Z", _
                            "Mao", "Repr", "Chanfro")
End Function

Public Function TiposParametros() As Variant
    Dim I_ As Long, D_ As Long
    I_ = swMacroFeatureParamTypeInteger: D_ = swMacroFeatureParamTypeDouble
    TiposParametros = Array(I_, I_, I_, D_, D_, D_, I_, D_, I_, D_, D_, D_, D_, I_, D_, D_, D_, D_, I_, I_, I_, I_)
End Function

' Valores como texto, sempre com ponto decimal (Str ignora a configuração regional)
Public Function ValoresParametros(p As ParamsPonta) As Variant
    ValoresParametros = Array(Txt(p.Perfil), Txt(p.Tipo), Txt(p.Modo), Txt(p.S), Txt(p.DArco), _
                              Txt(p.L), Txt(p.Passante), Txt(p.Angulo), Txt(p.Canto), _
                              Txt(p.RCanto), Txt(p.C), Txt(p.AngC), Txt(p.R), Txt(p.Forma), _
                              Txt(p.Medida), Txt(p.T1), Txt(p.M), Txt(p.Prof), Txt(p.Z), _
                              Txt(p.Mao), Txt(p.Repr), Txt(p.Chanfro))
End Function

Private Function Txt(ByVal x As Double) As String
    Txt = Trim$(Str$(x))
End Function

' Mesmos dados acima, em arrays tipados (exigência do InsertMacroFeature3)
Public Sub ParametrosTipados(p As ParamsPonta, nomes() As String, tipos() As Long, valores() As String)
    Dim vN As Variant, vT As Variant, vV As Variant, i As Long
    vN = NomesParametros(): vT = TiposParametros(): vV = ValoresParametros(p)
    ReDim nomes(UBound(vN)): ReDim tipos(UBound(vN)): ReDim valores(UBound(vN))
    For i = 0 To UBound(vN)
        nomes(i) = vN(i): tipos(i) = vT(i): valores(i) = vV(i)
    Next
End Sub

Public Sub ParametrosPadrao(p As ParamsPonta)
    p.Perfil = PERFIL_QUADRADO: p.Tipo = 0: p.Modo = 0
    p.S = 0: p.DArco = 0: p.L = 0: p.Passante = 1: p.Angulo = 0
    p.Canto = 0: p.RCanto = 0
    p.C = 1: p.AngC = 45: p.R = 1
    p.Forma = 0: p.Medida = 0: p.T1 = 0: p.M = 0: p.Prof = 0: p.Z = 0
    p.Mao = 0: p.Repr = 0: p.Chanfro = 1
End Sub

Public Sub LerParametros(swData As SldWorks.MacroFeatureData, p As ParamsPonta)
    Dim i As Long, d As Double
    ParametrosPadrao p
    i = p.Perfil: swData.GetIntegerByName "Perfil", i: p.Perfil = i
    i = p.Tipo: swData.GetIntegerByName "Tipo", i: p.Tipo = i
    i = p.Modo: swData.GetIntegerByName "Modo", i: p.Modo = i
    d = p.S: swData.GetDoubleByName "S", d: p.S = d
    d = p.DArco: swData.GetDoubleByName "DArco", d: p.DArco = d
    d = p.L: swData.GetDoubleByName "L", d: p.L = d
    i = p.Passante: swData.GetIntegerByName "Passante", i: p.Passante = i
    d = p.Angulo: swData.GetDoubleByName "Angulo", d: p.Angulo = d
    i = p.Canto: swData.GetIntegerByName "Canto", i: p.Canto = i
    d = p.RCanto: swData.GetDoubleByName "RCanto", d: p.RCanto = d
    d = p.C: swData.GetDoubleByName "C", d: p.C = d
    d = p.AngC: swData.GetDoubleByName "AngC", d: p.AngC = d
    d = p.R: swData.GetDoubleByName "R", d: p.R = d
    ' fase 2 (features antigas não têm estes nomes: ficam os padrões)
    i = p.Forma: swData.GetIntegerByName "Forma", i: p.Forma = i
    d = p.Medida: swData.GetDoubleByName "Medida", d: p.Medida = d
    d = p.T1: swData.GetDoubleByName "T1", d: p.T1 = d
    d = p.M: swData.GetDoubleByName "M", d: p.M = d
    d = p.Prof: swData.GetDoubleByName "Prof", d: p.Prof = d
    i = p.Z: swData.GetIntegerByName "Z", i: p.Z = i
    ' fase 7
    i = p.Mao: swData.GetIntegerByName "Mao", i: p.Mao = i
    i = p.Repr: swData.GetIntegerByName "Repr", i: p.Repr = i
    i = p.Chanfro: swData.GetIntegerByName "Chanfro", i: p.Chanfro = i
End Sub

Public Sub GravarParametros(swData As SldWorks.MacroFeatureData, p As ParamsPonta)
    swData.SetIntegerByName "Perfil", p.Perfil
    swData.SetIntegerByName "Tipo", p.Tipo
    swData.SetIntegerByName "Modo", p.Modo
    swData.SetDoubleByName "S", p.S
    swData.SetDoubleByName "DArco", p.DArco
    swData.SetDoubleByName "L", p.L
    swData.SetIntegerByName "Passante", p.Passante
    swData.SetDoubleByName "Angulo", p.Angulo
    swData.SetIntegerByName "Canto", p.Canto
    swData.SetDoubleByName "RCanto", p.RCanto
    swData.SetDoubleByName "C", p.C
    swData.SetDoubleByName "AngC", p.AngC
    swData.SetDoubleByName "R", p.R
    swData.SetIntegerByName "Forma", p.Forma
    swData.SetDoubleByName "Medida", p.Medida
    swData.SetDoubleByName "T1", p.T1
    swData.SetDoubleByName "M", p.M
    swData.SetDoubleByName "Prof", p.Prof
    swData.SetIntegerByName "Z", p.Z
    swData.SetIntegerByName "Mao", p.Mao
    swData.SetIntegerByName "Repr", p.Repr
    swData.SetIntegerByName "Chanfro", p.Chanfro
End Sub

'==============================================================================
' Seleção: face cilíndrica (marca 1), face plana da ponta (marca 2) e,
' opcionalmente, um plano ou face plana de orientação (marca 4)
'==============================================================================
Public Function AnalisarSelecao(vObjs As Variant, vTypes As Variant, vMarks As Variant, _
                                swFace As SldWorks.Face2, swPonta As SldWorks.Face2, _
                                refN() As Double, temRef As Boolean) As String
    Dim i As Long, f As SldWorks.Face2, marca As Long, vN As Variant

    Set swFace = Nothing: Set swPonta = Nothing
    temRef = False
    If Not IsArray(vObjs) Then
        AnalisarSelecao = "Selecione a face cilíndrica e a face plana da ponta."
        Exit Function
    End If

    For i = LBound(vObjs) To UBound(vObjs)
        If IsObject(vObjs(i)) Then
            If Not vObjs(i) Is Nothing Then
                marca = 0
                If IsArray(vMarks) Then marca = vMarks(i)
                If vTypes(i) = swSelDATUMPLANES Then
                    If Not temRef Then refN = NormalDoPlano(vObjs(i)): temRef = True
                ElseIf vTypes(i) = swSelFACES Then
                    Set f = vObjs(i)
                    If f.GetSurface.IsCylinder And swFace Is Nothing And marca <> MARCA_PLANO Then
                        Set swFace = f
                    ElseIf f.GetSurface.IsPlane Then
                        If (marca = MARCA_PONTA Or (marca = 0 And swPonta Is Nothing)) And swPonta Is Nothing Then
                            Set swPonta = f
                        ElseIf Not temRef Then
                            vN = f.Normal
                            refN = Vec(vN(0), vN(1), vN(2))
                            temRef = True
                        End If
                    End If
                End If
            End If
        End If
    Next

    If swFace Is Nothing Then
        AnalisarSelecao = "Nenhuma face cilíndrica selecionada (ou a face de referência não existe mais)."
    ElseIf swPonta Is Nothing Then
        AnalisarSelecao = "Selecione a face plana da ponta (onde o perfil começa)."
    End If
End Function

Private Function NormalDoPlano(obj As Variant) As Double()
    Dim swRefPlane As SldWorks.RefPlane, swFeat As SldWorks.feature, vT As Variant
    If TypeOf obj Is SldWorks.feature Then
        Set swFeat = obj
        Set swRefPlane = swFeat.GetSpecificFeature2
    Else
        Set swRefPlane = obj
    End If
    vT = swRefPlane.Transform.ArrayData
    NormalDoPlano = Vec(vT(6), vT(7), vT(8))     ' eixo Z local = normal do plano
End Function

'==============================================================================
' Cálculo do perfil (dimensões, orientação e posição). Retorna "" ou o erro.
'==============================================================================
Public Function CalcularPonta(swFace As SldWorks.Face2, swPonta As SldWorks.Face2, refN() As Double, _
                              ByVal temRef As Boolean, p As ParamsPonta, g As GeoPonta) As String
    Dim vC As Variant, vP As Variant, o0() As Double, eixo() As Double, nP() As Double
    Dim sMin As Double, sMax As Double, sTip As Double, d As Double, sMm As Double, e2 As Double
    Dim ref() As Double, u0() As Double, v0() As Double, ang As Double, disp As Double, msg As String
    Dim furo As Boolean

    vC = swFace.GetSurface.CylinderParams
    o0 = Vec(vC(0), vC(1), vC(2))
    eixo = VNorm(Vec(vC(3), vC(4), vC(5)))
    g.R = vC(6)
    d = Round(2 * g.R / MM, 3)

    If Not ExtensaoAxial(swFace, o0, eixo, sMin, sMax) Then
        CalcularPonta = "Não foi possível medir o comprimento da face cilíndrica."
        Exit Function
    End If

    ' Ponta: a face plana precisa ser perpendicular ao eixo e encostar na face
    vP = swPonta.GetSurface.PlaneParams
    nP = VNorm(Vec(vP(0), vP(1), vP(2)))
    If Abs(VDot(nP, eixo)) < 0.999 Then
        CalcularPonta = "A face da ponta precisa ser perpendicular ao eixo."
        Exit Function
    End If
    sTip = VDot(VSub(Vec(vP(3), vP(4), vP(5)), o0), eixo)
    If sTip < sMin - TOLM Or sTip > sMax + TOLM Then
        CalcularPonta = "A face da ponta não encosta na face cilíndrica."
        Exit Function
    End If
    If sMax - sTip >= sTip - sMin Then
        g.W = eixo: g.Disp = sMax - sTip
    Else
        g.W = VScl(eixo, -1): g.Disp = sTip - sMin
    End If
    If g.Disp < TOLM Then CalcularPonta = "A face cilíndrica não tem comprimento a partir da ponta.": Exit Function
    g.Origem = VAdd(o0, VScl(eixo, sTip))
    disp = g.Disp / MM

    ' Eixo ou cubo? A normal de uma face de eixo aponta para fora do cilindro.
    Select Case p.Tipo
        Case 1: g.EhCubo = False
        Case 2: g.EhCubo = True
        Case Else: furo = FaceEhFuro(swFace, o0, eixo): g.EhCubo = furo     ' via variável: evita o erro 10 do VBA
    End Select

    ' Orientação: primeira face do perfil voltada para a normal do plano de
    ' referência (ou para o eixo Y global), girada pelo ângulo informado.
    If temRef Then ref = refN Else ref = Vec(0, 1, 0)
    If Abs(VDot(ref, g.W)) > 0.999 Then
        If temRef Then
            CalcularPonta = "O plano de orientação deve conter o eixo (não pode ser perpendicular a ele)."
            Exit Function
        End If
        ref = Vec(0, 0, 1)
    End If
    u0 = VNorm(VSub(ref, VScl(g.W, VDot(ref, g.W))))
    v0 = VCross(g.W, u0)
    ang = p.Angulo * 4 * Atn(1) / 180
    g.U = VAdd(VScl(u0, Cos(ang)), VScl(v0, Sin(ang)))
    g.V = VCross(g.W, g.U)

    g.Perfil = p.Perfil
    Select Case p.Perfil
        Case PERFIL_QUADRADO, PERFIL_SEXTAVADO, PERFIL_DOIS_PLANOS
            msg = CalcularPoligono(p, g, d, disp)
        Case PERFIL_CHANFRO
            msg = CalcularChanfro(p, g, d, disp)
        Case PERFIL_RAIO
            msg = CalcularRaio(p, g, d, disp)
        Case PERFIL_ANEL
            msg = CalcularAnel(p, g, d, disp)
        Case PERFIL_ALIVIO
            msg = CalcularAlivio(p, g, d, disp)
        Case PERFIL_CENTRO
            msg = CalcularCentro(p, g, d, disp)
        Case PERFIL_ISO14
            msg = CalcularISO14(p, g, d, disp)
        Case PERFIL_DIN5480
            msg = CalcularDIN5480(p, g, d, disp)
        Case PERFIL_DIN748
            msg = CalcularDIN748(p, g, d, disp)
        Case PERFIL_ORING
            msg = CalcularORing(p, g, d, disp)
        Case PERFIL_GAXETA
            msg = CalcularGaxeta(p, g, d, disp)
        Case PERFIL_CHAVETA
            msg = CalcularChaveta(p, g, d, disp)
        Case PERFIL_ROSCA
            msg = CalcularRosca(p, g, d, disp)
        Case Else
            msg = "Perfil desconhecido (" & p.Perfil & ")."
    End Select
    CalcularPonta = msg
End Function

Private Function CalcularPoligono(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim sMm As Double, e As Double, nome As String, norma As Boolean, lMm As Double

    Select Case p.Perfil
        Case PERFIL_QUADRADO: g.NLados = 4
        Case PERFIL_SEXTAVADO: g.NLados = 6
        Case Else: g.NLados = 2
    End Select
    g.Canto = 0: g.RC = 0: g.E = 0

    ' Medida entre faces
    norma = (p.Modo = 0)
    If norma Then
        Select Case p.Perfil
            Case PERFIL_QUADRADO
                If g.EhCubo Then
                    If Not DIN79Furo(d, sMm, e) Then CalcularPoligono = "Furo Ø" & Fmt(d) & " maior que a DIN 79 (até s = 55).": Exit Function
                Else
                    If Not DIN79Eixo(d, sMm) Then
                        CalcularPoligono = "Ø" & Fmt(d) & " fora das faixas e1 da DIN 79. Use a medida manual."
                        Exit Function
                    End If
                End If
            Case PERFIL_SEXTAVADO
                If g.EhCubo Then
                    If Not ChaveFuro(d, sMm) Then CalcularPoligono = "Furo Ø" & Fmt(d) & " maior que a série de chaves (até 65).": Exit Function
                Else
                    If Not SextavadoEixo(d, sMm) Then CalcularPoligono = "Ø" & Fmt(d) & " pequeno demais para a série de chaves.": Exit Function
                End If
            Case Else
                If g.EhCubo Then
                    If Not ChaveFuro(d, sMm) Then CalcularPoligono = "Furo Ø" & Fmt(d) & " maior que a série de chaves (até 65).": Exit Function
                Else
                    If Not DoisPlanosEixo(d, sMm) Then CalcularPoligono = "Ø" & Fmt(d) & " pequeno demais para a série de chaves.": Exit Function
                End If
        End Select
    Else
        sMm = p.S
        If sMm <= 0 Then CalcularPoligono = "Modo manual: informe a medida entre faces s.": Exit Function
        If p.Perfil = PERFIL_QUADRADO Then e = DIN79E2(sMm)
    End If
    g.S = sMm * MM

    If g.EhCubo Then
        If g.S < 2 * g.R - TOLM Then
            CalcularPoligono = "A medida s = " & Fmt(sMm) & " é menor que o furo (Ø" & Fmt(d) & ")."
            Exit Function
        End If
        ' Cantos
        If p.Perfil = PERFIL_DOIS_PLANOS Then
            If p.DArco > 0 Then e = p.DArco Else e = Arredondar05(sMm / FRACAO_DOIS_PLANOS)
            If e <= sMm + 0.001 Then CalcularPoligono = "O Ø dos arcos precisa ser maior que s.": Exit Function
            g.E = e * MM
        Else
            g.Canto = p.Canto
            Select Case p.Canto
                Case 1
                    If p.RCanto <= 0 Or p.RCanto >= sMm / 2 Then CalcularPoligono = "Raio de canto deve ficar entre 0 e s/2.": Exit Function
                    g.RC = p.RCanto * MM
                Case 2
                    If p.RCanto <= 0 Or p.RCanto >= sMm Then CalcularPoligono = "Ø do alívio deve ficar entre 0 e s.": Exit Function
                    g.RC = p.RCanto * MM
                Case Else
                    g.Canto = 0
                    If p.Perfil = PERFIL_QUADRADO And e > sMm Then g.E = e * MM
            End Select
        End If
    Else
        If g.S >= 2 * g.R - TOLM Then
            CalcularPoligono = "A medida s = " & Fmt(sMm) & " precisa ser menor que o diâmetro (Ø" & Fmt(d) & ")."
            Exit Function
        End If
    End If

    ' Comprimento
    CalcularPoligono = CalcularComprimento(p, g, d, disp)
    If CalcularPoligono <> "" Then Exit Function

    ' Designação
    Select Case p.Perfil
        Case PERFIL_QUADRADO
            nome = "Quadrado " & IIf(norma, "DIN 79 - ", "") & Fmt(sMm)
        Case PERFIL_SEXTAVADO
            nome = "Sextavado SW " & Fmt(sMm)
        Case Else
            nome = "Dois planos SW " & Fmt(sMm)
            If g.EhCubo Then nome = nome & " Ø" & Fmt(g.E / MM)
    End Select
    If g.EhCubo Then
        nome = "Furo " & LCase$(Left$(nome, 1)) & Mid$(nome, 2)
        If Not g.Passante Then nome = nome & " x " & Fmt(g.L / MM)
    Else
        nome = nome & " x " & Fmt(g.L / MM)
    End If
    g.Designacao = nome
End Function

Private Function CalcularChanfro(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim a As Double
    If p.C <= 0 Then CalcularChanfro = "Informe o comprimento do chanfro.": Exit Function
    If p.AngC <= 0 Or p.AngC >= 85 Then CalcularChanfro = "O ângulo do chanfro deve ficar entre 0 e 85°.": Exit Function
    a = p.AngC * 4 * Atn(1) / 180
    g.C = p.C * MM
    g.HC = g.C * Tan(a)
    If g.C >= g.Disp - TOLM Then CalcularChanfro = "Chanfro mais comprido que a face (" & Fmt(disp) & " mm).": Exit Function
    If Not g.EhCubo And g.HC >= g.R - TOLM Then
        CalcularChanfro = "Chanfro mais fundo que o raio do eixo (" & Fmt(g.HC / MM) & " mm radiais)."
        Exit Function
    End If
    g.Designacao = IIf(g.EhCubo, "Chanfro do furo ", "Chanfro ") & Fmt(p.C) & " x " & Fmt(p.AngC) & "°"
End Function

Private Function CalcularRaio(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    If p.R <= 0 Then CalcularRaio = "Informe o raio.": Exit Function
    g.RP = p.R * MM
    If g.RP >= g.Disp - TOLM Then CalcularRaio = "Raio maior que o comprimento da face (" & Fmt(disp) & " mm).": Exit Function
    If Not g.EhCubo And g.RP >= g.R - TOLM Then CalcularRaio = "Raio maior que o raio do eixo.": Exit Function
    g.Designacao = IIf(g.EhCubo, "Raio do furo R", "Raio R") & Fmt(p.R)
    If SerieDIN250(p.R) > 0 Then g.Designacao = g.Designacao & " DIN 250"
End Function

' Canal para anel elástico a uma distância da ponta. Automático: DIN 471
' (eixo) ou DIN 472 (furo) pelo diâmetro; distância padrão = n mínimo.
Private Function CalcularAnel(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim d2 As Double, m As Double, t As Double, n As Double, a As Double, nome As String
    If p.Modo = 0 Then
        If Not CanalAnel(d, g.EhCubo, d2, m, t, n) Then
            CalcularAnel = "Ø" & Fmt(d) & " não está na " & IIf(g.EhCubo, "DIN 472", "DIN 471") & _
                           " (diâmetros nominais de " & IIf(g.EhCubo, "8", "3") & " a 300). Use a medida manual."
            Exit Function
        End If
        nome = IIf(g.EhCubo, "Canal DIN 472 - ", "Canal DIN 471 - ") & Fmt(d)
    Else
        m = p.M: t = p.Prof
        If m <= 0 Or t <= 0 Then CalcularAnel = "Modo manual: informe a largura m e a profundidade t.": Exit Function
        If g.EhCubo Then d2 = d + 2 * t Else d2 = d - 2 * t
        nome = "Canal p/ anel"
    End If
    If Not g.EhCubo And t >= g.R / MM - 0.001 Then CalcularAnel = "Canal mais fundo que o raio do eixo.": Exit Function
    If p.L > 0 Then a = p.L Else a = n
    If a <= 0 Then CalcularAnel = "Informe a distância da ponta até o canal.": Exit Function
    If a + m > disp + 0.001 Then
        CalcularAnel = "O canal (" & Fmt(a) & " + " & Fmt(m) & ") não cabe na face (" & Fmt(disp) & " mm a partir da ponta)."
        Exit Function
    End If
    g.AP = a * MM: g.MW = m * MM: g.DF = d2 / 2 * MM
    g.Designacao = nome & " (Ø" & Fmt(d2) & " x " & Fmt(m) & ")"
End Function

' Alívio de retífica no encosto: a "ponta" é a face do ressalto.
Private Function CalcularAlivio(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim i As Long, v As Variant
    If p.Modo = 0 Then
        i = AlivioAuto(d)
        If i < 0 Then CalcularAlivio = "Sem alívio DIN 509 para Ø" & Fmt(d) & ".": Exit Function
    Else
        i = IndiceDIN509(p.Medida, p.T1)
        If i < 0 Then CalcularAlivio = "Escolha um alívio da lista DIN 509.": Exit Function
    End If
    v = LinhaDIN509(i)
    g.Forma = IIf(p.Forma = 1, 1, 0)
    g.RF = v(0) * MM: g.T1 = v(1) * MM: g.T2 = v(2) * MM: g.MW = v(3) * MM
    If g.MW > g.Disp - TOLM Then CalcularAlivio = "Alívio mais largo (" & Fmt(v(3)) & ") que a face (" & Fmt(disp) & " mm).": Exit Function
    If Not g.EhCubo And g.T1 >= g.R - TOLM Then CalcularAlivio = "Alívio mais fundo que o raio do eixo.": Exit Function
    If g.EhCubo Then g.DF = g.R + g.T1 Else g.DF = g.R - g.T1
    g.Designacao = "Alívio DIN 509 - " & IIf(g.Forma = 1, "F ", "E ") & Fmt(v(0)) & " x " & Fmt(v(1))
End Function

' Furo de centro na face da ponta (só em eixo)
Private Function CalcularCentro(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim dC As Double, i As Long, v As Variant, boca As Double
    If g.EhCubo Then CalcularCentro = "O furo de centro é feito na ponta de um eixo, não num furo.": Exit Function
    If p.Modo = 0 Then dC = CentroAuto(d) Else dC = p.Medida
    i = IndiceDIN332(dC)
    If i < 0 Then CalcularCentro = "Escolha um d da lista DIN 332.": Exit Function
    v = LinhaDIN332(i)
    g.Forma = IIf(p.Forma = 1, 1, 0)
    If g.Forma = 1 And v(3) = 0 Then
        If p.Modo = 0 Then
            g.Forma = 0                               ' forma B só a partir de d = 1
        Else
            CalcularCentro = "A forma B começa em d = 1.": Exit Function
        End If
    End If
    g.DC = v(0) * MM: g.DA = v(1) * MM
    If g.Forma = 1 Then g.DB = v(3) * MM: g.TC = v(4) * MM Else g.DB = 0: g.TC = v(2) * MM
    If g.Forma = 1 Then boca = g.DB Else boca = g.DA
    If boca >= 2 * g.R - TOLM Then CalcularCentro = "Furo de centro maior que o eixo (Ø" & Fmt(d) & ").": Exit Function
    If g.TC + g.DC >= g.Disp - TOLM Then CalcularCentro = "Furo de centro mais fundo que o comprimento do eixo.": Exit Function
    g.Designacao = "Centro DIN 332-1 " & IIf(g.Forma = 1, "B ", "A ") & Fmt(v(0)) & " x " & Fmt(boca / MM)
End Function

' Comprimento do perfil a partir da ponta (quadrado, sextavado, dois planos e
' estriados): passante no furo, L digitado ou L = Ø limitado à face.
Private Function CalcularComprimento(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim lMm As Double
    g.Passante = g.EhCubo And (p.Passante <> 0)
    If g.Passante Then
        g.L = g.Disp
    Else
        If p.L > 0 Then lMm = p.L Else lMm = Int(Min2(disp, d) + 0.000001)
        If lMm <= 0 Then CalcularComprimento = "Comprimento inválido.": Exit Function
        If lMm > disp + 0.001 Then
            CalcularComprimento = "Comprimento " & Fmt(lMm) & " não cabe (" & Fmt(disp) & " mm de face a partir da ponta)."
            Exit Function
        End If
        g.L = lMm * MM
    End If
End Function

Private Function SufixoComprimento(g As GeoPonta) As String
    If Not g.Passante Then SufixoComprimento = " x " & Fmt(g.L / MM)
End Function

' Estriado reto ISO 14. Eixo: D = Ø do eixo; furo: d = Ø do furo.
Private Function CalcularISO14(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim i As Long, v As Variant, serie As Long, msg As String
    serie = IIf(p.Forma = 1, 1, 0)
    If p.Modo = 0 Then
        i = ISO14Auto(d, g.EhCubo, serie)
        If i < 0 Then
            If g.EhCubo Then
                CalcularISO14 = "Furo Ø" & Fmt(d) & " não é um d da ISO 14. Escolha a linha na lista."
            Else
                CalcularISO14 = "Eixo Ø" & Fmt(d) & " não é um D da ISO 14. Escolha a linha na lista."
            End If
            Exit Function
        End If
    Else
        For i = 0 To NumISO14() - 1
            v = LinhaISO14(i)
            If Abs(v(0) - p.Medida) < 0.001 And v(4) = serie Then Exit For
        Next
        If i >= NumISO14() Then CalcularISO14 = "Escolha uma linha da ISO 14.": Exit Function
    End If
    v = LinhaISO14(i)
    g.NZ = v(1): g.DMin = v(0) * MM: g.DMax = v(2) * MM: g.BW = v(3) * MM
    If g.EhCubo Then
        If 2 * g.R > g.DMin + TOLM Then CalcularISO14 = "O furo (Ø" & Fmt(d) & ") é maior que o d da estria (" & Fmt(v(0)) & ").": Exit Function
    Else
        If 2 * g.R < g.DMax - TOLM Then CalcularISO14 = "O eixo (Ø" & Fmt(d) & ") é menor que o D da estria (" & Fmt(v(2)) & ").": Exit Function
    End If
    msg = CalcularComprimento(p, g, d, disp)
    If msg <> "" Then CalcularISO14 = msg: Exit Function
    g.Designacao = IIf(g.EhCubo, "Furo estriado ISO 14 - ", "Estriado ISO 14 - ") & v(1) & " x " & Fmt(v(0)) & " x " & Fmt(v(2)) & _
                   SufixoComprimento(g)
End Function

' Estriado de evolvente DIN 5480 (tabelas da IS 3665). Eixo: d1 = Ø do eixo;
' furo: d1 = Ø do furo + 2m.
Private Function CalcularDIN5480(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim m As Double, z As Long, d1 As Double, xm As Double, msg As String, naoPref As Boolean, origem As String
    If p.Modo = 0 Then
        m = ModuloAutoPeca(d, g.EhCubo)
        If m <= 0 Then
            CalcularDIN5480 = IIf(g.EhCubo, "Furo", "Eixo") & " Ø" & Fmt(d) & " fora das tabelas da DIN 5480. Escolha o módulo."
            Exit Function
        End If
    Else
        m = p.Medida
        If m <= 0 Then CalcularDIN5480 = "Escolha o módulo.": Exit Function
    End If
    If g.EhCubo Then d1 = d + 2 * m Else d1 = d
    d1 = Round(d1, 3)
    If p.Modo = 1 And p.Z > 0 Then
        z = p.Z: origem = " (z manual)"
    Else
        z = DIN5480Z(d1, m, naoPref)
        If z = 0 Then
            z = DIN5480ZFormula(d1, m): origem = " (fora da tabela)"
        End If
    End If
    xm = (d1 - m * z - 1.1 * m) / 2
    If xm < -0.05 * m - 0.0001 Or xm > 0.45 * m + 0.0001 Then
        CalcularDIN5480 = "Com z = " & z & " o deslocamento xm = " & Fmt(xm) & " sai da faixa da norma (-0,05m a +0,45m)."
        Exit Function
    End If
    If z < 6 Then CalcularDIN5480 = "z = " & z & ": a norma começa em 6 dentes.": Exit Function
    g.NZ = z: g.MD = m * MM: g.DMin = d1 * MM: g.XM = xm * MM
    g.RBase = m * z * Cos(Pi() / 6) / 2 * MM
    g.Psi0 = (m * Pi() / 2 + 2 * xm * Tan(Pi() / 6)) / (m * z)
    If g.EhCubo Then
        g.RTopo = d1 / 2 * MM: g.RPe = (d1 - 2 * m) / 2 * MM
    Else
        g.RTopo = (d1 - 0.2 * m) / 2 * MM: g.RPe = (d1 - 2.2 * m) / 2 * MM
    End If
    If BetaEvolvente(g, g.RTopo) <= 0 Then CalcularDIN5480 = "Dente em ponta: aumente z ou o módulo.": Exit Function
    msg = CalcularComprimento(p, g, d, disp)
    If msg <> "" Then CalcularDIN5480 = msg: Exit Function
    g.Designacao = "DIN 5480 - " & IIf(g.EhCubo, "N ", "W ") & Fmt(d1) & " x " & Fmt(m) & " x " & z & SufixoComprimento(g) & origem
End Function

' Módulo automático: eixo pelo d1 = Ø; furo testa d1 = Ø + 2m em cada módulo
' e fica com o de z mais perto de 18 (mesma convenção de DIN5480ModuloAuto)
Private Function ModuloAutoPeca(ByVal d As Double, ByVal furo As Boolean) As Double
    Dim v As Variant, k As Long, z As Long, melhor As Long
    If Not furo Then ModuloAutoPeca = DIN5480ModuloAuto(Round(d, 3)): Exit Function
    v = ModulosDIN5480()
    melhor = 9999
    For k = 0 To UBound(v)
        z = DIN5480Z(Round(d + 2 * v(k), 3), CDbl(v(k)))
        If z > 0 Then
            If Abs(z - 18) < melhor Then melhor = Abs(z - 18): ModuloAutoPeca = v(k)
        End If
    Next
End Function

' Meio ângulo do dente do eixo (ou do vão do cubo) no raio r (r e rb em m)
Public Function BetaEvolvente(g As GeoPonta, ByVal r As Double) As Double
    Dim b0 As Double
    b0 = g.Psi0 + InvF(Pi() / 6)
    If r <= g.RBase Then
        BetaEvolvente = b0
    Else
        BetaEvolvente = b0 - InvF(ACosF(g.RBase / r))
    End If
End Function

Private Function InvF(ByVal a As Double) As Double
    InvF = Tan(a) - a
End Function

Private Function ACosF(ByVal x As Double) As Double
    If x >= 1 Then ACosF = 0 Else ACosF = Atn(Sqr(1 - x * x) / x)
End Function

' Ponta DIN 748 (cilíndrica) ou cônica 1:10. Automático: cilíndrica, maior d1
' menor que o Ø (rebaixa o eixo); cônica, maior d1 até o Ø (o cone pode
' começar no próprio Ø).
Private Function CalcularDIN748(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim i As Long, v As Variant, cone As Boolean, curta As Boolean, pino As Boolean, f As Long
    Dim l1 As Double, l2 As Double, l3 As Double, nome As String, rosca As String
    If g.EhCubo Then CalcularDIN748 = "A ponta DIN 748 é feita num eixo, não num furo.": Exit Function
    f = p.Forma: If f < 0 Or f > 5 Then f = 0
    cone = (f >= 2): curta = (f Mod 2 = 1): pino = (f = 2 Or f = 3)
    If p.Modo = 0 Then
        i = DIN748Auto(d, cone, curta, cone)
        If i < 0 Then CalcularDIN748 = "Não há ponta " & IIf(curta, "curta ", "") & "da tabela para o eixo Ø" & Fmt(d) & ".": Exit Function
    Else
        i = IndiceDIN748(p.Medida)
        If i < 0 Then CalcularDIN748 = "Escolha um d1 da lista.": Exit Function
    End If
    If cone Then
        v = LinhaCone110(i)
        If curta Then l1 = v(4): l2 = v(5): l3 = v(6) Else l1 = v(1): l2 = v(2): l3 = v(3)
        If l1 <= 0 Then CalcularDIN748 = "A ponta cônica curta só existe de d1 = 16 a 220.": Exit Function
        rosca = "M" & Fmt(v(7)) & IIf(v(8) > 0, "x" & Fmt(v(8)), "")
        If Not pino Then l1 = l2: l3 = 0
        g.RPino = v(7) / 2 * MM
    Else
        v = LinhaDIN748(i)
        If curta Then l1 = v(3) Else l1 = v(2)
        If l1 <= 0 Then CalcularDIN748 = "Ø" & Fmt(v(0)) & " não tem série curta.": Exit Function
        l2 = 0: l3 = 0
    End If
    If v(0) > d + 0.001 Then CalcularDIN748 = "d1 = " & Fmt(v(0)) & " é maior que o eixo (Ø" & Fmt(d) & ").": Exit Function
    If Not cone And Abs(v(0) - d) < 0.001 Then CalcularDIN748 = "d1 igual ao Ø do eixo: não há o que rebaixar. Escolha um d1 menor.": Exit Function
    If l1 > disp + 0.001 Then
        CalcularDIN748 = "Comprimento " & Fmt(l1) & " não cabe (" & Fmt(disp) & " mm de face a partir da ponta)."
        Exit Function
    End If
    g.RPonta = v(0) / 2 * MM: g.L = l1 * MM: g.LCone = l2 * MM: g.LPino = l3 * MM
    If cone Then
        nome = "Ponta cônica 1:10 - " & Fmt(v(0)) & " x " & Fmt(l2)
        If pino Then nome = nome & " + " & rosca & " x " & Fmt(l3)
    Else
        nome = "Ponta DIN 748 - " & Fmt(v(0)) & " " & ToleranciaDIN748(CLng(v(1))) & " x " & Fmt(l1)
    End If
    If curta Then nome = nome & " (curta)"
    g.Designacao = nome
End Function

' Canal de o-ring (IS 9975-3, mesma série da ISO 3601 / DIN 3771).
' Radial: no eixo é o canal de pistão (d3 = Ø - 2 t1; o Ø do eixo é tomado
' como o furo d4 do cilindro); no furo é o de haste (d6 = Ø + 2 t1; o Ø do
' furo é a haste d8). Largura b1, raio r1 no fundo.
' Axial: canal na face da ponta, profundidade t3 e largura b2 (cláusula 4.2).
Private Function CalcularORing(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim i As Long, v As Variant, sec As Variant, fora As Double, k As Long, a As Double
    Dim t As Double, b As Double, d3 As Double, dIn As Double, dOut As Double, nome As String
    g.Forma = p.Forma: If g.Forma < 0 Or g.Forma > 2 Then g.Forma = 0
    If p.Modo = 0 Then
        If g.Forma = 0 Then i = ORingRadialAuto(d, g.EhCubo, fora) Else i = ORingAxialAuto(d, g.EhCubo, (g.Forma = 1))
        If i < 0 Then CalcularORing = "Nenhum o-ring da IS 9975 serve para Ø" & Fmt(d) & ". Escolha na lista.": Exit Function
    Else
        i = IndiceORing(p.Medida, p.T1)
        If i < 0 Then CalcularORing = "Escolha um o-ring da lista.": Exit Function
    End If
    v = LinhaORing(i): sec = SecaoORing(v(0))
    g.RF = sec(5) * MM: g.DMin = v(1) * MM: g.DMax = v(0) * MM   ' d1 e d2 (para a janela)
    nome = Fmt(v(1)) & " x " & Fmt(v(0))
    If g.Forma = 0 Then
        b = sec(1)
        If g.EhCubo Then
            t = sec(3): d3 = d + 2 * t: k = 4
        Else
            t = sec(2): d3 = d - 2 * t: k = 2
            If d3 <= 0.001 Then CalcularORing = "Canal mais fundo que o raio do eixo.": Exit Function
        End If
        If p.L > 0 Then a = p.L Else a = b
        If a + b > disp + 0.001 Then
            CalcularORing = "O canal (" & Fmt(a) & " + " & Fmt(b) & ") não cabe na face (" & Fmt(disp) & " mm a partir da ponta)."
            Exit Function
        End If
        g.AP = a * MM: g.MW = b * MM: g.DF = d3 / 2 * MM
        nome = "Canal o-ring " & nome & " - Ø" & Fmt(d3) & " x " & Fmt(b)
        If ForaDaFaixa(d, v(k), v(k + 1)) > 0.001 Then nome = nome & " (fora da faixa)"
    Else
        CanalAxialORing i, (g.Forma = 1), dIn, dOut
        t = sec(7)
        If g.EhCubo Then
            If dIn < d + 0.001 Then CalcularORing = "O canal (Ø" & Fmt(dIn) & " interno) invade o furo Ø" & Fmt(d) & ".": Exit Function
        Else
            If dOut > d - 0.001 Then CalcularORing = "O canal (Ø" & Fmt(dOut) & " externo) não cabe na face Ø" & Fmt(d) & ".": Exit Function
        End If
        g.AP = 0: g.T1 = t * MM: g.DF = dOut / 2 * MM: g.RIn = dIn / 2 * MM: g.MW = (dOut - dIn) / 2 * MM
        nome = "Canal o-ring axial " & nome & " - Ø" & Fmt(dOut) & " / Ø" & Fmt(dIn) & " x " & Fmt(t)
    End If
    g.Designacao = nome
End Function

' Alojamento de gaxeta (vedação de pistão de simples efeito) ISO 5597: canal
' retangular de profundidade S e comprimento L, raio r no fundo. No eixo
' (pistão) pela tabela 2; no furo (haste) só com S e L informados.
Private Function CalcularGaxeta(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim i As Long, v As Variant, S As Double, L As Double, dF As Double, a As Double, nome As String, f As Long
    f = p.Forma: If f < 0 Or f > 2 Then f = 1
    If p.Modo = 0 Then
        If g.EhCubo Then
            CalcularGaxeta = "A tabela de hastes da ISO 5597 não tem fonte pública: desmarque ""Pela ISO 5597"" e informe S e L."
            Exit Function
        End If
        i = ISO5597Auto(d, p.Z)
        If i < 0 Then CalcularGaxeta = "Ø" & Fmt(d) & " não é um furo D da ISO 5597 (" & FurosISO5597() & ").": Exit Function
        v = LinhaISO5597(i)
        S = v(1): L = v(3 + f)
        If L <= 0 Then CalcularGaxeta = "S = " & Fmt(S) & " não tem comprimento longo L3. Escolha L1 ou L2.": Exit Function
        dF = v(2): g.RF = v(6) * MM
        nome = "Alojamento ISO 5597 - " & Fmt(v(0)) & " x " & Fmt(v(2)) & " x " & Fmt(L)
    Else
        S = p.Prof: L = p.M
        If S <= 0 Or L <= 0 Then CalcularGaxeta = "Modo manual: informe a profundidade S e o comprimento L.": Exit Function
        If g.EhCubo Then dF = d + 2 * S Else dF = d - 2 * S
        g.RF = RaioISO5597(S) * MM
        nome = "Alojamento p/ gaxeta - Ø" & Fmt(dF) & " x " & Fmt(L)
    End If
    If Not g.EhCubo And dF <= 0.001 Then CalcularGaxeta = "Alojamento mais fundo que o raio do eixo.": Exit Function
    If p.L > 0 Then a = p.L Else a = L
    If a + L > disp + 0.001 Then
        CalcularGaxeta = "O alojamento (" & Fmt(a) & " + " & Fmt(L) & ") não cabe na face (" & Fmt(disp) & " mm a partir da ponta)."
        Exit Function
    End If
    g.Forma = 0: g.AP = a * MM: g.MW = L * MM: g.DF = dF / 2 * MM: g.DMax = S * MM
    g.Designacao = nome
End Function

' Rasgo de chaveta DIN 6885-1. Eixo: forma A (pontas arredondadas), fechado a
' uma distância a da ponta (Forma 0), no meio da face (1) ou aberto na ponta
' (2, só a ponta de dentro arredondada). Cubo: sai na face da ponta e vai até
' o fim do furo (passante) ou até L.
Private Function CalcularChaveta(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim i As Long, v As Variant, b As Double, h As Double, t As Double, lMin As Double, lMax As Double
    Dim L As Double, a As Double, livre As Double, nome As String, f As Long
    f = p.Forma: If f < 0 Or f > 2 Then f = 0
    lMax = 1000
    If p.Modo = 0 Then
        i = IndiceDIN6885(d)
        If i < 0 Then CalcularChaveta = "Ø" & Fmt(d) & " fora da faixa da DIN 6885 (acima de 6 até 500 mm).": Exit Function
        v = LinhaDIN6885(i)
        b = v(2): h = v(3): lMin = v(6): lMax = v(7)
        If g.EhCubo Then t = v(5) Else t = v(4)
    Else
        b = p.M: t = p.Prof
        If b <= 0 Or t <= 0 Then CalcularChaveta = "Modo manual: informe a largura b e a profundidade t.": Exit Function
    End If
    If b >= d - 0.001 Then CalcularChaveta = "Rasgo mais largo que o diâmetro.": Exit Function
    If Not g.EhCubo And t >= d / 2 - 0.001 Then CalcularChaveta = "Profundidade maior que o raio do eixo.": Exit Function
    g.BW = b * MM: g.T1 = t * MM: g.Forma = f

    If g.EhCubo Then
        g.Passante = (p.Passante <> 0 Or p.L <= 0)
        If g.Passante Then L = disp Else L = p.L
        If L > disp + 0.001 Then
            CalcularChaveta = "Rasgo de " & Fmt(L) & " mm não cabe no furo (" & Fmt(disp) & " mm a partir da ponta)."
            Exit Function
        End If
        g.AP = 0: g.L = L * MM: g.Forma = 2
        If p.Modo = 0 Then nome = "Rasgo cubo DIN 6885 - " Else nome = "Rasgo cubo - "
        nome = nome & Fmt(b) & " x " & Fmt(t)
        If Not g.Passante Then nome = nome & " x " & Fmt(L)
    Else
        g.Passante = False
        If f = 0 Then a = p.C Else a = 0
        If a < 0 Then CalcularChaveta = "A distância da ponta não pode ser negativa.": Exit Function
        livre = disp - a
        If p.L > 0 Then L = p.L Else L = ComprimentoChaveta(d, b, lMin, lMax, livre)
        If L <= 0 Then
            CalcularChaveta = "Nenhum comprimento preferido cabe na face (" & Fmt(livre) & " mm livres)."
            Exit Function
        End If
        If L < b - 0.001 Then CalcularChaveta = "Comprimento menor que a largura do rasgo.": Exit Function
        If L > livre + 0.001 Then
            CalcularChaveta = "Rasgo de " & Fmt(L) & " mm não cabe (" & Fmt(livre) & " mm livres na face)."
            Exit Function
        End If
        If f = 1 Then a = (disp - L) / 2
        g.AP = a * MM: g.L = L * MM
        If p.Modo = 0 Then
            nome = "Rasgo DIN 6885 A - " & Fmt(b) & " x " & Fmt(h) & " x " & Fmt(L)
        Else
            nome = "Rasgo " & Fmt(b) & " x " & Fmt(L) & " prof " & Fmt(t)
        End If
        If f = 2 Then nome = nome & " (aberto)"
    End If
    g.Designacao = nome
End Function

' Rosca (fase 7). Medida padrão pelo Ø (ou a escolhida na lista); a macro só
' remove material: o eixo maior que d é rebaixado e o furo menor que D1 é
' alargado no trecho da rosca, com aviso. Medida manual que precisaria de
' material a mais é recusada.
Private Function CalcularRosca(p As ParamsPonta, g As GeoPonta, ByVal d As Double, ByVal disp As Double) As String
    Dim sis As Long, k As Long, v As Variant, pf As Variant, al As Variant, Pa As Double, conica As Boolean
    Dim LU As Double, ext As Double, nome As String, sug As Long, dNom As Double, rAtual As Double

    sis = p.Forma: If sis < RS_MGROSSA Or sis > RS_R Then sis = RS_MGROSSA
    conica = EhConica(sis)
    If p.Modo = 0 Then
        k = SugerirRosca(sis, d, g.EhCubo)
        If k < 0 Then
            If g.EhCubo Then
                CalcularRosca = "Furo Ø" & Fmt(d) & " maior que a maior rosca " & NomeSistema(sis) & " da tabela."
            Else
                CalcularRosca = "Eixo Ø" & Fmt(d) & " menor que a menor rosca " & NomeSistema(sis) & " da tabela."
            End If
            Exit Function
        End If
    Else
        k = p.Z
        If k < 0 Or k >= NumRoscas(sis) Then CalcularRosca = "Escolha a medida da rosca na lista.": Exit Function
        If Not RoscaCabe(sis, k, d, g.EhCubo) Then
            nome = DesignacaoRosca(sis, k, g.EhCubo, False)
            sug = SugerirRosca(sis, d, g.EhCubo)
            If g.EhCubo Then
                CalcularRosca = nome & " não cabe no furo Ø" & Fmt(d) & " (o furo já é maior que o da rosca)."
            Else
                CalcularRosca = nome & " não cabe no eixo Ø" & Fmt(d) & " (precisaria acrescentar material)."
            End If
            If sug >= 0 Then CalcularRosca = CalcularRosca & " Use " & DesignacaoRosca(sis, sug, g.EhCubo, False) & "."
            Exit Function
        End If
    End If

    v = DadosRosca(sis, k)
    Pa = v(0): dNom = v(1)
    pf = PerfilRosca(sis, g.EhCubo)
    g.RSis = sis: g.RK = k
    g.PR = Pa * MM
    If p.Mao = 1 Then g.RMao = -1 Else g.RMao = 1
    g.RLeve = (p.Repr = 1)
    g.RCham = (p.Chanfro <> 0)
    g.RAlfa = pf(0) * Pi() / 180
    g.RH = pf(1) * Pa * MM
    g.RW0 = pf(2) * Pa * MM
    g.RE = pf(3) * Pa * MM
    g.RReb = 0: g.Aviso = "": g.Passante = False
    nome = DesignacaoRosca(sis, k, g.EhCubo, p.Mao = 1)

    If Not g.EhCubo Then
        g.RRaiz0 = v(9) * MM: g.RCrista0 = v(11) * MM
        If conica Then g.RCone = 1 / 32 Else g.RCone = 0
        If d > v(3) + 0.001 Then
            g.RReb = v(3) / 2 * MM
            g.Aviso = "Ø" & Fmt(d) & " não é padrão: o eixo será rebaixado para Ø" & Fmt(v(3)) & _
                      " no trecho da rosca (" & nome & ")."
        End If
        ' fim da rosca: alívio ISO 4755 ou saída de rosca (cônicas: sempre saída)
        g.RFim = 1
        If Not conica And p.Canto = 0 Then
            al = AlivioISO4755(Pa)
            If Not IsEmpty(al) Then
                g.RFim = 0
                g.RDg = (dNom - al(0)) / 2 * MM: g.RG1 = al(1) * MM: g.RG2 = al(2) * MM
            End If
        End If
        If g.RFim = 0 Then ext = al(2) Else ext = 1.5 * Pa      ' saída: uma volta + meio perfil
        If conica Then
            If p.L > 0 Then LU = p.L Else LU = v(7)
        ElseIf p.L > 0 Then
            LU = p.L
        Else
            LU = Min2(1.5 * dNom, disp - ext)
        End If
        If LU < 2 * Pa - 0.001 Then
            CalcularRosca = "Face curta para a rosca " & nome & " (" & Fmt(disp) & " mm a partir da ponta)."
            Exit Function
        End If
        If LU + ext > disp + 0.001 Then
            CalcularRosca = "Rosca de " & Fmt(LU) & " mm + " & IIf(g.RFim = 0, "alívio", "saída") & " de " & _
                            Fmt(ext) & " mm não cabe na face (" & Fmt(disp) & " mm a partir da ponta)."
            Exit Function
        End If
        g.L = LU * MM
        g.RSFim = (LU + ext) * MM
    Else
        g.RRaiz0 = v(10) * MM: g.RCrista0 = v(12) * MM
        If conica Then g.RCone = -1 / 32 Else g.RCone = 0
        g.RFim = 1
        If Not conica And d < v(4) - 0.001 Then
            g.RReb = v(4) / 2 * MM
            g.Aviso = "Ø" & Fmt(d) & " não é padrão: o furo será alargado para Ø" & Fmt(v(4)) & _
                      " no trecho da rosca (" & nome & ")."
        End If
        If conica Then
            If p.L > 0 Then LU = p.L Else LU = v(8)
        ElseIf p.Passante <> 0 Then
            g.Passante = True
            LU = disp
        ElseIf p.L > 0 Then
            LU = p.L
        Else
            LU = Min2(1.5 * dNom, disp - 1.5 * Pa)
        End If
        If LU < 2 * Pa - 0.001 Then
            CalcularRosca = "Furo curto para a rosca " & nome & " (" & Fmt(disp) & " mm a partir da face)."
            Exit Function
        End If
        If Not g.Passante And LU + 1.5 * Pa > disp + 0.001 Then
            CalcularRosca = "Rosca de " & Fmt(LU) & " mm + saída de " & Fmt(1.5 * Pa) & " mm não cabe no furo (" & _
                            Fmt(disp) & " mm). Marque ""Passante"" se o furo atravessa a peça."
            Exit Function
        End If
        g.L = LU * MM
        If g.Passante Then g.RSFim = g.Disp + FOLGA Else g.RSFim = (LU + 1.5 * Pa) * MM
    End If
    If g.RSFim >= g.Disp - TOLM Then g.RSFim = g.Disp + FOLGA

    g.Designacao = "Rosca " & nome
    If Not g.Passante And Not (conica And p.L <= 0) Then g.Designacao = g.Designacao & " x " & Fmt(LU)
    If g.RLeve Then g.Designacao = g.Designacao & " (leve)"
End Function

Private Function NomeSistema(ByVal sis As Long) As String
    NomeSistema = Choose(sis + 1, "métrica grossa", "métrica fina", "UNC", "UNF", "G", "NPT", "R/Rc")
End Function

' Mede a extensão da face ao longo do eixo projetando centros de arestas
' circulares e vértices.
Private Function ExtensaoAxial(swFace As SldWorks.Face2, o0() As Double, eixo() As Double, _
                               sMin As Double, sMax As Double) As Boolean
    Dim vE As Variant, i As Long, achou As Boolean, vP As Variant
    Dim swEdge As SldWorks.Edge, swCurve As SldWorks.Curve, swVx As SldWorks.Vertex

    vE = swFace.GetEdges
    If IsEmpty(vE) Then Exit Function
    For i = 0 To UBound(vE)
        Set swEdge = vE(i)
        Set swCurve = swEdge.GetCurve
        If swCurve.IsCircle Then
            vP = swCurve.CircleParams
            Acumular VDot(VSub(Vec(vP(0), vP(1), vP(2)), o0), eixo), sMin, sMax, achou
        End If
        Set swVx = swEdge.GetStartVertex
        If Not swVx Is Nothing Then vP = swVx.GetPoint: Acumular VDot(VSub(Vec(vP(0), vP(1), vP(2)), o0), eixo), sMin, sMax, achou
        Set swVx = swEdge.GetEndVertex
        If Not swVx Is Nothing Then vP = swVx.GetPoint: Acumular VDot(VSub(Vec(vP(0), vP(1), vP(2)), o0), eixo), sMin, sMax, achou
    Next
    ExtensaoAxial = achou And (sMax - sMin) > TOL
End Function

Private Sub Acumular(ByVal s As Double, sMin As Double, sMax As Double, achou As Boolean)
    If Not achou Then
        sMin = s: sMax = s: achou = True
    Else
        If s < sMin Then sMin = s
        If s > sMax Then sMax = s
    End If
End Sub

' Eixo ou furo? As normais da tesselação apontam para fora do material:
' para longe do eixo geométrico numa face de eixo, para o eixo num furo.
Private Function FaceEhFuro(swFace As SldWorks.Face2, o0() As Double, eixo() As Double) As Boolean
    Dim vT As Variant, vN As Variant, rel() As Double, rad() As Double, n() As Double
    vT = swFace.GetTessTriangles(True)
    vN = swFace.GetTessNorms
    If IsArray(vT) And IsArray(vN) Then
        rel = VSub(Vec(vT(0), vT(1), vT(2)), o0)
        rad = VSub(rel, VScl(eixo, VDot(rel, eixo)))
        n = Vec(vN(0), vN(1), vN(2))
        FaceEhFuro = (VDot(rad, n) < 0)
    Else
        FaceEhFuro = swFace.FaceInSurfaceSense      ' reserva (observado: eixo = False)
    End If
End Function

'==============================================================================
' Aplicação no corpo: corta com as ferramentas ou arredonda a aresta da ponta.
' Devolve "" e os corpos resultantes em vRes, ou a mensagem de erro.
'==============================================================================
Public Function AplicarPerfil(swApp As SldWorks.SldWorks, g As GeoPonta, corpo As SldWorks.Body2, _
                              vRes As Variant) As String
    Dim atual() As SldWorks.Body2, novo() As SldWorks.Body2, n As Long, m As Long
    Dim vTools As Variant, swTool As SldWorks.Body2, vOp As Variant
    Dim i As Long, j As Long, k As Long, errCode As Long

    If g.Perfil = PERFIL_RAIO Then
        AplicarPerfil = Arredondar(corpo, g, vRes)
        Exit Function
    End If

    vTools = ConstruirFerramentas(swApp, g)
    If Not IsArray(vTools) Then AplicarPerfil = "Falha ao gerar a ferramenta do perfil.": Exit Function

    ReDim atual(0): Set atual(0) = corpo.Copy: n = 1
    For i = 0 To UBound(vTools)
        m = 0: ReDim novo(0)
        For j = 0 To n - 1
            Set swTool = vTools(i)
            Set swTool = swTool.Copy
            vOp = atual(j).Operations2(SWBODYCUT, swTool, errCode)
            Log "cortar: ferramenta " & i & " corpo " & j & " isArray=" & IsArray(vOp) & " err=" & errCode
            If Not IsArray(vOp) Then
                AplicarPerfil = "O corte falhou (código " & errCode & ")."
                Exit Function
            End If
            For k = 0 To UBound(vOp)
                ReDim Preserve novo(m): Set novo(m) = vOp(k): m = m + 1
            Next
        Next
        atual = novo: n = m
    Next
    If g.Perfil = PERFIL_ALIVIO Then
        AplicarPerfil = ArredondarAlivio(atual, g)
        If AplicarPerfil <> "" Then Exit Function
    End If
    If g.Perfil = PERFIL_ORING Or g.Perfil = PERFIL_GAXETA Then
        AplicarPerfil = ArredondarCanal(atual, g)
        If AplicarPerfil <> "" Then Exit Function
    End If
    vRes = atual
End Function

' Raio r no canto do alívio (fundo x encosto): aresta circular de raio DF
' no plano do encosto (forma E) ou no pé da parede de 8° (forma F)
Private Function ArredondarAlivio(corpos() As SldWorks.Body2, g As GeoPonta) As String
    Dim k As Long, swEdge As SldWorks.Edge, arestas() As SldWorks.Edge, vE As Variant, vF As Variant
    Dim c() As Double
    c = VAdd(g.Origem, VScl(g.W, XParedeF(g)))
    For k = 0 To UBound(corpos)
        Set swEdge = ArestaCircular(corpos(k), c, g.DF)
        If Not swEdge Is Nothing Then
            ReDim arestas(0): Set arestas(0) = swEdge: vE = arestas
            vF = corpos(k).AddConstantFillets(g.RF, vE)
            Log "alivio: filete=" & IsArray(vF)
            If Not IsArray(vF) Then ArredondarAlivio = "O SolidWorks não conseguiu fazer o raio R" & Fmt(g.RF / MM) & " do alívio."
            Exit Function
        End If
    Next
    ArredondarAlivio = "Aresta do fundo do alívio não encontrada."
End Function

' Raio r nos dois cantos do fundo do canal de o-ring ou do alojamento de
' gaxeta: arestas circulares de raio DF nas duas paredes (radial) ou de raios
' DF e RIn na profundidade T1 (o-ring axial)
Private Function ArredondarCanal(corpos() As SldWorks.Body2, g As GeoPonta) As String
    Dim k As Long, e1 As SldWorks.Edge, e2 As SldWorks.Edge, arestas() As SldWorks.Edge
    Dim vE As Variant, vF As Variant, c1() As Double, c2() As Double, r2 As Double
    If g.RF <= 0 Then Exit Function
    If g.Perfil = PERFIL_ORING And g.Forma >= 1 Then
        c1 = VAdd(g.Origem, VScl(g.W, g.T1)): c2 = c1: r2 = g.RIn
    Else
        c1 = VAdd(g.Origem, VScl(g.W, g.AP)): c2 = VAdd(g.Origem, VScl(g.W, g.AP + g.MW)): r2 = g.DF
    End If
    For k = 0 To UBound(corpos)
        Set e1 = ArestaCircular(corpos(k), c1, g.DF)
        Set e2 = ArestaCircular(corpos(k), c2, r2)
        If Not e1 Is Nothing And Not e2 Is Nothing Then
            ReDim arestas(1): Set arestas(0) = e1: Set arestas(1) = e2: vE = arestas
            vF = corpos(k).AddConstantFillets(g.RF, vE)
            Log "canal: filete=" & IsArray(vF)
            If Not IsArray(vF) Then ArredondarCanal = "O SolidWorks não conseguiu fazer o raio r" & Fmt(g.RF / MM) & " no fundo do canal."
            Exit Function
        End If
    Next
    ArredondarCanal = "Arestas do fundo do canal não encontradas."
End Function

' Posição (ao longo de W) do canto do fundo: 0 na forma E; na forma F, pé da
' parede de 8° que entra t2 no encosto (o raio r fica tangente à parede).
Private Function XParedeF(g As GeoPonta) As Double
    Dim s8 As Double, c8 As Double, t8 As Double
    If g.Forma <> 1 Then Exit Function
    s8 = Sin(8 * Pi() / 180): c8 = Cos(8 * Pi() / 180): t8 = s8 / c8
    XParedeF = (g.RF - g.T2 - g.RF * c8) - g.RF * (1 + s8) * t8
End Function

' Raio na aresta circular da ponta (filete constante sobre uma cópia do corpo)
Private Function Arredondar(corpo As SldWorks.Body2, g As GeoPonta, vRes As Variant) As String
    Dim swBody As SldWorks.Body2, swEdge As SldWorks.Edge, arestas() As SldWorks.Edge
    Dim vE As Variant, vF As Variant, r() As SldWorks.Body2
    ReDim arestas(0): ReDim r(0)

    Set swBody = corpo.Copy
    Set swEdge = ArestaDaPonta(swBody, g)
    If swEdge Is Nothing Then Arredondar = "Aresta circular da ponta não encontrada.": Exit Function
    Set arestas(0) = swEdge
    vE = arestas
    vF = swBody.AddConstantFillets(g.RP, vE)
    Log "raio: faces=" & IsArray(vF)
    If Not IsArray(vF) Then Arredondar = "O SolidWorks não conseguiu arredondar a aresta com R" & Fmt(g.RP / MM) & ".": Exit Function
    Set r(0) = swBody
    vRes = r
End Function

' Aresta circular de raio R centrada na ponta
Public Function ArestaDaPonta(swBody As SldWorks.Body2, g As GeoPonta) As SldWorks.Edge
    Set ArestaDaPonta = ArestaCircular(swBody, g.Origem, g.R)
End Function

' Aresta circular com este centro e este raio
Public Function ArestaCircular(swBody As SldWorks.Body2, centro() As Double, ByVal raio As Double) As SldWorks.Edge
    Dim vE As Variant, i As Long, swEdge As SldWorks.Edge, swCurve As SldWorks.Curve, vP As Variant
    vE = swBody.GetEdges
    If Not IsArray(vE) Then Exit Function
    For i = 0 To UBound(vE)
        Set swEdge = vE(i)
        Set swCurve = swEdge.GetCurve
        If swCurve.IsCircle Then
            vP = swCurve.CircleParams
            If VLen(VSub(Vec(vP(0), vP(1), vP(2)), centro)) < TOLM And Abs(vP(6) - raio) < TOLM Then
                Set ArestaCircular = swEdge
                Exit Function
            End If
        End If
    Next
End Function

' Corpos para a pré-visualização: as ferramentas de corte; no raio, o anel
' que será removido (corpo original menos o corpo arredondado).
Public Function CorposPrevia(swApp As SldWorks.SldWorks, g As GeoPonta, corpo As SldWorks.Body2) As Variant
    Dim vRes As Variant, swOrig As SldWorks.Body2, swArred As SldWorks.Body2, errCode As Long
    On Error GoTo Fim
    If g.Perfil <> PERFIL_RAIO Then
        CorposPrevia = ConstruirFerramentas(swApp, g)
        Exit Function
    End If
    If corpo Is Nothing Then Exit Function
    If Arredondar(corpo, g, vRes) <> "" Then Exit Function
    Set swArred = vRes(0)
    Set swOrig = corpo.Copy
    CorposPrevia = swOrig.Operations2(SWBODYCUT, swArred, errCode)
Fim:
End Function

'==============================================================================
' Corpos-ferramenta (temporários, construídos pelo IModeler)
'==============================================================================
Public Function ConstruirFerramentas(swApp As SldWorks.SldWorks, g As GeoPonta) As Variant
    Dim swMod As SldWorks.Modeler, swMath As SldWorks.MathUtility
    Dim lst() As SldWorks.Body2, n As Long, i As Long, k As Long
    Dim b As SldWorks.Body2, s1 As Double, vV As Variant

    Set swMod = swApp.GetModeler
    Set swMath = swApp.GetMathUtility

    ' fim do perfil ao longo do eixo: passa da face se chega até o fim dela
    If g.Passante Or g.L >= g.Disp - TOLM Then s1 = g.Disp + FOLGA Else s1 = g.L

    Select Case g.Perfil
        Case PERFIL_CHANFRO
            ReDim lst(0)
            If g.EhCubo Then
                Set lst(0) = ChanfroInterno(swMod, g)
            Else
                Set lst(0) = ChanfroExterno(swMod, g)
            End If
            If lst(0) Is Nothing Then Exit Function

        Case PERFIL_ANEL
            ReDim lst(0)
            If g.EhCubo Then
                Set lst(0) = CilS(swMod, g, g.AP, g.AP + g.MW, g.DF)
            Else
                Set lst(0) = Diferenca(CilS(swMod, g, g.AP, g.AP + g.MW, g.R + FOLGA), _
                                       CilS(swMod, g, g.AP - FOLGA, g.AP + g.MW + FOLGA, g.DF))
            End If
            If lst(0) Is Nothing Then Exit Function

        Case PERFIL_ALIVIO
            If Not FerramentasAlivio(swMod, g, lst) Then Exit Function

        Case PERFIL_CENTRO
            If Not FerramentasCentro(swMod, g, lst) Then Exit Function

        Case PERFIL_ISO14
            If Not FerramentasISO14(swMod, swMath, g, s1, lst) Then Exit Function

        Case PERFIL_DIN5480
            If Not FerramentasDIN5480(swMod, swMath, g, s1, lst) Then Exit Function

        Case PERFIL_DIN748
            ReDim lst(0)
            Set lst(0) = FerramentaDIN748(swMod, g)
            If lst(0) Is Nothing Then Exit Function

        Case PERFIL_ORING, PERFIL_GAXETA
            ReDim lst(0)
            If g.Perfil = PERFIL_ORING And g.Forma >= 1 Then
                Set lst(0) = Diferenca(CilS(swMod, g, -FOLGA, g.T1, g.DF), _
                                       CilS(swMod, g, -2 * FOLGA, g.T1 + FOLGA, g.RIn))
            ElseIf g.EhCubo Then
                Set lst(0) = CilS(swMod, g, g.AP, g.AP + g.MW, g.DF)
            Else
                Set lst(0) = Diferenca(CilS(swMod, g, g.AP, g.AP + g.MW, g.R + FOLGA), _
                                       CilS(swMod, g, g.AP - FOLGA, g.AP + g.MW + FOLGA, g.DF))
            End If
            If lst(0) Is Nothing Then Exit Function

        Case PERFIL_CHAVETA
            ReDim lst(0)
            Set lst(0) = FerramentaChaveta(swMod, swMath, g)
            If lst(0) Is Nothing Then Exit Function

        Case PERFIL_ROSCA
            If Not FerramentasRosca(swMod, g, lst) Then Exit Function

        Case PERFIL_QUADRADO, PERFIL_SEXTAVADO, PERFIL_DOIS_PLANOS
            If g.EhCubo Then
                ReDim lst(0)
                Set lst(0) = PrismaInterno(swMod, swMath, g, s1)
                If lst(0) Is Nothing Then Exit Function
                If g.Canto = 2 Then
                    vV = VerticesPoligono(g)
                    For k = 0 To g.NLados - 1
                        Set b = Cilindro(swMod, swMath, g, vV(2 * k), vV(2 * k + 1), g.RC / 2, s1)
                        If b Is Nothing Then Exit Function
                        ReDim Preserve lst(UBound(lst) + 1)
                        Set lst(UBound(lst)) = b
                    Next
                End If
            Else
                ReDim lst(g.NLados - 1)
                For k = 0 To g.NLados - 1
                    Set lst(k) = PlacaExterna(swMod, swMath, g, k, s1)
                    If lst(k) Is Nothing Then Exit Function
                Next
            End If
        Case Else
            Exit Function
    End Select
    ConstruirFerramentas = lst
End Function

' Ângulo da normal da face k do perfil (em torno do eixo, a partir de U)
Private Function AnguloFace(g As GeoPonta, ByVal k As Long) As Double
    AnguloFace = 2 * Pi() * k / g.NLados
End Function

' Ponto no plano da seção: s ao longo do eixo, (x, y) nas direções U e V
Private Function Q(g As GeoPonta, ByVal s As Double, ByVal x As Double, ByVal y As Double) As Double()
    Q = VAdd(VAdd(VAdd(g.Origem, VScl(g.W, s)), VScl(g.U, x)), VScl(g.V, y))
End Function

' Eixo: um bloco por face plana, do plano da face (a s/2 do eixo) até fora
' do cilindro, da ponta até o fim do perfil.
Private Function PlacaExterna(swMod As SldWorks.Modeler, swMath As SldWorks.MathUtility, g As GeoPonta, _
                              ByVal k As Long, ByVal s1 As Double) As SldWorks.Body2
    Dim th As Double, dirK() As Double, perpK() As Double, a As Double, rr As Double, s0 As Double
    Dim crv() As SldWorks.Curve, p(3) As Variant, i As Long, raiz() As Double

    th = AnguloFace(g, k)
    dirK = VAdd(VScl(g.U, Cos(th)), VScl(g.V, Sin(th)))
    perpK = VCross(g.W, dirK)
    a = g.S / 2
    rr = g.R + FOLGA
    s0 = -FOLGA
    ReDim crv(3)
    p(0) = PPlaca(g, dirK, perpK, a, s0, -rr)
    p(1) = PPlaca(g, dirK, perpK, a, s1, -rr)
    p(2) = PPlaca(g, dirK, perpK, a, s1, rr)
    p(3) = PPlaca(g, dirK, perpK, a, s0, rr)
    For i = 0 To 3
        Set crv(i) = Linha(swMod, p(i), p((i + 1) Mod 4))
    Next
    raiz = PPlaca(g, dirK, perpK, a, (s0 + s1) / 2, 0)
    Set PlacaExterna = Extrudar(swMod, swMath, crv, raiz, dirK, g.W, rr - a + FOLGA)
End Function

Private Function PPlaca(g As GeoPonta, dirK() As Double, perpK() As Double, ByVal a As Double, _
                        ByVal s As Double, ByVal t As Double) As Double()
    PPlaca = VAdd(VAdd(VAdd(g.Origem, VScl(g.W, s)), VScl(dirK, a)), VScl(perpK, t))
End Function

' Cubo: prisma com a seção do furo, da ponta (com folga) até o fim do perfil
Private Function PrismaInterno(swMod As SldWorks.Modeler, swMath As SldWorks.MathUtility, g As GeoPonta, _
                               ByVal s1 As Double) As SldWorks.Body2
    Dim crv() As SldWorks.Curve, n As Long, k As Long, k1 As Long, s0 As Double
    Dim a As Double, th As Double, th1 As Double, ro As Double, t As Double, rv As Double, cc As Double
    Dim p1() As Double, p2() As Double, q1() As Double, c0() As Double, c1() As Double
    Dim pi_n As Double, clip As Boolean

    n = g.NLados
    s0 = -FOLGA
    a = g.S / 2
    pi_n = Pi() / n
    c0 = Q(g, s0, 0, 0)

    ' Recorte dos cantos por um círculo (DIN 79 e2 / arcos dos dois planos)
    If g.E > 0 And g.Canto = 0 Then
        ro = g.E / 2
        If n = 2 Then clip = True Else clip = (ro < a / Cos(pi_n) - TOLM)
    End If

    If clip Then
        t = Sqr(ro * ro - a * a)
        ReDim crv(2 * n - 1)
        For k = 0 To n - 1
            k1 = (k + 1) Mod n
            th = AnguloFace(g, k): th1 = AnguloFace(g, k1)
            p1 = QPol(g, s0, a, -t, th)
            p2 = QPol(g, s0, a, t, th)
            q1 = QPol(g, s0, a, -t, th1)
            Set crv(2 * k) = Linha(swMod, p1, p2)
            Set crv(2 * k + 1) = Arco(swMod, c0, g.W, ro, p2, q1)
        Next
    ElseIf g.Canto = 1 Then
        ' cantos arredondados: centro do arco na bissetriz, a (a - r)/cos(pi/n)
        rv = g.RC
        cc = (a - rv) / Cos(pi_n)
        ReDim crv(2 * n - 1)
        For k = 0 To n - 1
            k1 = (k + 1) Mod n
            th = AnguloFace(g, k): th1 = AnguloFace(g, k1)
            c1 = Q(g, s0, cc * Cos(th + pi_n), cc * Sin(th + pi_n))
            ' ponto de tangência na face k (vindo do canto anterior) e na face k+1
            p1 = VAdd(Q(g, s0, cc * Cos(th - pi_n), cc * Sin(th - pi_n)), VScl(DirUV(g, th), rv))
            p2 = VAdd(c1, VScl(DirUV(g, th), rv))
            q1 = VAdd(c1, VScl(DirUV(g, th1), rv))
            Set crv(2 * k) = Linha(swMod, p1, p2)
            Set crv(2 * k + 1) = Arco(swMod, c1, g.W, rv, p2, q1)
        Next
    Else
        ' cantos vivos
        If n = 2 Then Exit Function
        rv = a / Cos(pi_n)
        ReDim crv(n - 1)
        For k = 0 To n - 1
            th = AnguloFace(g, k)
            p1 = Q(g, s0, rv * Cos(th - pi_n), rv * Sin(th - pi_n))
            p2 = Q(g, s0, rv * Cos(th + pi_n), rv * Sin(th + pi_n))
            Set crv(k) = Linha(swMod, p1, p2)
        Next
    End If

    Set PrismaInterno = Extrudar(swMod, swMath, crv, c0, g.W, g.U, s1 - s0)
End Function

' Ponto da face de normal th, à distância a do eixo, deslocado t ao longo da face
Private Function QPol(g As GeoPonta, ByVal s As Double, ByVal a As Double, ByVal t As Double, _
                      ByVal th As Double) As Double()
    QPol = Q(g, s, a * Cos(th) - t * Sin(th), a * Sin(th) + t * Cos(th))
End Function

Private Function DirUV(g As GeoPonta, ByVal th As Double) As Double()
    DirUV = VAdd(VScl(g.U, Cos(th)), VScl(g.V, Sin(th)))
End Function

' Vértices do polígono de cantos vivos, como pares (x, y) no plano U-V
Private Function VerticesPoligono(g As GeoPonta) As Variant
    Dim r() As Double, k As Long, rv As Double, th As Double, pi_n As Double
    pi_n = Pi() / g.NLados
    rv = (g.S / 2) / Cos(pi_n)
    ReDim r(2 * g.NLados - 1)
    For k = 0 To g.NLados - 1
        th = AnguloFace(g, k) + pi_n
        r(2 * k) = rv * Cos(th): r(2 * k + 1) = rv * Sin(th)
    Next
    VerticesPoligono = r
End Function

' Cilindro de alívio com centro (x, y) no plano U-V
Private Function Cilindro(swMod As SldWorks.Modeler, swMath As SldWorks.MathUtility, g As GeoPonta, _
                          ByVal x As Double, ByVal y As Double, ByVal raio As Double, ByVal s1 As Double) As SldWorks.Body2
    Dim crv() As SldWorks.Curve, c() As Double, a() As Double, b() As Double, s0 As Double
    ReDim crv(1)
    s0 = -FOLGA
    c = Q(g, s0, x, y)
    a = VAdd(c, VScl(g.U, raio))
    b = VAdd(c, VScl(g.U, -raio))
    Set crv(0) = Arco(swMod, c, g.W, raio, a, b)
    Set crv(1) = Arco(swMod, c, g.W, raio, b, a)
    Set Cilindro = Extrudar(swMod, swMath, crv, c, g.W, g.U, s1 - s0)
End Function

' Chanfro no eixo: cilindro em volta da ponta menos o cone que fica.
' Raio do cone na posição s: R - HC + s.tan(a) (vale R em s = C).
Private Function ChanfroExterno(swMod As SldWorks.Modeler, g As GeoPonta) As SldWorks.Body2
    Dim ta As Double, s0 As Double, s1 As Double, r0 As Double, r1 As Double, rc As Double
    Dim swCil As SldWorks.Body2, swCone As SldWorks.Body2, vRes As Variant, errCode As Long, b() As Double

    ta = g.HC / g.C
    s0 = -FOLGA
    If g.R - g.HC + s0 * ta < 0.1 * (g.R - g.HC) Then s0 = -0.9 * (g.R - g.HC) / ta
    s1 = g.C + FOLGA
    r0 = g.R - g.HC + s0 * ta
    r1 = g.R - g.HC + s1 * ta
    rc = r1 + FOLGA

    b = VAdd(g.Origem, VScl(g.W, -FOLGA))
    Set swCil = swMod.CreateBodyFromCyl(Arr8(b, g.W, rc, s1 + FOLGA))
    b = VAdd(g.Origem, VScl(g.W, s0))
    Set swCone = swMod.CreateBodyFromCone(Arr9(b, g.W, r0, r1, s1 - s0))
    If swCil Is Nothing Or swCone Is Nothing Then Exit Function
    vRes = swCil.Operations2(SWBODYCUT, swCone, errCode)
    If IsArray(vRes) Then Set ChanfroExterno = vRes(0)
End Function

' Chanfro no furo: cone que sai da ponta (raio R + HC) e entra no furo.
' Raio na posição s: R + HC - s.tan(a) (vale R em s = C).
Private Function ChanfroInterno(swMod As SldWorks.Modeler, g As GeoPonta) As SldWorks.Body2
    Dim ta As Double, s0 As Double, s1 As Double, r0 As Double, r1 As Double, b() As Double
    ta = g.HC / g.C
    s0 = -FOLGA
    s1 = g.C + FOLGA
    If g.R - FOLGA * ta < 0.5 * g.R Then s1 = g.C + 0.5 * g.R / ta
    r0 = g.R + g.HC - s0 * ta
    r1 = g.R + g.HC - s1 * ta
    b = VAdd(g.Origem, VScl(g.W, s0))
    Set ChanfroInterno = swMod.CreateBodyFromCone(Arr9(b, g.W, r0, r1, s1 - s0))
End Function

' Cilindro e cone coaxiais à face, de s0 a s1 ao longo de W a partir da ponta
Private Function CilS(swMod As SldWorks.Modeler, g As GeoPonta, ByVal s0 As Double, ByVal s1 As Double, _
                      ByVal raio As Double) As SldWorks.Body2
    Set CilS = swMod.CreateBodyFromCyl(Arr8(VAdd(g.Origem, VScl(g.W, s0)), g.W, raio, s1 - s0))
End Function

Private Function ConeS(swMod As SldWorks.Modeler, g As GeoPonta, ByVal s0 As Double, ByVal r0 As Double, _
                       ByVal s1 As Double, ByVal r1 As Double) As SldWorks.Body2
    Set ConeS = swMod.CreateBodyFromCone(Arr9(VAdd(g.Origem, VScl(g.W, s0)), g.W, r0, r1, s1 - s0))
End Function

' a - b (primeiro corpo do resultado)
Private Function Diferenca(a As SldWorks.Body2, b As SldWorks.Body2) As SldWorks.Body2
    Dim vRes As Variant, errCode As Long
    If a Is Nothing Or b Is Nothing Then Exit Function
    vRes = a.Operations2(SWBODYCUT, b, errCode)
    If IsArray(vRes) Then Set Diferenca = vRes(0)
End Function

Private Sub Juntar(lst() As SldWorks.Body2, n As Long, b As SldWorks.Body2)
    ReDim Preserve lst(n): Set lst(n) = b: n = n + 1
End Sub

' DIN 509: fundo cilíndrico de raio DF até xs, saída a 15° até f; na forma F
' um anel cônico (parede a 8° da face) entra t2 no encosto. O raio r do canto
' é feito depois, como filete (ArredondarAlivio).
Private Function FerramentasAlivio(swMod As SldWorks.Modeler, g As GeoPonta, lst() As SldWorks.Body2) As Boolean
    Dim t15 As Double, t8 As Double, xs As Double, x0 As Double, x1 As Double, dd As Double
    Dim n As Long, b As SldWorks.Body2, rb As Double, big As Double
    t15 = Tan(15 * Pi() / 180): t8 = Tan(8 * Pi() / 180)
    xs = g.MW - g.T1 / t15
    rb = g.DF: big = g.R + FOLGA
    x0 = XParedeF(g)
    dd = Min2(0.2 * g.RF, 0.5 * rb * t8)
    If g.EhCubo Then
        Juntar lst, n, CilS(swMod, g, 0, xs, rb)
        Juntar lst, n, ConeS(swMod, g, xs, rb, g.MW + FOLGA, g.R - FOLGA * t15)
        If g.Forma = 1 Then
            x1 = Min2(0, x0 + 0.95 * rb * t8)
            Juntar lst, n, Diferenca(CilS(swMod, g, x0, 0, rb), _
                                     ConeS(swMod, g, x0 - dd, rb + dd / t8, x1, rb - (x1 - x0) / t8))
        End If
    Else
        Juntar lst, n, Diferenca(CilS(swMod, g, 0, xs, big), CilS(swMod, g, -FOLGA, xs + FOLGA, rb))
        Juntar lst, n, Diferenca(CilS(swMod, g, xs, g.MW + FOLGA, big), _
                                 ConeS(swMod, g, xs, rb, g.MW + FOLGA, rb + (g.MW + FOLGA - xs) * t15))
        If g.Forma = 1 Then
            Juntar lst, n, Diferenca(ConeS(swMod, g, x0 - dd, rb - dd / t8, 0, rb - x0 / t8), _
                                     CilS(swMod, g, x0 - 2 * dd, FOLGA, rb))
        End If
    End If
    For n = 0 To UBound(lst)
        If lst(n) Is Nothing Then Exit Function
    Next
    FerramentasAlivio = True
End Function

' DIN 332-1: (forma B: chanfro de 120°) + cone de 60° + piloto d até TC +
' ponta da broca (118°)
Private Function FerramentasCentro(swMod As SldWorks.Modeler, g As GeoPonta, lst() As SldWorks.Body2) As Boolean
    Dim t30 As Double, t60 As Double, h60 As Double, x As Double, n As Long
    t30 = Tan(30 * Pi() / 180): t60 = Tan(60 * Pi() / 180)
    h60 = (g.DA - g.DC) / 2 / t30
    If g.Forma = 1 Then
        x = (g.DB - g.DA) / 2 / t60
        Juntar lst, n, ConeS(swMod, g, -FOLGA, g.DB / 2 + FOLGA * t60, x, g.DA / 2)
    End If
    Juntar lst, n, ConeS(swMod, g, x - FOLGA, g.DA / 2 + FOLGA * t30, x + h60, g.DC / 2)
    Juntar lst, n, CilS(swMod, g, x + h60 - FOLGA, g.TC, g.DC / 2)
    Juntar lst, n, ConeS(swMod, g, g.TC, g.DC / 2, g.TC + (g.DC / 2) / Tan(59 * Pi() / 180), 0.000001)
    For n = 0 To UBound(lst)
        If lst(n) Is Nothing Then Exit Function
    Next
    FerramentasCentro = True
End Function

'------------------------------------------------------------------------------
' Estriados (fase 3): um corpo por vão, feito de uma folha plana extrudada.
' O laço de curvas vai em sequência (flanco, arco, flanco, arco).
'------------------------------------------------------------------------------
' Ponto no raio rho, deslocado "off" na perpendicular da direção th
Private Function PDesl(g As GeoPonta, ByVal s As Double, ByVal th As Double, ByVal rho As Double, _
                       ByVal off As Double) As Double()
    Dim x As Double
    x = Sqr(rho * rho - off * off)
    PDesl = Q(g, s, x * Cos(th) - off * Sin(th), x * Sin(th) + off * Cos(th))
End Function

Private Function QPolar(g As GeoPonta, ByVal s As Double, ByVal r As Double, ByVal th As Double) As Double()
    QPolar = Q(g, s, r * Cos(th), r * Sin(th))
End Function

Private Function FerramentasISO14(swMod As SldWorks.Modeler, swMath As SldWorks.MathUtility, g As GeoPonta, _
                                  ByVal s1 As Double, lst() As SldWorks.Body2) As Boolean
    Dim k As Long, n As Long, s0 As Double, b As Double, ri As Double, ro As Double
    Dim t0 As Double, t1 As Double, c0() As Double, mW() As Double, crv() As SldWorks.Curve
    Dim a1() As Double, a2() As Double, b1() As Double, b2() As Double
    s0 = -FOLGA: b = g.BW / 2: c0 = Q(g, s0, 0, 0): mW = VScl(g.W, -1)
    ReDim crv(3)
    If g.EhCubo Then
        ri = g.DMin / 2 - FOLGA: ro = g.DMax / 2
        If ri <= b Then ri = (g.DMin / 2 + b) / 2
        For k = 0 To g.NZ - 1
            t0 = 2 * Pi() * k / g.NZ
            a1 = PDesl(g, s0, t0, ri, -b): a2 = PDesl(g, s0, t0, ro, -b)
            b1 = PDesl(g, s0, t0, ri, b): b2 = PDesl(g, s0, t0, ro, b)
            Set crv(0) = Linha(swMod, a1, a2)
            Set crv(1) = Arco(swMod, c0, g.W, ro, a2, b2)
            Set crv(2) = Linha(swMod, b2, b1)
            Set crv(3) = Arco(swMod, c0, mW, ri, b1, a1)
            Juntar lst, n, Extrudar(swMod, swMath, crv, c0, g.W, g.U, s1 - s0)
        Next
        ' furo menor que d: abre até d
        If g.R < g.DMin / 2 - TOLM Then Juntar lst, n, CilS(swMod, g, s0, s1, g.DMin / 2)
    Else
        ri = g.DMin / 2: ro = g.R + FOLGA
        For k = 0 To g.NZ - 1
            t0 = 2 * Pi() * k / g.NZ: t1 = 2 * Pi() * (k + 1) / g.NZ
            a1 = PDesl(g, s0, t0, ri, b): a2 = PDesl(g, s0, t0, ro, b)
            b1 = PDesl(g, s0, t1, ri, -b): b2 = PDesl(g, s0, t1, ro, -b)
            Set crv(0) = Linha(swMod, a1, a2)
            Set crv(1) = Arco(swMod, c0, g.W, ro, a2, b2)
            Set crv(2) = Linha(swMod, b2, b1)
            Set crv(3) = Arco(swMod, c0, mW, ri, b1, a1)
            Juntar lst, n, Extrudar(swMod, swMath, crv, c0, g.W, g.U, s1 - s0)
        Next
        ' eixo maior que D: tira o excesso por fora das estrias
        If g.R > g.DMax / 2 + TOLM Then
            Juntar lst, n, Diferenca(CilS(swMod, g, s0, s1, g.R + FOLGA), CilS(swMod, g, s0 - FOLGA, s1 + FOLGA, g.DMax / 2))
        End If
    End If
    For n = 0 To UBound(lst)
        If lst(n) Is Nothing Then Exit Function
    Next
    FerramentasISO14 = True
End Function

' DIN 5480. Eixo: vão entre o dente k e o k+1, do pé (d4) até fora do eixo;
' se o eixo passa de d3, um anel corta o topo dos dentes. Cubo: vão k, do
' furo (d2) até d1, com a mesma forma do dente do eixo.
Private Function FerramentasDIN5480(swMod As SldWorks.Modeler, swMath As SldWorks.MathUtility, g As GeoPonta, _
                                    ByVal s1 As Double, lst() As SldWorks.Body2) As Boolean
    Dim k As Long, n As Long, s0 As Double, ri As Double, ro As Double, t0 As Double, t1 As Double
    Dim c0() As Double, mW() As Double, crv() As SldWorks.Curve, nc As Long, pa() As Double, pb() As Double
    s0 = -FOLGA: c0 = Q(g, s0, 0, 0): mW = VScl(g.W, -1)
    For k = 0 To g.NZ - 1
        nc = 0: ReDim crv(0)
        t0 = 2 * Pi() * k / g.NZ
        If g.EhCubo Then
            ri = g.RPe - FOLGA: ro = g.RTopo
            FlancoCurvas swMod, g, s0, t0, -1, ri, ro, True, crv, nc
            pa = QPolar(g, s0, ro, t0 - BetaEvolvente(g, ro)): pb = QPolar(g, s0, ro, t0 + BetaEvolvente(g, ro))
            JuntarCurva crv, nc, Arco(swMod, c0, g.W, ro, pa, pb)
            FlancoCurvas swMod, g, s0, t0, 1, ri, ro, False, crv, nc
            pa = QPolar(g, s0, ri, t0 + BetaEvolvente(g, ri)): pb = QPolar(g, s0, ri, t0 - BetaEvolvente(g, ri))
            JuntarCurva crv, nc, Arco(swMod, c0, mW, ri, pa, pb)
        Else
            t1 = 2 * Pi() * (k + 1) / g.NZ
            ri = g.RPe: ro = Max2(g.R, g.RTopo) + FOLGA
            FlancoCurvas swMod, g, s0, t0, 1, ri, ro, True, crv, nc
            pa = QPolar(g, s0, ro, t0 + BetaEvolvente(g, ro)): pb = QPolar(g, s0, ro, t1 - BetaEvolvente(g, ro))
            JuntarCurva crv, nc, Arco(swMod, c0, g.W, ro, pa, pb)
            FlancoCurvas swMod, g, s0, t1, -1, ri, ro, False, crv, nc
            pa = QPolar(g, s0, ri, t1 - BetaEvolvente(g, ri)): pb = QPolar(g, s0, ri, t0 + BetaEvolvente(g, ri))
            JuntarCurva crv, nc, Arco(swMod, c0, mW, ri, pa, pb)
        End If
        Juntar lst, n, Extrudar(swMod, swMath, crv, c0, g.W, g.U, s1 - s0)
    Next
    If g.EhCubo Then
        If g.R < g.RPe - TOLM Then Juntar lst, n, CilS(swMod, g, s0, s1, g.RPe)
    ElseIf g.R > g.RTopo + TOLM Then
        Juntar lst, n, Diferenca(CilS(swMod, g, s0, s1, g.R + FOLGA), CilS(swMod, g, s0 - FOLGA, s1 + FOLGA, g.RTopo))
    End If
    For n = 0 To UBound(lst)
        If lst(n) Is Nothing Then Exit Function
    Next
    FerramentasDIN5480 = True
End Function

Private Sub JuntarCurva(crv() As SldWorks.Curve, n As Long, c As SldWorks.Curve)
    ReDim Preserve crv(n): Set crv(n) = c: n = n + 1
End Sub

' Flanco do dente centrado em thc (lado +1 / -1), de rLo a rHi: reta radial
' abaixo do círculo de base e evolvente (B-spline) acima. subindo = False
' devolve as curvas de rHi para rLo.
Private Sub FlancoCurvas(swMod As SldWorks.Modeler, g As GeoPonta, ByVal s As Double, ByVal thc As Double, _
                         ByVal lado As Long, ByVal rLo As Double, ByVal rHi As Double, ByVal subindo As Boolean, _
                         crv() As SldWorks.Curve, nc As Long)
    Dim th As Double, temReta As Boolean, pR0() As Double, pR1() As Double, cB As SldWorks.Curve
    th = thc + lado * (g.Psi0 + InvF(Pi() / 6))
    If rLo < g.RBase Then
        temReta = True
        pR0 = QPolar(g, s, rLo, th): pR1 = QPolar(g, s, g.RBase, th)
        rLo = g.RBase
    End If
    Set cB = CurvaEvolvente(swMod, g, s, thc, lado, rLo, rHi, Not subindo)
    If subindo Then
        If temReta Then JuntarCurva crv, nc, Linha(swMod, pR0, pR1)
        JuntarCurva crv, nc, cB
    Else
        JuntarCurva crv, nc, cB
        If temReta Then JuntarCurva crv, nc, Linha(swMod, pR1, pR0)
    End If
End Sub

' Evolvente de rA a rB como B-spline cúbica de N_TRECHOS trechos de Bézier
' (Hermite em u = t², t = ângulo de rolamento). Erro < 0,1 µm por mm de módulo.
Private Function CurvaEvolvente(swMod As SldWorks.Modeler, g As GeoPonta, ByVal s As Double, ByVal thc As Double, _
                                ByVal lado As Long, ByVal rA As Double, ByVal rB As Double, ByVal inverter As Boolean) As SldWorks.Curve
    Const N_TRECHOS As Long = 8
    Dim ua As Double, ub As Double, u0 As Double, u1 As Double, t0 As Double, t1 As Double, h As Double
    Dim px() As Double, py() As Double, np As Long, k As Long, j As Long, b0 As Double
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double, dx0 As Double, dy0 As Double, dx1 As Double, dy1 As Double
    Dim props(1) As Double, knots() As Double, ctrl() As Double, pt() As Double, c As SldWorks.Curve
    Dim vP As Variant, vK As Variant, vC As Variant, pIni() As Double, pFim() As Double

    b0 = g.Psi0 + InvF(Pi() / 6)
    ua = (rA / g.RBase) ^ 2 - 1: If ua < 0 Then ua = 0
    ub = (rB / g.RBase) ^ 2 - 1
    np = 3 * N_TRECHOS + 1
    ReDim px(np - 1): ReDim py(np - 1)
    For k = 0 To N_TRECHOS - 1
        u0 = ua + (ub - ua) * k / N_TRECHOS: u1 = ua + (ub - ua) * (k + 1) / N_TRECHOS
        t0 = Sqr(u0): t1 = Sqr(u1): h = (u1 - u0) / 3
        PontoEvolvente g, thc, lado, b0, t0, x0, y0, dx0, dy0
        PontoEvolvente g, thc, lado, b0, t1, x1, y1, dx1, dy1
        j = 3 * k
        px(j) = x0: py(j) = y0
        px(j + 1) = x0 + h * dx0: py(j + 1) = y0 + h * dy0
        px(j + 2) = x1 - h * dx1: py(j + 2) = y1 - h * dy1
        px(j + 3) = x1: py(j + 3) = y1
    Next
    ReDim ctrl(3 * np - 1)
    For k = 0 To np - 1
        If inverter Then j = np - 1 - k Else j = k
        pt = Q(g, s, px(j), py(j))
        ctrl(3 * k) = pt(0): ctrl(3 * k + 1) = pt(1): ctrl(3 * k + 2) = pt(2)
        If k = 0 Then pIni = pt
        If k = np - 1 Then pFim = pt
    Next
    ReDim knots(np + 3)
    For k = 0 To 3: knots(k) = 0: knots(np + k) = N_TRECHOS: Next
    For k = 1 To N_TRECHOS - 1
        For j = 0 To 2: knots(4 + 3 * (k - 1) + j) = k: Next
    Next
    props(0) = Empacotar(3, 4): props(1) = Empacotar(np, 0)
    vP = props: vK = knots: vC = ctrl
    Set c = swMod.CreateBsplineCurve(vP, vK, vC)
    If c Is Nothing Then Log "evolvente: B-spline nula": Exit Function
    Set CurvaEvolvente = c.CreateTrimmedCurve2(pIni(0), pIni(1), pIni(2), pFim(0), pFim(1), pFim(2))
End Function

' Ponto (x, y no plano U, V) e derivada em u = t² da evolvente com ângulo de rolamento t
Private Sub PontoEvolvente(g As GeoPonta, ByVal thc As Double, ByVal lado As Long, ByVal b0 As Double, ByVal t As Double, _
                           x As Double, y As Double, dx As Double, dy As Double)
    Dim r As Double, ph As Double, dr As Double, dph As Double
    r = g.RBase * Sqr(1 + t * t)
    ph = thc + lado * (b0 - (t - Atn(t)))
    x = r * Cos(ph): y = r * Sin(ph)
    If t < 0.000000001 Then
        dx = g.RBase / 2 * Cos(ph): dy = g.RBase / 2 * Sin(ph)
    Else
        dr = g.RBase * t / Sqr(1 + t * t): dph = -lado * t * t / (1 + t * t)
        dx = (dr * Cos(ph) - r * Sin(ph) * dph) / (2 * t)
        dy = (dr * Sin(ph) + r * Cos(ph) * dph) / (2 * t)
    End If
End Sub

' Dois inteiros de 32 bits num Double (formato do Props do CreateBsplineCurve)
Private Function Empacotar(ByVal a As Long, ByVal b As Long) As Double
    Dim x As DuasLong, y As UmDouble
    x.A1 = a: x.A2 = b
    LSet y = x
    Empacotar = y.D
End Function

' DIN 748: casca entre o Ø do eixo e a ponta. Cilíndrica: anel de d1/2 até
' fora do eixo, de 0 a l1. Cônica: tira o cone (de d1 em s = l1 até
' d1 - l2/10 em s = l3) e o pino (d3, de 0 a l3); as partes que encostam
' passam um pouco do limite para não deixar faces coincidentes.
Private Function FerramentaDIN748(swMod As SldWorks.Modeler, g As GeoPonta) As SldWorks.Body2
    Dim fora As SldWorks.Body2, s1 As Double, sc As Double, rc As Double, re As Double
    s1 = g.L
    Set fora = CilS(swMod, g, -FOLGA, s1, g.R + FOLGA)
    If g.LCone <= 0 Then
        Set FerramentaDIN748 = Diferenca(fora, CilS(swMod, g, -2 * FOLGA, s1 + FOLGA, g.RPonta))
        Exit Function
    End If
    sc = s1 - g.LCone                         ' início do cone (fim do pino)
    rc = g.RPonta - g.LCone / 20              ' raio do cone em sc (conicidade 1:10 no Ø)
    re = g.RPonta + FOLGA / 20                ' raio do cone em s1 + FOLGA
    If g.LPino > 0 Then
        Set fora = Diferenca(fora, ConeS(swMod, g, sc, rc, s1 + FOLGA, re))
        Set FerramentaDIN748 = Diferenca(fora, CilS(swMod, g, -2 * FOLGA, sc + FOLGA, g.RPino))
    Else
        Set FerramentaDIN748 = Diferenca(fora, ConeS(swMod, g, -2 * FOLGA, rc - FOLGA / 10, s1 + FOLGA, re))
    End If
End Function

' Parâmetros do CreateBodyFromCyl: centro da base, eixo, raio, altura
Private Function Arr8(b() As Double, e() As Double, ByVal raio As Double, ByVal h As Double) As Variant
    Dim r() As Double
    ReDim r(7)
    r(0) = b(0): r(1) = b(1): r(2) = b(2): r(3) = e(0): r(4) = e(1): r(5) = e(2): r(6) = raio: r(7) = h
    Arr8 = r
End Function

' Parâmetros do CreateBodyFromCone: centro da base, eixo, raio da base, raio do topo, altura
Private Function Arr9(b() As Double, e() As Double, ByVal r0 As Double, ByVal r1 As Double, ByVal h As Double) As Variant
    Dim r() As Double
    ReDim r(8)
    r(0) = b(0): r(1) = b(1): r(2) = b(2): r(3) = e(0): r(4) = e(1): r(5) = e(2): r(6) = r0: r(7) = r1: r(8) = h
    Arr9 = r
End Function

' Folha plana limitada pelas curvas, extrudada ao longo da normal do plano
' Rasgo de chaveta: folha plana perpendicular a U com o contorno do rasgo
' (s ao longo do eixo, y ao longo de V), extrudada na direção radial. No eixo
' a folha fica fora do cilindro e desce t1; no cubo fica dentro do furo, na
' corda de largura b, e sobe até R + t2.
Private Function FerramentaChaveta(swMod As SldWorks.Modeler, swMath As SldWorks.MathUtility, _
                                   g As GeoPonta) As SldWorks.Body2
    Dim hw As Double, rp As Double, compr As Double, s1 As Double, s2 As Double
    Dim crv() As SldWorks.Curve, mU() As Double, nrm() As Double, raiz() As Double
    Dim a1() As Double, a2() As Double, b1() As Double, b2() As Double, c1() As Double, c2() As Double
    hw = g.BW / 2: mU = VScl(g.U, -1)
    If g.EhCubo Then
        rp = Sqr(g.R * g.R - hw * hw) - FOLGA
        nrm = g.U: compr = g.R + g.T1 - rp
        s1 = -FOLGA
        If g.Passante Then s2 = g.Disp + FOLGA Else s2 = g.L
    Else
        rp = g.R + FOLGA
        nrm = mU: compr = FOLGA + g.T1
        s2 = g.AP + g.L - hw                       ' centro do arco de dentro
        If g.Forma = 2 Then s1 = -FOLGA Else s1 = g.AP + hw
    End If
    a1 = Q(g, s1, rp, -hw): a2 = Q(g, s2, rp, -hw)
    b1 = Q(g, s1, rp, hw): b2 = Q(g, s2, rp, hw)
    c1 = Q(g, s1, rp, 0): c2 = Q(g, s2, rp, 0)
    ' arcos em torno de -U: de -V passando por +W até +V (e o inverso)
    If g.EhCubo Then
        ReDim crv(3)
        Set crv(0) = Linha(swMod, a1, a2)
        Set crv(1) = Linha(swMod, a2, b2)
        Set crv(2) = Linha(swMod, b2, b1)
        Set crv(3) = Linha(swMod, b1, a1)
    ElseIf g.Forma = 2 Then
        ReDim crv(3)
        Set crv(0) = Linha(swMod, a1, a2)
        Set crv(1) = Arco(swMod, c2, mU, hw, a2, b2)
        Set crv(2) = Linha(swMod, b2, b1)
        Set crv(3) = Linha(swMod, b1, a1)
    ElseIf s2 - s1 < TOLM Then
        ReDim crv(1)                               ' L = b: furo redondo
        Set crv(0) = Arco(swMod, c1, mU, hw, a1, b1)
        Set crv(1) = Arco(swMod, c1, mU, hw, b1, a1)
    Else
        ReDim crv(3)
        Set crv(0) = Linha(swMod, a1, a2)
        Set crv(1) = Arco(swMod, c2, mU, hw, a2, b2)
        Set crv(2) = Linha(swMod, b2, b1)
        Set crv(3) = Arco(swMod, c1, mU, hw, b1, a1)
    End If
    raiz = Q(g, (s1 + s2) / 2, rp, 0)
    Set FerramentaChaveta = Extrudar(swMod, swMath, crv, raiz, nrm, g.W, compr)
End Function

Private Function Extrudar(swMod As SldWorks.Modeler, swMath As SldWorks.MathUtility, crv() As SldWorks.Curve, _
                          raiz() As Double, normal() As Double, refDir() As Double, ByVal compr As Double) As SldWorks.Body2
    Dim swSurf As SldWorks.Surface, swSheet As SldWorks.Body2, vCurvas As Variant, i As Long
    For i = 0 To UBound(crv)
        If crv(i) Is Nothing Then Log "extrudar: curva " & i & " nula": Exit Function
    Next
    vCurvas = crv
    Set swSurf = swMod.CreatePlanarSurface2(AV(raiz), AV(normal), AV(refDir))
    If swSurf Is Nothing Then Exit Function
    Set swSheet = swSurf.CreateTrimmedSheet4(vCurvas, True)
    If swSheet Is Nothing Then Log "extrudar: folha nula": Exit Function
    Set Extrudar = swMod.CreateExtrudedBody(swSheet, swMath.CreateVector(AV(normal)), compr)
End Function

Private Function Linha(swMod As SldWorks.Modeler, ByVal a As Variant, ByVal b As Variant) As SldWorks.Curve
    Dim c As SldWorks.Curve
    Set c = swMod.CreateLine(a, AV(Vec(b(0) - a(0), b(1) - a(1), b(2) - a(2))))
    If c Is Nothing Then Exit Function
    Set Linha = c.CreateTrimmedCurve2(a(0), a(1), a(2), b(0), b(1), b(2))
End Function

Private Function Arco(swMod As SldWorks.Modeler, centro() As Double, eixo() As Double, ByVal raio As Double, _
                      a() As Double, b() As Double) As SldWorks.Curve
    Dim c As SldWorks.Curve
    Set c = swMod.CreateArc(AV(centro), AV(eixo), raio, AV(a), AV(b))
    If c Is Nothing Then Exit Function
    Set Arco = c.CreateTrimmedCurve2(a(0), a(1), a(2), b(0), b(1), b(2))
End Function

'==============================================================================
' Rosca (fase 7): rebaixo do eixo / alargamento do furo, cone das cristas
' (cônicas), chanfro ou escareado de entrada, alívio ISO 4755 e a ferramenta
' helicoidal. Tudo coaxial à face; s = distância da ponta ao longo de W.
'==============================================================================
Private Function FerramentasRosca(swMod As SldWorks.Modeler, g As GeoPonta, lst() As SldWorks.Body2) As Boolean
    Dim n As Long, b As SldWorks.Body2, P As Double, conica As Boolean, rFora As Double
    Dim s0 As Double, s1 As Double, sT As Double, rAt As Double, rCh As Double, rampa As Double
    Dim rr As Double, rt As Double, wt As Double, rho() As Double, ax() As Double

    P = g.PR: conica = (g.RCone <> 0)
    rFora = g.R + FOLGA
    If g.RReb > rFora - FOLGA Then rFora = g.RReb + FOLGA
    ReDim lst(0): n = 0

    If Not g.EhCubo Then
        ' rebaixo até o Ø padrão no trecho da rosca
        If g.RReb > 0 Then
            Set b = Diferenca(CilS(swMod, g, -FOLGA, g.RSFim, rFora), CilS(swMod, g, -2 * FOLGA, g.RSFim + FOLGA, g.RReb))
            If b Is Nothing Then Exit Function
            Juntar lst, n, b
        End If
        ' cônica: tira o que fica fora do cone das cristas
        If conica Then
            s1 = g.L + 1.5 * P
            If s1 >= g.Disp - TOLM Then s1 = g.Disp + FOLGA
            Set b = Diferenca(CilS(swMod, g, -FOLGA, s1, rFora), _
                              ConeS(swMod, g, -2 * FOLGA, g.RCrista0 - 2 * FOLGA * g.RCone, s1 + FOLGA, g.RCrista0 + (s1 + FOLGA) * g.RCone))
            If b Is Nothing Then Exit Function
            Juntar lst, n, b
        End If
        ' chanfro de 45° até um pouco abaixo da raiz
        If g.RCham Then
            If conica Then
                rAt = g.RCrista0
            ElseIf g.RReb > 0 Then
                rAt = g.RReb
            Else
                rAt = g.R
            End If
            rCh = g.RRaiz0 - 0.1 * P
            If rCh > 0 And rAt - rCh > TOLM Then
                s0 = -Min2(FOLGA, 0.5 * rCh)
                s1 = rAt - rCh + 0.0001
                Set b = Diferenca(CilS(swMod, g, s0, s1, rFora), ConeS(swMod, g, 1.5 * s0, rCh + 1.5 * s0, s1 + FOLGA, rCh + s1 + FOLGA))
                If b Is Nothing Then Exit Function
                Juntar lst, n, b
            End If
        End If
        ' alívio ISO 4755: transição de 30° de d até dg, fundo dg até g2
        If g.RFim = 0 Then
            s0 = g.L: s1 = g.L + g.RG2: sT = g.L + (g.RG2 - g.RG1)
            If s1 >= g.Disp - TOLM Then s1 = g.Disp + FOLGA
            Set b = Diferenca(CilS(swMod, g, s0, s1, rFora), _
                              ConeS(swMod, g, s0 - FOLGA, g.RCrista0 + FOLGA * Tan(Pi() / 6), sT, g.RDg))
            Set b = Diferenca(b, CilS(swMod, g, s0, s1 + FOLGA, g.RDg))
            If b Is Nothing Then Exit Function
            Juntar lst, n, b
        End If
        ' hélice
        If Not g.RLeve Then
            rr = g.RRaiz0: rt = rr + g.RH + g.RE
            wt = g.RW0 + Tan(g.RAlfa) * (g.RH + g.RE)
            ReDim rho(3): ReDim ax(3)
            rho(0) = rr: ax(0) = -g.RW0
            rho(1) = rr: ax(1) = g.RW0
            rho(2) = rt: ax(2) = wt
            rho(3) = rt: ax(3) = -wt
            If g.RFim = 0 Then
                s1 = g.L + (g.RG2 - g.RG1) + g.RG1 / 2: rampa = 0
            Else
                s1 = g.L + P: rampa = g.RH + g.RE
            End If
            Set b = FerramentaHelice(swMod, g, rho, ax, -P, s1, rampa, g.L)
            If b Is Nothing Then Exit Function
            Juntar lst, n, b
        End If
    Else
        ' alargamento do furo até D1 no trecho da rosca
        If g.RReb > 0 Then
            Set b = CilS(swMod, g, -FOLGA, g.RSFim, g.RReb)
            If b Is Nothing Then Exit Function
            Juntar lst, n, b
        End If
        ' cônica: furo cônico no núcleo (cristas da rosca interna)
        If conica Then
            s1 = g.L + 1.5 * P
            Set b = ConeS(swMod, g, -FOLGA, g.RCrista0 - FOLGA * g.RCone, s1, g.RCrista0 + s1 * g.RCone)
            If b Is Nothing Then Exit Function
            Juntar lst, n, b
        End If
        ' escareado de 90° até Ø 1,05 D na face
        If g.RCham Then
            rCh = 1.05 * g.RRaiz0
            If conica Then
                rAt = g.RCrista0
            ElseIf g.RReb > 0 Then
                rAt = g.RReb
            Else
                rAt = g.R
            End If
            If rCh > rAt + TOLM Then
                Set b = ConeS(swMod, g, -FOLGA, rCh + FOLGA, rCh - 0.9 * rAt, 0.9 * rAt)
                If b Is Nothing Then Exit Function
                Juntar lst, n, b
            End If
        End If
        ' hélice
        If Not g.RLeve Then
            rr = g.RRaiz0: rt = rr - g.RH - g.RE
            wt = g.RW0 + Tan(g.RAlfa) * (g.RH + g.RE)
            ReDim rho(3): ReDim ax(3)
            rho(0) = rt: ax(0) = -wt
            rho(1) = rt: ax(1) = wt
            rho(2) = rr: ax(2) = g.RW0
            rho(3) = rr: ax(3) = -g.RW0
            If g.Passante Then
                s1 = g.Disp + P: rampa = 0
            Else
                s1 = g.L + P: rampa = -(g.RH + g.RE)
            End If
            Set b = FerramentaHelice(swMod, g, rho, ax, -P, s1, rampa, g.L)
            If b Is Nothing Then Exit Function
            Juntar lst, n, b
        End If
    End If
    If n = 0 Then Exit Function
    FerramentasRosca = True
End Function

' Ferramenta helicoidal: o perfil (raio rho(i) e deslocamento axial ax(i) em
' s = 0) percorre a hélice de s0 a s1 (passo g.PR, sentido g.RMao, início em U
' já girado pelo ângulo). O raio de cada vértice é rho + RCone.s, mais a rampa
' (em cosseno) entre sR e s1 para a saída da rosca.
' Cada face lateral é uma B-spline regrada: cúbica ao longo da hélice (arcos
' de Bézier de 45°, alça 4/3.tan(dtheta/4) que segue o círculo) e linear entre
' dois vértices. As tampas são planas. As folhas são costuradas num sólido.
Private Function FerramentaHelice(swMod As SldWorks.Modeler, g As GeoPonta, rho() As Double, ax() As Double, _
                                  ByVal s0 As Double, ByVal s1 As Double, ByVal rampa As Double, _
                                  ByVal sR As Double) As SldWorks.Body2
    Const POR_VOLTA As Long = 8
    Dim nv As Long, nseg As Long, np As Long, dth As Double, kx As Double, q As Double, h As Double
    Dim i As Long, j As Long, c As Long, k As Long, th As Double, s As Double, r As Double, drs As Double
    Dim u As Double, ra As Double, dra As Double, cs As Double, sn As Double
    Dim pt() As Double, dv() As Double, cp() As Double
    Dim folhas() As SldWorks.Body2, swSurf As SldWorks.Surface, crv() As SldWorks.Curve
    Dim props(3) As Double, uk() As Double, vk(3) As Double, ctrl() As Double, uv(3) As Double
    Dim a() As Double, b() As Double, e1() As Double, e2() As Double, nrm() As Double, cen() As Double
    Dim vRes As Variant, vF As Variant, vC As Variant, errCode As Long, swBody As SldWorks.Body2
    Dim vP As Variant, vU As Variant, vV As Variant, vX As Variant, vR As Variant

    nv = UBound(rho) + 1
    nseg = -Int(-((s1 - s0) / g.PR) * POR_VOLTA)
    If nseg < 4 Then nseg = 4
    np = 3 * nseg + 1
    dth = g.RMao * 2 * Pi() * ((s1 - s0) / g.PR) / nseg
    kx = (4 / 3 * Tan(Abs(dth) / 4)) / (Abs(dth) / 3)
    q = (s1 - s0) / (nseg * dth)                 ' ds/dtheta (com sinal)
    h = dth / 3

    ' pontos de controle: cp(vértice, índice, xyz)
    ReDim cp(nv - 1, np - 1, 2)
    ReDim pt(nseg, 2): ReDim dv(nseg, 2)
    For i = 0 To nv - 1
        For j = 0 To nseg
            s = s0 + (s1 - s0) * j / nseg
            th = dth * j
            ra = 0: dra = 0
            If rampa <> 0 And s > sR And s1 > sR Then
                u = (s - sR) / (s1 - sR)
                ra = rampa * (1 - Cos(Pi() * u)) / 2
                dra = rampa * Pi() / 2 * Sin(Pi() * u) / (s1 - sR)
            End If
            r = rho(i) + g.RCone * s + ra
            drs = (g.RCone + dra) * q
            cs = Cos(th): sn = Sin(th)
            For c = 0 To 2
                pt(j, c) = g.Origem(c) + g.W(c) * (s + ax(i)) + g.U(c) * r * cs + g.V(c) * r * sn
                dv(j, c) = g.W(c) * q + g.U(c) * (drs * cs - kx * r * sn) + g.V(c) * (drs * sn + kx * r * cs)
            Next
        Next
        For j = 0 To nseg - 1
            For c = 0 To 2
                cp(i, 3 * j, c) = pt(j, c)
                cp(i, 3 * j + 1, c) = pt(j, c) + h * dv(j, c)
                cp(i, 3 * j + 2, c) = pt(j + 1, c) - h * dv(j + 1, c)
            Next
        Next
        For c = 0 To 2: cp(i, np - 1, c) = pt(nseg, c): Next
    Next

    ' nós ao longo da hélice: 0 0 0 0 1 1 1 ... nseg nseg nseg nseg
    ReDim uk(np + 3)
    For k = 0 To 3: uk(k) = 0: uk(np + k) = nseg: Next
    For j = 1 To nseg - 1
        For k = 0 To 2: uk(4 + 3 * (j - 1) + k) = j: Next
    Next
    vk(0) = 0: vk(1) = 0: vk(2) = 1: vk(3) = 1
    ' formato observado na API: (ordem u, ordem v), (2, nº de pontos em u),
    ' (periodicidade), (dimensão); pontos com u variando mais rápido
    props(0) = Empacotar(4, 2): props(1) = Empacotar(2, np)
    props(2) = Empacotar(0, 0): props(3) = Empacotar(3, 0)
    uv(0) = 0: uv(1) = nseg: uv(2) = 0: uv(3) = 1: vR = uv

    ReDim folhas(nv + 1)
    ReDim ctrl(6 * np - 1)
    For i = 0 To nv - 1
        k = 0
        For c = 0 To 1
            For j = 0 To np - 1
                ctrl(k) = cp((i + c) Mod nv, j, 0): ctrl(k + 1) = cp((i + c) Mod nv, j, 1): ctrl(k + 2) = cp((i + c) Mod nv, j, 2)
                k = k + 3
            Next
        Next
        vP = props: vU = uk: vV = vk: vX = ctrl
        Set swSurf = swMod.CreateBsplineSurface(vP, vU, vV, vX)
        If swSurf Is Nothing Then Log "hélice: superfície " & i & " nula": Exit Function
        Set folhas(i) = swMod.CreateSheetFromSurface(swSurf, vR)
        If folhas(i) Is Nothing Then Log "hélice: folha " & i & " nula": Exit Function
    Next

    ' tampas planas nas duas pontas
    For k = 0 To 1
        j = IIf(k = 0, 0, np - 1)
        ReDim crv(nv - 1)
        cen = Vec(0, 0, 0)
        For i = 0 To nv - 1
            a = Vec(cp(i, j, 0), cp(i, j, 1), cp(i, j, 2))
            b = Vec(cp((i + 1) Mod nv, j, 0), cp((i + 1) Mod nv, j, 1), cp((i + 1) Mod nv, j, 2))
            Set crv(i) = Linha(swMod, a, b)
            If crv(i) Is Nothing Then Log "hélice: aresta da tampa nula": Exit Function
            cen = VAdd(cen, VScl(a, 1 / nv))
        Next
        a = Vec(cp(0, j, 0), cp(0, j, 1), cp(0, j, 2))
        e1 = VSub(Vec(cp(1, j, 0), cp(1, j, 1), cp(1, j, 2)), a)
        e2 = VSub(Vec(cp(nv - 1, j, 0), cp(nv - 1, j, 1), cp(nv - 1, j, 2)), a)
        nrm = VNorm(VCross(e1, e2))
        e1 = VNorm(e1)
        Set swSurf = swMod.CreatePlanarSurface2(AV(cen), AV(nrm), AV(e1))
        If swSurf Is Nothing Then Exit Function
        vC = crv
        Set folhas(nv + k) = swSurf.CreateTrimmedSheet4(vC, True)
        If folhas(nv + k) Is Nothing Then Log "hélice: tampa nula": Exit Function
    Next

    vF = folhas
    vRes = swMod.CreateBodiesFromSheets2(vF, 0, 0.000001, errCode)
    If Not IsArray(vRes) Then Log "hélice: costura falhou (" & errCode & ")": Exit Function
    Set swBody = vRes(0)
    If swBody.GetType <> swSolidBody Then Log "hélice: costura não deu sólido": Exit Function
    Set FerramentaHelice = swBody
End Function

' IDs estáveis para faces e arestas novas (evita referências perdidas em
' cotas e relações de montagem feitas sobre o perfil)
Private Sub AtribuirIds(swData As SldWorks.MacroFeatureData, vRes As Variant)
    Dim i As Long, j As Long, nF As Long, nE As Long
    Dim swBody As SldWorks.Body2, vF As Variant, vE As Variant
    On Error Resume Next
    For i = 0 To UBound(vRes)
        Set swBody = vRes(i)
        vF = Empty: vE = Empty
        swData.GetEntitiesNeedUserId swBody, vF, vE
        If IsArray(vF) Then
            For j = 0 To UBound(vF)
                swData.SetFaceUserId vF(j), nF, 0: nF = nF + 1
            Next
        End If
        If IsArray(vE) Then
            For j = 0 To UBound(vE)
                swData.SetEdgeUserId vE(j), nE, 0: nE = nE + 1
            Next
        End If
    Next
End Sub

'==============================================================================
' Helpers usados pela PropertyManager Page e pela inserção
'==============================================================================
' Calcula o perfil a partir dos objetos escolhidos (face, ponta, plano opcional)
Public Function CalcularDeObjetos(face As Object, ponta As Object, plano As Object, _
                                  p As ParamsPonta, g As GeoPonta) As String
    Dim objs() As Object, tipos() As Long, marcas() As Long, n As Long
    Dim vO As Variant, vT As Variant, vM As Variant
    Dim swFace As SldWorks.Face2, swPonta As SldWorks.Face2, refN() As Double, temRef As Boolean, msg As String

    If face Is Nothing Then CalcularDeObjetos = "Selecione a face cilíndrica do eixo ou do furo.": Exit Function
    If ponta Is Nothing Then CalcularDeObjetos = "Selecione a face plana da ponta.": Exit Function
    If plano Is Nothing Then n = 1 Else n = 2
    ReDim objs(n): ReDim tipos(n): ReDim marcas(n)
    Set objs(0) = face: tipos(0) = swSelFACES: marcas(0) = MARCA_FACE
    Set objs(1) = ponta: tipos(1) = swSelFACES: marcas(1) = MARCA_PONTA
    If n = 2 Then Set objs(2) = plano: tipos(2) = TipoSelecao(plano): marcas(2) = MARCA_PLANO
    vO = objs: vT = tipos: vM = marcas
    msg = AnalisarSelecao(vO, vT, vM, swFace, swPonta, refN, temRef)
    If msg = "" Then msg = CalcularPonta(swFace, swPonta, refN, temRef, p, g)
    CalcularDeObjetos = msg
End Function

Public Function TipoSelecao(obj As Object) As Long
    If TypeOf obj Is SldWorks.Face2 Then TipoSelecao = swSelFACES Else TipoSelecao = swSelDATUMPLANES
End Function

' Seleciona (acrescentando) uma face ou um plano com a marca indicada
Public Sub SelecionarObjeto(swModel As SldWorks.ModelDoc2, obj As Object, ByVal marca As Long)
    Dim sd As SldWorks.SelectData, swEnt As SldWorks.Entity, swF As SldWorks.feature
    If obj Is Nothing Then Exit Sub
    If TypeOf obj Is SldWorks.feature Then
        Set swF = obj
        swF.Select2 True, marca
    Else
        Set sd = swModel.SelectionManager.CreateSelectData
        sd.Mark = marca
        Set swEnt = obj
        swEnt.Select4 True, sd
    End If
End Sub

'==============================================================================
' Utilidades
'==============================================================================
Public Sub Renomear(swFeat As SldWorks.feature, ByVal nome As String)
    Dim k As Long, tentativa As String
    On Error Resume Next
    tentativa = nome
    For k = 2 To 30
        swFeat.Name = tentativa
        If swFeat.Name = tentativa Then Exit Sub
        tentativa = nome & " (" & k & ")"
    Next
End Sub

Public Function Fmt(ByVal x As Double) As String
    Dim s As String
    s = Format$(Round(x, 2), "0.##")
    If Right$(s, 1) = "," Or Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    Fmt = s
End Function

Private Function Arredondar05(ByVal x As Double) As Double
    Arredondar05 = -Int(-x * 2 - 0.000001) / 2       ' para cima, em passos de 0,5
End Function

Private Function Max2(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then Max2 = a Else Max2 = b
End Function

Private Function Min2(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then Min2 = a Else Min2 = b
End Function

Public Function Pi() As Double
    Pi = 4 * Atn(1)
End Function

Private Function AV(a() As Double) As Variant
    AV = a
End Function

Public Function Vec(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Double()
    Dim r(2) As Double
    r(0) = x: r(1) = y: r(2) = z
    Vec = r
End Function

Private Function VAdd(a() As Double, b() As Double) As Double()
    VAdd = Vec(a(0) + b(0), a(1) + b(1), a(2) + b(2))
End Function

Private Function VSub(a() As Double, b() As Double) As Double()
    VSub = Vec(a(0) - b(0), a(1) - b(1), a(2) - b(2))
End Function

Private Function VScl(a() As Double, ByVal k As Double) As Double()
    VScl = Vec(a(0) * k, a(1) * k, a(2) * k)
End Function

Private Function VDot(a() As Double, b() As Double) As Double
    VDot = a(0) * b(0) + a(1) * b(1) + a(2) * b(2)
End Function

Private Function VCross(a() As Double, b() As Double) As Double()
    VCross = Vec(a(1) * b(2) - a(2) * b(1), a(2) * b(0) - a(0) * b(2), a(0) * b(1) - a(1) * b(0))
End Function

Private Function VLen(a() As Double) As Double
    VLen = Sqr(VDot(a, a))
End Function

Private Function VNorm(a() As Double) As Double()
    VNorm = VScl(a, 1 / VLen(a))
End Function
