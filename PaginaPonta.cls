VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PaginaPonta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'*************************Gilmar Barbosa*****Autom Mecatrônica*********
'==============================================================================
' PropertyManager Page da Ponta de eixo
'
' Usada na inserção (Inserir.main) e na edição (swmEditDefinition).
' Requer a referência "SOLIDWORKS <versão> exposed type libraries for add-in use".
'
' O perfil e o tipo de canto são escolhidos em listas, e uma figura cotada
' mostra o perfil escolhido com as medidas. Não há botões de opção: no
' PropertyManager eles formam um grupo só na página inteira (marcar um
' desmarca os dos outros grupos).
'==============================================================================
Option Explicit

Implements PropertyManagerPage2Handler9

' True = esconde os grupos que não valem para o perfil escolhido
Private Const OCULTAR_GRUPOS As Boolean = True
' True = grava cada passo da janela em %TEMP%\PontaEixo_janela.log (diagnóstico de travamento)
Private Const GRAVAR_RASTRO As Boolean = True
' Largura da figura cotada, em unidades de diálogo (0 = não ajusta), posta pelo
' PropertyManagerPageControl na montagem. Normalmente desnecessária: o controle
' toma o tamanho do bitmap carregado antes do Show (ver CriarPagina).
Private Const LARGURA_FIGURA As Long = 0

' IDs dos controles
Private Const ID_GRP_REF As Long = 1
Private Const ID_GRP_PERFIL As Long = 2
Private Const ID_GRP_APLICAR As Long = 3
Private Const ID_GRP_MEDIDA As Long = 4
Private Const ID_GRP_COMPR As Long = 5
Private Const ID_GRP_CANTO As Long = 6
Private Const ID_GRP_CHANFRO As Long = 7
Private Const ID_GRP_RAIO As Long = 8
Private Const ID_SEL_FACE As Long = 10
Private Const ID_SEL_PONTA As Long = 11
Private Const ID_SEL_PLANO As Long = 12
Private Const ID_CBO_PERFIL As Long = 20
Private Const ID_BMP_FIGURA As Long = 25
Private Const ID_LBL_INFO As Long = 26
Private Const ID_CBO_TIPO As Long = 30
Private Const ID_CHK_NORMA As Long = 40
Private Const ID_LBL_S As Long = 42
Private Const ID_NUM_S As Long = 43
Private Const ID_LBL_ARCO As Long = 44
Private Const ID_NUM_ARCO As Long = 45
Private Const ID_CHK_LAUTO As Long = 50
Private Const ID_LBL_L As Long = 51
Private Const ID_NUM_L As Long = 52
Private Const ID_CHK_PASSANTE As Long = 53
Private Const ID_LBL_ANG As Long = 54
Private Const ID_NUM_ANG As Long = 55
Private Const ID_CBO_CANTO As Long = 60
Private Const ID_LBL_RC As Long = 63
Private Const ID_NUM_RC As Long = 64
Private Const ID_LBL_C As Long = 70
Private Const ID_NUM_C As Long = 71
Private Const ID_LBL_ANGC As Long = 72
Private Const ID_NUM_ANGC As Long = 73
Private Const ID_CHK_RAIO_DIN As Long = 80
Private Const ID_CBO_RAIO As Long = 82
Private Const ID_LBL_R As Long = 83
Private Const ID_NUM_R As Long = 84
' fase 2
Private Const ID_GRP_ANEL As Long = 90
Private Const ID_CHK_ANEL_TAB As Long = 91
Private Const ID_LBL_M As Long = 92
Private Const ID_NUM_M As Long = 93
Private Const ID_LBL_PROF As Long = 94
Private Const ID_NUM_PROF As Long = 95
Private Const ID_CHK_DIST As Long = 96
Private Const ID_LBL_DIST As Long = 97
Private Const ID_NUM_DIST As Long = 98
Private Const ID_GRP_ALIVIO As Long = 100
Private Const ID_CBO_FORMA_AL As Long = 101
Private Const ID_CHK_AL_AUTO As Long = 102
Private Const ID_CBO_ALIVIO As Long = 103
Private Const ID_GRP_CENTRO As Long = 110
Private Const ID_CBO_FORMA_CE As Long = 111
Private Const ID_CHK_CE_AUTO As Long = 112
Private Const ID_CBO_CENTRO As Long = 113
Private Const ID_GRP_ISO14 As Long = 120
Private Const ID_CBO_SERIE14 As Long = 121
Private Const ID_CHK_AUTO14 As Long = 122
Private Const ID_CBO_ISO14 As Long = 123
Private Const ID_GRP_DIN5480 As Long = 130
Private Const ID_CHK_AUTO5480 As Long = 131
Private Const ID_CBO_MODULO As Long = 132
Private Const ID_LBL_Z As Long = 133
Private Const ID_NUM_Z As Long = 134
Private Const ID_GRP_DIN748 As Long = 140
Private Const ID_CBO_FORMA_PT As Long = 141
Private Const ID_CHK_AUTO_PT As Long = 142
Private Const ID_CBO_DIN748 As Long = 143
Private Const ID_GRP_ORING As Long = 150
Private Const ID_CBO_POS_OR As Long = 151
Private Const ID_CHK_AUTO_OR As Long = 152
Private Const ID_CBO_ORING As Long = 153
Private Const ID_CHK_DIST_OR As Long = 154
Private Const ID_LBL_DIST_OR As Long = 155
Private Const ID_NUM_DIST_OR As Long = 156
Private Const ID_GRP_GAXETA As Long = 160
Private Const ID_CHK_AUTO_GX As Long = 161
Private Const ID_CBO_SECAO_GX As Long = 162
Private Const ID_CBO_COMP_GX As Long = 163
Private Const ID_LBL_S_GX As Long = 164
Private Const ID_NUM_S_GX As Long = 165
Private Const ID_LBL_L_GX As Long = 166
Private Const ID_NUM_L_GX As Long = 167
Private Const ID_CHK_DIST_GX As Long = 168
Private Const ID_LBL_DIST_GX As Long = 169
Private Const ID_NUM_DIST_GX As Long = 170
Private Const ID_GRP_CHAVETA As Long = 180
Private Const ID_CHK_AUTO_CH As Long = 181
Private Const ID_LBL_B_CH As Long = 182
Private Const ID_NUM_B_CH As Long = 183
Private Const ID_LBL_T_CH As Long = 184
Private Const ID_NUM_T_CH As Long = 185
Private Const ID_CBO_POS_CH As Long = 186
Private Const ID_LBL_DIST_CH As Long = 187
Private Const ID_NUM_DIST_CH As Long = 188
Private Const ID_CHK_L_CH As Long = 189
Private Const ID_LBL_L_CH As Long = 190
Private Const ID_NUM_L_CH As Long = 191
Private Const ID_CHK_PASS_CH As Long = 192
Private Const ID_LBL_ANG_CH As Long = 193
Private Const ID_NUM_ANG_CH As Long = 194
' fase 7: rosca
Private Const ID_GRP_ROSCA As Long = 200
Private Const ID_CBO_SIS_RS As Long = 201
Private Const ID_CHK_AUTO_RS As Long = 202
Private Const ID_CBO_MED_RS As Long = 203
Private Const ID_CHK_L_RS As Long = 204
Private Const ID_LBL_L_RS As Long = 205
Private Const ID_NUM_L_RS As Long = 206
Private Const ID_CHK_PASS_RS As Long = 207
Private Const ID_CBO_FIM_RS As Long = 208
Private Const ID_CBO_MAO_RS As Long = 209
Private Const ID_CBO_REPR_RS As Long = 210
Private Const ID_CHK_CHAN_RS As Long = 211
Private Const ID_LBL_ANG_RS As Long = 212
Private Const ID_NUM_ANG_RS As Long = 213

' Estado
Private swApp As SldWorks.SldWorks
Private swModel As SldWorks.ModelDoc2
Private swPage As SldWorks.PropertyManagerPage2
Private swFeat As SldWorks.feature
Private swData As SldWorks.MacroFeatureData
Private mEdicao As Boolean
Private mP As ParamsPonta
Private mFace As Object
Private mPonta As Object
Private mPlano As Object
Private mOk As Boolean
Private mPronto As Boolean
Private mPreview As Variant
Private mAberta As Boolean
Private mPasta As String          ' pasta da macro (com "\" no fim)
Private mFiguraAtual As String
Private mPerfilVisivel As Long
Private mRaios As Variant         ' valores da lista de raios DIN 250

' Grupos e controles (precisam ficar referenciados enquanto a página existir)
Private grpRef As SldWorks.PropertyManagerPageGroup
Private grpPerfil As SldWorks.PropertyManagerPageGroup
Private grpAplicar As SldWorks.PropertyManagerPageGroup
Private grpMedida As SldWorks.PropertyManagerPageGroup
Private grpCompr As SldWorks.PropertyManagerPageGroup
Private grpCanto As SldWorks.PropertyManagerPageGroup
Private grpChanfro As SldWorks.PropertyManagerPageGroup
Private grpRaio As SldWorks.PropertyManagerPageGroup
Private selFace As SldWorks.PropertyManagerPageSelectionbox
Private selPonta As SldWorks.PropertyManagerPageSelectionbox
Private selPlano As SldWorks.PropertyManagerPageSelectionbox
Private cboPerfil As SldWorks.PropertyManagerPageCombobox
Private bmpFigura As SldWorks.PropertyManagerPageBitmap
Private lblInfo As SldWorks.PropertyManagerPageLabel
Private cboTipo As SldWorks.PropertyManagerPageCombobox
Private chkNorma As SldWorks.PropertyManagerPageCheckbox
Private lblS As SldWorks.PropertyManagerPageLabel
Private numS As SldWorks.PropertyManagerPageNumberbox
Private lblArco As SldWorks.PropertyManagerPageLabel
Private numArco As SldWorks.PropertyManagerPageNumberbox
Private chkLAuto As SldWorks.PropertyManagerPageCheckbox
Private lblL As SldWorks.PropertyManagerPageLabel
Private numL As SldWorks.PropertyManagerPageNumberbox
Private chkPassante As SldWorks.PropertyManagerPageCheckbox
Private lblAng As SldWorks.PropertyManagerPageLabel
Private numAng As SldWorks.PropertyManagerPageNumberbox
Private cboCanto As SldWorks.PropertyManagerPageCombobox
Private lblRC As SldWorks.PropertyManagerPageLabel
Private numRC As SldWorks.PropertyManagerPageNumberbox
Private lblC As SldWorks.PropertyManagerPageLabel
Private numC As SldWorks.PropertyManagerPageNumberbox
Private lblAngC As SldWorks.PropertyManagerPageLabel
Private numAngC As SldWorks.PropertyManagerPageNumberbox
Private chkRaioDin As SldWorks.PropertyManagerPageCheckbox
Private cboRaio As SldWorks.PropertyManagerPageCombobox
Private lblR As SldWorks.PropertyManagerPageLabel
Private numR As SldWorks.PropertyManagerPageNumberbox
Private grpAnel As SldWorks.PropertyManagerPageGroup
Private chkAnelTab As SldWorks.PropertyManagerPageCheckbox
Private lblM As SldWorks.PropertyManagerPageLabel
Private numM As SldWorks.PropertyManagerPageNumberbox
Private lblProf As SldWorks.PropertyManagerPageLabel
Private numProf As SldWorks.PropertyManagerPageNumberbox
Private chkDist As SldWorks.PropertyManagerPageCheckbox
Private lblDist As SldWorks.PropertyManagerPageLabel
Private numDist As SldWorks.PropertyManagerPageNumberbox
Private grpAlivio As SldWorks.PropertyManagerPageGroup
Private cboFormaAl As SldWorks.PropertyManagerPageCombobox
Private chkAlAuto As SldWorks.PropertyManagerPageCheckbox
Private cboAlivio As SldWorks.PropertyManagerPageCombobox
Private grpCentro As SldWorks.PropertyManagerPageGroup
Private cboFormaCe As SldWorks.PropertyManagerPageCombobox
Private chkCeAuto As SldWorks.PropertyManagerPageCheckbox
Private cboCentro As SldWorks.PropertyManagerPageCombobox
Private grpISO14 As SldWorks.PropertyManagerPageGroup
Private cboSerie14 As SldWorks.PropertyManagerPageCombobox
Private chkAuto14 As SldWorks.PropertyManagerPageCheckbox
Private cboISO14 As SldWorks.PropertyManagerPageCombobox
Private grpDIN5480 As SldWorks.PropertyManagerPageGroup
Private chkAuto5480 As SldWorks.PropertyManagerPageCheckbox
Private cboModulo As SldWorks.PropertyManagerPageCombobox
Private lblZ As SldWorks.PropertyManagerPageLabel
Private numZ As SldWorks.PropertyManagerPageNumberbox
Private grpDIN748 As SldWorks.PropertyManagerPageGroup
Private cboFormaPt As SldWorks.PropertyManagerPageCombobox
Private chkAutoPt As SldWorks.PropertyManagerPageCheckbox
Private cboDIN748 As SldWorks.PropertyManagerPageCombobox
Private grpORing As SldWorks.PropertyManagerPageGroup
Private cboPosOR As SldWorks.PropertyManagerPageCombobox
Private chkAutoOR As SldWorks.PropertyManagerPageCheckbox
Private cboORing As SldWorks.PropertyManagerPageCombobox
Private chkDistOR As SldWorks.PropertyManagerPageCheckbox
Private lblDistOR As SldWorks.PropertyManagerPageLabel
Private numDistOR As SldWorks.PropertyManagerPageNumberbox
Private grpGaxeta As SldWorks.PropertyManagerPageGroup
Private chkAutoGx As SldWorks.PropertyManagerPageCheckbox
Private cboSecaoGx As SldWorks.PropertyManagerPageCombobox
Private cboCompGx As SldWorks.PropertyManagerPageCombobox
Private lblSGx As SldWorks.PropertyManagerPageLabel
Private numSGx As SldWorks.PropertyManagerPageNumberbox
Private lblLGx As SldWorks.PropertyManagerPageLabel
Private numLGx As SldWorks.PropertyManagerPageNumberbox
Private chkDistGx As SldWorks.PropertyManagerPageCheckbox
Private lblDistGx As SldWorks.PropertyManagerPageLabel
Private numDistGx As SldWorks.PropertyManagerPageNumberbox
Private grpChaveta As SldWorks.PropertyManagerPageGroup
Private chkAutoCh As SldWorks.PropertyManagerPageCheckbox
Private lblBCh As SldWorks.PropertyManagerPageLabel
Private numBCh As SldWorks.PropertyManagerPageNumberbox
Private lblTCh As SldWorks.PropertyManagerPageLabel
Private numTCh As SldWorks.PropertyManagerPageNumberbox
Private cboPosCh As SldWorks.PropertyManagerPageCombobox
Private lblDistCh As SldWorks.PropertyManagerPageLabel
Private numDistCh As SldWorks.PropertyManagerPageNumberbox
Private chkLCh As SldWorks.PropertyManagerPageCheckbox
Private lblLCh As SldWorks.PropertyManagerPageLabel
Private numLCh As SldWorks.PropertyManagerPageNumberbox
Private chkPassCh As SldWorks.PropertyManagerPageCheckbox
Private lblAngCh As SldWorks.PropertyManagerPageLabel
Private numAngCh As SldWorks.PropertyManagerPageNumberbox
' fase 7: rosca
Private grpRosca As SldWorks.PropertyManagerPageGroup
Private cboSisRs As SldWorks.PropertyManagerPageCombobox
Private chkAutoRs As SldWorks.PropertyManagerPageCheckbox
Private cboMedRs As SldWorks.PropertyManagerPageCombobox
Private chkLRs As SldWorks.PropertyManagerPageCheckbox
Private lblLRs As SldWorks.PropertyManagerPageLabel
Private numLRs As SldWorks.PropertyManagerPageNumberbox
Private chkPassRs As SldWorks.PropertyManagerPageCheckbox
Private cboFimRs As SldWorks.PropertyManagerPageCombobox
Private cboMaoRs As SldWorks.PropertyManagerPageCombobox
Private cboReprRs As SldWorks.PropertyManagerPageCombobox
Private chkChanRs As SldWorks.PropertyManagerPageCheckbox
Private lblAngRs As SldWorks.PropertyManagerPageLabel
Private numAngRs As SldWorks.PropertyManagerPageNumberbox
Private mSisLista As Long         ' sistema de rosca cuja lista está carregada (-1 = nenhum)
Private mAvisoAtual As String     ' aviso de rosca mostrado na caixa de mensagem

'==============================================================================
' Abertura
'==============================================================================
Public Property Get Aberta() As Boolean
    Aberta = mAberta
End Property

Public Sub AbrirInsercao(app As SldWorks.SldWorks, model As SldWorks.ModelDoc2, ByVal caminhoMacro As String)
    Rastro "---- AbrirInsercao " & caminhoMacro
    Dim swSel As SldWorks.SelectionMgr, i As Long
    Set swApp = app
    Set swModel = model
    mEdicao = False
    mPasta = PastaDe(caminhoMacro)
    ParametrosPadrao mP

    ' Aproveita o que já estava selecionado
    Set swSel = swModel.SelectionManager
    For i = 1 To swSel.GetSelectedObjectCount2(-1)
        Classificar swSel.GetSelectedObject6(i, -1), swSel.GetSelectedObjectType3(i, -1), 0
    Next
    swModel.ClearSelection2 True
    Mostrar
End Sub

Public Sub AbrirEdicao(app As SldWorks.SldWorks, model As SldWorks.ModelDoc2, _
                       feat As SldWorks.feature, data As SldWorks.MacroFeatureData)
    Dim vObjs As Variant, vTypes As Variant, vMarks As Variant, vViews As Variant, vXf As Variant
    Dim i As Long, marca As Long
    Set swApp = app
    Set swModel = model
    Set swFeat = feat
    Set swData = data
    mEdicao = True
    mPasta = PastaDe(swData.MacroFileName)
    If mPasta = "" Then mPasta = PastaDe(swApp.GetCurrentMacroPathName)
    LerParametros swData, mP

    swData.GetSelections3 vObjs, vTypes, vMarks, vViews, vXf
    If IsArray(vObjs) Then
        For i = LBound(vObjs) To UBound(vObjs)
            marca = 0
            If IsArray(vMarks) Then marca = vMarks(i)
            If IsObject(vObjs(i)) Then Classificar vObjs(i), vTypes(i), marca
        Next
    End If
    swModel.ClearSelection2 True
    Mostrar
End Sub

Private Function PastaDe(ByVal caminho As String) As String
    If InStr(caminho, "\") > 0 Then PastaDe = Left$(caminho, InStrRev(caminho, "\"))
End Function

' Distribui um objeto entre face cilíndrica, face da ponta e plano de orientação
Private Sub Classificar(ByVal obj As Object, ByVal tipo As Long, ByVal marca As Long)
    Dim f As SldWorks.Face2
    If obj Is Nothing Then Exit Sub
    If tipo = swSelFACES Then
        Set f = obj
        If f.GetSurface.IsCylinder Then
            If mFace Is Nothing Then Set mFace = obj
        ElseIf f.GetSurface.IsPlane Then
            If marca = MARCA_PLANO Then
                If mPlano Is Nothing Then Set mPlano = obj
            ElseIf mPonta Is Nothing Then
                Set mPonta = obj
            ElseIf mPlano Is Nothing Then
                Set mPlano = obj
            End If
        End If
    ElseIf tipo = swSelDATUMPLANES Then
        If mPlano Is Nothing Then Set mPlano = obj
    End If
End Sub

Private Sub Mostrar()
    Log "pmp: criando pagina (edicao=" & mEdicao & ")"
    Rastro "Mostrar: CriarPagina (edicao=" & mEdicao & ")"
    If Not CriarPagina() Then
        mAberta = False
        MsgBox "Não foi possível criar a janela da ponta de eixo.", vbCritical, "Ponta de eixo"
        If mEdicao Then swData.ReleaseSelectionAccess
        Exit Sub
    End If
    Rastro "PreencherControles"
    PreencherControles
    Rastro "pre-selecao"
    ' Pré-seleção com as marcas das caixas: o SolidWorks distribui ao exibir
    swModel.ClearSelection2 True
    SelecionarObjeto swModel, mFace, MARCA_FACE
    SelecionarObjeto swModel, mPonta, MARCA_PONTA
    SelecionarObjeto swModel, mPlano, MARCA_PLANO
    mAberta = True
    mPerfilVisivel = -1
    mAvisoAtual = ""
    Rastro "Show"
    swPage.Show
    Rastro "Show ok"
    ' Primeira atualização só depois de a página estar montada
    mPronto = True
    Atualizar
    Rastro "aberta"
End Sub

' Uma linha por passo, com o arquivo fechado a cada linha: se o SolidWorks
' travar, a última linha mostra onde.
Private Sub Rastro(ByVal txt As String)
    Dim f As Integer
    If Not GRAVAR_RASTRO Then Exit Sub
    On Error Resume Next
    f = FreeFile
    Open Environ$("TEMP") & "\PontaEixo_janela.log" For Append As #f
    Print #f, Format$(Now, "hh:nn:ss") & "  " & txt
    Close #f
End Sub

'==============================================================================
' Montagem da página
'==============================================================================
Private Function CriarPagina() As Boolean
    Dim errs As Long, opc As Long, grpOpc As Long, ctl As Long, k As Long
    Dim grp As SldWorks.PropertyManagerPageGroup   ' atalho local; o grupo fica guardado em grpXxx
    Dim filtros() As Long, itens() As String, v As Variant, r As Variant

    opc = swPropertyManagerOptions_OkayButton + swPropertyManagerOptions_CancelButton
    Rastro "CreatePropertyManagerPage"
    Set swPage = swApp.CreatePropertyManagerPage("Ponta de eixo", opc, Me, errs)
    If swPage Is Nothing Or errs <> swPropertyManagerPage_Okay Then Exit Function
    Rastro "SetTitleBitmap2"
    On Error Resume Next
    If Dir(mPasta & "imagens\PontaArvore_20.bmp") <> "" Then swPage.SetTitleBitmap2 mPasta & "imagens\PontaArvore_20.bmp"
    On Error GoTo 0

    grpOpc = swGroupBoxOptions_Visible + swGroupBoxOptions_Expanded
    ctl = swControlOptions_Visible + swControlOptions_Enabled

    ' --- Perfil (lista + figura cotada) ------------------------------------
    Set grpPerfil = swPage.AddGroupBox(ID_GRP_PERFIL, "Perfil", grpOpc): Set grp = grpPerfil
    Rastro "cboPerfil"
    Set cboPerfil = grp.AddControl(ID_CBO_PERFIL, CInt(swControlType_Combobox), "Perfil", CInt(swControlAlign_Indent), ctl, _
                    "Perfis da ponta, do furo do cubo, canais e furo de centro")
    v = Array("Quadrado DIN 79", "Sextavado", "Dois planos (chave)", "Chanfro", "Raio DIN 250", _
              "Canal p/ anel DIN 471/472", "Alívio DIN 509 (encosto)", "Furo de centro DIN 332", _
              "Estriado reto ISO 14", "Estriado evolvente DIN 5480", "Ponta DIN 748 / cônica 1:10", _
              "Canal de o-ring ISO 3601", "Alojamento de gaxeta ISO 5597", "Rasgo de chaveta DIN 6885", _
              "Rosca (métrica, UNC/UNF, G, NPT, R)")
    ReDim itens(UBound(v)): For k = 0 To UBound(v): itens(k) = v(k): Next
    v = itens: cboPerfil.AddItems v
    cboPerfil.Height = 290
    Rastro "figura"
    Set bmpFigura = grp.AddControl(ID_BMP_FIGURA, CInt(swControlType_Bitmap), "", _
                    CInt(swControlAlign_Indent), ctl, "Medidas do perfil escolhido")
    ' O controle toma o tamanho do primeiro bitmap, e isso só vale antes do Show.
    ' Carregado depois, o bitmap é espremido na largura padrão (de ícone).
    MostrarFigura False
    LarguraFigura
    Set lblInfo = grp.AddControl(ID_LBL_INFO, CInt(swControlType_Label), " ", CInt(swControlAlign_LeftEdge), ctl, "")

    ' --- Referências -------------------------------------------------------
    Rastro "grpRef"
    Set grpRef = swPage.AddGroupBox(ID_GRP_REF, "Referências", grpOpc): Set grp = grpRef
    Set selFace = grp.AddControl(ID_SEL_FACE, CInt(swControlType_Selectionbox), "Face cilíndrica", _
                  CInt(swControlAlign_Indent), ctl, "Face cilíndrica do eixo ou do furo do cubo")
    ReDim filtros(0): filtros(0) = swSelFACES
    v = filtros: selFace.SetSelectionFilters v
    selFace.SingleEntityOnly = True
    selFace.Mark = MARCA_FACE
    selFace.Height = 15

    Set selPonta = grp.AddControl(ID_SEL_PONTA, CInt(swControlType_Selectionbox), "Face da ponta", _
                   CInt(swControlAlign_Indent), ctl, "Face plana da extremidade, perpendicular ao eixo. " & _
                   "O comprimento é medido a partir dela.")
    v = filtros: selPonta.SetSelectionFilters v
    selPonta.SingleEntityOnly = True
    selPonta.Mark = MARCA_PONTA
    selPonta.Height = 15

    Set selPlano = grp.AddControl(ID_SEL_PLANO, CInt(swControlType_Selectionbox), "Plano de orientação", _
                   CInt(swControlAlign_Indent), ctl, "Opcional: plano ou face plana que contenha o eixo. " & _
                   "A primeira face do perfil fica voltada para a normal dele.")
    ReDim filtros(1): filtros(0) = swSelDATUMPLANES: filtros(1) = swSelFACES
    v = filtros: selPlano.SetSelectionFilters v
    selPlano.SingleEntityOnly = True
    selPlano.Mark = MARCA_PLANO
    selPlano.Height = 15

    ' --- Aplicar em --------------------------------------------------------
    Rastro "grpAplicar"
    Set grpAplicar = swPage.AddGroupBox(ID_GRP_APLICAR, "Aplicar em", grpOpc): Set grp = grpAplicar
    Set cboTipo = grp.AddControl(ID_CBO_TIPO, CInt(swControlType_Combobox), "Aplicar em", CInt(swControlAlign_Indent), ctl, _
                  "Detectar: decide pela face (externa = eixo, interna = furo)")
    ReDim itens(2): itens(0) = "Detectar automaticamente": itens(1) = "Eixo (perfil externo)": itens(2) = "Cubo (perfil no furo)"
    v = itens: cboTipo.AddItems v
    cboTipo.Height = 80

    ' --- Medida entre faces (quadrado, sextavado, dois planos) -------------
    Rastro "grpMedida"
    Set grpMedida = swPage.AddGroupBox(ID_GRP_MEDIDA, "Medida entre faces", grpOpc): Set grp = grpMedida
    Set chkNorma = grp.AddControl(ID_CHK_NORMA, CInt(swControlType_Checkbox), "Automática pela norma", _
                   CInt(swControlAlign_Indent), ctl, "Escolhe s pela tabela, a partir do diâmetro. Desmarque para digitar s")
    Set lblS = grp.AddControl(ID_LBL_S, CInt(swControlType_Label), "Entre faces s:", CInt(swControlAlign_Indent), ctl, "")
    Set numS = grp.AddControl(ID_NUM_S, CInt(swControlType_Numberbox), "s", CInt(swControlAlign_Indent), ctl, "Medida entre faces")
    numS.SetRange2 swNumberBox_Length, 0.0005, 0.2, True, 0.001, 0.005, 0.0001
    Set lblArco = grp.AddControl(ID_LBL_ARCO, CInt(swControlType_Label), "Ø dos arcos D (furo; 0 = auto):", _
                  CInt(swControlAlign_Indent), ctl, "")
    Set numArco = grp.AddControl(ID_NUM_ARCO, CInt(swControlType_Numberbox), "D", CInt(swControlAlign_Indent), ctl, _
                  "Dois planos no furo: diâmetro dos arcos. 0 = s / 0,85, arredondado")
    numArco.SetRange2 swNumberBox_Length, 0, 0.3, True, 0.001, 0.005, 0.0001

    ' --- Comprimento e orientação -----------------------------------------
    Rastro "grpCompr"
    Set grpCompr = swPage.AddGroupBox(ID_GRP_COMPR, "Comprimento e orientação", grpOpc): Set grp = grpCompr
    Set chkPassante = grp.AddControl(ID_CHK_PASSANTE, CInt(swControlType_Checkbox), "Passante (furo)", _
                      CInt(swControlAlign_Indent), ctl, "No furo, vai até o fim da face cilíndrica")
    Set chkLAuto = grp.AddControl(ID_CHK_LAUTO, CInt(swControlType_Checkbox), "Comprimento automático (= Ø)", _
                   CInt(swControlAlign_Indent), ctl, "L igual ao diâmetro, limitado ao comprimento da face")
    Set lblL = grp.AddControl(ID_LBL_L, CInt(swControlType_Label), "Comprimento L a partir da ponta:", CInt(swControlAlign_Indent), ctl, "")
    Set numL = grp.AddControl(ID_NUM_L, CInt(swControlType_Numberbox), "L", CInt(swControlAlign_Indent), ctl, "")
    numL.SetRange2 swNumberBox_Length, 0.0005, 2, True, 0.001, 0.005, 0.0001
    Set lblAng = grp.AddControl(ID_LBL_ANG, CInt(swControlType_Label), "Ângulo em torno do eixo:", CInt(swControlAlign_Indent), ctl, "")
    Set numAng = grp.AddControl(ID_NUM_ANG, CInt(swControlType_Numberbox), "Ângulo", CInt(swControlAlign_Indent), ctl, "")
    numAng.SetRange2 swNumberBox_Angle, -2 * Pi(), 2 * Pi(), True, Pi() / 12, Pi() / 4, Pi() / 180

    ' --- Cantos do furo ---------------------------------------------------
    Rastro "grpCanto"
    Set grpCanto = swPage.AddGroupBox(ID_GRP_CANTO, "Cantos do furo", grpOpc): Set grp = grpCanto
    Rastro "cboCanto"
    Set cboCanto = grp.AddControl(ID_CBO_CANTO, CInt(swControlType_Combobox), "Cantos", CInt(swControlAlign_Indent), ctl, _
                   "Padrão: quadrado com cantos no Ø e2 da DIN 79; sextavado com cantos vivos")
    ReDim itens(2): itens(0) = "Padrão": itens(1) = "Raio de canto": itens(2) = "Alívio circular"
    v = itens: cboCanto.AddItems v
    cboCanto.Height = 80
    Set lblRC = grp.AddControl(ID_LBL_RC, CInt(swControlType_Label), "Raio r / Ø do alívio:", CInt(swControlAlign_Indent), ctl, "")
    Set numRC = grp.AddControl(ID_NUM_RC, CInt(swControlType_Numberbox), "r", CInt(swControlAlign_Indent), ctl, "")
    numRC.SetRange2 swNumberBox_Length, 0, 0.1, True, 0.0005, 0.001, 0.0001

    ' --- Chanfro -----------------------------------------------------------
    Rastro "grpChanfro"
    Set grpChanfro = swPage.AddGroupBox(ID_GRP_CHANFRO, "Chanfro", grpOpc): Set grp = grpChanfro
    Set lblC = grp.AddControl(ID_LBL_C, CInt(swControlType_Label), "Comprimento c (ao longo do eixo):", CInt(swControlAlign_Indent), ctl, "")
    Set numC = grp.AddControl(ID_NUM_C, CInt(swControlType_Numberbox), "c", CInt(swControlAlign_Indent), ctl, "")
    numC.SetRange2 swNumberBox_Length, 0.0001, 0.1, True, 0.0005, 0.001, 0.0001
    Set lblAngC = grp.AddControl(ID_LBL_ANGC, CInt(swControlType_Label), "Ângulo com o eixo:", CInt(swControlAlign_Indent), ctl, "")
    Set numAngC = grp.AddControl(ID_NUM_ANGC, CInt(swControlType_Numberbox), "Ângulo", CInt(swControlAlign_Indent), ctl, "")
    numAngC.SetRange2 swNumberBox_Angle, Pi() / 180, 84 * Pi() / 180, True, Pi() / 36, Pi() / 12, Pi() / 180

    ' --- Raio ---------------------------------------------------------------
    Rastro "grpRaio"
    Set grpRaio = swPage.AddGroupBox(ID_GRP_RAIO, "Raio", grpOpc): Set grp = grpRaio
    Set chkRaioDin = grp.AddControl(ID_CHK_RAIO_DIN, CInt(swControlType_Checkbox), "Série DIN 250", _
                     CInt(swControlAlign_Indent), ctl, "Série 1 é a preferencial. Desmarque para digitar o raio")
    Set cboRaio = grp.AddControl(ID_CBO_RAIO, CInt(swControlType_Combobox), "Raio", CInt(swControlAlign_Indent), ctl, "")
    mRaios = DIN250Todos()
    ReDim itens(UBound(mRaios))
    For k = 0 To UBound(mRaios)
        itens(k) = "R " & Fmt(CDbl(mRaios(k)))
        If SerieDIN250(CDbl(mRaios(k))) = 1 Then itens(k) = itens(k) & "   (série 1)" Else itens(k) = itens(k) & "   (série 2)"
    Next
    Rastro "cboRaio"
    v = itens: cboRaio.AddItems v
    cboRaio.Height = 200
    Set lblR = grp.AddControl(ID_LBL_R, CInt(swControlType_Label), "Raio manual:", CInt(swControlAlign_Indent), ctl, "")
    Set numR = grp.AddControl(ID_NUM_R, CInt(swControlType_Numberbox), "r", CInt(swControlAlign_Indent), ctl, "")
    numR.SetRange2 swNumberBox_Length, 0.0001, 0.2, True, 0.0005, 0.001, 0.0001

    ' --- Canal para anel elástico ---------------------------------------------
    Rastro "grpAnel"
    Set grpAnel = swPage.AddGroupBox(ID_GRP_ANEL, "Canal para anel elástico", grpOpc): Set grp = grpAnel
    Set chkAnelTab = grp.AddControl(ID_CHK_ANEL_TAB, CInt(swControlType_Checkbox), "Pela DIN 471 / 472", _
                     CInt(swControlAlign_Indent), ctl, "d2, m e n pela tabela, a partir do diâmetro. Desmarque para digitar m e t")
    Set lblM = grp.AddControl(ID_LBL_M, CInt(swControlType_Label), "Largura m:", CInt(swControlAlign_Indent), ctl, "")
    Set numM = grp.AddControl(ID_NUM_M, CInt(swControlType_Numberbox), "m", CInt(swControlAlign_Indent), ctl, "Largura do canal")
    numM.SetRange2 swNumberBox_Length, 0.0001, 0.05, True, 0.0001, 0.0005, 0.00005
    Set lblProf = grp.AddControl(ID_LBL_PROF, CInt(swControlType_Label), "Profundidade t:", CInt(swControlAlign_Indent), ctl, "")
    Set numProf = grp.AddControl(ID_NUM_PROF, CInt(swControlType_Numberbox), "t", CInt(swControlAlign_Indent), ctl, "Profundidade radial do canal")
    numProf.SetRange2 swNumberBox_Length, 0.00005, 0.05, True, 0.00005, 0.0005, 0.00005
    Set chkDist = grp.AddControl(ID_CHK_DIST, CInt(swControlType_Checkbox), "Distância = n mínimo", _
                  CInt(swControlAlign_Indent), ctl, "Canal na menor distância da ponta permitida pela norma")
    Set lblDist = grp.AddControl(ID_LBL_DIST, CInt(swControlType_Label), "Distância da ponta ao canal:", CInt(swControlAlign_Indent), ctl, "")
    Set numDist = grp.AddControl(ID_NUM_DIST, CInt(swControlType_Numberbox), "a", CInt(swControlAlign_Indent), ctl, "")
    numDist.SetRange2 swNumberBox_Length, 0.0001, 2, True, 0.001, 0.005, 0.0001

    ' --- Alívio DIN 509 -----------------------------------------------------
    Rastro "grpAlivio"
    Set grpAlivio = swPage.AddGroupBox(ID_GRP_ALIVIO, "Alívio de retífica", grpOpc): Set grp = grpAlivio
    Set cboFormaAl = grp.AddControl(ID_CBO_FORMA_AL, CInt(swControlType_Combobox), "Forma", CInt(swControlAlign_Indent), ctl, _
                     "E: só no cilindro. F: entra também t2 na face do encosto (retífica dos dois lados)")
    ReDim itens(1): itens(0) = "Forma E (cilindro)": itens(1) = "Forma F (cilindro e face)"
    v = itens: cboFormaAl.AddItems v
    cboFormaAl.Height = 60
    Set chkAlAuto = grp.AddControl(ID_CHK_AL_AUTO, CInt(swControlType_Checkbox), "Automático pelo Ø", _
                    CInt(swControlAlign_Indent), ctl, "Linha da tabela para solicitação normal. Escolha na lista para outra")
    Set cboAlivio = grp.AddControl(ID_CBO_ALIVIO, CInt(swControlType_Combobox), "r x t1", CInt(swControlAlign_Indent), ctl, _
                    "r x t1, largura f e faixa de diâmetros")
    ReDim itens(NumDIN509() - 1)
    For k = 0 To NumDIN509() - 1
        r = LinhaDIN509(k)
        itens(k) = Fmt(r(0)) & " x " & Fmt(r(1)) & "  f " & Fmt(r(3)) & "  Ø>" & Fmt(r(5)) & _
                   IIf(r(6) > 0, "-" & Fmt(r(6)), "") & IIf(r(7) = 1, "  fadiga", "")
    Next
    v = itens: cboAlivio.AddItems v
    cboAlivio.Height = 200

    ' --- Furo de centro DIN 332 ---------------------------------------------
    Rastro "grpCentro"
    Set grpCentro = swPage.AddGroupBox(ID_GRP_CENTRO, "Furo de centro", grpOpc): Set grp = grpCentro
    Set cboFormaCe = grp.AddControl(ID_CBO_FORMA_CE, CInt(swControlType_Combobox), "Forma", CInt(swControlAlign_Indent), ctl, _
                     "A: cone de 60°. B: com chanfro de proteção de 120°")
    ReDim itens(1): itens(0) = "Forma A (60°)": itens(1) = "Forma B (60° + chanfro 120°)"
    v = itens: cboFormaCe.AddItems v
    cboFormaCe.Height = 60
    Set chkCeAuto = grp.AddControl(ID_CHK_CE_AUTO, CInt(swControlType_Checkbox), "Automático pelo Ø da peça", _
                    CInt(swControlAlign_Indent), ctl, "d pelo apêndice A da norma. Escolha na lista para outro")
    Set cboCentro = grp.AddControl(ID_CBO_CENTRO, CInt(swControlType_Combobox), "d x D", CInt(swControlAlign_Indent), ctl, _
                    "d do piloto x D do cone (forma A). Entre parênteses: evitar")
    ReDim itens(NumDIN332() - 1)
    For k = 0 To NumDIN332() - 1
        r = LinhaDIN332(k)
        itens(k) = IIf(r(5) = 1, "", "(") & Fmt(r(0)) & IIf(r(5) = 1, "", ")") & " x " & Fmt(r(1)) & _
                   IIf(r(3) > 0, "   B: " & Fmt(r(3)), "")
    Next
    v = itens: cboCentro.AddItems v
    cboCentro.Height = 200

    ' --- Estriado reto ISO 14 ----------------------------------------------
    Rastro "grpISO14"
    Set grpISO14 = swPage.AddGroupBox(ID_GRP_ISO14, "Estriado reto ISO 14", grpOpc): Set grp = grpISO14
    Set cboSerie14 = grp.AddControl(ID_CBO_SERIE14, CInt(swControlType_Combobox), "Série", CInt(swControlAlign_Indent), ctl, _
                     "Série usada na escolha automática")
    ReDim itens(1): itens(0) = "Série leve": itens(1) = "Série média"
    v = itens: cboSerie14.AddItems v
    cboSerie14.Height = 60
    Set chkAuto14 = grp.AddControl(ID_CHK_AUTO14, CInt(swControlType_Checkbox), "Automático pelo Ø", _
                    CInt(swControlAlign_Indent), ctl, "Eixo: Ø = D. Furo: Ø = d. Escolha na lista para outra medida")
    Set cboISO14 = grp.AddControl(ID_CBO_ISO14, CInt(swControlType_Combobox), "N x d x D", CInt(swControlAlign_Indent), ctl, _
                   "Estrias x Ø menor x Ø maior, largura B")
    ReDim itens(NumISO14() - 1)
    For k = 0 To NumISO14() - 1
        r = LinhaISO14(k)
        itens(k) = r(1) & " x " & Fmt(r(0)) & " x " & Fmt(r(2)) & "  B " & Fmt(r(3)) & IIf(r(4) = 1, "  (média)", "  (leve)")
    Next
    v = itens: cboISO14.AddItems v
    cboISO14.Height = 200

    ' --- Estriado evolvente DIN 5480 -----------------------------------------
    Rastro "grpDIN5480"
    Set grpDIN5480 = swPage.AddGroupBox(ID_GRP_DIN5480, "Estriado evolvente DIN 5480", grpOpc): Set grp = grpDIN5480
    Set chkAuto5480 = grp.AddControl(ID_CHK_AUTO5480, CInt(swControlType_Checkbox), "Módulo automático", _
                      CInt(swControlAlign_Indent), ctl, "Eixo: d1 = Ø. Furo: d1 = Ø + 2m. Entre os módulos da tabela, o de z mais perto de 18")
    Set cboModulo = grp.AddControl(ID_CBO_MODULO, CInt(swControlType_Combobox), "Módulo", CInt(swControlAlign_Indent), ctl, "Módulo m")
    r = ModulosDIN5480()
    ReDim itens(UBound(r))
    For k = 0 To UBound(r): itens(k) = "m = " & Fmt(CDbl(r(k))): Next
    v = itens: cboModulo.AddItems v
    cboModulo.Height = 200
    Set lblZ = grp.AddControl(ID_LBL_Z, CInt(swControlType_Label), "Dentes z (0 = pela tabela):", CInt(swControlAlign_Indent), ctl, "")
    Set numZ = grp.AddControl(ID_NUM_Z, CInt(swControlType_Numberbox), "z", CInt(swControlAlign_Indent), ctl, _
                "0 = z da tabela (ou pela fórmula, fora dela)")
    numZ.SetRange2 swNumberBox_UnitlessInteger, 0, 200, True, 1, 5, 1

    ' --- Ponta DIN 748 / cônica 1:10 -------------------------------------------
    Rastro "grpDIN748"
    Set grpDIN748 = swPage.AddGroupBox(ID_GRP_DIN748, "Ponta de eixo DIN 748", grpOpc): Set grp = grpDIN748
    Set cboFormaPt = grp.AddControl(ID_CBO_FORMA_PT, CInt(swControlType_Combobox), "Forma", CInt(swControlAlign_Indent), ctl, _
                     "Cilíndrica DIN 748 ou cônica 1:10 (ISO/R 775), série longa ou curta")
    ReDim itens(5)
    itens(0) = "Cilíndrica, longa": itens(1) = "Cilíndrica, curta"
    itens(2) = "Cônica 1:10, longa, com pino roscado": itens(3) = "Cônica 1:10, curta, com pino roscado"
    itens(4) = "Cônica 1:10, longa, sem pino": itens(5) = "Cônica 1:10, curta, sem pino"
    v = itens: cboFormaPt.AddItems v
    cboFormaPt.Height = 120
    Set chkAutoPt = grp.AddControl(ID_CHK_AUTO_PT, CInt(swControlType_Checkbox), "Automático pelo Ø", _
                    CInt(swControlAlign_Indent), ctl, "Cilíndrica: maior d1 menor que o Ø do eixo. Cônica: maior d1 até o Ø. Escolha na lista para outro")
    Set cboDIN748 = grp.AddControl(ID_CBO_DIN748, CInt(swControlType_Combobox), "d1", CInt(swControlAlign_Indent), ctl, _
                    "d1, tolerância e comprimentos l1 (longa / curta)")
    ReDim itens(NumDIN748() - 1)
    For k = 0 To NumDIN748() - 1
        r = LinhaDIN748(k)
        itens(k) = Fmt(r(0)) & " " & ToleranciaDIN748(CLng(r(1))) & "   l1 " & Fmt(r(2)) & IIf(r(3) > 0, " / " & Fmt(r(3)), "")
    Next
    v = itens: cboDIN748.AddItems v
    cboDIN748.Height = 200

    ' --- Canal de o-ring -------------------------------------------------------
    Rastro "grpORing"
    Set grpORing = swPage.AddGroupBox(ID_GRP_ORING, "Canal de o-ring", grpOpc): Set grp = grpORing
    Set cboPosOR = grp.AddControl(ID_CBO_POS_OR, CInt(swControlType_Combobox), "Posição", CInt(swControlAlign_Indent), ctl, _
                   "Radial: no cilindro (eixo = pistão, furo = haste). Axial: na face da ponta")
    ReDim itens(2)
    itens(0) = "Radial (no eixo ou no furo)"
    itens(1) = "Axial na face, pressão interna": itens(2) = "Axial na face, pressão externa"
    v = itens: cboPosOR.AddItems v
    cboPosOR.Height = 80
    Set chkAutoOR = grp.AddControl(ID_CHK_AUTO_OR, CInt(swControlType_Checkbox), "Automático pelo Ø", _
                    CInt(swControlAlign_Indent), ctl, "O-ring da IS 9975 cuja faixa contém o Ø; havendo mais de um, a maior seção. Escolha na lista para outro")
    Set cboORing = grp.AddControl(ID_CBO_ORING, CInt(swControlType_Combobox), "d1 x d2", CInt(swControlAlign_Indent), ctl, _
                   "O-ring d1 x d2 e as faixas de Ø do eixo (furo do cilindro) e do furo (haste)")
    ReDim itens(NumORing() - 1)
    For k = 0 To NumORing() - 1
        r = LinhaORing(k)
        itens(k) = Fmt(r(1)) & " x " & Fmt(r(0)) & "   eixo " & Fmt(r(2)) & "-" & Fmt(r(3)) & ", furo " & Fmt(r(4)) & "-" & Fmt(r(5))
    Next
    v = itens: cboORing.AddItems v
    cboORing.Height = 200
    Set chkDistOR = grp.AddControl(ID_CHK_DIST_OR, CInt(swControlType_Checkbox), "Distância = largura do canal", _
                    CInt(swControlAlign_Indent), ctl, "Canal radial a uma largura b1 da ponta")
    Set lblDistOR = grp.AddControl(ID_LBL_DIST_OR, CInt(swControlType_Label), "Distância da ponta ao canal:", CInt(swControlAlign_Indent), ctl, "")
    Set numDistOR = grp.AddControl(ID_NUM_DIST_OR, CInt(swControlType_Numberbox), "a", CInt(swControlAlign_Indent), ctl, "")
    numDistOR.SetRange2 swNumberBox_Length, 0.0001, 2, True, 0.001, 0.005, 0.0001

    ' --- Alojamento de gaxeta --------------------------------------------------
    Rastro "grpGaxeta"
    Set grpGaxeta = swPage.AddGroupBox(ID_GRP_GAXETA, "Alojamento de gaxeta", grpOpc): Set grp = grpGaxeta
    Set chkAutoGx = grp.AddControl(ID_CHK_AUTO_GX, CInt(swControlType_Checkbox), "Pela ISO 5597 (pistão)", _
                    CInt(swControlAlign_Indent), ctl, "S, d e L pela tabela de pistões (Ø do eixo = furo D). Desmarque para digitar S e L (obrigatório no furo)")
    Set cboSecaoGx = grp.AddControl(ID_CBO_SECAO_GX, CInt(swControlType_Combobox), "Seção S", CInt(swControlAlign_Indent), ctl, _
                     "A norma dá duas seções para a maioria dos diâmetros; a maior serve para pressões e folgas maiores")
    ReDim itens(1): itens(0) = "Seção S menor": itens(1) = "Seção S maior"
    v = itens: cboSecaoGx.AddItems v
    cboSecaoGx.Height = 60
    Set cboCompGx = grp.AddControl(ID_CBO_COMP_GX, CInt(swControlType_Combobox), "Comprimento", CInt(swControlAlign_Indent), ctl, _
                    "Comprimento axial L do alojamento; a escolha depende da gaxeta (consulte o fabricante)")
    ReDim itens(2): itens(0) = "L1 curto": itens(1) = "L2 médio": itens(2) = "L3 longo"
    v = itens: cboCompGx.AddItems v
    cboCompGx.Height = 80
    Set lblSGx = grp.AddControl(ID_LBL_S_GX, CInt(swControlType_Label), "Profundidade radial S:", CInt(swControlAlign_Indent), ctl, "")
    Set numSGx = grp.AddControl(ID_NUM_S_GX, CInt(swControlType_Numberbox), "S", CInt(swControlAlign_Indent), ctl, "Profundidade radial do alojamento")
    numSGx.SetRange2 swNumberBox_Length, 0.0005, 0.05, True, 0.0005, 0.0025, 0.0001
    Set lblLGx = grp.AddControl(ID_LBL_L_GX, CInt(swControlType_Label), "Comprimento L:", CInt(swControlAlign_Indent), ctl, "")
    Set numLGx = grp.AddControl(ID_NUM_L_GX, CInt(swControlType_Numberbox), "L", CInt(swControlAlign_Indent), ctl, "Comprimento axial do alojamento")
    numLGx.SetRange2 swNumberBox_Length, 0.0005, 0.2, True, 0.0005, 0.0025, 0.0001
    Set chkDistGx = grp.AddControl(ID_CHK_DIST_GX, CInt(swControlType_Checkbox), "Distância = comprimento L", _
                    CInt(swControlAlign_Indent), ctl, "Alojamento a um comprimento L da ponta")
    Set lblDistGx = grp.AddControl(ID_LBL_DIST_GX, CInt(swControlType_Label), "Distância da ponta ao alojamento:", CInt(swControlAlign_Indent), ctl, "")
    Set numDistGx = grp.AddControl(ID_NUM_DIST_GX, CInt(swControlType_Numberbox), "a", CInt(swControlAlign_Indent), ctl, "")
    numDistGx.SetRange2 swNumberBox_Length, 0.0001, 2, True, 0.001, 0.005, 0.0001

    ' --- Rasgo de chaveta ------------------------------------------------------
    Rastro "grpChaveta"
    Set grpChaveta = swPage.AddGroupBox(ID_GRP_CHAVETA, "Rasgo de chaveta", grpOpc): Set grp = grpChaveta
    Set chkAutoCh = grp.AddControl(ID_CHK_AUTO_CH, CInt(swControlType_Checkbox), "Pela DIN 6885", _
                    CInt(swControlAlign_Indent), ctl, "b, h, t1 (eixo) e t2 (cubo) pela faixa do Ø. Desmarque para digitar b e t")
    Set lblBCh = grp.AddControl(ID_LBL_B_CH, CInt(swControlType_Label), "Largura b:", CInt(swControlAlign_Indent), ctl, "")
    Set numBCh = grp.AddControl(ID_NUM_B_CH, CInt(swControlType_Numberbox), "b", CInt(swControlAlign_Indent), ctl, "Largura do rasgo")
    numBCh.SetRange2 swNumberBox_Length, 0.0005, 0.2, True, 0.001, 0.005, 0.0001
    Set lblTCh = grp.AddControl(ID_LBL_T_CH, CInt(swControlType_Label), "Profundidade t (t1 no eixo, t2 no furo):", CInt(swControlAlign_Indent), ctl, "")
    Set numTCh = grp.AddControl(ID_NUM_T_CH, CInt(swControlType_Numberbox), "t", CInt(swControlAlign_Indent), ctl, _
                 "Profundidade do rasgo, medida na linha de centro a partir do cilindro")
    numTCh.SetRange2 swNumberBox_Length, 0.0001, 0.1, True, 0.0005, 0.001, 0.0001
    Set cboPosCh = grp.AddControl(ID_CBO_POS_CH, CInt(swControlType_Combobox), "Posição", CInt(swControlAlign_Indent), ctl, _
                   "No eixo. No furo o rasgo sempre sai na face da ponta")
    ReDim itens(2)
    itens(0) = "Fechado, a uma distância da ponta": itens(1) = "Fechado, no meio da face": itens(2) = "Aberto na ponta"
    v = itens: cboPosCh.AddItems v
    cboPosCh.Height = 80
    Set lblDistCh = grp.AddControl(ID_LBL_DIST_CH, CInt(swControlType_Label), "Distância a da ponta ao rasgo:", CInt(swControlAlign_Indent), ctl, "")
    Set numDistCh = grp.AddControl(ID_NUM_DIST_CH, CInt(swControlType_Numberbox), "a", CInt(swControlAlign_Indent), ctl, _
                    "Da face da ponta até o início do rasgo fechado")
    numDistCh.SetRange2 swNumberBox_Length, 0, 2, True, 0.001, 0.005, 0.0001
    Set chkLCh = grp.AddControl(ID_CHK_L_CH, CInt(swControlType_Checkbox), "Comprimento preferido (perto de 1,5 x Ø)", _
                 CInt(swControlAlign_Indent), ctl, "Comprimento da tabela que caiba na face, dentro da faixa da largura b")
    Set lblLCh = grp.AddControl(ID_LBL_L_CH, CInt(swControlType_Label), "Comprimento L:", CInt(swControlAlign_Indent), ctl, "")
    Set numLCh = grp.AddControl(ID_NUM_L_CH, CInt(swControlType_Numberbox), "L", CInt(swControlAlign_Indent), ctl, "")
    numLCh.SetRange2 swNumberBox_Length, 0.0005, 2, True, 0.001, 0.005, 0.0001
    Set chkPassCh = grp.AddControl(ID_CHK_PASS_CH, CInt(swControlType_Checkbox), "Passante (furo)", _
                    CInt(swControlAlign_Indent), ctl, "No furo, vai até o fim da face cilíndrica. Desmarque para usar L")
    Set lblAngCh = grp.AddControl(ID_LBL_ANG_CH, CInt(swControlType_Label), "Ângulo em torno do eixo:", CInt(swControlAlign_Indent), ctl, "")
    Set numAngCh = grp.AddControl(ID_NUM_ANG_CH, CInt(swControlType_Numberbox), "Ângulo", CInt(swControlAlign_Indent), ctl, _
                   "0 = rasgo voltado para a normal do plano de orientação (ou para +Y)")
    numAngCh.SetRange2 swNumberBox_Angle, -2 * Pi(), 2 * Pi(), True, Pi() / 12, Pi() / 4, Pi() / 180

    ' --- Rosca -----------------------------------------------------------------
    Rastro "grpRosca"
    Set grpRosca = swPage.AddGroupBox(ID_GRP_ROSCA, "Rosca", grpOpc): Set grp = grpRosca
    Set cboSisRs = grp.AddControl(ID_CBO_SIS_RS, CInt(swControlType_Combobox), "Sistema", CInt(swControlAlign_Indent), ctl, _
                   "Norma da rosca. Só medidas padronizadas (1ª escolha na métrica)")
    v = Array("Métrica grossa ISO 261", "Métrica fina ISO 261", "UNC (ASME B1.1)", "UNF (ASME B1.1)", _
              "G - gás cilíndrica ISO 228", "NPT cônica (ASME B1.20.1)", "R / Rc cônica ISO 7")
    ReDim itens(UBound(v)): For k = 0 To UBound(v): itens(k) = v(k): Next
    v = itens: cboSisRs.AddItems v
    cboSisRs.Height = 120
    Set chkAutoRs = grp.AddControl(ID_CHK_AUTO_RS, CInt(swControlType_Checkbox), "Medida pelo Ø da face", _
                    CInt(swControlAlign_Indent), ctl, "Escolhe a medida padrão mais próxima: rebaixa o eixo ou alarga o furo quando o Ø não é padrão")
    Set cboMedRs = grp.AddControl(ID_CBO_MED_RS, CInt(swControlType_Combobox), "Medida", CInt(swControlAlign_Indent), ctl, _
                   "Medidas padronizadas do sistema escolhido")
    cboMedRs.Height = 200
    mSisLista = -1
    Set cboFimRs = grp.AddControl(ID_CBO_FIM_RS, CInt(swControlType_Combobox), "Fim da rosca", CInt(swControlAlign_Indent), ctl, _
                   "Eixo: alívio ISO 4755 ou saída de rosca (as cônicas e os furos terminam sempre em saída)")
    v = Array("Alívio ISO 4755", "Saída de rosca"): ReDim itens(1): itens(0) = v(0): itens(1) = v(1)
    v = itens: cboFimRs.AddItems v
    Set cboMaoRs = grp.AddControl(ID_CBO_MAO_RS, CInt(swControlType_Combobox), "Sentido", CInt(swControlAlign_Indent), ctl, "Sentido da hélice")
    v = Array("Rosca direita", "Rosca esquerda (LH)"): ReDim itens(1): itens(0) = v(0): itens(1) = v(1)
    v = itens: cboMaoRs.AddItems v
    Set cboReprRs = grp.AddControl(ID_CBO_REPR_RS, CInt(swControlType_Combobox), "Representação", CInt(swControlAlign_Indent), ctl, _
                    "Leve: só rebaixo, chanfro e alívio, sem a hélice (modelo mais rápido)")
    v = Array("Completa (hélice)", "Leve (sem hélice)"): ReDim itens(1): itens(0) = v(0): itens(1) = v(1)
    v = itens: cboReprRs.AddItems v
    Set chkChanRs = grp.AddControl(ID_CHK_CHAN_RS, CInt(swControlType_Checkbox), "Chanfro de entrada (eixo 45°, furo 90°)", _
                    CInt(swControlAlign_Indent), ctl, "Eixo: chanfro de 45° até o fundo da rosca. Furo: escareado de 90° até 1,05 x D")
    Set chkLRs = grp.AddControl(ID_CHK_L_RS, CInt(swControlType_Checkbox), "Comprimento automático", _
                 CInt(swControlAlign_Indent), ctl, "1,5 x d limitado pela face; nas cônicas, o comprimento da norma")
    Set lblLRs = grp.AddControl(ID_LBL_L_RS, CInt(swControlType_Label), "Comprimento útil da rosca:", CInt(swControlAlign_Indent), ctl, "")
    Set numLRs = grp.AddControl(ID_NUM_L_RS, CInt(swControlType_Numberbox), "L", CInt(swControlAlign_Indent), ctl, "")
    numLRs.SetRange2 swNumberBox_Length, 0.0005, 2, True, 0.001, 0.005, 0.0001
    Set chkPassRs = grp.AddControl(ID_CHK_PASS_RS, CInt(swControlType_Checkbox), "Passante (furo)", _
                    CInt(swControlAlign_Indent), ctl, "Rosca em todo o comprimento do furo")
    Set lblAngRs = grp.AddControl(ID_LBL_ANG_RS, CInt(swControlType_Label), "Início da hélice (ângulo):", CInt(swControlAlign_Indent), ctl, "")
    Set numAngRs = grp.AddControl(ID_NUM_ANG_RS, CInt(swControlType_Numberbox), "Ângulo", CInt(swControlAlign_Indent), ctl, _
                   "Gira o início da rosca em torno do eixo")
    numAngRs.SetRange2 swNumberBox_Angle, -2 * Pi(), 2 * Pi(), True, Pi() / 12, Pi() / 4, Pi() / 180

    Rastro "pagina montada"
    CriarPagina = True
End Function

' Largura do controle da figura (o SolidWorks só ajusta a altura ao bitmap)
Private Sub LarguraFigura()
    Dim c As SldWorks.PropertyManagerPageControl
    If LARGURA_FIGURA <= 0 Then Exit Sub
    On Error Resume Next
    Rastro "LarguraFigura"
    Set c = bmpFigura
    c.Width = LARGURA_FIGURA
    Rastro "LarguraFigura ok " & c.Width
End Sub

'==============================================================================
' Controles <-> parâmetros
'==============================================================================
Private Sub PreencherControles()
    Dim k As Long
    mPronto = False
    cboPerfil.CurrentSelection = mP.Perfil
    cboTipo.CurrentSelection = mP.Tipo
    chkNorma.Checked = Not (mP.Modo = 1 And mP.Perfil <> PERFIL_RAIO)
    If mP.S > 0 Then numS.Value = mP.S * 0.001 Else numS.Value = 0.01
    numArco.Value = mP.DArco * 0.001
    chkPassante.Checked = (mP.Passante <> 0)
    chkLAuto.Checked = (mP.L <= 0)
    If mP.L > 0 Then numL.Value = mP.L * 0.001 Else numL.Value = 0.02
    numAng.Value = mP.Angulo * Pi() / 180
    cboCanto.CurrentSelection = mP.Canto
    numRC.Value = mP.RCanto * 0.001
    numC.Value = mP.C * 0.001
    numAngC.Value = mP.AngC * Pi() / 180
    numR.Value = mP.R * 0.001
    cboRaio.CurrentSelection = IndiceRaio(mP.R)
    chkRaioDin.Checked = Not (mP.Perfil = PERFIL_RAIO And mP.Modo = 1)
    ' fase 2
    chkAnelTab.Checked = Not (mP.Perfil = PERFIL_ANEL And mP.Modo = 1)
    If mP.M > 0 Then numM.Value = mP.M * 0.001 Else numM.Value = 0.0011
    If mP.Prof > 0 Then numProf.Value = mP.Prof * 0.001 Else numProf.Value = 0.0005
    chkDist.Checked = (mP.L <= 0)
    If mP.L > 0 Then numDist.Value = mP.L * 0.001 Else numDist.Value = 0.003
    cboFormaAl.CurrentSelection = IIf(mP.Perfil = PERFIL_ALIVIO And mP.Forma = 1, 1, 0)
    chkAlAuto.Checked = Not (mP.Perfil = PERFIL_ALIVIO And mP.Modo = 1)
    k = IndiceDIN509(mP.Medida, mP.T1): If k < 0 Then k = 4
    cboAlivio.CurrentSelection = k
    cboFormaCe.CurrentSelection = IIf(mP.Perfil = PERFIL_CENTRO And mP.Forma = 1, 1, 0)
    chkCeAuto.Checked = Not (mP.Perfil = PERFIL_CENTRO And mP.Modo = 1)
    k = IndiceDIN332(mP.Medida): If k < 0 Then k = 7
    cboCentro.CurrentSelection = k
    ' fase 3
    cboSerie14.CurrentSelection = IIf(mP.Perfil = PERFIL_ISO14 And mP.Forma = 1, 1, 0)
    chkAuto14.Checked = Not (mP.Perfil = PERFIL_ISO14 And mP.Modo = 1)
    cboISO14.CurrentSelection = IndiceISO14(mP.Medida, mP.Forma)
    chkAuto5480.Checked = Not (mP.Perfil = PERFIL_DIN5480 And mP.Modo = 1)
    cboModulo.CurrentSelection = IndiceModuloLista(IIf(mP.Perfil = PERFIL_DIN5480, mP.Medida, 2))
    numZ.Value = IIf(mP.Perfil = PERFIL_DIN5480, mP.Z, 0)
    ' fase 4
    cboFormaPt.CurrentSelection = IIf(mP.Perfil = PERFIL_DIN748, mP.Forma, 0)
    chkAutoPt.Checked = Not (mP.Perfil = PERFIL_DIN748 And mP.Modo = 1)
    k = IndiceDIN748(mP.Medida): If k < 0 Then k = 12
    cboDIN748.CurrentSelection = k
    ' fase 5
    cboPosOR.CurrentSelection = IIf(mP.Perfil = PERFIL_ORING, mP.Forma, 0)
    chkAutoOR.Checked = Not (mP.Perfil = PERFIL_ORING And mP.Modo = 1)
    k = IndiceORing(mP.Medida, mP.T1): If k < 0 Then k = 40
    cboORing.CurrentSelection = k
    chkDistOR.Checked = (mP.L <= 0)
    If mP.L > 0 Then numDistOR.Value = mP.L * 0.001 Else numDistOR.Value = 0.004
    chkAutoGx.Checked = Not (mP.Perfil = PERFIL_GAXETA And mP.Modo = 1)
    cboSecaoGx.CurrentSelection = IIf(mP.Perfil = PERFIL_GAXETA And mP.Z = 1, 1, 0)
    cboCompGx.CurrentSelection = IIf(mP.Perfil = PERFIL_GAXETA, mP.Forma, 1)
    If mP.Prof > 0 Then numSGx.Value = mP.Prof * 0.001 Else numSGx.Value = 0.005
    If mP.M > 0 Then numLGx.Value = mP.M * 0.001 Else numLGx.Value = 0.008
    chkDistGx.Checked = (mP.L <= 0)
    If mP.L > 0 Then numDistGx.Value = mP.L * 0.001 Else numDistGx.Value = 0.008
    ' fase 6
    chkAutoCh.Checked = Not (mP.Perfil = PERFIL_CHAVETA And mP.Modo = 1)
    If mP.M > 0 Then numBCh.Value = mP.M * 0.001 Else numBCh.Value = 0.008
    If mP.Prof > 0 Then numTCh.Value = mP.Prof * 0.001 Else numTCh.Value = 0.004
    cboPosCh.CurrentSelection = IIf(mP.Perfil = PERFIL_CHAVETA, mP.Forma, 0)
    numDistCh.Value = IIf(mP.Perfil = PERFIL_CHAVETA, mP.C, 5) * 0.001
    chkLCh.Checked = (mP.L <= 0)
    If mP.L > 0 Then numLCh.Value = mP.L * 0.001 Else numLCh.Value = 0.04
    chkPassCh.Checked = (mP.Passante <> 0)
    numAngCh.Value = mP.Angulo * Pi() / 180
    ' fase 7
    k = IIf(mP.Perfil = PERFIL_ROSCA, mP.Forma, 0): If k < 0 Or k > RS_R Then k = 0
    cboSisRs.CurrentSelection = k
    EncherListaRosca k
    chkAutoRs.Checked = Not (mP.Perfil = PERFIL_ROSCA And mP.Modo = 1)
    If mP.Perfil = PERFIL_ROSCA And mP.Z >= 0 And mP.Z < NumRoscas(k) Then cboMedRs.CurrentSelection = mP.Z Else cboMedRs.CurrentSelection = 0
    cboFimRs.CurrentSelection = IIf(mP.Perfil = PERFIL_ROSCA And mP.Canto = 1, 1, 0)
    cboMaoRs.CurrentSelection = IIf(mP.Mao = 1, 1, 0)
    cboReprRs.CurrentSelection = IIf(mP.Repr = 1, 1, 0)
    chkChanRs.Checked = (mP.Chanfro <> 0)
    chkLRs.Checked = (mP.L <= 0)
    If mP.L > 0 Then numLRs.Value = mP.L * 0.001 Else numLRs.Value = 0.02
    chkPassRs.Checked = (mP.Passante <> 0)
    numAngRs.Value = mP.Angulo * Pi() / 180
    mPronto = True
End Sub

' Lista de medidas do sistema de rosca (só recarrega quando o sistema muda)
Private Sub EncherListaRosca(ByVal sis As Long)
    Dim k As Long, n As Long, itens() As String, v As Variant
    If sis = mSisLista Then Exit Sub
    n = NumRoscas(sis)
    If n <= 0 Then Exit Sub
    ReDim itens(n - 1)
    For k = 0 To n - 1: itens(k) = TextoLista(sis, k): Next
    v = itens
    cboMedRs.Clear
    cboMedRs.AddItems v
    cboMedRs.CurrentSelection = 0
    mSisLista = sis
End Sub

Private Function IndiceISO14(ByVal d As Double, ByVal serie As Long) As Long
    Dim k As Long, r As Variant
    IndiceISO14 = 5
    For k = 0 To NumISO14() - 1
        r = LinhaISO14(k)
        If Abs(r(0) - d) < 0.001 And r(4) = serie Then IndiceISO14 = k: Exit Function
    Next
End Function

Private Function IndiceISO14Medidas(ByVal d As Double, ByVal dMaior As Double) As Long
    Dim k As Long, r As Variant
    For k = 0 To NumISO14() - 1
        r = LinhaISO14(k)
        If Abs(r(0) - d) < 0.001 And Abs(r(2) - dMaior) < 0.001 Then IndiceISO14Medidas = k: Exit Function
    Next
End Function

Private Function IndiceModuloLista(ByVal m As Double) As Long
    Dim k As Long, r As Variant
    r = ModulosDIN5480()
    IndiceModuloLista = 3
    For k = 0 To UBound(r)
        If Abs(r(k) - m) < 0.001 Then IndiceModuloLista = k: Exit Function
    Next
End Function

Private Function IndiceRaio(ByVal r As Double) As Long
    Dim k As Long, melhor As Long
    For k = 0 To UBound(mRaios)
        If Abs(mRaios(k) - r) < Abs(mRaios(melhor) - r) Then melhor = k
    Next
    IndiceRaio = melhor
End Function

Private Sub LerControles()
    Dim k As Long, lin As Variant
    If cboPerfil.CurrentSelection >= 0 Then mP.Perfil = cboPerfil.CurrentSelection
    If cboTipo.CurrentSelection >= 0 Then mP.Tipo = cboTipo.CurrentSelection Else mP.Tipo = 0
    If mP.Perfil = PERFIL_RAIO Then
        If chkRaioDin.Checked Then mP.Modo = 0 Else mP.Modo = 1
    ElseIf mP.Perfil = PERFIL_ANEL Then
        If chkAnelTab.Checked Then mP.Modo = 0 Else mP.Modo = 1
    ElseIf mP.Perfil = PERFIL_ALIVIO Then
        If chkAlAuto.Checked Then mP.Modo = 0 Else mP.Modo = 1
    ElseIf mP.Perfil = PERFIL_CENTRO Then
        If chkCeAuto.Checked Then mP.Modo = 0 Else mP.Modo = 1
    ElseIf mP.Perfil = PERFIL_ISO14 Then
        If chkAuto14.Checked Then mP.Modo = 0 Else mP.Modo = 1
    ElseIf mP.Perfil = PERFIL_DIN5480 Then
        If chkAuto5480.Checked Then mP.Modo = 0 Else mP.Modo = 1
    ElseIf mP.Perfil = PERFIL_DIN748 Then
        If chkAutoPt.Checked Then mP.Modo = 0 Else mP.Modo = 1
    ElseIf mP.Perfil = PERFIL_ORING Then
        If chkAutoOR.Checked Then mP.Modo = 0 Else mP.Modo = 1
    ElseIf mP.Perfil = PERFIL_GAXETA Then
        If chkAutoGx.Checked Then mP.Modo = 0 Else mP.Modo = 1
    ElseIf mP.Perfil = PERFIL_CHAVETA Then
        If chkAutoCh.Checked Then mP.Modo = 0 Else mP.Modo = 1
    ElseIf mP.Perfil = PERFIL_ROSCA Then
        If chkAutoRs.Checked Then mP.Modo = 0 Else mP.Modo = 1
    Else
        If chkNorma.Checked Then mP.Modo = 0 Else mP.Modo = 1
    End If
    mP.S = Round(numS.Value * 1000, 4)
    mP.DArco = Round(numArco.Value * 1000, 4)
    If chkPassante.Checked Then mP.Passante = 1 Else mP.Passante = 0
    If chkLAuto.Checked Then mP.L = 0 Else mP.L = Round(numL.Value * 1000, 4)
    mP.Angulo = Round(numAng.Value * 180 / Pi(), 4)
    If cboCanto.CurrentSelection >= 0 Then mP.Canto = cboCanto.CurrentSelection
    mP.RCanto = Round(numRC.Value * 1000, 4)
    mP.C = Round(numC.Value * 1000, 4)
    mP.AngC = Round(numAngC.Value * 180 / Pi(), 4)
    If mP.Perfil = PERFIL_RAIO And mP.Modo = 0 And cboRaio.CurrentSelection >= 0 Then
        mP.R = mRaios(cboRaio.CurrentSelection)
    Else
        mP.R = Round(numR.Value * 1000, 4)
    End If
    ' fase 2
    mP.M = Round(numM.Value * 1000, 4)
    mP.Prof = Round(numProf.Value * 1000, 4)
    Select Case mP.Perfil
        Case PERFIL_ANEL
            If chkDist.Checked Then mP.L = 0 Else mP.L = Round(numDist.Value * 1000, 4)
        Case PERFIL_ALIVIO
            mP.Forma = cboFormaAl.CurrentSelection: If mP.Forma < 0 Then mP.Forma = 0
            k = cboAlivio.CurrentSelection
            If k >= 0 Then lin = LinhaDIN509(k): mP.Medida = lin(0): mP.T1 = lin(1)
        Case PERFIL_CENTRO
            mP.Forma = cboFormaCe.CurrentSelection: If mP.Forma < 0 Then mP.Forma = 0
            k = cboCentro.CurrentSelection
            If k >= 0 Then lin = LinhaDIN332(k): mP.Medida = lin(0)
        Case PERFIL_ISO14
            If mP.Modo = 0 Then
                mP.Forma = cboSerie14.CurrentSelection: If mP.Forma < 0 Then mP.Forma = 0
            Else
                k = cboISO14.CurrentSelection
                If k >= 0 Then lin = LinhaISO14(k): mP.Medida = lin(0): mP.Forma = lin(4)
            End If
        Case PERFIL_DIN5480
            k = cboModulo.CurrentSelection
            If k >= 0 Then lin = ModulosDIN5480(): mP.Medida = lin(k)
            mP.Z = CLng(numZ.Value): If mP.Z < 0 Then mP.Z = 0
        Case PERFIL_DIN748
            mP.Forma = cboFormaPt.CurrentSelection: If mP.Forma < 0 Then mP.Forma = 0
            k = cboDIN748.CurrentSelection
            If k >= 0 Then lin = LinhaDIN748(k): mP.Medida = lin(0)
        Case PERFIL_ORING
            mP.Forma = cboPosOR.CurrentSelection: If mP.Forma < 0 Then mP.Forma = 0
            k = cboORing.CurrentSelection
            If k >= 0 Then lin = LinhaORing(k): mP.Medida = lin(1): mP.T1 = lin(0)
            If chkDistOR.Checked Then mP.L = 0 Else mP.L = Round(numDistOR.Value * 1000, 4)
        Case PERFIL_GAXETA
            mP.Forma = cboCompGx.CurrentSelection: If mP.Forma < 0 Then mP.Forma = 1
            mP.Z = cboSecaoGx.CurrentSelection: If mP.Z < 0 Then mP.Z = 0
            mP.Prof = Round(numSGx.Value * 1000, 4)
            mP.M = Round(numLGx.Value * 1000, 4)
            If chkDistGx.Checked Then mP.L = 0 Else mP.L = Round(numDistGx.Value * 1000, 4)
        Case PERFIL_CHAVETA
            mP.Forma = cboPosCh.CurrentSelection: If mP.Forma < 0 Then mP.Forma = 0
            mP.M = Round(numBCh.Value * 1000, 4)
            mP.Prof = Round(numTCh.Value * 1000, 4)
            mP.C = Round(numDistCh.Value * 1000, 4)
            If chkLCh.Checked Then mP.L = 0 Else mP.L = Round(numLCh.Value * 1000, 4)
            If chkPassCh.Checked Then mP.Passante = 1 Else mP.Passante = 0
            mP.Angulo = Round(numAngCh.Value * 180 / Pi(), 4)
        Case PERFIL_ROSCA
            mP.Forma = cboSisRs.CurrentSelection: If mP.Forma < 0 Then mP.Forma = 0
            EncherListaRosca mP.Forma
            mP.Z = cboMedRs.CurrentSelection: If mP.Z < 0 Then mP.Z = 0
            mP.Canto = cboFimRs.CurrentSelection: If mP.Canto < 0 Then mP.Canto = 0
            mP.Mao = IIf(cboMaoRs.CurrentSelection = 1, 1, 0)
            mP.Repr = IIf(cboReprRs.CurrentSelection = 1, 1, 0)
            If chkChanRs.Checked Then mP.Chanfro = 1 Else mP.Chanfro = 0
            If chkLRs.Checked Then mP.L = 0 Else mP.L = Round(numLRs.Value * 1000, 4)
            If chkPassRs.Checked Then mP.Passante = 1 Else mP.Passante = 0
            mP.Angulo = Round(numAngRs.Value * 180 / Pi(), 4)
    End Select
End Sub

' Aviso de medida ajustada ao padrão, na caixa de mensagem da janela
Private Sub MostrarAviso(ByVal txt As String)
    If txt = mAvisoAtual Then Exit Sub
    On Error Resume Next
    If txt = "" Then
        swPage.SetMessage3 "", swMessageBoxHidden, swMessageBoxMaintainExpandState, ""
    Else
        swPage.SetMessage3 txt, swImportantMessageBox, swMessageBoxExpand, "Medida ajustada ao padrão"
    End If
    mAvisoAtual = txt
End Sub

'==============================================================================
' Atualização (grupos visíveis, figura, designação e pré-visualização)
'==============================================================================
Private Sub Atualizar()
    Dim g As GeoPonta, msg As String, face As Object, ponta As Object, plano As Object
    Dim corpo As SldWorks.Body2, f As SldWorks.Face2, cubo As Boolean, k As Long
    If Not mPronto Then Exit Sub
    On Error GoTo Falha

    Rastro "Atualizar: LerControles"
    LerControles
    EsconderPreview
    MostrarGrupos

    Set face = ObterSelecao(MARCA_FACE)
    Set ponta = ObterSelecao(MARCA_PONTA)
    Set plano = ObterSelecao(MARCA_PLANO)
    cubo = (cboTipo.CurrentSelection = 2)

    If face Is Nothing Then
        lblInfo.Caption = "Selecione a face cilíndrica do eixo ou do furo."
    ElseIf ponta Is Nothing Then
        If mP.Perfil = PERFIL_ALIVIO Then
            lblInfo.Caption = "Selecione a face plana do encosto (ressalto)."
        Else
            lblInfo.Caption = "Selecione a face plana da ponta."
        End If
    Else
        Rastro "Atualizar: CalcularDeObjetos"
        msg = CalcularDeObjetos(face, ponta, plano, mP, g)
        If mP.Perfil = PERFIL_ROSCA And msg = "" Then MostrarAviso g.Aviso Else MostrarAviso ""
        If msg <> "" Then
            lblInfo.Caption = "! " & msg
        Else
            cubo = g.EhCubo
            lblInfo.Caption = g.Designacao
            ' mostra os valores calculados nos campos automáticos
            mPronto = False
            Select Case mP.Perfil
                Case PERFIL_ANEL
                    If chkAnelTab.Checked Then numM.Value = g.MW: numProf.Value = Abs(g.DF - g.R)
                    If chkDist.Checked Then numDist.Value = g.AP
                Case PERFIL_ALIVIO
                    If chkAlAuto.Checked Then
                        k = IndiceDIN509(Round(g.RF * 1000, 3), Round(g.T1 * 1000, 3))
                        If k >= 0 Then cboAlivio.CurrentSelection = k
                    End If
                Case PERFIL_CENTRO
                    If chkCeAuto.Checked Then
                        k = IndiceDIN332(Round(g.DC * 1000, 3))
                        If k >= 0 Then cboCentro.CurrentSelection = k
                    End If
                Case PERFIL_ISO14
                    If chkAuto14.Checked Then cboISO14.CurrentSelection = IndiceISO14Medidas(g.DMin * 1000, g.DMax * 1000)
                    If chkLAuto.Checked And Not g.Passante Then numL.Value = g.L
                Case PERFIL_DIN5480
                    If chkAuto5480.Checked Then cboModulo.CurrentSelection = IndiceModuloLista(Round(g.MD * 1000, 3)): numZ.Value = 0
                    If chkLAuto.Checked And Not g.Passante Then numL.Value = g.L
                Case PERFIL_DIN748
                    If chkAutoPt.Checked Then
                        k = IndiceDIN748(Round(g.RPonta * 2000, 3))
                        If k >= 0 Then cboDIN748.CurrentSelection = k
                    End If
                Case PERFIL_ORING
                    If chkAutoOR.Checked Then
                        k = IndiceORing(Round(g.DMin * 1000, 3), Round(g.DMax * 1000, 3))
                        If k >= 0 Then cboORing.CurrentSelection = k
                    End If
                    If chkDistOR.Checked And g.Forma = 0 Then numDistOR.Value = g.AP
                Case PERFIL_GAXETA
                    If chkAutoGx.Checked Then numSGx.Value = g.DMax: numLGx.Value = g.MW
                    If chkDistGx.Checked Then numDistGx.Value = g.AP
                Case PERFIL_CHAVETA
                    If chkAutoCh.Checked Then numBCh.Value = g.BW: numTCh.Value = g.T1
                    If chkLCh.Checked And Not g.Passante Then numLCh.Value = g.L
                Case PERFIL_ROSCA
                    If chkAutoRs.Checked Then cboMedRs.CurrentSelection = g.RK
                    If chkLRs.Checked And Not g.Passante Then numLRs.Value = g.L
            End Select
            If mP.Perfil <= PERFIL_DOIS_PLANOS Then
                If chkNorma.Checked Then numS.Value = g.S
                If chkLAuto.Checked And Not g.Passante Then numL.Value = g.L
                If g.EhCubo And mP.Perfil = PERFIL_DOIS_PLANOS And mP.DArco <= 0 Then lblArco.Caption = "Ø dos arcos D (auto: " & Fmt(g.E * 1000) & "):"
            End If
            mPronto = True

            Set f = face
            Set corpo = f.GetBody
            Rastro "Atualizar: CorposPrevia " & g.Designacao
            mPreview = CorposPrevia(swApp, g, corpo)
            Rastro "Atualizar: Display3"
            If IsArray(mPreview) Then
                For k = 0 To UBound(mPreview)
                    mPreview(k).Display3 swModel, RGB(255, 170, 0), swTempBodySelectOptionNone
                Next
                swModel.GraphicsRedraw2
            End If
        End If
    End If
    MostrarFigura cubo
    Rastro "Atualizar: fim"
    Exit Sub

Falha:
    Log "pmp: Atualizar ERRO " & Err.Description
    Rastro "Atualizar ERRO " & Err.Description
    lblInfo.Caption = "! " & Err.Description
    mPronto = True
End Sub

' Só os grupos do perfil escolhido ficam visíveis
Private Sub MostrarGrupos()
    Dim pol As Boolean
    If Not OCULTAR_GRUPOS Then Exit Sub
    If mP.Perfil = mPerfilVisivel Then Exit Sub
    Rastro "MostrarGrupos perfil " & mP.Perfil
    On Error Resume Next
    pol = (mP.Perfil <= PERFIL_DOIS_PLANOS)
    grpMedida.Visible = pol
    grpCompr.Visible = pol Or mP.Perfil = PERFIL_ISO14 Or mP.Perfil = PERFIL_DIN5480
    grpCanto.Visible = (mP.Perfil = PERFIL_QUADRADO Or mP.Perfil = PERFIL_SEXTAVADO)
    grpChanfro.Visible = (mP.Perfil = PERFIL_CHANFRO)
    grpRaio.Visible = (mP.Perfil = PERFIL_RAIO)
    grpAnel.Visible = (mP.Perfil = PERFIL_ANEL)
    grpAlivio.Visible = (mP.Perfil = PERFIL_ALIVIO)
    grpCentro.Visible = (mP.Perfil = PERFIL_CENTRO)
    grpISO14.Visible = (mP.Perfil = PERFIL_ISO14)
    grpDIN5480.Visible = (mP.Perfil = PERFIL_DIN5480)
    grpDIN748.Visible = (mP.Perfil = PERFIL_DIN748)
    grpORing.Visible = (mP.Perfil = PERFIL_ORING)
    grpGaxeta.Visible = (mP.Perfil = PERFIL_GAXETA)
    grpChaveta.Visible = (mP.Perfil = PERFIL_CHAVETA)
    grpRosca.Visible = (mP.Perfil = PERFIL_ROSCA)
    mPerfilVisivel = mP.Perfil
End Sub

' Figura cotada: imagens\Fig_<perfil>_<eixo|furo>[_<canto>|_f|_b].bmp
Private Sub MostrarFigura(ByVal cubo As Boolean)
    Dim nome As String, arq As String
    nome = "Fig_" & Choose(mP.Perfil + 1, "quadrado", "sextavado", "doisplanos", "chanfro", "raio", _
                           "anel", "alivio", "centro", "iso14", "din5480", "din748", "oring", "gaxeta", "chaveta", "rosca")
    If mP.Perfil = PERFIL_CENTRO Or mP.Perfil = PERFIL_DIN748 Then cubo = False
    If cubo Then nome = nome & "_furo" Else nome = nome & "_eixo"
    If cubo And mP.Perfil <= PERFIL_SEXTAVADO And mP.Canto > 0 Then nome = nome & Choose(mP.Canto, "_raio", "_alivio")
    ' mP.Forma e não as listas: na montagem da página elas ainda não existem
    If mP.Perfil = PERFIL_ALIVIO And mP.Forma = 1 Then nome = nome & "_f"
    If mP.Perfil = PERFIL_CENTRO And mP.Forma = 1 Then nome = nome & "_b"
    If mP.Perfil = PERFIL_DIN748 And mP.Forma >= 2 Then nome = nome & IIf(mP.Forma >= 4, "_conesp", "_cone")
    If mP.Perfil = PERFIL_ORING And mP.Forma >= 1 Then nome = "Fig_oring_face"
    If mP.Perfil = PERFIL_CHAVETA And Not cubo And mP.Forma = 2 Then nome = "Fig_chaveta_aberto"
    If nome = mFiguraAtual Then Exit Sub
    arq = mPasta & "imagens\" & nome & ".bmp"
    If Dir(arq) = "" Or Dir(mPasta & "imagens\" & nome & "_mask.bmp") = "" Then Exit Sub
    On Error Resume Next
    Rastro "SetBitmapByName " & nome
    bmpFigura.SetBitmapByName arq, mPasta & "imagens\" & nome & "_mask.bmp"
    mFiguraAtual = nome
End Sub

Private Sub EsconderPreview()
    Dim k As Long
    On Error Resume Next
    If IsArray(mPreview) Then
        For k = 0 To UBound(mPreview)
            mPreview(k).Hide swModel
        Next
        swModel.GraphicsRedraw2
    End If
    mPreview = Empty
End Sub

Private Function ObterSelecao(ByVal marca As Long) As Object
    Dim swSel As SldWorks.SelectionMgr
    Set swSel = swModel.SelectionManager
    If swSel.GetSelectedObjectCount2(marca) > 0 Then Set ObterSelecao = swSel.GetSelectedObject6(1, marca)
End Function

'==============================================================================
' Conclusão
'==============================================================================
Private Sub Concluir()
    Dim g As GeoPonta, msg As String
    Dim objs() As Object, marcas() As Long, vistas() As SldWorks.View, n As Long
    Dim vO As Variant, vM As Variant, vV As Variant

    If Not mEdicao Then
        If mOk Then
            If mFace Is Nothing Or mPonta Is Nothing Then
                MsgBox "Selecione a face cilíndrica e a face plana da ponta.", vbExclamation, "Ponta de eixo"
            Else
                InserirFeature swApp, swModel, mFace, mPonta, mPlano, mP
            End If
        End If
        Exit Sub
    End If

    If Not mOk Or mFace Is Nothing Or mPonta Is Nothing Then
        swData.ReleaseSelectionAccess
        Exit Sub
    End If

    msg = CalcularDeObjetos(mFace, mPonta, mPlano, mP, g)
    If mPlano Is Nothing Then n = 1 Else n = 2
    ReDim objs(n): ReDim marcas(n): ReDim vistas(n)
    Set objs(0) = mFace: marcas(0) = MARCA_FACE
    Set objs(1) = mPonta: marcas(1) = MARCA_PONTA
    If n = 2 Then Set objs(2) = mPlano: marcas(2) = MARCA_PLANO
    vO = objs: vM = marcas: vV = vistas
    swData.SetSelections2 vO, vM, vV
    GravarParametros swData, mP
    swFeat.ModifyDefinition swData, swModel, Nothing
    If msg = "" Then Renomear swFeat, g.Designacao
End Sub

'==============================================================================
' Eventos da PropertyManager Page
'==============================================================================
Private Sub PropertyManagerPage2Handler9_AfterActivation()
    Rastro "evento AfterActivation"
End Sub

Private Sub PropertyManagerPage2Handler9_OnClose(ByVal Reason As Long)
    Rastro "evento OnClose " & Reason
    Log "pmp: OnClose " & Reason
    On Error GoTo Falha
    mPronto = False
    EsconderPreview
    If Reason = swPropertyManagerPageClose_Okay Then
        LerControles
        Set mFace = ObterSelecao(MARCA_FACE)
        Set mPonta = ObterSelecao(MARCA_PONTA)
        Set mPlano = ObterSelecao(MARCA_PLANO)
        mOk = True
    Else
        mOk = False
    End If
    Exit Sub
Falha:
    Log "pmp: OnClose ERRO " & Err.Description
End Sub

Private Sub PropertyManagerPage2Handler9_AfterClose()
    Rastro "evento AfterClose"
    On Error GoTo Falha
    Concluir
    mAberta = False
    Exit Sub
Falha:
    mAberta = False
    MsgBox "Ponta de eixo: " & Err.Description, vbExclamation, "Ponta de eixo"
End Sub

Private Function PropertyManagerPage2Handler9_OnSubmitSelection(ByVal Id As Long, ByVal Selection As Object, _
                                                               ByVal SelType As Long, ItemText As String) As Boolean
    Dim f As SldWorks.Face2
    On Error GoTo Nao
    Select Case Id
        Case ID_SEL_FACE
            If SelType = swSelFACES Then
                Set f = Selection
                PropertyManagerPage2Handler9_OnSubmitSelection = f.GetSurface.IsCylinder
            End If
        Case ID_SEL_PONTA
            If SelType = swSelFACES Then
                Set f = Selection
                PropertyManagerPage2Handler9_OnSubmitSelection = f.GetSurface.IsPlane
            End If
        Case ID_SEL_PLANO
            If SelType = swSelDATUMPLANES Then
                PropertyManagerPage2Handler9_OnSubmitSelection = True
            ElseIf SelType = swSelFACES Then
                Set f = Selection
                PropertyManagerPage2Handler9_OnSubmitSelection = f.GetSurface.IsPlane
            End If
        Case Else
            PropertyManagerPage2Handler9_OnSubmitSelection = True
    End Select
    Exit Function
Nao:
    PropertyManagerPage2Handler9_OnSubmitSelection = False
End Function

Private Sub PropertyManagerPage2Handler9_OnSelectionboxListChanged(ByVal Id As Long, ByVal Count As Long)
    Rastro "evento OnSelectionboxListChanged " & Id
    Atualizar
End Sub

Private Sub PropertyManagerPage2Handler9_OnOptionCheck(ByVal Id As Long)
    Rastro "evento OnOptionCheck " & Id
    Atualizar
End Sub

Private Sub PropertyManagerPage2Handler9_OnCheckboxCheck(ByVal Id As Long, ByVal Checked As Boolean)
    Rastro "evento OnCheckboxCheck " & Id
    Atualizar
End Sub

Private Sub PropertyManagerPage2Handler9_OnNumberboxChanged(ByVal Id As Long, ByVal Value As Double)
    Rastro "evento OnNumberboxChanged " & Id
    ' digitar um valor num campo automático passa para manual
    If mPronto Then
        mPronto = False
        Select Case Id
            Case ID_NUM_S: chkNorma.Checked = False
            Case ID_NUM_L: chkLAuto.Checked = False
            Case ID_NUM_R: chkRaioDin.Checked = False
            Case ID_NUM_M, ID_NUM_PROF: chkAnelTab.Checked = False
            Case ID_NUM_DIST: chkDist.Checked = False
            Case ID_NUM_Z: chkAuto5480.Checked = False
            Case ID_NUM_DIST_OR: chkDistOR.Checked = False
            Case ID_NUM_S_GX, ID_NUM_L_GX: chkAutoGx.Checked = False
            Case ID_NUM_DIST_GX: chkDistGx.Checked = False
            Case ID_NUM_B_CH, ID_NUM_T_CH: chkAutoCh.Checked = False
            Case ID_NUM_L_CH: chkLCh.Checked = False
            Case ID_NUM_L_RS: chkLRs.Checked = False
        End Select
        mPronto = True
    End If
    Atualizar
End Sub

Private Sub PropertyManagerPage2Handler9_OnComboboxSelectionChanged(ByVal Id As Long, ByVal Item As Long)
    Rastro "evento OnComboboxSelectionChanged " & Id
    If Id = ID_CBO_RAIO And mPronto Then
        mPronto = False
        chkRaioDin.Checked = True
        mPronto = True
    End If
    ' trocar o sistema de rosca volta à medida automática; escolher a medida passa a manual
    If Id = ID_CBO_SIS_RS And mPronto Then
        mPronto = False: chkAutoRs.Checked = True: mPronto = True
    ElseIf Id = ID_CBO_MED_RS And mPronto Then
        mPronto = False: chkAutoRs.Checked = False: mPronto = True
    End If
    ' escolher uma linha da tabela passa para a escolha manual
    If (Id = ID_CBO_ALIVIO Or Id = ID_CBO_CENTRO Or Id = ID_CBO_ISO14 Or Id = ID_CBO_MODULO Or Id = ID_CBO_DIN748 _
        Or Id = ID_CBO_ORING) And mPronto Then
        mPronto = False
        Select Case Id
            Case ID_CBO_ALIVIO: chkAlAuto.Checked = False
            Case ID_CBO_CENTRO: chkCeAuto.Checked = False
            Case ID_CBO_ISO14: chkAuto14.Checked = False
            Case ID_CBO_MODULO: chkAuto5480.Checked = False
            Case ID_CBO_DIN748: chkAutoPt.Checked = False
            Case ID_CBO_ORING: chkAutoOR.Checked = False
        End Select
        mPronto = True
    End If
    Atualizar
End Sub

Private Sub PropertyManagerPage2Handler9_OnButtonPress(ByVal Id As Long)
    Rastro "evento OnButtonPress " & Id
End Sub

' --- Eventos não usados (exigidos pela interface) ---------------------------
Private Function PropertyManagerPage2Handler9_OnActiveXControlCreated(ByVal Id As Long, ByVal Status As Boolean) As Long
    PropertyManagerPage2Handler9_OnActiveXControlCreated = 0
End Function
Private Sub PropertyManagerPage2Handler9_OnComboboxEditChanged(ByVal Id As Long, ByVal Text As String)
    Rastro "evento OnComboboxEditChanged " & Id
End Sub
Private Sub PropertyManagerPage2Handler9_OnGainedFocus(ByVal Id As Long)
    Rastro "evento OnGainedFocus " & Id
End Sub
Private Sub PropertyManagerPage2Handler9_OnGroupCheck(ByVal Id As Long, ByVal Checked As Boolean)
    Rastro "evento OnGroupCheck " & Id
End Sub
Private Sub PropertyManagerPage2Handler9_OnGroupExpand(ByVal Id As Long, ByVal Expanded As Boolean)
    Rastro "evento OnGroupExpand " & Id
End Sub
' Botão "?" da janela: abre a ajuda na seção do perfil escolhido
Private Function PropertyManagerPage2Handler9_OnHelp() As Boolean
    Rastro "evento OnHelp"
    AbrirAjuda
    PropertyManagerPage2Handler9_OnHelp = True
End Function

' Abre Ajuda.html (na pasta da macro) no navegador padrão, já na seção do
' perfil. Abrir o arquivo pelo Windows descarta a âncora "#seção", então o
' endereço completo vai num HTML temporário que redireciona para ele.
Private Sub AbrirAjuda()
    Dim arq As String, url As String, tmp As String, ancora As String, k As Long, f As Integer
    On Error GoTo Falha
    arq = mPasta & "Ajuda.html"
    If Dir(arq) = "" Then
        MsgBox "Arquivo de ajuda não encontrado:" & vbCrLf & arq, vbExclamation, "Ponta de eixo"
        Exit Sub
    End If
    k = cboPerfil.CurrentSelection
    If k < 0 Then k = mP.Perfil
    If k >= 0 And k <= PERFIL_ROSCA Then
        ancora = Choose(k + 1, "quadrado", "sextavado", "doisplanos", "chanfro", "raio", "anel", "alivio", _
                        "centro", "iso14", "din5480", "din748", "oring", "gaxeta", "chaveta", "rosca")
    Else
        ancora = "uso"
    End If
    url = "file:///" & Replace(Replace(Replace(arq, "%", "%25"), "\", "/"), " ", "%20") & "#" & ancora
    tmp = Environ$("TEMP") & "\PontaEixo_ajuda.html"
    f = FreeFile
    Open tmp For Output As #f
    Print #f, "<!DOCTYPE html><html><head><meta charset=""windows-1252"">"
    Print #f, "<meta http-equiv=""refresh"" content=""0; url=" & url & """>"
    Print #f, "<script>location.replace(""" & url & """);</script></head>"
    Print #f, "<body><a href=""" & url & """>Abrir a ajuda da Ponta de eixo</a></body></html>"
    Close #f
    CreateObject("Shell.Application").ShellExecute tmp
    Exit Sub
Falha:
    Log "pmp: AbrirAjuda ERRO " & Err.Description
    MsgBox "Não foi possível abrir a ajuda: " & Err.Description, vbExclamation, "Ponta de eixo"
End Sub
Private Function PropertyManagerPage2Handler9_OnKeystroke(ByVal Wparam As Long, ByVal Message As Long, _
                                                         ByVal Lparam As Long, ByVal Id As Long) As Boolean
    PropertyManagerPage2Handler9_OnKeystroke = False
End Function
Private Sub PropertyManagerPage2Handler9_OnListboxRMBUp(ByVal Id As Long, ByVal PosX As Long, ByVal PosY As Long)
    Rastro "evento OnListboxRMBUp " & Id
End Sub
Private Sub PropertyManagerPage2Handler9_OnListboxSelectionChanged(ByVal Id As Long, ByVal Item As Long)
    Rastro "evento OnListboxSelectionChanged " & Id
End Sub
Private Sub PropertyManagerPage2Handler9_OnLostFocus(ByVal Id As Long)
    Rastro "evento OnLostFocus " & Id
End Sub
Private Function PropertyManagerPage2Handler9_OnNextPage() As Boolean
    PropertyManagerPage2Handler9_OnNextPage = True
End Function
Private Sub PropertyManagerPage2Handler9_OnNumberBoxTrackingCompleted(ByVal Id As Long, ByVal Value As Double)
    Rastro "evento OnNumberBoxTrackingCompleted " & Id
End Sub
Private Sub PropertyManagerPage2Handler9_OnPopupMenuItem(ByVal Id As Long)
    Rastro "evento OnPopupMenuItem " & Id
End Sub
Private Sub PropertyManagerPage2Handler9_OnPopupMenuItemUpdate(ByVal Id As Long, retval As Long)
End Sub
Private Function PropertyManagerPage2Handler9_OnPreview() As Boolean
    PropertyManagerPage2Handler9_OnPreview = True
End Function
Private Function PropertyManagerPage2Handler9_OnPreviousPage() As Boolean
    PropertyManagerPage2Handler9_OnPreviousPage = True
End Function
Private Sub PropertyManagerPage2Handler9_OnRedo()
    Rastro "evento OnRedo"
End Sub
Private Sub PropertyManagerPage2Handler9_OnSelectionboxCalloutCreated(ByVal Id As Long)
    Rastro "evento OnSelectionboxCalloutCreated " & Id
End Sub
Private Sub PropertyManagerPage2Handler9_OnSelectionboxCalloutDestroyed(ByVal Id As Long)
    Rastro "evento OnSelectionboxCalloutDestroyed " & Id
End Sub
Private Sub PropertyManagerPage2Handler9_OnSelectionboxFocusChanged(ByVal Id As Long)
    Rastro "evento OnSelectionboxFocusChanged " & Id
End Sub
Private Sub PropertyManagerPage2Handler9_OnSliderPositionChanged(ByVal Id As Long, ByVal Value As Double)
    Rastro "evento OnSliderPositionChanged " & Id
End Sub
Private Sub PropertyManagerPage2Handler9_OnSliderTrackingCompleted(ByVal Id As Long, ByVal Value As Double)
    Rastro "evento OnSliderTrackingCompleted " & Id
End Sub
Private Function PropertyManagerPage2Handler9_OnTabClicked(ByVal Id As Long) As Boolean
    PropertyManagerPage2Handler9_OnTabClicked = True
End Function
Private Sub PropertyManagerPage2Handler9_OnTextboxChanged(ByVal Id As Long, ByVal Text As String)
    Rastro "evento OnTextboxChanged " & Id
End Sub
Private Sub PropertyManagerPage2Handler9_OnUndo()
    Rastro "evento OnUndo"
End Sub
Private Sub PropertyManagerPage2Handler9_OnWhatsNew()
End Sub
Private Function PropertyManagerPage2Handler9_OnWindowFromHandleControlCreated(ByVal Id As Long, _
                                                                              ByVal Status As Boolean) As Long
    PropertyManagerPage2Handler9_OnWindowFromHandleControlCreated = 0
End Function
