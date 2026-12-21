Attribute VB_Name = "Roscas"
'*************************Gilmar Barbosa*****Autom Mecatrônica*********
'==============================================================================
' Roscas (fase 7): tabelas das normas, escolha da medida padrão e designação.
' Valores em mm (as tabelas em polegada são convertidas com 1" = 25,4 mm).
'
' A macro só remove material e nunca cria rosca fora de padrão:
'   - eixo: maior medida padrão cujo d cabe no Ø (dentro da tolerância 6g do
'     diâmetro externo conta como a própria medida); Ø maior que d é rebaixado
'     até d no trecho da rosca;
'   - furo: menor medida padrão cujo D1 (furo da rosca) é >= Ø (dentro da
'     tolerância 6H do D1 conta como a própria medida); furo menor é alargado
'     até D1 no trecho da rosca.
' A escolha automática usa só a 1ª escolha da ISO 261 (métrica); as outras
' medidas padrão podem ser escolhidas na lista.
'==============================================================================
Option Explicit

Public Const RS_MGROSSA As Long = 0
Public Const RS_MFINA As Long = 1
Public Const RS_UNC As Long = 2
Public Const RS_UNF As Long = 3
Public Const RS_G As Long = 4
Public Const RS_NPT As Long = 5
Public Const RS_R As Long = 6

Private Const POL As Double = 25.4
Private Const TOLR As Double = 0.001          ' mm, nas comparações de diâmetro

' Linhas montadas na primeira chamada (uma coleção por sistema)
Private mNomes(6) As Variant
Private mDados(6) As Variant
Private mMontado As Boolean

'------------------------------------------------------------------------------
' ISO 261:1998 - Rosca métrica ISO de uso geral, plano geral (tabela 2)
'
' Fonte: IS 4218 (Part 2):2001, idêntica à ISO 261:1998
'   https://law.resource.org/pub/in/bis/S01/is.4218.2.2001.pdf
'
'   d  escolha (1, 2 ou 3)  passo grosso (0 = não há)  passos finos...
'   Passos entre parênteses na norma ("a evitar") e os casos especiais das
'   notas a e b (M14x1,25 para velas e M35x1,5 para porcas de travamento de
'   rolamentos) ficaram de fora.
'------------------------------------------------------------------------------
Private Function DadosISO261() As String
    DadosISO261 = _
        "1 1 .25 .2;1.1 2 .25 .2;1.2 1 .25 .2;1.4 2 .3 .2;1.6 1 .35 .2;1.8 2 .35 .2;2 1 .4 .25;2.2 2 .45 .25;" & _
        "2.5 1 .45 .35;3 1 .5 .35;3.5 2 .6 .35;4 1 .7 .5;4.5 2 .75 .5;5 1 .8 .5;5.5 3 0 .5;6 1 1 .75;7 2 1 .75;" & _
        "8 1 1.25 1 .75;9 3 0 1 .75;10 1 1.5 1.25 1 .75;11 3 0 1 .75;12 1 1.75 1.5 1.25 1;14 2 2 1.5 1;" & _
        "15 3 0 1.5 1;16 1 2 1.5 1;17 3 0 1.5 1;18 2 2.5 2 1.5 1;20 1 2.5 2 1.5 1;22 2 2.5 2 1.5 1;" & _
        "24 1 3 2 1.5 1;25 3 0 2 1.5 1;26 3 0 1.5;27 2 3 2 1.5 1;28 3 0 2 1.5 1;30 1 3.5 2 1.5 1;32 3 0 2 1.5;" & _
        "33 2 3.5 2 1.5;36 1 4 3 2 1.5;38 3 0 1.5;39 2 4 3 2 1.5;40 3 0 3 2 1.5;42 1 4.5 4 3 2 1.5;" & _
        "45 2 4.5 4 3 2 1.5;48 1 5 4 3 2 1.5;50 3 0 3 2 1.5;52 2 5 4 3 2 1.5;55 3 0 4 3 2 1.5;56 1 5.5 4 3 2 1.5;" & _
        "58 3 0 4 3 2 1.5;60 2 5.5 4 3 2 1.5;62 3 0 4 3 2 1.5;64 1 6 4 3 2 1.5;65 3 0 4 3 2 1.5;68 2 6 4 3 2 1.5;" & _
        "70 3 0 6 4 3 2 1.5;72 1 0 6 4 3 2 1.5;75 3 0 4 3 2 1.5;76 2 0 6 4 3 2 1.5;78 3 0 2;80 1 0 6 4 3 2 1.5;" & _
        "82 3 0 2;85 2 0 6 4 3 2;90 1 0 6 4 3 2;95 2 0 6 4 3 2;100 1 0 6 4 3 2;105 2 0 6 4 3 2;110 1 0 6 4 3 2;" & _
        "115 2 0 6 4 3 2;120 2 0 6 4 3 2;125 1 0 8 6 4 3 2;130 2 0 8 6 4 3 2;135 3 0 6 4 3 2;140 1 0 8 6 4 3 2;" & _
        "145 3 0 6 4 3 2;150 2 0 8 6 4 3 2;155 3 0 6 4 3;160 1 0 8 6 4 3;165 3 0 6 4 3;170 2 0 8 6 4 3;" & _
        "175 3 0 6 4 3;180 1 0 8 6 4 3;185 3 0 6 4 3;190 2 0 8 6 4 3;195 3 0 6 4 3;200 1 0 8 6 4 3"
End Function

'------------------------------------------------------------------------------
' ISO 262:1998 - Medidas selecionadas para parafusos e porcas (tabela 1)
'
' Fonte: IS 4218 (Part 4):2001, idêntica à ISO 262:1998
'   https://law.resource.org/pub/in/bis/S01/is.4218.4.2001.pdf
'
' Passo fino escolhido automaticamente: o primeiro passo fino da ISO 262 para
' o d. Para d sem passo fino na ISO 262, o maior passo fino da ISO 261.
'   d  passo fino
'------------------------------------------------------------------------------
Private Function DadosISO262() As String
    DadosISO262 = "8 1;10 1.25;12 1.5;14 1.5;16 1.5;18 2;20 2;22 2;24 2;27 2;30 2;33 2;36 3;39 3;42 3;" & _
                  "45 3;48 3;52 4;56 4;60 4;64 4"
End Function

'------------------------------------------------------------------------------
' ISO 965-1:1998 - Tolerâncias da rosca métrica (tabelas 1, 3 e 4)
'
' Fonte: IS 14962 (Part 1):2001, idêntica à ISO 965-1:1998
'   https://law.resource.org/pub/in/bis/S01/is.14962.1.2001.pdf
'
'   P   es da posição g (µm)   Td grau 6 (µm)   TD1 grau 6 (µm)
'   Para P 0,2 e 0,25 a norma não tem TD1 grau 6: usados os graus 4 e 5.
'   Eixo 6g: d de d + es - Td até d + es.  Furo 6H: D1 de D1 até D1 + TD1.
'------------------------------------------------------------------------------
Private Function DadosISO965() As String
    DadosISO965 = _
        ".2 -17 56 38;.25 -18 67 56;.3 -18 75 85;.35 -19 85 100;.4 -19 95 112;.45 -20 100 125;" & _
        ".5 -20 106 140;.6 -21 125 160;.7 -22 140 180;.75 -22 140 190;.8 -24 150 200;1 -26 180 236;" & _
        "1.25 -28 212 265;1.5 -32 236 300;1.75 -34 265 335;2 -38 280 375;2.5 -42 335 450;3 -48 375 500;" & _
        "3.5 -53 425 560;4 -60 475 600;4.5 -63 500 670;5 -71 530 710;5.5 -75 560 750;6 -80 600 800;8 -100 710 1000"
End Function

'------------------------------------------------------------------------------
' Rosca unificada UNC e UNF (ISO 263 / ASME B1.1) - medidas e furos da rosca
'
' Fonte: IS 10952:1984, idêntica à ISO 2306:1972, tabelas 3 (UNC) e 4 (UNF)
'   https://law.resource.org/pub/in/bis/S01/is.10952.1984.pdf
'
'   d (pol)  fios por pol  D1 máx classe 2B (mm)  D1 mín 2B e 3B (mm)
'   Nº n: d = 0,060 + 0,013 n pol.
'   A ISO 2306 não dá o diâmetro externo do parafuso; a faixa aceita no eixo
'   (classe 2A) é aproximada pela faixa 6g da ISO 965-1 do passo mais perto.
'------------------------------------------------------------------------------
Private Function NomesUNC() As String
    NomesUNC = "Nº 1;Nº 2;Nº 3;Nº 4;Nº 5;Nº 6;Nº 8;Nº 10;Nº 12;1/4;5/16;3/8;7/16;1/2;9/16;5/8;3/4;7/8;1;" & _
               "1 1/8;1 1/4;1 3/8;1 1/2;1 3/4;2"
End Function
Private Function DadosUNC() As String
    DadosUNC = _
        ".073 64 1.582 1.425;.086 56 1.872 1.694;.099 48 2.146 1.941;.112 40 2.385 2.156;.125 40 2.697 2.487;" & _
        ".138 32 2.896 2.642;.164 32 3.531 3.302;.19 24 3.962 3.683;.216 24 4.597 4.343;.25 20 5.268 4.976;" & _
        ".3125 18 6.734 6.411;.375 16 8.164 7.805;.4375 14 9.55 9.149;.5 13 11.013 10.584;.5625 12 12.456 11.996;" & _
        ".625 11 13.868 13.376;.75 10 16.833 16.299;.875 9 19.748 19.169;1 8 22.598 21.963;1.125 7 25.349 24.648;" & _
        "1.25 7 28.524 27.823;1.375 6 31.12 30.343;1.5 6 34.295 33.518;1.75 5 39.814 38.951;2 4.5 45.598 44.689"
End Function
Private Function NomesUNF() As String
    NomesUNF = "Nº 0;Nº 1;Nº 2;Nº 3;Nº 4;Nº 5;Nº 6;Nº 8;Nº 10;Nº 12;1/4;5/16;3/8;7/16;1/2;9/16;5/8;3/4;7/8;1;" & _
               "1 1/8;1 1/4;1 3/8;1 1/2"
End Function
Private Function DadosUNF() As String
    DadosUNF = _
        ".06 80 1.306 1.181;.073 72 1.613 1.473;.086 64 1.913 1.755;.099 56 2.197 2.024;.112 48 2.459 2.271;" & _
        ".125 44 2.741 2.55;.138 40 3.023 2.819;.164 36 3.607 3.404;.19 32 4.166 3.962;.216 28 4.724 4.496;" & _
        ".25 28 5.58 5.367;.3125 24 7.038 6.792;.375 24 8.626 8.379;.4375 20 10.03 9.738;.5 20 11.618 11.326;" & _
        ".5625 18 13.084 12.761;.625 18 14.671 14.348;.75 16 17.689 17.33;.875 14 20.663 20.262;1 12 23.569 23.109;" & _
        "1.125 12 26.744 26.284;1.25 12 29.919 29.459;1.375 12 33.094 32.634;1.5 12 36.269 35.809"
End Function

'------------------------------------------------------------------------------
' Rosca G para tubos, vedação fora da rosca (ISO 228-1:2000, tabela 1)
'
' Fonte: IS 2643:2005, idêntica à ISO 228-1:2000
'   https://law.resource.org/pub/in/bis/S01/is.2643.2005.pdf
'
'   fios por pol  d  d1  Td (desvio inferior do d, externa)  TD1 (desvio superior do D1)
'   Perfil Whitworth de 55°, h = 0,640327 P.
'------------------------------------------------------------------------------
Private Function NomesG() As String
    NomesG = "1/16;1/8;1/4;3/8;1/2;5/8;3/4;7/8;1;1 1/8;1 1/4;1 1/2;1 3/4;2;2 1/4;2 1/2;2 3/4;3;3 1/2;4;" & _
             "4 1/2;5;5 1/2;6"
End Function
Private Function DadosG() As String
    DadosG = _
        "28 7.723 6.561 .214 .282;28 9.728 8.566 .214 .282;19 13.157 11.445 .25 .445;19 16.662 14.95 .25 .445;" & _
        "14 20.955 18.631 .284 .541;14 22.911 20.587 .284 .541;14 26.441 24.117 .284 .541;14 30.201 27.877 .284 .541;" & _
        "11 33.249 30.291 .36 .64;11 37.897 34.939 .36 .64;11 41.91 38.952 .36 .64;11 47.803 44.845 .36 .64;" & _
        "11 53.746 50.788 .36 .64;11 59.614 56.656 .36 .64;11 65.71 62.752 .434 .64;11 75.184 72.226 .434 .64;" & _
        "11 81.534 78.576 .434 .64;11 87.884 84.926 .434 .64;11 100.33 97.372 .434 .64;11 113.03 110.072 .434 .64;" & _
        "11 125.73 122.772 .434 .64;11 138.43 135.472 .434 .64;11 151.13 148.172 .434 .64;11 163.83 160.872 .434 .64"
End Function

'------------------------------------------------------------------------------
' Rosca R / Rc para tubos, vedação na rosca (ISO 7-1:1994, tabela 1)
'
' Fonte: IS 554:1999, idêntica à ISO 7-1:1994
'   https://law.resource.org/pub/in/bis/S01/is.554.1999.pdf
'
'   fios por pol  d (no plano de calibre)  d1  comprimento de calibre nominal
'   rosca útil externa p/ calibre nominal (col. 15)  rosca interna até (col. 16)
'   Cone 1:16 no diâmetro; perfil de 55° perpendicular ao eixo, h = 0,640327 P.
'------------------------------------------------------------------------------
Private Function NomesR() As String
    NomesR = "1/16;1/8;1/4;3/8;1/2;3/4;1;1 1/4;1 1/2;2;2 1/2;3;4;5;6"
End Function
Private Function DadosR() As String
    DadosR = _
        "28 7.723 6.561 4 6.5 7.4;28 9.728 8.566 4 6.5 7.4;19 13.157 11.445 6 9.7 11;19 16.662 14.95 6.4 10.1 11.4;" & _
        "14 20.955 18.631 8.2 13.2 15;14 26.441 24.117 9.5 14.5 16.3;11 33.249 30.291 10.4 16.8 19.1;" & _
        "11 41.91 38.952 12.7 19.1 21.4;11 47.803 44.845 12.7 19.1 21.4;11 59.614 56.656 15.9 23.4 25.7;" & _
        "11 75.184 72.226 17.5 26.7 30.2;11 87.884 84.926 20.6 29.8 33.3;11 113.03 110.072 25.4 35.8 39.3;" & _
        "11 138.43 135.472 28.6 40.1 43.6;11 163.83 160.872 28.6 40.1 43.6"
End Function

'------------------------------------------------------------------------------
' Rosca cônica americana para tubos NPT (tabela VII.2)
'
' Fonte: NBS Handbook H28 (1957), Part II, "Screw-thread standards for
'   Federal services", seção VII, tabela VII.2 (domínio público)
'   https://nvlpubs.nist.gov/nistpubs/Legacy/hb/nbshandbook28supp1957pt2.pdf
'   Conferida com E0 = D - (0,05 D + 1,1) p e L2 = (0,80 D + 6,8) p.
'
'   D (pol)  fios por pol  E0  L1  L2 (pol)
'   E0 = Ø primitivo na ponta da rosca externa; L1 = aperto manual;
'   L2 = rosca efetiva. Cone 1:16; perfil de 60°, h = 0,8 p.
'------------------------------------------------------------------------------
Private Function NomesNPT() As String
    NomesNPT = "1/16;1/8;1/4;3/8;1/2;3/4;1;1 1/4;1 1/2;2;2 1/2;3;3 1/2;4"
End Function
Private Function DadosNPT() As String
    DadosNPT = _
        ".3125 27 .27118 .16 .2611;.405 27 .36351 .1615 .2639;.54 18 .47739 .2278 .4018;.675 18 .61201 .24 .4078;" & _
        ".84 14 .75843 .32 .5337;1.05 14 .96768 .339 .5457;1.315 11.5 1.21363 .4 .6828;1.66 11.5 1.55713 .42 .7068;" & _
        "1.9 11.5 1.79609 .42 .7235;2.375 11.5 2.26902 .436 .7565;2.875 8 2.71953 .682 1.1375;3.5 8 3.34062 .766 1.2;" & _
        "4 8 3.8375 .821 1.25;4.5 8 4.33438 .844 1.3"
End Function

'------------------------------------------------------------------------------
' ISO 4755:1983 - Alívio (escape) de rosca externa métrica
'
' Fonte: IS 1369 (Part 2):1993, idêntica à ISO 4755:1983, tabela
'   https://law.resource.org/pub/in/bis/S01/is.1369.2.1993.pdf
'
'   P   dg = d - x   g1 mín   g2 máx (~3P)   r
'   Transição de 30° entre d e dg (g2 - g1).
'------------------------------------------------------------------------------
Private Function DadosISO4755() As String
    DadosISO4755 = _
        ".25 .4 .4 .75 .12;.3 .5 .5 .9 .16;.35 .6 .6 1.05 .16;.4 .7 .6 1.2 .2;.45 .7 .7 1.35 .2;.5 .8 .8 1.5 .2;" & _
        ".6 1 .9 1.8 .4;.7 1.1 1.1 2.1 .4;.75 1.2 1.2 2.25 .4;.8 1.3 1.3 2.4 .4;1 1.6 1.6 3 .6;1.25 2 2 3.75 .6;" & _
        "1.5 2.3 2.5 4.5 .8;1.75 2.6 3 5.25 1;2 3 3.4 6 1;2.5 3.6 4.4 7.5 1.2;3 4.4 5.2 9 1.6;3.5 5 6.2 10.5 1.6;" & _
        "4 5.7 7 12 2;4.5 6.4 8 13.5 2.5;5 7 9 15 2.5;5.5 7.7 11 17.5 3.2;6 8.3 11 18 3.2"
End Function

'==============================================================================
' Acesso
'==============================================================================
' Campos de DadosRosca (todos em mm):
'   0 P          passo
'   1 d          diâmetro nominal (externo; nas cônicas, NPT = Ø do tubo e
'                R = d no plano de calibre)
'   2 dMinExt    eixo: menor Ø aceito sem trabalho (fim da tolerância)
'   3 dMaxExt    eixo: Ø acima do qual o eixo é rebaixado
'   4 D1Min      furo: Ø abaixo do qual o furo é alargado (0 = cônica)
'   5 D1Max      furo: maior Ø aceito
'   6 escolha    1 = usada na escolha automática
'   7 LExt       cônica: comprimento da rosca externa (0 = paralela)
'   8 LInt       cônica: profundidade da rosca interna
'   9 rRaizExt   raio da raiz da rosca externa em s = 0 (ponta)
'  10 rRaizInt   raio da raiz da rosca interna em s = 0 (face)
'  11 rCristaExt raio da crista externa em s = 0
'  12 rCristaInt raio da crista interna (núcleo) em s = 0
'  13 fios       fios por polegada (0 = métrica)
Public Function NumRoscas(ByVal sis As Long) As Long
    Montar
    If sis < 0 Or sis > 6 Then Exit Function
    NumRoscas = UBound(mNomes(sis)) + 1
End Function

Public Function NomeRosca(ByVal sis As Long, ByVal k As Long) As String
    Montar
    If k < 0 Or k >= NumRoscas(sis) Then Exit Function
    NomeRosca = mNomes(sis)(k)
End Function

Public Function DadosRosca(ByVal sis As Long, ByVal k As Long) As Variant
    Montar
    If k < 0 Or k >= NumRoscas(sis) Then Exit Function
    DadosRosca = mDados(sis)(k)
End Function

Public Function EhConica(ByVal sis As Long) As Boolean
    EhConica = (sis = RS_NPT Or sis = RS_R)
End Function

' Texto da lista: nome e as medidas que interessam para escolher
Public Function TextoLista(ByVal sis As Long, ByVal k As Long) As String
    Dim v As Variant, t As String
    v = DadosRosca(sis, k)
    If IsEmpty(v) Then Exit Function
    t = NomeRosca(sis, k)
    If sis = RS_MGROSSA Or sis = RS_MFINA Then
        t = t & "   D1 " & Fmt(v(4))
        If v(6) = 2 Or v(6) = 3 Then t = t & "   (" & v(6) & "ª escolha)"
    ElseIf EhConica(sis) Then
        t = t & "-" & TextoFios(v(13)) & "   Ø eixo " & Fmt(v(2)) & "-" & Fmt(v(3)) & ", furo até " & Fmt(v(5))
    Else
        t = t & "-" & TextoFios(v(13)) & "   d " & Fmt(v(1)) & ", D1 " & Fmt(v(4))
    End If
    TextoLista = t
End Function

Public Function TextoFios(ByVal n As Double) As String
    If Abs(n - Int(n) - 0.5) < 0.01 Then
        TextoFios = Int(n) & " 1/2"
    Else
        TextoFios = Trim$(Str$(n))
    End If
End Function

' Designação conforme a norma (sem a palavra "Rosca")
Public Function DesignacaoRosca(ByVal sis As Long, ByVal k As Long, ByVal cubo As Boolean, _
                                ByVal esquerda As Boolean) As String
    Dim v As Variant, t As String
    v = DadosRosca(sis, k)
    If IsEmpty(v) Then Exit Function
    Select Case sis
        Case RS_MGROSSA: t = NomeRosca(sis, k) & IIf(cubo, "-6H", "-6g")
        Case RS_MFINA: t = NomeRosca(sis, k) & IIf(cubo, "-6H", "-6g")
        Case RS_UNC: t = NomeRosca(sis, k) & "-" & TextoFios(v(13)) & " UNC-" & IIf(cubo, "2B", "2A")
        Case RS_UNF: t = NomeRosca(sis, k) & "-" & TextoFios(v(13)) & " UNF-" & IIf(cubo, "2B", "2A")
        Case RS_G: t = "G " & NomeRosca(sis, k) & IIf(cubo, "", " A")
        Case RS_NPT: t = NomeRosca(sis, k) & "-" & TextoFios(v(13)) & " NPT"
        Case RS_R: t = IIf(cubo, "Rc ", "R ") & NomeRosca(sis, k)
    End Select
    If esquerda Then t = t & " LH"
    DesignacaoRosca = t
End Function

' Escolha automática pelo Ø da face (mm). -1 = nenhuma medida serve.
'   eixo: maior medida (1ª escolha) com dMinExt <= Ø
'   furo: menor medida (1ª escolha) com D1Max >= Ø
Public Function SugerirRosca(ByVal sis As Long, ByVal diam As Double, ByVal cubo As Boolean) As Long
    Dim k As Long, v As Variant, melhor As Long, ref As Double
    melhor = -1
    For k = 0 To NumRoscas(sis) - 1
        v = DadosRosca(sis, k)
        If v(6) = 1 Then
            If cubo Then
                If v(5) >= diam - TOLR And (melhor < 0 Or v(5) < ref) Then melhor = k: ref = v(5)
            Else
                If v(2) <= diam + TOLR And (melhor < 0 Or v(2) > ref) Then melhor = k: ref = v(2)
            End If
        End If
    Next
    SugerirRosca = melhor
End Function

' Uma medida escolhida à mão serve sem acrescentar material?
Public Function RoscaCabe(ByVal sis As Long, ByVal k As Long, ByVal diam As Double, ByVal cubo As Boolean) As Boolean
    Dim v As Variant
    v = DadosRosca(sis, k)
    If IsEmpty(v) Then Exit Function
    If cubo Then
        RoscaCabe = (v(5) >= diam - TOLR)
    Else
        RoscaCabe = (v(2) <= diam + TOLR)
    End If
End Function

' Índice da medida pelo nome (para reabrir a edição); -1 se não achar
Public Function IndiceRoscaNome(ByVal sis As Long, ByVal nome As String) As Long
    Dim k As Long
    IndiceRoscaNome = -1
    For k = 0 To NumRoscas(sis) - 1
        If NomeRosca(sis, k) = nome Then IndiceRoscaNome = k: Exit Function
    Next
End Function

' Alívio ISO 4755 para o passo P (mm): Array(x, g1, g2, r) com dg = d - x.
' Para passos que não estão na tabela (polegada), usa a linha do menor passo
' da tabela que seja >= P. Empty se P > 6.
Public Function AlivioISO4755(ByVal P As Double) As Variant
    Dim k As Long, v As Variant, lin As Variant
    lin = Split(DadosISO4755(), ";")
    For k = 0 To UBound(lin)
        v = Numeros(lin(k))
        If v(0) >= P - 0.0001 Then AlivioISO4755 = Array(v(1), v(2), v(3), v(4)): Exit Function
    Next
End Function

' Perfil da ferramenta (frações do passo): Array(meio ângulo em graus, altura
' radial h/P, meia largura da raiz w0/P, folga radial além da crista e/P)
Public Function PerfilRosca(ByVal sis As Long, ByVal cubo As Boolean) As Variant
    Select Case sis
        Case RS_G, RS_R
            ' 55°: raiz arredondada trocada pelo fundo plano no truncamento H/6
            PerfilRosca = Array(27.5, 0.640327, 1 / 12, 0.08)
        Case RS_NPT
            ' 60° truncado: h = 0,8 p; a crista é cortada pelo cone (folga pequena)
            PerfilRosca = Array(30, 0.8, 0.019, 0.02)
        Case Else
            ' ISO 68-1 / UN: H = 0,866 P, altura 5H/8; fundo P/4 no eixo, P/8 no furo
            If cubo Then
                PerfilRosca = Array(30, 0.541266, 1 / 16, 0.1)
            Else
                PerfilRosca = Array(30, 0.541266, 1 / 8, 0.08)
            End If
    End Select
End Function

'==============================================================================
' Montagem das linhas
'==============================================================================
Private Sub Montar()
    If mMontado Then Exit Sub
    MontarMetrica
    MontarUN RS_UNC, NomesUNC(), DadosUNC()
    MontarUN RS_UNF, NomesUNF(), DadosUNF()
    MontarG
    MontarR
    MontarNPT
    mMontado = True
End Sub

Private Sub MontarMetrica()
    Dim lin As Variant, k As Long, j As Long, v As Variant, d As Double, esc As Long, pf As Double
    Dim nG() As String, dG() As Variant, nF() As String, dF() As Variant, cG As Long, cF As Long
    lin = Split(DadosISO261(), ";")
    ReDim nG(UBound(lin)): ReDim dG(UBound(lin)): ReDim nF(400): ReDim dF(400)
    For k = 0 To UBound(lin)
        v = Numeros(lin(k))
        d = v(0): esc = v(1)
        If v(2) > 0 Then
            nG(cG) = "M" & Fmt(d)
            dG(cG) = LinhaMetrica(d, v(2), esc)
            cG = cG + 1
        End If
        pf = PassoFinoPreferido(d, v)
        For j = 3 To UBound(v)
            nF(cF) = "M" & Fmt(d) & "x" & Fmt(v(j))
            If Abs(v(j) - pf) < 0.0001 And esc = 1 Then
                dF(cF) = LinhaMetrica(d, v(j), 1)
            Else
                dF(cF) = LinhaMetrica(d, v(j), IIf(esc = 1, 9, esc))
            End If
            cF = cF + 1
        Next
    Next
    ReDim Preserve nG(cG - 1): ReDim Preserve dG(cG - 1)
    ReDim Preserve nF(cF - 1): ReDim Preserve dF(cF - 1)
    mNomes(RS_MGROSSA) = nG: mDados(RS_MGROSSA) = dG
    mNomes(RS_MFINA) = nF: mDados(RS_MFINA) = dF
End Sub

Private Function PassoFinoPreferido(ByVal d As Double, v As Variant) As Double
    Dim lin As Variant, k As Long, w As Variant
    lin = Split(DadosISO262(), ";")
    For k = 0 To UBound(lin)
        w = Numeros(lin(k))
        If Abs(w(0) - d) < 0.0001 Then PassoFinoPreferido = w(1): Exit Function
    Next
    If UBound(v) >= 3 Then PassoFinoPreferido = v(3)
End Function

Private Function LinhaMetrica(ByVal d As Double, ByVal P As Double, ByVal esc As Long) As Variant
    Dim t As Variant, es As Double, D1 As Double, h As Double
    t = TolISO965(P)
    es = t(0) / 1000
    D1 = d - 1.082532 * P
    h = 0.541266 * P
    LinhaMetrica = Array(P, d, d + es - t(1) / 1000, d, D1, D1 + t(2) / 1000, esc, 0#, 0#, _
                         d / 2 - h, d / 2, d / 2, D1 / 2, 0#)
End Function

' es, Td(6), TD1(6) em µm para o passo da tabela mais perto
Private Function TolISO965(ByVal P As Double) As Variant
    Dim lin As Variant, k As Long, v As Variant, melhor As Variant, dm As Double
    lin = Split(DadosISO965(), ";")
    dm = 1E+99
    For k = 0 To UBound(lin)
        v = Numeros(lin(k))
        If Abs(v(0) - P) < dm Then dm = Abs(v(0) - P): melhor = v
    Next
    TolISO965 = Array(melhor(1), melhor(2), melhor(3))
End Function

Private Sub MontarUN(ByVal sis As Long, ByVal nomes As String, ByVal dados As String)
    Dim lin As Variant, nm As Variant, k As Long, v As Variant, d As Double, P As Double, t As Variant
    Dim n() As String, dd() As Variant
    lin = Split(dados, ";"): nm = Split(nomes, ";")
    ReDim n(UBound(lin)): ReDim dd(UBound(lin))
    For k = 0 To UBound(lin)
        v = Numeros(lin(k))
        d = v(0) * POL: P = POL / v(1)
        t = TolISO965(P)
        n(k) = nm(k)
        dd(k) = Array(P, d, d - (Abs(t(0)) + t(1)) / 1000, d, v(3), v(2), 1, 0#, 0#, _
                      d / 2 - 0.541266 * P, d / 2, d / 2, v(3) / 2, v(1))
    Next
    mNomes(sis) = n: mDados(sis) = dd
End Sub

Private Sub MontarG()
    Dim lin As Variant, nm As Variant, k As Long, v As Variant, P As Double
    Dim n() As String, dd() As Variant
    lin = Split(DadosG(), ";"): nm = Split(NomesG(), ";")
    ReDim n(UBound(lin)): ReDim dd(UBound(lin))
    For k = 0 To UBound(lin)
        v = Numeros(lin(k))
        P = POL / v(0)
        n(k) = nm(k)
        dd(k) = Array(P, v(1), v(1) - v(3), v(1), v(2), v(2) + v(4), 1, 0#, 0#, _
                      v(2) / 2, v(1) / 2, v(1) / 2, v(2) / 2, v(0))
    Next
    mNomes(RS_G) = n: mDados(RS_G) = dd
End Sub

' R externa: crista no plano de calibre (a L da ponta) = d; Ø em s = d - (L - s)/16.
' Rc interna: plano de calibre na face: Ø maior em s = d - s/16. Furo aceito
' até o Ø menor no comprimento de calibre (filetes completos nesse trecho).
Private Sub MontarR()
    Dim lin As Variant, nm As Variant, k As Long, v As Variant, P As Double, h As Double
    Dim n() As String, dd() As Variant, rc0 As Double, Lu As Double, Li As Double
    lin = Split(DadosR(), ";"): nm = Split(NomesR(), ";")
    ReDim n(UBound(lin)): ReDim dd(UBound(lin))
    For k = 0 To UBound(lin)
        v = Numeros(lin(k))
        P = POL / v(0): h = 0.640327 * P
        Lu = v(4): Li = v(5)
        rc0 = v(1) / 2 - v(3) / 32
        n(k) = nm(k)
        dd(k) = Array(P, v(1), v(1), v(1) + (Lu - v(3)) / 16, 0#, v(2) - v(3) / 16, 1, Lu, Li, _
                      rc0 - h, v(1) / 2, rc0, v(2) / 2, v(0))
    Next
    mNomes(RS_R) = n: mDados(RS_R) = dd
End Sub

' NPT externa: Ø primitivo na ponta = E0, cresce 1/16 por unidade de comprimento.
' Interna: na face fica o plano de aperto manual (E1 = E0 + L1/16).
' Eixo aceito a partir da crista em L1 (E1 + h); acima de D, rebaixado para D.
' Furo aceito até o Ø menor na profundidade L1: filetes completos no trecho
' de aperto manual (mais fundo, as cristas podem ficar truncadas).
Private Sub MontarNPT()
    Dim lin As Variant, nm As Variant, k As Long, v As Variant, P As Double, h As Double
    Dim n() As String, dd() As Variant, D As Double, E0 As Double, E1 As Double, L2 As Double
    lin = Split(DadosNPT(), ";"): nm = Split(NomesNPT(), ";")
    ReDim n(UBound(lin)): ReDim dd(UBound(lin))
    For k = 0 To UBound(lin)
        v = Numeros(lin(k))
        P = POL / v(1): h = 0.8 * P
        D = v(0) * POL: E0 = v(2) * POL: E1 = E0 + v(3) * POL / 16: L2 = v(4) * POL
        n(k) = nm(k)
        dd(k) = Array(P, D, E1 + h, D, 0#, E1 - h - v(3) * POL / 16, 1, L2, L2, _
                      E0 / 2 - h / 2, E1 / 2 + h / 2, E0 / 2 + h / 2, E1 / 2 - h / 2, v(1))
    Next
    mNomes(RS_NPT) = n: mDados(RS_NPT) = dd
End Sub

' Campos de uma linha de tabela em texto (ponto decimal)
Private Function Numeros(ByVal s As String) As Variant
    Dim c As Variant, r() As Double, k As Long
    c = Split(Trim$(s), " ")
    ReDim r(UBound(c))
    For k = 0 To UBound(c): r(k) = Val(c(k)): Next
    Numeros = r
End Function
