Attribute VB_Name = "Normas"
'*************************Gilmar Barbosa*****Autom Mecatrônica*********
'==============================================================================
' Tabelas usadas pela macro Ponta de Eixo. Valores em mm.
'
' As normas DIN são pagas; cada tabela abaixo cita a fonte pública de onde
' os valores foram copiados.
'==============================================================================
Option Explicit

Private Const TOL As Double = 0.01        ' mm
Private Const N_DIN79 As Long = 25        ' linhas da tabela DIN 79
Public Const FRACAO_DOIS_PLANOS As Double = 0.85

'------------------------------------------------------------------------------
' DIN 79 - Vierkante für Spindeln und Bedienteile (quadrados para eixos,
' volantes e manivelas)
'
' Fonte: ELESA+GANTER, Technical Data, folha A16, item 10.2
'   "DIN 79 Square holes and shafts" (Copyright ELESA+GANTER 2018)
'   https://elesa-ganter.be/operatinginstructions/--technical_annex--DIN79_Square_Holes_Shafts.pdf/en
'
'   s       = medida entre faces (tolerância H11 no furo / h11 no eixo)
'   d max   = diâmetro máximo do furo de pré-usinagem do quadrado interno
'   e1      = diagonal do quadrado externo (cantos arredondados pelo
'             cilindro de diâmetro e1): e1 min ... e1 max
'   e2 min  = diagonal mínima do quadrado interno (cantos aliviados)
'------------------------------------------------------------------------------
'                 s     d max  e1 max  e1 min  e2 min
Private Function LinhaDIN79(ByVal i As Long) As Variant
    Select Case i
        Case 0:  LinhaDIN79 = Array(4, 4.2, 5, 4.8, 5.3)
        Case 1:  LinhaDIN79 = Array(5, 5.3, 6.5, 6, 6.6)
        Case 2:  LinhaDIN79 = Array(5.5, 5.8, 7, 6.6, 7.2)
        Case 3:  LinhaDIN79 = Array(6, 6.3, 8, 7.2, 8.1)
        Case 4:  LinhaDIN79 = Array(7, 7.3, 9, 8.4, 9.1)
        Case 5:  LinhaDIN79 = Array(8, 8.4, 10, 9.6, 10.1)
        Case 6:  LinhaDIN79 = Array(9, 9.5, 12, 10.8, 12.1)
        Case 7:  LinhaDIN79 = Array(10, 10.5, 13, 12, 13.1)
        Case 8:  LinhaDIN79 = Array(11, 11.6, 14, 13.2, 14.1)
        Case 9:  LinhaDIN79 = Array(12, 12.6, 16, 14.4, 16.1)
        Case 10: LinhaDIN79 = Array(13, 13.7, 17, 15.6, 17.1)
        Case 11: LinhaDIN79 = Array(14, 14.7, 18, 16.8, 18.1)
        Case 12: LinhaDIN79 = Array(16, 16.8, 21, 19.2, 21.2)
        Case 13: LinhaDIN79 = Array(17, 17.9, 22, 20.4, 22.2)
        Case 14: LinhaDIN79 = Array(19, 20, 25, 22.8, 25.2)
        Case 15: LinhaDIN79 = Array(22, 23.1, 28, 26.4, 28.2)
        Case 16: LinhaDIN79 = Array(24, 25.3, 32, 28.8, 32.2)
        Case 17: LinhaDIN79 = Array(27, 28.4, 36, 32.4, 36.2)
        Case 18: LinhaDIN79 = Array(30, 31.7, 40, 36, 40.2)
        Case 19: LinhaDIN79 = Array(32, 33.7, 42, 38.4, 42.2)
        Case 20: LinhaDIN79 = Array(36, 38, 48, 43.3, 48.2)
        Case 21: LinhaDIN79 = Array(41, 43.2, 54, 49.3, 54.2)
        Case 22: LinhaDIN79 = Array(46, 48.5, 60, 55.2, 60.2)
        Case 23: LinhaDIN79 = Array(50, 52.7, 65, 60, 65.2)
        Case 24: LinhaDIN79 = Array(55, 57.9, 72, 66, 72.2)
        Case Else: LinhaDIN79 = Empty
    End Select
End Function

' Quadrado externo: o eixo de diâmetro d deve ficar entre e1 min e e1 max.
' Se duas linhas servirem, fica a de maior s.
Public Function DIN79Eixo(ByVal d As Double, ByRef s As Double) As Boolean
    Dim i As Long, v As Variant
    For i = N_DIN79 - 1 To 0 Step -1
        v = LinhaDIN79(i)
        If d >= v(3) - TOL And d <= v(2) + TOL Then
            s = v(0): DIN79Eixo = True: Exit Function
        End If
    Next
End Function

' Quadrado interno: menor s cujo furo de pré-usinagem (d max) aceite o furo
' existente. Devolve também e2 min (diagonal dos cantos).
Public Function DIN79Furo(ByVal d As Double, ByRef s As Double, ByRef e2 As Double) As Boolean
    Dim i As Long, v As Variant
    For i = 0 To N_DIN79 - 1
        v = LinhaDIN79(i)
        If v(1) >= d - TOL Then
            s = v(0): e2 = v(4): DIN79Furo = True: Exit Function
        End If
    Next
End Function

' e2 min de um s da tabela (0 se s não estiver na tabela)
Public Function DIN79E2(ByVal s As Double) As Double
    Dim i As Long, v As Variant
    For i = 0 To N_DIN79 - 1
        v = LinhaDIN79(i)
        If Abs(v(0) - s) < TOL Then DIN79E2 = v(4): Exit Function
    Next
End Function

'------------------------------------------------------------------------------
' Medidas entre faces (sextavado e dois planos)
'
' DIN 475-1 (Schlüsselweiten) não tem tabela pública. A série abaixo é a da
' ISO 272 (= DIN ISO 272), que a DIN 475-1 adota para sextavados:
'   Wikipedia (de), "Schlüsselweite", tabela "Schlüsselweiten für
'   Sechskantmuttern und -schrauben"
'   https://de.wikipedia.org/wiki/Schl%C3%BCsselweite
' Valores 17, 19, 22 e 32 são as medidas DIN antigas (DIN 931/933), entre
' parênteses na mesma tabela; foram mantidas porque ainda são comuns.
'------------------------------------------------------------------------------
Public Function SerieChaves() As Variant
    SerieChaves = Array(3.2, 4, 5, 5.5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, _
                        21, 22, 24, 27, 30, 32, 34, 36, 41, 46, 50, 55, 60, 65)
End Function

' Sextavado no eixo: maior medida da série com os cantos vivos dentro do
' diâmetro (diagonal e = s / cos 30° <= d).
Public Function SextavadoEixo(ByVal d As Double, ByRef s As Double) As Boolean
    Dim v As Variant, i As Long
    v = SerieChaves()
    For i = UBound(v) To 0 Step -1
        If v(i) * 2 / Sqr(3) <= d + TOL Then s = v(i): SextavadoEixo = True: Exit Function
    Next
End Function

' Dois planos no eixo: maior medida da série que não passe de 85 % do diâmetro
' (FRACAO_DOIS_PLANOS: convenção desta macro, não da norma).
Public Function DoisPlanosEixo(ByVal d As Double, ByRef s As Double) As Boolean
    Dim v As Variant, i As Long
    v = SerieChaves()
    For i = UBound(v) To 0 Step -1
        If v(i) <= FRACAO_DOIS_PLANOS * d + TOL Then s = v(i): DoisPlanosEixo = True: Exit Function
    Next
End Function

' No furo: menor medida da série que não seja menor que o furo existente
Public Function ChaveFuro(ByVal d As Double, ByRef s As Double) As Boolean
    Dim v As Variant, i As Long
    v = SerieChaves()
    For i = 0 To UBound(v)
        If v(i) >= d - TOL Then s = v(i): ChaveFuro = True: Exit Function
    Next
End Function

'------------------------------------------------------------------------------
' DIN 250 - Radien (raios em peças)
'
' Fonte: IS 3457:2009 "Radii for rounding for general engineering purposes",
'   tabela 1 (página 1 da norma, página 6 do PDF). O prefácio diz que foi
'   elaborada com base na DIN 250:2002.
'   https://law.resource.org/pub/in/bis/S01/is.3457.2009.pdf
' Série 1 = preferencial; série 2 = segunda escolha.
'------------------------------------------------------------------------------
Public Function DIN250Serie1() As Variant
    DIN250Serie1 = Array(0.2, 0.4, 0.6, 1, 1.6, 2.5, 4, 6, 10, 16, 20, 25, 32, 40, 50, 63, 80, 100, 125, 160, 200)
End Function

Public Function DIN250Serie2() As Variant
    DIN250Serie2 = Array(0.3, 0.5, 0.8, 1.2, 2, 3, 5, 8, 12, 18, 22, 28, 36, 45, 56, 70, 90, 110, 140, 180)
End Function

' As duas séries juntas, em ordem crescente (lista da janela)
Public Function DIN250Todos() As Variant
    Dim a As Variant, b As Variant, r() As Double, i As Long, j As Long, k As Long
    a = DIN250Serie1(): b = DIN250Serie2()
    ReDim r(UBound(a) + UBound(b) + 1)
    Do While i <= UBound(a) Or j <= UBound(b)
        If j > UBound(b) Then
            r(k) = a(i): i = i + 1
        ElseIf i > UBound(a) Then
            r(k) = b(j): j = j + 1
        ElseIf a(i) < b(j) Then
            r(k) = a(i): i = i + 1
        Else
            r(k) = b(j): j = j + 1
        End If
        k = k + 1
    Loop
    DIN250Todos = r
End Function

' 1 = série 1, 2 = série 2, 0 = fora da DIN 250
Public Function SerieDIN250(ByVal r As Double) As Long
    Dim v As Variant, i As Long
    v = DIN250Serie1()
    For i = 0 To UBound(v)
        If Abs(v(i) - r) < 0.001 Then SerieDIN250 = 1: Exit Function
    Next
    v = DIN250Serie2()
    For i = 0 To UBound(v)
        If Abs(v(i) - r) < 0.001 Then SerieDIN250 = 2: Exit Function
    Next
End Function

'==============================================================================
' FASE 2
'==============================================================================

' Lê uma tabela gravada como texto: linhas separadas por ";" e campos por
' espaço, sempre com ponto decimal (Val ignora a configuração regional).
Private Function LinhaTexto(ByVal dados As String, ByVal i As Long) As Variant
    Dim lin As Variant, cam As Variant, r() As Double, k As Long
    lin = Split(dados, ";")
    If i < 0 Or i > UBound(lin) Then Exit Function
    If Trim$(lin(i)) = "" Then Exit Function
    cam = Split(Trim$(lin(i)), " ")
    ReDim r(UBound(cam))
    For k = 0 To UBound(cam): r(k) = Val(cam(k)): Next
    LinhaTexto = r
End Function

'------------------------------------------------------------------------------
' DIN 471 - Sicherungsringe für Wellen (anéis elásticos para eixos), tipo normal
'
' Fonte: IS 3075 (Part 1):1986 "Circlips - Part 1: For shafts", tabela 1
'   (páginas 9 e 10 do PDF). A norma indiana é baseada na DIN 471 (1981).
'   https://law.resource.org/pub/in/bis/S01/is.3075.1.1986.pdf
'
'   d1 = diâmetro do eixo (nominal)
'   s  = espessura do anel
'   d2 = diâmetro do fundo do canal
'   m  = largura do canal (H13)
'   t  = profundidade do canal = (d1 - d2) / 2
'   n  = distância mínima do canal até a ponta do eixo
'   Na linha d1 = 34 o PDF imprime d2 = 31,3; com t = 0,85 o certo é
'   d2 = 34 - 2 x 0,85 = 32,3 (erro de impressão), valor usado aqui.
'------------------------------------------------------------------------------
'                      d1 s d2 m t n
Private Function DadosDIN471() As String
    Dim s As String
    s = s & "3 0.4 2.8 0.5 0.1 0.3;4 0.4 3.8 0.5 0.1 0.3;5 0.6 4.8 0.7 0.1 0.3;6 0.7 5.7 0.8 0.15 0.5;7 0.8 6.7 0.9 0.15 0.5;8 0.8 7.6 0.9 0.2 0.6;9 1 8.6 1.1 0.2 0.6;10 1 9.6 1.1 0.2 0.6;"
    s = s & "11 1 10.5 1.1 0.25 0.8;12 1 11.5 1.1 0.25 0.8;13 1 12.4 1.1 0.3 0.9;14 1 13.4 1.1 0.3 0.9;15 1 14.3 1.1 0.35 1.1;16 1 15.2 1.1 0.4 1.2;17 1 16.2 1.1 0.4 1.2;18 1.2 17 1.3 0.5 1.5;"
    s = s & "19 1.2 18 1.3 0.5 1.5;20 1.2 19 1.3 0.5 1.5;21 1.2 20 1.3 0.5 1.5;22 1.2 21 1.3 0.5 1.5;24 1.2 22.9 1.3 0.55 1.7;25 1.2 23.9 1.3 0.55 1.7;26 1.2 24.9 1.3 0.55 1.7;28 1.5 26.6 1.6 0.7 2.1;"
    s = s & "29 1.5 27.6 1.6 0.7 2.1;30 1.5 28.6 1.6 0.7 2.1;32 1.5 30.3 1.6 0.85 2.6;34 1.5 32.3 1.6 0.85 2.6;35 1.5 33 1.6 1 3;36 1.75 34 1.85 1 3;38 1.75 36 1.85 1 3;40 1.75 37.5 1.85 1.25 3.8;"
    s = s & "42 1.75 39.5 1.85 1.25 3.8;45 1.75 42.5 1.85 1.25 3.8;48 1.75 45.5 1.85 1.25 3.8;50 2 47 2.15 1.5 4.5;52 2 49 2.15 1.5 4.5;55 2 52 2.15 1.5 4.5;56 2 53 2.15 1.5 4.5;58 2 55 2.15 1.5 4.5;"
    s = s & "60 2 57 2.15 1.5 4.5;62 2 59 2.15 1.5 4.5;63 2 60 2.15 1.5 4.5;65 2.5 62 2.65 1.5 4.5;68 2.5 65 2.65 1.5 4.5;70 2.5 67 2.65 1.5 4.5;72 2.5 69 2.65 1.5 4.5;75 2.5 72 2.65 1.5 4.5;"
    s = s & "78 2.5 75 2.65 1.5 4.5;80 2.5 76.5 2.65 1.75 5.3;82 2.5 78.5 2.65 1.75 5.3;85 3 81.5 3.15 1.75 5.3;88 3 84.5 3.15 1.75 5.3;90 3 86.5 3.15 1.75 5.3;95 3 91.5 3.15 1.75 5.3;100 3 96.5 3.15 1.75 5.3;"
    s = s & "105 4 101 4.15 2 6;110 4 106 4.15 2 6;115 4 111 4.15 2 6;120 4 116 4.15 2 6;125 4 121 4.15 2 6;130 4 126 4.15 2 6;135 4 131 4.15 2 6;140 4 136 4.15 2 6;"
    s = s & "145 4 141 4.15 2 6;150 4 145 4.15 2.5 7.5;155 4 150 4.15 2.5 7.5;160 4 155 4.15 2.5 7.5;165 4 160 4.15 2.5 7.5;170 4 165 4.15 2.5 7.5;175 4 170 4.15 2.5 7.5;180 4 175 4.15 2.5 7.5;"
    s = s & "185 4 180 4.15 2.5 7.5;190 4 185 4.15 2.5 7.5;195 4 190 4.15 2.5 7.5;200 4 195 4.15 2.5 7.5;210 5 204 5.15 3 9;220 5 214 5.15 3 9;230 5 224 5.15 3 9;240 5 234 5.15 3 9;"
    s = s & "250 5 244 5.15 3 9;260 5 252 5.15 4 12;270 5 262 5.15 4 12;280 5 272 5.15 4 12;290 5 282 5.15 4 12;300 5 292 5.15 4 12;"
    DadosDIN471 = s
End Function

'------------------------------------------------------------------------------
' DIN 472 - Sicherungsringe für Bohrungen (anéis elásticos para furos), tipo
' normal
'
' Fonte: IS 3075 (Part 2):1986 "Circlips - Part 2: For bores", tabela 1
'   (páginas 5 a 8 do PDF). Baseada na DIN 472 (1981).
'   https://law.resource.org/pub/in/bis/S01/is.3075.2.1986.pdf
'   Na linha d1 = 78 o PDF imprime m = 2,85; todas as outras linhas com
'   s = 2,5 têm m = 2,65, então foi usado 2,65 (erro de impressão).
'
'   d1 = diâmetro do furo (nominal); d2 = fundo do canal; m, t, n como acima
'------------------------------------------------------------------------------
'                      d1 d2 m t n
Private Function DadosDIN472() As String
    Dim s As String
    s = s & "8 8.4 0.9 0.2 0.6;9 9.4 0.9 0.2 0.6;10 10.4 1.1 0.2 0.6;11 11.4 1.1 0.2 0.6;12 12.5 1.1 0.25 0.8;13 13.6 1.1 0.3 0.9;14 14.6 1.1 0.3 0.9;15 15.7 1.1 0.35 1.1;"
    s = s & "16 16.8 1.1 0.4 1.2;17 17.8 1.1 0.4 1.2;18 19 1.1 0.5 1.5;19 20 1.1 0.5 1.5;20 21 1.1 0.5 1.5;21 22 1.1 0.5 1.5;22 23 1.1 0.5 1.5;24 25.2 1.3 0.6 1.8;"
    s = s & "25 26.2 1.3 0.6 1.8;26 27.2 1.3 0.6 1.8;28 29.4 1.3 0.7 2.1;30 31.4 1.3 0.7 2.1;31 32.7 1.3 0.85 2.6;32 33.7 1.3 0.85 2.6;34 35.7 1.6 0.85 2.6;35 37 1.6 1 3;"
    s = s & "36 38 1.6 1 3;37 39 1.6 1 3;38 40 1.6 1 3;40 42.5 1.85 1.25 3.8;42 44.5 1.85 1.25 3.8;45 47.5 1.85 1.25 3.8;47 49.5 1.85 1.25 3.8;48 50.5 1.85 1.25 3.8;"
    s = s & "50 53 2.15 1.5 4.5;52 55 2.15 1.5 4.5;55 58 2.15 1.5 4.5;56 59 2.15 1.5 4.5;58 61 2.15 1.5 4.5;60 63 2.15 1.5 4.5;62 65 2.15 1.5 4.5;63 66 2.15 1.5 4.5;"
    s = s & "65 68 2.65 1.5 4.5;68 71 2.65 1.5 4.5;70 73 2.65 1.5 4.5;72 75 2.65 1.5 4.5;75 78 2.65 1.5 4.5;78 81 2.65 1.5 4.5;80 83.5 2.65 1.75 5.3;82 85.5 2.65 1.75 5.3;"
    s = s & "85 88.5 3.15 1.75 5.3;88 91.5 3.15 1.75 5.3;90 93.5 3.15 1.75 5.3;92 95.5 3.15 1.75 5.3;95 98.5 3.15 1.75 5.3;98 101.5 3.15 1.75 5.3;100 103.5 3.15 1.75 5.3;102 106 4.15 2 6;"
    s = s & "105 109 4.15 2 6;108 112 4.15 2 6;110 114 4.15 2 6;112 116 4.15 2 6;115 119 4.15 2 6;120 124 4.15 2 6;125 129 4.15 2 6;130 134 4.15 2 6;"
    s = s & "135 139 4.15 2 6;140 144 4.15 2 6;145 149 4.15 2 6;150 155 4.15 2.5 7.5;155 160 4.15 2.5 7.5;160 165 4.15 2.5 7.5;165 170 4.15 2.5 7.5;170 175 4.15 2.5 7.5;"
    s = s & "175 180 4.15 2.5 7.5;180 185 4.15 2.5 7.5;185 190 4.15 2.5 7.5;190 195 4.15 2.5 7.5;195 200 4.15 2.5 7.5;200 205 4.15 2.5 7.5;210 216 5.15 3 9;220 226 5.15 3 9;"
    s = s & "230 236 5.15 3 9;240 246 5.15 3 9;250 256 5.15 3 9;260 268 5.15 4 12;270 278 5.15 4 12;280 288 5.15 4 12;290 298 5.15 4 12;300 308 5.15 4 12;"
    DadosDIN472 = s
End Function

' Canal para anel: procura o diâmetro nominal na tabela (eixo = DIN 471,
' furo = DIN 472). Devolve d2, m, t e n em mm.
Public Function CanalAnel(ByVal d As Double, ByVal furo As Boolean, d2 As Double, m As Double, _
                          t As Double, n As Double) As Boolean
    Dim dados As String, i As Long, v As Variant
    If furo Then dados = DadosDIN472() Else dados = DadosDIN471()
    Do
        v = LinhaTexto(dados, i)
        If IsEmpty(v) Then Exit Function
        If Abs(v(0) - d) < TOL Then
            If furo Then
                d2 = v(1): m = v(2): t = v(3): n = v(4)
            Else
                d2 = v(2): m = v(3): t = v(4): n = v(5)
            End If
            CanalAnel = True: Exit Function
        End If
        i = i + 1
    Loop
End Function

'------------------------------------------------------------------------------
' DIN 509 - Freistiche (alívios de retífica), formas E e F
'
' Fonte: IS 3428:2009 "Relief grooves", tabela 1 (página 9 do PDF). O
'   prefácio diz que foi elaborada com auxílio da DIN 509:2006.
'   https://law.resource.org/pub/in/bis/S01/is.3428.2009.pdf
'
'   r  = raio do fundo (±0,1)          t1 = profundidade no cilindro (+0,1)
'   t2 = recuo na face, só forma F (+0,05)
'   f  = largura no cilindro (+0,2)    g  = largura de referência (forma F)
'   dmin, dmax = faixa de diâmetros recomendada (acima de dmin até dmax;
'                dmax = 0: sem limite)
'   uso = 0: solicitação normal; 1: maior resistência à fadiga
'   serie = 1 (preferencial) ou 2 (DIN 250)
' Ângulo de saída no cilindro: 15°. Forma F: parede a 8° da face.
'------------------------------------------------------------------------------
'                      r t1 t2 f g dmin dmax uso serie
Private Function DadosDIN509() As String
    Dim s As String
    s = s & "0.2 0.1 0.1 1 0.9 1.6 3 0 2;0.4 0.2 0.1 2 1.1 3 18 0 1;0.6 0.2 0.1 2 1.4 10 18 0 2;"
    s = s & "0.6 0.3 0.2 2.5 2.1 18 80 0 2;0.8 0.3 0.2 2.5 2.3 18 80 0 1;1 0.2 0.1 2.5 1.8 18 50 1 2;"
    s = s & "1 0.4 0.3 4 3.2 80 0 0 2;1.2 0.2 0.1 2.5 2 18 50 1 1;1.2 0.4 0.3 4 3.4 80 0 0 1;"
    s = s & "1.6 0.3 0.2 4 3.1 50 80 1 1;2.5 0.4 0.3 5 4.8 80 125 1 1;4 0.5 0.3 7 6.4 125 0 1 1;"
    DadosDIN509 = s
End Function

Public Function NumDIN509() As Long
    NumDIN509 = 12
End Function

' Linha i da DIN 509 (0 a NumDIN509 - 1): r, t1, t2, f, g, dmin, dmax, uso, serie
Public Function LinhaDIN509(ByVal i As Long) As Variant
    LinhaDIN509 = LinhaTexto(DadosDIN509(), i)
End Function

' Índice da linha com estes r e t1 (-1 se não houver)
Public Function IndiceDIN509(ByVal r As Double, ByVal t1 As Double) As Long
    Dim i As Long, v As Variant
    IndiceDIN509 = -1
    For i = 0 To NumDIN509() - 1
        v = LinhaDIN509(i)
        If Abs(v(0) - r) < 0.001 And Abs(v(1) - t1) < 0.001 Then IndiceDIN509 = i: Exit Function
    Next
End Function

' Escolha automática pelo diâmetro (solicitação normal; série 1 primeiro)
Public Function AlivioAuto(ByVal d As Double) As Long
    Dim i As Long, v As Variant, achou As Long, va As Variant
    achou = -1
    For i = 0 To NumDIN509() - 1
        v = LinhaDIN509(i)
        If v(7) = 0 And d > v(5) + TOL And (v(6) = 0 Or d <= v(6) + TOL) Then
            If achou < 0 Then
                achou = i
            Else
                va = LinhaDIN509(achou)
                If v(8) = 1 And va(8) <> 1 Then achou = i
            End If
        End If
    Next
    If achou < 0 And d > 0 And d <= 1.6 + TOL Then achou = 0
    AlivioAuto = achou
End Function

'------------------------------------------------------------------------------
' DIN 332-1 - Zentrierbohrungen 60° (furos de centro), formas A e B
'
' Fonte: IS 2473:1975 "Dimensions for centre holes" (reafirmada em 2002),
'   alinhada à ISO 866 / ISO 2540, que a DIN 332-1 também segue.
'   Forma A: item 2.1 (página 4 do PDF); forma B: item 2.2 (página 5).
'   Apêndice A (página 7): faixa de diâmetros da peça para cada d.
'   https://law.resource.org/pub/in/bis/S01/is.2473.1975.pdf
'
'   d  = diâmetro do furo piloto      D = diâmetro da boca do cone de 60°
'   t  = profundidade de referência (da face ao fim do piloto)
'   DB, tB = forma B (chanfro de proteção de 120°, D da forma B = DB)
'   pref = 1 preferencial, 0 entre parênteses na norma (evitar)
'   (DB = 0: a forma B não tem este d)
'------------------------------------------------------------------------------
'                      d DA tA DB tB pref
Private Function DadosDIN332() As String
    Dim s As String
    s = s & "0.5 1.06 1 0 0 0;0.63 1.32 1.2 0 0 0;0.8 1.7 1.5 0 0 0;1 2.12 1.9 3.15 2.2 1;"
    s = s & "1.25 2.65 2.3 4 2.7 0;1.6 3.35 2.9 5 3.4 1;2 4.25 3.7 6.3 4.3 1;2.5 5.3 4.6 8 5.4 1;"
    s = s & "3.15 6.7 5.9 10 6.8 1;4 8.5 7.4 12.5 8.6 1;5 10.6 9.2 16 10.8 0;6.3 13.2 11.5 18 12.9 1;"
    s = s & "8 17 14.8 22.4 16.4 0;10 21.2 18.4 28 20.4 1;"
    DadosDIN332 = s
End Function

Public Function NumDIN332() As Long
    NumDIN332 = 14
End Function

Public Function LinhaDIN332(ByVal i As Long) As Variant
    LinhaDIN332 = LinhaTexto(DadosDIN332(), i)
End Function

Public Function IndiceDIN332(ByVal d As Double) As Long
    Dim i As Long, v As Variant
    IndiceDIN332 = -1
    For i = 0 To NumDIN332() - 1
        v = LinhaDIN332(i)
        If Abs(v(0) - d) < 0.001 Then IndiceDIN332 = i: Exit Function
    Next
End Function

' Apêndice A: d pelo diâmetro da peça. Acima de 80 mm a norma escolhe pelo
' peso da peça (6,3 até 1600 kg; 10 até 4000 kg): aqui fica 6,3.
Public Function CentroAuto(ByVal dPeca As Double) As Double
    If dPeca <= 4 + TOL Then
        CentroAuto = 0.5
    ElseIf dPeca <= 6 + TOL Then
        CentroAuto = 0.8
    ElseIf dPeca <= 10 + TOL Then
        CentroAuto = 1
    ElseIf dPeca <= 16 + TOL Then
        CentroAuto = 1.6
    ElseIf dPeca <= 40 + TOL Then
        CentroAuto = 2.5
    ElseIf dPeca <= 80 + TOL Then
        CentroAuto = 4
    Else
        CentroAuto = 6.3
    End If
End Function

'==============================================================================
' FASE 3
'==============================================================================

'------------------------------------------------------------------------------
' ISO 14 - Estriados retos (straight-sided splines), centragem interna
'
' Fonte: IS 2327:1993 "Straight-sided splines for cylindrical shafts with
'   internal centering", tabela 1 (pág. 1 da norma, pág. 6 do PDF). O
'   prefácio diz que é idêntica à ISO 14:1982.
'   https://archive.org/details/gov.in.is.2327.1993
'
'   d = diâmetro menor (centragem)   N = número de estrias
'   D = diâmetro maior               B = largura da estria
'   serie = 0 leve, 1 média.  Designação: N x d x D
'------------------------------------------------------------------------------
'                      d N D B serie
Private Function DadosISO14() As String
    Dim s As String
    s = s & "23 6 26 6 0;26 6 30 6 0;28 6 32 7 0;32 8 36 6 0;36 8 40 7 0;42 8 46 8 0;46 8 50 9 0;52 8 58 10 0;"
    s = s & "56 8 62 10 0;62 8 68 12 0;72 10 78 12 0;82 10 88 12 0;92 10 98 14 0;102 10 108 16 0;112 10 120 18 0;11 6 14 3 1;"
    s = s & "13 6 16 3.5 1;16 6 20 4 1;18 6 22 5 1;21 6 25 5 1;23 6 28 6 1;26 6 32 6 1;28 6 34 7 1;32 8 38 6 1;"
    s = s & "36 8 42 7 1;42 8 48 8 1;46 8 54 9 1;52 8 60 10 1;56 8 65 10 1;62 8 72 12 1;72 10 82 12 1;82 10 92 12 1;"
    s = s & "92 10 102 14 1;102 10 112 16 1;112 10 125 18 1;"
    DadosISO14 = s
End Function

Public Function NumISO14() As Long
    NumISO14 = 35
End Function

' Linha i (0 a NumISO14 - 1): d, N, D, B, serie
Public Function LinhaISO14(ByVal i As Long) As Variant
    LinhaISO14 = LinhaTexto(DadosISO14(), i)
End Function

' Eixo: linha com D = diâmetro do eixo; furo: linha com d = furo. Procura
' primeiro na série pedida, depois na outra. Devolve -1 se não achar.
Public Function ISO14Auto(ByVal dPeca As Double, ByVal furo As Boolean, ByVal serie As Long) As Long
    Dim i As Long, v As Variant, passo As Long, s As Long
    ISO14Auto = -1
    For passo = 0 To 1
        If passo = 0 Then s = serie Else s = 1 - serie
        For i = 0 To NumISO14() - 1
            v = LinhaISO14(i)
            If v(4) = s Then
                If furo Then
                    If Abs(v(0) - dPeca) < TOL Then ISO14Auto = i: Exit Function
                Else
                    If Abs(v(2) - dPeca) < TOL Then ISO14Auto = i: Exit Function
                End If
            End If
        Next
    Next
End Function

'------------------------------------------------------------------------------
' DIN 5480 - Estriados de evolvente, ângulo de pressão 30°
'
' Fonte: IS 3665:1966 "Dimensions for involute sided splines" (reafirmada em
'   2005), tabelas 1 a 11 (págs. 19 a 29 do PDF). O prefácio diz que é
'   baseada no projeto DIN 5480-1964, folhas 1 a 14.
'   https://law.resource.org/pub/in/bis/S01/is.3665.1966.pdf
'
'   Fórmulas (itens 5.2 a 5.8 da norma), m = módulo, z = número de dentes:
'     d1 = diâmetro de referência (maior do cubo)   xm = (d1 - m.z - 1,1m) / 2
'     d2 = d1 - 2m (menor do cubo)                  d3 = d1 - 0,2m (maior do eixo)
'     d4 = d1 - 2,2m (menor do eixo)                d0 = m.z (primitivo)
'     espessura = vão no primitivo = m.pi/2 + 2.xm.tan 30°
'   xm fica entre -0,05m e +0,45m. Cada tabela abaixo lista d1 e z (e 1 nas
'   medidas entre parênteses na norma, "não preferenciais"); todas as linhas
'   foram conferidas pela faixa de xm.
'------------------------------------------------------------------------------
Public Function ModulosDIN5480() As Variant
    ModulosDIN5480 = Array(1, 1.25, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10)
End Function

Private Function IS3665M1() As String
    Dim s As String
    s = s & "8 6;10 8;12 10;15 13;17 15;18 16;20 18;22 20;25 24;28 26;30 28;32 30;"
    s = s & "35 34;37 36;38 36;40 38;42 40;"
    IS3665M1 = s
End Function

Private Function IS3665M1_25() As String
    Dim s As String
    s = s & "10 6;12 8;15 10;17 12;18 13;20 14;22 16;25 18;28 21;30 22;32 24;35 26;"
    s = s & "37 28;38 29;40 30;42 32;45 34;47 36;48 37;50 38;52 40 1;"
    IS3665M1_25 = s
End Function

Private Function IS3665M1_5() As String
    Dim s As String
    s = s & "12 6;15 8;17 10;18 10;20 12;22 13;25 15;28 17;30 18;32 20;35 22;37 23;"
    s = s & "38 24;40 25;42 26;45 28;47 30;48 30;50 32;52 33 1;55 35;58 37 1;60 38;62 40 1;"
    IS3665M1_5 = s
End Function

Private Function IS3665M2() As String
    Dim s As String
    s = s & "15 6;17 7;18 7;20 8;22 9;25 11;28 12;30 14;32 14;35 16;37 17;38 18;"
    s = s & "40 18;42 20;45 21;47 22;48 22;50 24;52 24 1;55 26;58 28 1;60 28;62 30 1;65 31;"
    s = s & "68 32 1;70 34;72 34 1;75 36;78 38 1;80 38;82 40 1;"
    IS3665M2 = s
End Function

Private Function IS3665M2_5() As String
    Dim s As String
    s = s & "20 6;22 7;25 8;28 10;30 10;32 11;35 12;37 13;38 14;40 14;42 15;45 16;"
    s = s & "47 17;48 18;50 18;52 19 1;55 20;58 22 1;60 22;62 23 1;65 24;68 26 1;70 26;72 27 1;"
    s = s & "75 28;78 30 1;80 30;82 31 1;85 32;88 34 1;90 34;92 35 1;95 36;98 38 1;100 38;105 40;"
    IS3665M2_5 = s
End Function

Private Function IS3665M3() As String
    Dim s As String
    s = s & "22 6;25 7;28 8;30 8;32 9;35 10;37 11;38 11;40 12;42 12;45 14;47 14;"
    s = s & "48 14;50 15;52 16 1;55 17;58 18 1;60 18;62 19 1;65 20;68 21 1;70 22;72 22 1;75 24;"
    s = s & "78 24 1;80 25;82 26 1;85 27;88 28 1;90 28;92 29 1;95 30;98 31 1;100 32;105 34;110 35;"
    s = s & "120 38;130 42;140 45;150 48;"
    IS3665M3 = s
End Function

Private Function IS3665M4() As String
    Dim s As String
    s = s & "32 6;35 7;37 8;38 8;40 8;42 9;45 10;47 10;48 10;50 11;52 11 1;55 12;"
    s = s & "58 13 1;60 14;62 14 1;65 15;68 16 1;70 16;72 16 1;75 17;78 18 1;80 18;82 19 1;85 20;"
    s = s & "88 20 1;90 21;92 22 1;95 22;98 23 1;100 24;105 25;110 26;120 28;130 31;140 34;150 36;"
    s = s & "160 38;170 41;"
    IS3665M4 = s
End Function

Private Function IS3665M5() As String
    Dim s As String
    s = s & "40 6;42 7;45 7;47 8;48 8;50 8;52 9 1;55 9;58 10 1;60 10;62 11 1;65 11;"
    s = s & "68 12 1;70 12;72 13 1;75 14;78 14 1;80 14;82 15 1;85 16;88 16 1;90 16;92 17 1;95 18;"
    s = s & "98 18 1;100 18;105 20;110 21;120 22;130 24;140 26;150 28;160 30;170 32;180 34;190 36;"
    s = s & "200 38;210 40;220 42;240 46;250 48;260 50;280 54;"
    IS3665M5 = s
End Function

Private Function IS3665M6() As String
    Dim s As String
    s = s & "48 6;50 7;52 7 1;55 8;58 8 1;60 8;62 9 1;65 9;68 10 1;70 10;72 10 1;75 11;"
    s = s & "78 12 1;80 12;82 12 1;85 13;88 13 1;90 14;92 14 1;95 14;98 15 1;100 15;105 16;110 17;"
    s = s & "120 18;130 20;140 22;150 24;160 25;170 27;180 28;190 30;200 32;210 34;220 35;240 38;"
    s = s & "250 40;260 42;280 45;"
    IS3665M6 = s
End Function

Private Function IS3665M8() As String
    Dim s As String
    s = s & "60 6;65 7;70 7;75 8;80 8;85 9;90 10;95 10;100 11;105 12;110 12;120 14;"
    s = s & "130 15;140 16;150 17;160 18;170 20;180 21;190 22;200 24;210 25;220 26;240 28;250 30;"
    s = s & "260 31;280 34;300 36;320 38;340 41;360 44;380 46;400 48;420 51;440 54;450 55;460 56;"
    s = s & "480 58;500 61;"
    IS3665M8 = s
End Function

Private Function IS3665M10() As String
    Dim s As String
    s = s & "80 6;85 7;90 7;95 8;100 8;105 9;110 9;120 10;130 12;140 12;150 14;160 14;"
    s = s & "170 16;180 16;190 18;200 18;210 20;220 20;240 22;250 24;260 24;280 26;300 28;320 30;"
    s = s & "340 32;360 34;380 36;400 38;420 40;440 42;450 44;460 44;480 46;500 48;"
    IS3665M10 = s
End Function

Private Function TabelaModulo(ByVal k As Long) As String
    Dim s As String
    Select Case k
        Case 0: s = IS3665M1()
        Case 1: s = IS3665M1_25()
        Case 2: s = IS3665M1_5()
        Case 3: s = IS3665M2()
        Case 4: s = IS3665M2_5()
        Case 5: s = IS3665M3()
        Case 6: s = IS3665M4()
        Case 7: s = IS3665M5()
        Case 8: s = IS3665M6()
        Case 9: s = IS3665M8()
        Case 10: s = IS3665M10()
    End Select
    TabelaModulo = s
End Function

Private Function IndiceModulo(ByVal m As Double) As Long
    Dim v As Variant, k As Long
    v = ModulosDIN5480()
    IndiceModulo = -1
    For k = 0 To UBound(v)
        If Abs(v(k) - m) < 0.001 Then IndiceModulo = k: Exit Function
    Next
End Function

' z da tabela para d1 e m (0 se a combinação não estiver na tabela)
Public Function DIN5480Z(ByVal d1 As Double, ByVal m As Double, Optional naoPref As Boolean) As Long
    Dim k As Long, i As Long, v As Variant, dados As String
    k = IndiceModulo(m)
    If k < 0 Then Exit Function
    dados = TabelaModulo(k)
    Do
        v = LinhaTexto(dados, i)
        If IsEmpty(v) Then Exit Function
        If Abs(v(0) - d1) < TOL Then
            DIN5480Z = v(1)
            naoPref = (UBound(v) >= 2)
            Exit Function
        End If
        i = i + 1
    Loop
End Function

' z pela fórmula quando d1 x m não está na tabela: menor z com xm <= 0,45m
Public Function DIN5480ZFormula(ByVal d1 As Double, ByVal m As Double) As Long
    DIN5480ZFormula = -Int(-(d1 / m - 2 - 0.000001))
End Function

' Módulo automático: entre os módulos cuja tabela tem este d1, o de z mais
' perto de 18 (convenção desta macro). 0 se nenhum.
Public Function DIN5480ModuloAuto(ByVal d1 As Double) As Double
    Dim v As Variant, k As Long, z As Long, melhor As Long
    v = ModulosDIN5480()
    melhor = 9999
    For k = 0 To UBound(v)
        z = DIN5480Z(d1, CDbl(v(k)))
        If z > 0 Then
            If Abs(z - 18) < melhor Then melhor = Abs(z - 18): DIN5480ModuloAuto = v(k)
        End If
    Next
End Function

'------------------------------------------------------------------------------
' DIN 748 - Pontas de eixo cilíndricas, e pontas cônicas 1:10 com pino roscado
'
' Fonte: IS 3688:1990 "Power transmission - Shafts - Dimensions for cylindrical
'   and 1/10 conical shaft ends" (reafirmada em 2006), idêntica à ISO/R 775:1969
'   segundo o prefácio. A DIN 748-1 (cilíndricas) e as DIN 1448 / 1449 (cônicas
'   longas / curtas) seguem a ISO/R 775.
'   https://law.resource.org/pub/in/bis/S01/is.3688.1990.pdf
'   Cilíndricas: item 2.1 (pág. 7 do PDF). Cônicas: itens 3.1.1 (pág. 11),
'   3.1.2 (pág. 13) e 3.2 (pág. 15).
'
'   Cilíndrica:  d1, tolerância (1 = j6, 2 = k6, 3 = m6), l1 da série longa,
'                l1 da série curta (0 = não há)
'   Cônica 1:10: d1 (Ø maior do cone), l1 l2 l3 da série longa, l1 l2 l3 da
'                curta (0 = não há), rosca externa d3 e passo (0 = grosso)
'   l1 = comprimento total, l2 = cone, l3 = pino roscado (l1 = l2 + l3).
'   d2 da norma (Ø no meio do cone) = d1 - l2 / 20, conferido em todas as linhas.
'------------------------------------------------------------------------------
Private Function DadosDIN748() As String
    Dim s As String
    s = s & "6 1 16 0;7 1 16 0;8 1 20 0;9 1 20 0;10 1 23 20;11 1 23 20;12 1 30 25;14 1 30 25;16 1 40 28;18 1 40 28;"
    s = s & "19 1 40 28;20 1 50 36;22 1 50 36;24 1 50 36;25 1 60 42;28 1 60 42;30 1 80 58;32 2 80 58;35 2 80 58;38 2 80 58;"
    s = s & "40 2 110 82;42 2 110 82;45 2 110 82;48 2 110 82;50 2 110 82;55 3 110 82;56 3 110 82;60 3 140 105;63 3 140 105;65 3 140 105;"
    s = s & "70 3 140 105;71 3 140 105;75 3 140 105;80 3 170 130;85 3 170 130;90 3 170 130;95 3 170 130;100 3 210 165;110 3 210 165;120 3 210 165;"
    s = s & "125 3 210 165;130 3 250 200;140 3 250 200;150 3 250 200;160 3 300 240;170 3 300 240;180 3 300 240;190 3 350 280;200 3 350 280;220 3 350 280;"
    s = s & "240 3 410 330;250 3 410 330;260 3 410 330;280 3 470 380;300 3 470 380;320 3 470 380;340 3 550 450;360 3 550 450;380 3 550 450;400 3 650 540;"
    s = s & "420 3 650 540;440 3 650 540;450 3 650 540;460 3 650 540;480 3 650 540;500 3 650 540;530 3 800 680;560 3 800 680;600 3 800 680;630 3 800 680;"
    DadosDIN748 = s
End Function

Private Function DadosCone110() As String
    Dim s As String
    s = s & "6 16 10 6 0 0 0 4 0;7 16 10 6 0 0 0 4 0;8 20 12 8 0 0 0 6 0;9 20 12 8 0 0 0 6 0;10 23 15 8 0 0 0 6 0;11 23 15 8 0 0 0 6 0;12 30 18 12 0 0 0 8 1;14 30 18 12 0 0 0 8 1;"
    s = s & "16 40 28 12 28 16 12 10 1.25;18 40 28 12 28 16 12 10 1.25;19 40 28 12 28 16 12 10 1.25;20 50 36 14 36 22 14 12 1.25;22 50 36 14 36 22 14 12 1.25;24 50 36 14 36 22 14 12 1.25;25 60 42 18 42 24 18 16 1.5;28 60 42 18 42 24 18 16 1.5;"
    s = s & "30 80 58 22 58 36 22 20 1.5;32 80 58 22 58 36 22 20 1.5;35 80 58 22 58 36 22 20 1.5;38 80 58 22 58 36 22 24 2;40 110 82 28 82 54 28 24 2;42 110 82 28 82 54 28 24 2;45 110 82 28 82 54 28 30 2;48 110 82 28 82 54 28 30 2;"
    s = s & "50 110 82 28 82 54 28 36 3;55 110 82 28 82 54 28 36 3;56 110 82 28 82 54 28 36 3;60 140 105 35 105 70 35 42 3;63 140 105 35 105 70 35 42 3;65 140 105 35 105 70 35 42 3;70 140 105 35 105 70 35 48 3;71 140 105 35 105 70 35 48 3;"
    s = s & "75 140 105 35 105 70 35 48 3;80 170 130 40 130 90 40 56 4;85 170 130 40 130 90 40 56 4;90 170 130 40 130 90 40 64 4;95 170 130 40 130 90 40 64 4;100 210 165 45 165 120 45 72 4;110 210 165 45 165 120 45 80 4;120 210 165 45 165 120 45 90 4;"
    s = s & "125 210 165 45 165 120 45 90 4;130 250 200 50 200 150 50 100 4;140 250 200 50 200 150 50 100 4;150 250 200 50 200 150 50 110 4;160 300 240 60 240 180 60 125 4;170 300 240 60 240 180 60 125 4;180 300 240 60 240 180 60 140 6;190 350 280 70 280 210 70 140 6;"
    s = s & "200 350 280 70 280 210 70 160 6;220 350 280 70 280 210 70 160 6;240 410 330 80 0 0 0 180 6;250 410 330 80 0 0 0 180 6;260 410 330 80 0 0 0 200 6;280 470 380 90 0 0 0 220 6;300 470 380 90 0 0 0 220 6;320 470 380 90 0 0 0 250 6;"
    s = s & "340 550 450 100 0 0 0 280 6;360 550 450 100 0 0 0 280 6;380 550 450 100 0 0 0 300 6;400 650 540 110 0 0 0 320 6;420 650 540 110 0 0 0 320 6;440 650 540 110 0 0 0 350 6;450 650 540 110 0 0 0 350 6;460 650 540 110 0 0 0 380 6;"
    s = s & "480 650 540 110 0 0 0 380 6;500 650 540 110 0 0 0 420 6;530 800 680 120 0 0 0 420 6;560 800 680 120 0 0 0 450 6;600 800 680 120 0 0 0 500 6;630 800 680 120 0 0 0 550 6;"
    DadosCone110 = s
End Function

Public Function NumDIN748() As Long
    NumDIN748 = 70
End Function

' Linha i (0 a NumDIN748 - 1): d1, tol, l1 longa, l1 curta
Public Function LinhaDIN748(ByVal i As Long) As Variant
    LinhaDIN748 = LinhaTexto(DadosDIN748(), i)
End Function

' Linha i (mesma ordem de d1): d1, l1 l2 l3 longa, l1 l2 l3 curta, d3, passo
Public Function LinhaCone110(ByVal i As Long) As Variant
    LinhaCone110 = LinhaTexto(DadosCone110(), i)
End Function

Public Function IndiceDIN748(ByVal d1 As Double) As Long
    Dim i As Long, v As Variant
    IndiceDIN748 = -1
    For i = 0 To NumDIN748() - 1
        v = LinhaDIN748(i)
        If Abs(v(0) - d1) < TOL Then IndiceDIN748 = i: Exit Function
    Next
End Function

' Maior d1 da tabela menor que o Ø do eixo (igual = True aceita d1 = Ø).
' curta = True só aceita linhas que tenham a série curta. -1 se nenhuma.
Public Function DIN748Auto(ByVal d As Double, ByVal igual As Boolean, ByVal curta As Boolean, ByVal cone As Boolean) As Long
    Dim i As Long, v As Variant, ok As Boolean
    DIN748Auto = -1
    For i = 0 To NumDIN748() - 1
        If cone Then v = LinhaCone110(i) Else v = LinhaDIN748(i)
        If igual Then ok = (v(0) <= d + TOL) Else ok = (v(0) < d - TOL)
        If ok And curta Then
            If cone Then ok = (v(4) > 0) Else ok = (v(3) > 0)
        End If
        If ok Then DIN748Auto = i
    Next
End Function

Public Function ToleranciaDIN748(ByVal codigo As Long) As String
    ToleranciaDIN748 = Choose(codigo, "j6", "k6", "m6")
End Function

'==============================================================================
' FASE 5
'==============================================================================

'------------------------------------------------------------------------------
' O-rings ISO 3601-1 / DIN 3771 (seções 1,80 / 2,65 / 3,55 / 5,30 / 7,00) e
' seus canais
'------------------------------------------------------------------------------
' A ISO 3601-2 e a DIN 3771-5 são pagas. A fonte pública é a norma indiana
' que segue a mesma série métrica de o-rings:
'   IS 9975 (Part 1):1981 "Specification for 'O' rings - Dimensions"
'     https://law.resource.org/pub/in/bis/S08/is.9975.1.1981.pdf
'   IS 9975 (Part 3):1984 "Seal housing dimensions, tolerances and design
'     criteria for standard applications" (reafirmada em 2009; feita a partir
'     da ISO/DP 3601-2 e da BS 1806)
'     https://law.resource.org/pub/in/bis/S08/is.9975.3.1984.pdf
'
' Tabela 1 da parte 3 (PDF pp. 4 a 7): faixa de diâmetros em que cada o-ring
' trabalha dentro dos critérios de estiramento e compressão da norma.
'   d2 d1   d4 min  d4 max   d8 min  d8 max
'   d4 = furo do cilindro (o-ring no canal do pistão = canal no eixo)
'   d8 = haste (o-ring no canal do mancal = canal no furo)
' O texto do PDF vem de reconhecimento de caracteres e tem erros de impressão.
' Os valores foram conferidos por ajuste contínuo em cada coluna; 33 valores
' fora da curva foram corrigidos (quase todos por um dígito trocado, como
' 31,36 -> 81,36) e conferidos nas imagens das páginas. Os dois exemplos do
' anexo A (d8 98,67-100,31 para 5,30 x 100 e d4 97,14-99,37 para
' 5,30 x 87,5) batem com a tabela.
Private Function DadosORing() As String
    Dim s As String
    s = s & "1.8 8 11.05 11.19 8.16 8.29;1.8 8.5 11.55 11.79 8.62 8.79;1.8 9 12.06 12.26 9.09 9.28;1.8 9.5 12.56 12.8 9.55 9.78;1.8 10 13.06 13.34 10.01 10.28;1.8 10.6 13.67 13.97 10.86 10.87;1.8 11.2 14.27 14.62 11.43 11.47;1.8 11.8 14.88 15.26 12 12.06;"
    s = s & "1.8 12.5 15.58 16.01 12.66 12.76;1.8 13.2 16.28 16.77 13.32 13.46;1.8 14 17.08 17.36 14.07 14.26;1.8 15 18.09 18.41 15.02 15.26;1.8 16 19.09 19.47 15.96 16.26;1.8 17 20.1 20.52 16.91 17.26;2.65 14 18.54 18.74 14.25 14.42;2.65 15 19.55 19.79 15.2 15.41;"
    s = s & "2.65 16 20.55 20.85 16.14 16.41;2.65 17 21.56 21.9 17 17.4;2.65 18 22.56 22.96 18.03 18.41;2.65 19 23.57 24.01 18.98 19.4;2.65 20 24.57 25.07 19.92 20.4;2.65 21.2 25.78 26.33 21.06 21.59;2.65 22.4 26.99 27.59 22.19 22.78;2.65 23.6 28.19 28.86 23.32 23.98;"
    s = s & "2.65 25 29.6 30.34 24.65 25.37;2.65 26.5 31.1 31.91 26.39 26.86;2.65 28 32.62 33.48 27.83 28.34;2.65 30 34.63 35.59 29.74 30.34;2.65 31.5 36.15 37.16 31.19 31.82;2.65 32.5 37.16 38.21 32.15 32.81;2.65 33.5 38.16 39.27 33.1 33.81;2.65 34.5 39.17 40.32 34.06 34.8;"
    s = s & "2.65 35.5 40.18 41.37 35.02 35.79;2.65 36.5 41.19 42.42 35.96 36.78;2.65 37.5 42.2 43.47 36.94 37.77;2.65 38.7 43.41 44.73 38.09 38.96;3.55 18 24.1 24.24 18.4 18.59;3.55 19 25.11 25.29 19.35 19.58;3.55 20 26.11 26.35 20.29 20.58;3.55 21.2 27.32 27.61 21.43 21.77;"
    s = s & "3.55 22.4 28.53 28.87 22.56 22.96;3.55 23.6 29.73 30.14 23.69 24.16;3.55 25 31.13 31.62 25.02 25.55;3.55 26.5 32.64 33.19 26.78 27.04;3.55 28 34.16 34.76 28.22 28.52;3.55 30 36.17 36.87 30.14 30.52;3.55 31.5 37.69 38.44 31.58 32;3.55 32.5 38.7 39.49 32.54 32.99;"
    s = s & "3.55 33.5 39.7 40.55 33.49 33.99;3.55 34.5 40.71 41.6 34.45 34.98;3.55 35.5 41.72 42.65 35.41 35.97;3.55 36.5 42.73 43.7 36.37 36.96;3.55 37.5 43.74 44.75 37.33 37.95;3.55 38.7 44.95 46.01 38.48 39.14;3.55 40 46.26 46.9 39.72 40.43;3.55 41.2 47.47 48.23 40.87 41.62;"
    s = s & "3.55 42.5 48.78 49.59 42.12 42.91;3.55 43.7 49.98 50.83 43.26 44.1;3.55 45 51.29 52.19 44.51 45.39;3.55 46.2 52.5 53.44 45.66 46.5;3.55 47.5 53.81 54.79 46.9 47.87;3.55 48.7 55.02 56.04 48.05 49.06;3.55 50 56.33 57.4 49.3 50.36;3.55 51.5 57.84 58.96 50.74 51.85;"
    s = s & "3.55 53 59.35 60.53 52.17 53.34;3.55 54.5 60.87 62.08 53.62 54.82;3.55 56 62.38 63.64 55.05 56.31;3.55 58 64.39 65.73 56.96 58.3;3.55 60 66.41 67.81 58.88 60.28;3.55 61.5 67.92 69.38 61.01 61.77;3.55 63 69.43 70.94 62.46 63.26;3.55 65 71.45 73.02 64.39 65.24;"
    s = s & "3.55 67 73.46 75.11 66.32 67.2;3.55 69 75.48 77.19 68.26 69.21;3.55 71 77.5 79.27 70.2 71.19;3.55 73 79.51 81.36 72.13 73.18;3.55 75 81.53 83.44 74.87 75.16;3.55 77.5 84.04 86.05 76.48 77.65;3.55 80 86.56 88.66 78.9 80.14;3.55 82.5 89.08 91.26 81.33 82.62;"
    s = s & "3.55 85 91.6 93.86 83.74 85.1;3.55 87.5 94.12 96.47 86.16 87.58;3.55 90 96.64 99.07 88.58 90.06;3.55 92.5 99.16 101.68 91 92.54;3.55 95 101.68 104.28 93.42 95.02;3.55 97.5 104.2 106.88 95.84 97.5;3.55 100 106.71 108.51 98.25 99.99;3.55 103 109.74 111.6 101.16 102.96;"
    s = s & "3.55 106 112.76 114.69 104.6 105.94;3.55 109 115.78 117.79 106.96 108.92;3.55 112 118.8 120.89 109.86 111.9;3.55 115 121.81 123.99 112.76 114.88;3.55 118 124.83 127.09 115.66 117.86;3.55 122 128.86 131.22 119.52 121.84;3.55 125 131.89 134.31 122.44 124.81;3.55 128 134.91 137.41 126.7 127.79;"
    s = s & "3.55 132 138.94 141.54 130.61 131.76;3.55 136 142.96 145.68 134.51 135.74;3.55 140 146.99 149.8 138.42 139.71;3.55 145 152.03 154.96 143.31 144.67;3.55 150 157.06 160.13 148.19 149.64;3.55 155 162.1 165.29 153.08 154.6;3.55 160 167.13 170.46 157.96 159.57;3.55 165 172.17 175.62 162.84 164.53;"
    s = s & "3.55 170 177.2 180.79 167.72 169.5;3.55 175 182.23 185.94 172.61 174.46;3.55 180 187.26 191.11 177.49 179.43;3.55 185 192.29 196.28 182.38 184.42;3.55 190 197.33 201.44 187.27 189.38;3.55 195 202.36 206.61 192.15 194.35;3.55 200 207.4 211.77 197.03 199.31;5.3 40 49.28 49.88 40.1 40.75;"
    s = s & "5.3 41.2 50.48 51.13 41.25 41.94;5.3 42.5 51.79 52.49 42.5 43.23;5.3 43.7 53 53.73 43.65 44.42;5.3 45 54.31 55.09 44.89 45.71;5.3 46.2 55.52 56.34 46.04 46.9;5.3 47.5 56.89 57.69 47.29 48.19;5.3 48.7 58.04 58.74 48.43 49.38;5.3 50 59.35 60.3 49.68 50.68;"
    s = s & "5.3 51.5 60.86 61.86 51.12 52.17;5.3 53 62.37 63.43 52.55 53.66;5.3 54.5 63.89 64.98 54 55.14;5.3 56 65.4 66.54 55.43 56.63;5.3 58 67.41 68.73 57.34 58.62;5.3 60 69.43 70.71 59.26 60.6;5.3 61.5 70.94 72.28 61.42 62.09;5.3 63 72.45 73.84 62.87 63.58;"
    s = s & "5.3 65 74.47 75.92 64.81 65.56;5.3 67 76.48 78.01 66.74 67.55;5.3 69 78.5 80.09 68.68 69.53;5.3 71 80.52 82.17 70.62 71.51;5.3 73 82.53 84.26 72.55 73.5;5.3 75 84.55 86.34 74.49 75.48;5.3 77.5 87.06 88.95 76.9 77.97;5.3 80 89.58 91.56 79.32 80.46;"
    s = s & "5.3 82.5 92.1 94.16 81.74 82.94;5.3 85 94.62 96.76 84.16 85.42;5.3 87.5 97.14 99.37 86.58 87.9;5.3 90 99.66 101.97 89 90.38;5.3 92.5 102.18 104.58 91.42 92.86;5.3 95 104.7 107.18 93.84 95.34;5.3 97.5 107.22 109.78 96.26 97.82;5.3 100 109.73 111.41 98.67 100.31;"
    s = s & "5.3 103 112.76 114.5 101.58 103.28;5.3 106 115.78 117.59 104.48 106.26;5.3 109 118.8 120.69 107.38 109.24;5.3 112 121.81 123.79 110.27 112.22;5.3 115 124.83 126.69 113.17 115.2;5.3 118 127.85 129.99 116.07 118.18;5.3 122 131.88 134.12 119.94 122.14;5.3 125 134.91 137.21 122.26 125.13;"
    s = s & "5.3 128 137.93 140.31 127.16 128.11;5.3 132 141.96 144.44 131.06 132.08;5.3 136 145.98 148.58 134.96 136.06;5.3 140 150.01 152.7 138.87 140.04;5.3 145 155.05 157.86 143.76 144.99;5.3 150 160.08 163.03 148.64 149.94;5.3 155 165.12 168.19 153.53 154.92;5.3 160 170.15 173.36 158.41 159.89;"
    s = s & "5.3 165 175.19 178.52 163.3 164.85;5.3 170 180.21 183.69 168.18 169.82;5.3 175 185.25 188.84 173.07 174.78;5.3 180 190.28 194.01 177.94 179.75;5.3 185 195.31 199.18 182.83 184.74;5.3 190 200.35 204.34 187.72 189.7;5.3 195 205.38 209.51 192.6 194.67;5.3 200 210.42 214.67 197.49 199.63;"
    s = s & "5.3 206 216.46 218.82 203.35 205.59;5.3 212 222.5 224.96 209.21 211.55;5.3 218 228.54 231.1 215.06 217.51;5.3 224 234.5 237.24 220.92 223.47;5.3 230 240.62 243.38 226.78 229.43;5.3 236 246.66 249.52 232.64 235.39;5.3 243 253.69 256.09 239.47 242.35;5.3 250 260.74 263.84 246.31 249.3;"
    s = s & "5.3 258 268.79 272.03 256.83 257.26;5.3 265 275.84 279.19 263.74 264.21;5.3 272 282.88 286.36 270.64 271.17;5.3 280 290.94 294.54 278.54 279.11;5.3 290 301 304.78 288.4 289.05;5.3 300 311.07 315 298.26 298.9;5.3 307 318.1 322.17 305.16 305.94;5.3 315 326.15 330.36 313.05 313.89;"
    s = s & "5.3 325 336.22 340.59 322.93 323.8;5.3 335 346.28 350.83 332.79 333.77;5.3 345 356.34 361.06 342.65 343.7;5.3 355 366.41 371.29 352.51 353.64;5.3 365 376.47 381.53 362.37 363.58;5.3 375 386.56 391.77 372.23 373.52;5.3 387 398.61 404.03 384.07 385.48;5.3 400 411.68 417.35 396.39 398.36;"
    s = s & "7 206 219.42 221.78 203.62 205.89;7 212 225.46 227.93 209.48 211.85;7 218 231.5 234.06 215.34 217.81;7 224 237.54 240.2 221.2 223.77;7 230 243.58 246.34 227.06 229.73;7 236 249.62 252.48 232.92 235.69;7 243 256.65 259.65 239.75 242.65;7 250 263.7 267.37 248.77 249.6;"
    s = s & "7 258 271.75 274.99 257.14 257.56;7 265 278.8 282.15 264.05 264.51;7 272 285.84 289.32 270.95 271.47;7 280 293.9 299.5 278.85 279.41;7 290 303.96 307.74 288.71 289.33;7 300 314.05 317.96 298.58 299.28;7 307 321.06 325.13 305.4 306.24;7 315 329.11 333.32 313.36 314.19;"
    s = s & "7 325 339.18 343.55 323.24 324.13;7 335 349.24 353.79 333.1 334.07;7 345 359.3 363.03 342.96 344.01;7 355 369.37 374.25 352.82 353.94;7 365 379.43 384.49 362.68 363.88;7 375 389.49 394.13 372.54 373.82;7 387 401.56 406.16 384.38 385.74;7 400 414.64 419.31 397.2 398.66;"
    s = s & "7 412 426.71 428.51 409.03 410.6;7 425 439.79 441.69 421.85 423.52;7 437 451.87 453.85 433.69 435.44;7 450 464.95 467.03 446.51 448.36;7 462 477.02 479.2 458.34 460.29;7 475 490.1 492.37 471.16 473.21;7 487 502.16 504.54 482.9 485.14;7 500 515.24 517.72 495.8 498.06;"
    s = s & "7 515 530.33 532.93 510.6 512.99;7 530 545.42 548.14 523.39 527.9;7 545 560.51 563.35 540.18 542.81;7 560 575.6 578.55 554.9 557.72;7 580 596.77 598.83 574.6 577.6;7 600 615.84 619.11 594.4 597.48;7 615 630.91 634.33 609.18 612.4;7 630 646 649.54 623.97 627.31;"
    s = s & "7 650 666.12 669.81 643.69 647.2;7 670 686.24 690.09 663.4 667.08;"
    DadosORing = s
End Function

Public Function NumORing() As Long
    NumORing = 234
End Function

' Linha i (0 a NumORing - 1): d2, d1, d4 min, d4 max, d8 min, d8 max
Public Function LinhaORing(ByVal i As Long) As Variant
    LinhaORing = LinhaTexto(DadosORing(), i)
End Function

' Tabelas 2, 3 e 5 da parte 3 (PDF pp. 8 e 12), por seção d2:
'   b1 = largura do canal radial (+0,25)
'   t1 = profundidade radial: pistão (canal no eixo) / haste (canal no furo)
'   C  = folga diametral máxima (até 10 MPa, borracha 70 IRHD)
'   r1 = raio de canto (fundo do canal); r2 (0,1-0,4, quebra da borda) não é feito
'   Z  = chanfro de entrada mínimo (15 a 20 graus), tabela 3
'   t3 / b2 = profundidade / largura do canal axial (de face), tabela 5
' Na tabela 5 o PDF imprime t3 = 6,72 para d2 = 7,00, mais que 7,00 x 0,96;
' as outras linhas dão aperto de 18 a 29 %, o que leva a 5,72 (erro de
' impressão; o mesmo PDF imprime "6.30" no lugar de 5,30 nesta tabela).
'                    d2    b1   t1 pist  t1 haste  C     r1   Z    t3    b2
Public Function SecaoORing(ByVal d2 As Double) As Variant
    Select Case Round(d2 * 100)
        Case 180: SecaoORing = Array(1.8, 2.4, 1.38, 1.42, 0.13, 0.5, 1.1, 1.28, 2.6)
        Case 265: SecaoORing = Array(2.65, 3.6, 2.07, 2.15, 0.13, 0.5, 1.5, 1.97, 3.8)
        Case 355: SecaoORing = Array(3.55, 4.8, 2.74, 2.85, 0.15, 1, 1.8, 2.75, 5)
        Case 530: SecaoORing = Array(5.3, 7.1, 4.19, 4.36, 0.18, 1, 2.7, 4.24, 7.3)
        Case 700: SecaoORing = Array(7, 9.5, 5.67, 5.89, 0.2, 1, 3.6, 5.72, 9.7)
    End Select
End Function

Public Function IndiceORing(ByVal d1 As Double, ByVal d2 As Double) As Long
    Dim i As Long, v As Variant
    IndiceORing = -1
    For i = 0 To NumORing() - 1
        v = LinhaORing(i)
        If Abs(v(0) - d2) < 0.001 And Abs(v(1) - d1) < 0.001 Then IndiceORing = i: Exit Function
    Next
End Function

' Distância de d até a faixa [a, b] (0 se dentro)
Public Function ForaDaFaixa(ByVal d As Double, ByVal a As Double, ByVal b As Double) As Double
    If d < a Then
        ForaDaFaixa = a - d
    ElseIf d > b Then
        ForaDaFaixa = d - b
    End If
End Function

' Canal radial: o-ring cuja faixa da tabela 1 contém o Ø (d4 no eixo, d8 no
' furo). Havendo mais de um, fica a maior seção (nota do anexo A: seção maior
' torce menos, deforma menos e aceita mais as tolerâncias); na mesma seção,
' o Ø mais perto do meio da faixa. Fora de todas as faixas fica o mais
' próximo (fora = distância até a faixa). -1 se nem perto (mais de 5 %).
Public Function ORingRadialAuto(ByVal d As Double, ByVal furo As Boolean, ByRef fora As Double) As Long
    Dim i As Long, v As Variant, k As Long, dist As Double, melhor As Double, meio As Double, mMeio As Double
    Dim d2 As Double
    ORingRadialAuto = -1: melhor = 1E+30
    If furo Then k = 4 Else k = 2
    For i = 0 To NumORing() - 1
        v = LinhaORing(i)
        dist = ForaDaFaixa(d, v(k), v(k + 1))
        meio = Abs(d - (v(k) + v(k + 1)) / 2)
        If dist < melhor - TOL Then
            melhor = dist: mMeio = meio: d2 = v(0): ORingRadialAuto = i
        ElseIf Abs(dist - melhor) <= TOL Then
            If v(0) > d2 + TOL Or (Abs(v(0) - d2) <= TOL And meio < mMeio) Then
                mMeio = meio: d2 = v(0): ORingRadialAuto = i
            End If
        End If
    Next
    If melhor > 0.05 * d Then ORingRadialAuto = -1
    fora = melhor
End Function

' Diâmetros do canal axial (cláusula 4.2): pressão interna d9 = d1 + 2 d2
' (o-ring encostado no lado de fora do canal); pressão externa d10 = d1
' (encostado no lado de dentro). Devolve os Ø interno e externo do canal.
Public Sub CanalAxialORing(ByVal i As Long, ByVal interna As Boolean, ByRef dIn As Double, ByRef dOut As Double)
    Dim v As Variant, sec As Variant
    v = LinhaORing(i): sec = SecaoORing(v(0))
    If interna Then
        dOut = v(1) + 2 * v(0): dIn = dOut - 2 * sec(8)
    Else
        dIn = v(1): dOut = dIn + 2 * sec(8)
    End If
End Sub

' Canal axial na face: começa pela seção que o canal radial usaria neste Ø
' e desce até caber. No eixo: o maior o-ring com o canal dentro do Ø,
' deixando uma parede igual à largura b2. No furo: o menor o-ring com o canal
' fora do furo, com a mesma parede. Convenção desta macro, não da norma.
Public Function ORingAxialAuto(ByVal d As Double, ByVal furo As Boolean, ByVal interna As Boolean) As Long
    Dim i As Long, v As Variant, sec As Variant, d2 As Double, fora As Double, k As Long
    Dim dIn As Double, dOut As Double, secs As Variant
    ORingAxialAuto = -1
    secs = Array(7, 5.3, 3.55, 2.65, 1.8)
    i = ORingRadialAuto(d, furo, fora)
    If i >= 0 Then d2 = LinhaORing(i)(0) Else d2 = 7
    For k = 0 To 4
        If secs(k) <= d2 + TOL Then
            sec = SecaoORing(secs(k))
            For i = 0 To NumORing() - 1
                v = LinhaORing(i)
                If Abs(v(0) - secs(k)) < TOL Then
                    CanalAxialORing i, interna, dIn, dOut
                    If furo Then
                        If dIn >= d + 2 * sec(8) - TOL Then ORingAxialAuto = i: Exit Function
                    Else
                        If dOut <= d - 2 * sec(8) + TOL Then ORingAxialAuto = i
                    End If
                End If
            Next
            If ORingAxialAuto >= 0 Then Exit Function
        End If
    Next
End Function

'------------------------------------------------------------------------------
' Alojamentos de gaxetas (vedações de simples efeito de pistão) - ISO 5597
'------------------------------------------------------------------------------
' Fonte: ISO 5597/1-1980 "Hydraulic fluid power - Cylinders - Housings for
'   piston and rod seals in reciprocating applications - Dimensions and
'   tolerances - Part 1: Normal series", amostra pública do iTeh:
'   tabela 2 (pistão, p. 5) e tabela 1 (chanfro de entrada, p. 3)
'   https://cdn.standards.iteh.ai/samples/11667/1b9eca03b675422f9ea34189bc3e363b/ISO-5597-1-1980.pdf
' A edição atual é a ISO 5597:2018 (= IS 10983:2021), sem cópia pública; ela
' pode ter mais diâmetros. A tabela 3 (haste) não está na amostra: no furo a
' macro só faz o alojamento com S e L informados.
'   D = furo do cilindro, S = profundidade radial, d = Ø do fundo do canal,
'   L1 / L2 / L3 = comprimento curto / médio / longo (0 = não tem),
'   r = raio de concordância máximo no fundo
'                  D    S    d     L1   L2   L3   r
Private Function DadosISO5597() As String
    Dim s As String
    s = s & "16 4 8 5 6.3 0 0.3;20 4 12 5 6.3 0 0.3;25 4 17 5 6.3 0 0.3;25 5 15 6.3 8 16 0.3;"
    s = s & "32 4 24 5 6.3 0 0.3;32 5 22 6.3 8 16 0.3;40 4 32 5 6.3 0 0.3;40 5 30 6.3 8 16 0.3;"
    s = s & "50 5 40 6.3 8 16 0.3;50 7.5 35 9.5 12.5 25 0.4;63 5 53 6.3 8 16 0.3;63 7.5 48 9.5 12.5 25 0.4;"
    s = s & "80 7.5 65 9.5 12.5 25 0.4;80 10 60 12.5 16 32 0.6;100 7.5 85 9.5 12.5 25 0.4;100 10 80 12.5 16 32 0.6;"
    s = s & "125 10 105 12.5 16 32 0.6;125 12.5 100 16 20 40 0.8;160 10 140 12.5 16 32 0.6;160 12.5 135 16 20 40 0.8;"
    s = s & "200 12.5 175 16 20 40 0.8;200 15 170 20 25 50 0.8;250 12.5 225 16 20 40 0.8;250 15 220 20 25 50 0.8;"
    s = s & "320 15 290 20 25 50 0.8;400 20 360 25 32 63 1;"
    DadosISO5597 = s
End Function

Public Function NumISO5597() As Long
    NumISO5597 = 26
End Function

' Linha i: D, S, d, L1, L2, L3, r
Public Function LinhaISO5597(ByVal i As Long) As Variant
    LinhaISO5597 = LinhaTexto(DadosISO5597(), i)
End Function

' Furos D da tabela, para a mensagem de erro
Public Function FurosISO5597() As String
    Dim i As Long, v As Variant, s As String, ant As Double
    For i = 0 To NumISO5597() - 1
        v = LinhaISO5597(i)
        If v(0) <> ant Then s = s & IIf(s = "", "", ", ") & v(0): ant = v(0)
    Next
    FurosISO5597 = s
End Function

' Linha do pistão: o Ø do eixo deve ser um D da tabela (aceita até 1 mm
' abaixo, para o pistão modelado com a folga). alt = 0: menor S; 1: maior S
' (5.3.2: o maior para pressões e folgas maiores). Sem a maior, fica a menor.
Public Function ISO5597Auto(ByVal d As Double, ByVal alt As Long) As Long
    Dim i As Long, v As Variant
    ISO5597Auto = -1
    For i = 0 To NumISO5597() - 1
        v = LinhaISO5597(i)
        If d >= v(0) - 1 - TOL And d <= v(0) + TOL Then
            If ISO5597Auto < 0 Or alt = 1 Then ISO5597Auto = i
        End If
    Next
End Function

' Tabela 1 da ISO 5597/1: chanfro de entrada mínimo C (20 a 30 graus) por S.
' Para S fora da lista, o do S tabelado imediatamente abaixo.
Public Function ChanfroISO5597(ByVal S As Double) As Double
    Dim v As Variant, c As Variant, i As Long
    v = Array(4, 5, 7.5, 10, 12.5, 15, 20): c = Array(2, 2.5, 4, 5, 6.5, 7.5, 10)
    For i = 0 To UBound(v)
        If S >= v(i) - TOL Then ChanfroISO5597 = c(i)
    Next
End Function

' Raio do fundo para um S informado: o da tabela 2 para o S tabelado
' imediatamente abaixo (convenção desta macro; mínimo 0,3).
Public Function RaioISO5597(ByVal S As Double) As Double
    Dim i As Long, v As Variant
    RaioISO5597 = 0.3
    For i = 0 To NumISO5597() - 1
        v = LinhaISO5597(i)
        If S >= v(1) - TOL And v(6) > RaioISO5597 Then RaioISO5597 = v(6)
    Next
End Function
'==============================================================================
' FASE 6 - Rasgo de chaveta paralela DIN 6885-1 (forma A, extremidades
' arredondadas no eixo)
'
' Fonte: IS 2048:1983 "Specification for parallel keys and keyways",
' equivalente à DIN 6885-1 / ISO 773 (mesmas medidas):
'   https://law.resource.org/pub/in/bis/S01/is.2048.1983.pdf
'   Tabela 3 (PDF p. 8): faixa do Ø d do eixo, chaveta b x h, profundidade
'                        t1 no eixo e t2 no cubo;
'   Tabela 1 (PDF p. 6): faixa de comprimentos l da chaveta para cada b;
'   Tabela 4 (PDF p. 9): comprimentos preferidos.
' Até d = 230 os valores são os mesmos da tabela DIN6885.bas da macro Rasgo
' de chaveta; a IS 2048 continua até d = 500.
'==============================================================================

' d acima de, d até, b, h, t1, t2, l mín, l máx (mm)
Private Function DadosDIN6885() As String
    DadosDIN6885 = _
              "6 8 2 2 1.2 1 6 20;8 10 3 3 1.8 1.4 6 36;10 12 4 4 2.5 1.8 8 45;12 17 5 5 3 2.3 10 56;" & _
              "17 22 6 6 3.5 2.8 14 70;22 30 8 7 4 3.3 18 90;30 38 10 8 5 3.3 22 110;38 44 12 8 5 3.3 28 140;" & _
              "44 50 14 9 5.5 3.8 36 160;50 58 16 10 6 4.3 45 180;58 65 18 11 7 4.4 50 200;65 75 20 12 7.5 4.9 56 220;" & _
              "75 85 22 14 9 5.4 63 250;85 95 25 14 9 5.4 70 280;95 110 28 16 10 6.4 80 320;110 130 32 18 11 7.4 90 360;" & _
              "130 150 36 20 12 8.4 100 400;150 170 40 22 13 9.4 110 400;170 200 45 25 15 10.4 125 400;200 230 50 28 17 11.4 140 400;" & _
              "230 260 56 32 20 12.4 160 400;260 290 63 32 20 12.4 180 400;290 330 70 36 22 14.4 200 400;330 380 80 40 25 15.4 220 400;" & _
              "380 440 90 45 28 17.4 250 400;440 500 100 50 31 19.5 280 400"
End Function

Public Function NumDIN6885() As Long
    NumDIN6885 = 26
End Function

' Linha i (0 a NumDIN6885 - 1): d de, d até, b, h, t1, t2, l mín, l máx
Public Function LinhaDIN6885(ByVal i As Long) As Variant
    LinhaDIN6885 = LinhaTexto(DadosDIN6885(), i)
End Function

' Linha cuja faixa contém d (acima de / até); -1 fora de 6 < d <= 500
Public Function IndiceDIN6885(ByVal d As Double) As Long
    Dim i As Long, v As Variant
    IndiceDIN6885 = -1
    For i = 0 To NumDIN6885() - 1
        v = LinhaDIN6885(i)
        If d > v(0) + TOL And d <= v(1) + TOL Then IndiceDIN6885 = i: Exit Function
    Next
End Function

' Comprimentos preferidos da chaveta (tabela 4)
Public Function ComprimentosDIN6885() As Variant
    ComprimentosDIN6885 = Array(6, 8, 10, 12, 14, 16, 18, 20, 22, 25, 28, 32, 36, 40, 45, 50, 56, 63, _
                                70, 80, 90, 100, 110, 125, 140, 160, 180, 200, 220, 250, 280, 320, 360, 400)
End Function

' Comprimento preferido mais perto de 1,5 x d que caiba em disp, dentro da
' faixa l mín a l máx da largura b. Se nenhum couber na faixa, aceita o maior
' preferido >= b que caiba (como a macro Rasgo de chaveta). 0 = nenhum cabe.
Public Function ComprimentoChaveta(ByVal d As Double, ByVal b As Double, ByVal lMin As Double, _
                                   ByVal lMax As Double, ByVal disp As Double) As Double
    Dim v As Variant, i As Long, alvo As Double, melhor As Double, maior As Double
    v = ComprimentosDIN6885()
    alvo = 1.5 * d
    For i = 0 To UBound(v)
        If v(i) >= b - TOL And v(i) <= disp + TOL Then
            If v(i) > maior Then maior = v(i)
            If v(i) >= lMin - TOL And v(i) <= lMax + TOL Then
                If melhor = 0 Or Abs(v(i) - alvo) < Abs(melhor - alvo) Then melhor = v(i)
            End If
        End If
    Next
    If melhor = 0 Then melhor = maior
    ComprimentoChaveta = melhor
End Function
