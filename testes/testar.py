"""
Testes automáticos da macro Ponta de Eixo (requer Python com pywin32).

    py testar.py 2024            usa o SOLIDWORKS 2024
    py testar.py 2027            usa o SOLIDWORKS 2027
    py testar.py 2024 --pecas    só cria as peças de teste (sem a macro)

Para cada caso: cria uma peça nova (eixo ou cubo feito por esboço e
extrusão), seleciona as referências com as marcas da macro, grava o pedido em
%TEMP%\\PontaEixo_teste.txt e roda "Ponta de Eixo.swp" › Teste.main. Confere:
  - a feature foi criada, sem erro de reconstrução, com o nome esperado;
  - o volume removido bate com o cálculo analítico;
  - ao mudar o diâmetro do esboço e reconstruir, a feature segue sem erro
    e o volume removido bate com a nova medida da norma;
  - a edição (Teste.main com acao=editar) troca o perfil.
Só fecha os documentos que ele mesmo criou, sem salvar.
"""
import math, os, sys, time
import pythoncom, win32com.client as wc
from win32com.client import gencache, VARIANT

VERSOES = {
    "2024": ("SldWorks.Application.32", r"C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS"),
    "2027": ("SldWorks.Application.35", r"C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS (2)"),
}
PASTA = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MACRO = os.path.join(PASTA, "Ponta de Eixo.swp")
TEMP = os.environ["TEMP"]
MM = 0.001

M = None
SW = None
def T(obj, iface):
    if obj is None:
        return None
    return getattr(M, iface)(obj._oleobj_ if hasattr(obj, "_oleobj_") else obj)
def dv(a):
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(x) for x in a])

def conectar(ver):
    global M
    progid, pasta = VERSOES[ver]
    tl = pythoncom.LoadTypeLib(os.path.join(pasta, "sldworks.tlb"))
    a = tl.GetLibAttr()
    M = gencache.EnsureModule(str(a[0]), a[1], a[3], a[4])
    global SW
    SW = M.ISldWorks(wc.Dispatch(progid)._oleobj_)
    SW.Visible = True
    return SW

# ---------------------------------------------------------------- peças --------
def nova_peca(sw):
    tpl = sw.GetUserPreferenceStringValue(8)            # swDefaultTemplatePart
    doc = T(sw.NewDocument(tpl, 0, 0, 0), "IModelDoc2")
    return doc

def extrudar(doc, prof):
    fm = T(doc.FeatureManager, "IFeatureManager")
    f = fm.FeatureExtrusion2(True, False, False, 0, 0, prof, 0.01, False, False, False, False,
                             0, 0, False, False, False, False, True, True, True, 0, 0, False)
    return T(f, "IFeature")

def esbocar_no_frontal(doc):
    # o primeiro plano da árvore é o frontal (XY), qualquer que seja o idioma
    f = T(doc.FirstFeature(), "IFeature")
    while f is not None and f.GetTypeName2() != "RefPlane":
        f = T(f.GetNextFeature(), "IFeature")
    doc.ClearSelection2(True)
    f.Select2(False, 0)
    sm = T(doc.SketchManager, "ISketchManager")
    sm.InsertSketch(True)
    return sm

def cotar_diametro(doc, circulo, x, y):
    doc.ClearSelection2(True)
    T(circulo, "ISketchSegment").Select4(False, None)
    sw = SW
    antes = sw.GetUserPreferenceToggle(10)            # swInputDimValOnCreate
    sw.SetUserPreferenceToggle(10, False)             # sem a janela "Modificar"
    try:
        dd = doc.AddDimension2(x, y, 0)
    finally:
        sw.SetUserPreferenceToggle(10, antes)
    return T(dd, "IDisplayDimension") if dd else None

def criar_eixo(sw, d, L):
    """Eixo Ø d x L (mm) ao longo de +Z; a ponta fica em z = L."""
    doc = nova_peca(sw)
    doc.SetAddToDB(True)
    sm = esbocar_no_frontal(doc)
    c = sm.CreateCircleByRadius(0, 0, 0, d / 2 * MM)
    doc.SetAddToDB(False)
    cotar_diametro(doc, c, d * MM, d * MM)
    sm.InsertSketch(True)
    extrudar(doc, L * MM)
    return doc

def criar_cubo(sw, d, lado, H):
    """Placa lado x lado x H com furo Ø d no centro; a ponta é a face z = H."""
    doc = nova_peca(sw)
    doc.SetAddToDB(True)
    sm = esbocar_no_frontal(doc)
    sm.CreateCenterRectangle(0, 0, 0, lado / 2 * MM, lado / 2 * MM, 0)
    c = sm.CreateCircleByRadius(0, 0, 0, d / 2 * MM)
    doc.SetAddToDB(False)
    cotar_diametro(doc, c, d * MM, -d * MM)
    sm.InsertSketch(True)
    extrudar(doc, H * MM)
    return doc

def criar_eixo_ressalto(sw, d, L, D, Lr):
    """Ressalto Ø D x Lr e eixo Ø d x L, ambos a partir de z = 0 ao longo de +Z.
    A face do encosto fica em z = Lr; a ponta, em z = L."""
    doc = nova_peca(sw)
    doc.SetAddToDB(True)
    sm = esbocar_no_frontal(doc)
    sm.CreateCircleByRadius(0, 0, 0, D / 2 * MM)
    doc.SetAddToDB(False)
    sm.InsertSketch(True)
    extrudar(doc, Lr * MM)
    doc.SetAddToDB(True)
    sm = esbocar_no_frontal(doc)
    sm.CreateCircleByRadius(0, 0, 0, d / 2 * MM)
    doc.SetAddToDB(False)
    sm.InsertSketch(True)
    extrudar(doc, L * MM)
    return doc

def corpo(doc):
    pd = T(doc, "IPartDoc")
    b = pd.GetBodies2(0, True)
    return T(b[0], "IBody2")

def volume(doc):
    return corpo(doc).GetMassProperties(1.0)[3]

def faces(doc, raio=None, z=None):
    """(face cilíndrica, face plana da ponta). Sem argumentos: o primeiro
    cilindro e a face plana em z máximo. Com raio / z (mm): o cilindro desse
    raio e a face plana nessa altura (o encosto do ressalto)."""
    cil = ponta = None; zmax = -1e9
    for f in corpo(doc).GetFaces():
        f = T(f, "IFace2"); s = T(f.GetSurface(), "ISurface")
        if s.IsCylinder():
            if cil is None and (raio is None or abs(s.CylinderParams[6] - raio * MM) < 1e-6):
                cil = f
        elif s.IsPlane():
            p = s.PlaneParams
            if abs(p[2]) > 0.999:
                if z is not None:
                    if abs(p[5] - z * MM) < 1e-6: ponta = f
                elif p[5] > zmax:
                    zmax = p[5]; ponta = f
    return cil, ponta

def selecionar(doc, ent, marca, anexar):
    sel = T(doc.SelectionManager, "ISelectionMgr")
    sd = T(sel.CreateSelectData(), "ISelectData")
    sd.Mark = marca
    return T(ent, "IEntity").Select4(anexar, sd)

def mudar_diametro(doc, d):
    for nome in ("D1@Esboço1", "D1@Sketch1"):
        dim = doc.Parameter(nome)
        if dim is not None:
            T(dim, "IDimension").SystemValue = d * MM
            break
    doc.EditRebuild3()

# ---------------------------------------------------------------- macro --------
def rodar_macro(sw, pedido):
    with open(os.path.join(TEMP, "PontaEixo_teste.txt"), "w", encoding="cp1252") as f:
        for k, v in pedido.items():
            f.write(f"{k}={v}\n")
    saida = os.path.join(TEMP, "PontaEixo_teste_saida.txt")
    if os.path.exists(saida):
        os.remove(saida)
    r = sw.RunMacro2(MACRO, "Teste", "main", 0, 0)
    ok = r[0] if isinstance(r, tuple) else r
    if not os.path.exists(saida):
        return "erro|RunMacro2 sem saída (retorno %s)" % (r,)
    return open(saida, encoding="cp1252").read().strip()

def erro_feature(doc, nome):
    f = T(T(doc, "IPartDoc").FeatureByName(nome), "IFeature")
    if f is None:
        return "feature sumiu"
    r = f.GetErrorCode2()
    cod = r[0] if isinstance(r, tuple) else r
    return "" if cod == 0 else "código de erro %s" % (r,)

# ------------------------------------------------------------ esperado ---------
def seg(r, a):
    return r * r * math.acos(a / r) - a * math.sqrt(r * r - a * a) if a < r else 0.0

def area_poligono_externo(n, s, R):
    """Área removida de um círculo de raio R por n faces planas a s/2 do eixo."""
    a = s / 2
    if n == 2:
        return 2 * seg(R, a)
    if n == 4:
        if a * math.sqrt(2) >= R:
            return 4 * seg(R, a)
    if n == 6:
        if a / math.cos(math.pi / 6) <= R + 1e-12:
            return math.pi * R * R - 2 * math.sqrt(3) * a * a
    return None

CASOS = [
    # nome, tipo de peça, (d, L ou lado,H), pedido, área/volume esperado, novo d, s esperado depois
    dict(nome="Quadrado DIN 79 no eixo", peca=("eixo", 25, 60), pedido=dict(perfil=0, l=20),
         s=19, nlados=4, L=20, novo_d=30, s_novo=24, nome_feat="Quadrado DIN 79 - 19 x 20"),
    dict(nome="Sextavado no eixo", peca=("eixo", 25, 60), pedido=dict(perfil=1, l=15),
         s=21, nlados=6, L=15, novo_d=30, s_novo=24, nome_feat="Sextavado SW 21 x 15"),
    dict(nome="Dois planos no eixo", peca=("eixo", 25, 60), pedido=dict(perfil=2),
         s=21, nlados=2, novo_d=30, s_novo=24, nome_feat="Dois planos SW 21 x 25"),
    dict(nome="Chanfro no eixo", peca=("eixo", 25, 60), pedido=dict(perfil=3, c=2, angc=45),
         chanfro=(2, 45), novo_d=30, nome_feat="Chanfro 2 x 45°"),
    dict(nome="Raio DIN 250 no eixo", peca=("eixo", 25, 60), pedido=dict(perfil=4, r=2.5),
         raio=2.5, novo_d=30, nome_feat="Raio R2,5 DIN 250"),
    dict(nome="Quadrado DIN 79 no furo", peca=("cubo", 10, 60, 30), pedido=dict(perfil=0),
         furo=True, s=10, e2=13.1, novo_d=12, s_novo=12, e2_novo=16.1, nome_feat="Furo quadrado DIN 79 - 10"),
    dict(nome="Sextavado no furo, alívio", peca=("cubo", 10, 60, 30), pedido=dict(perfil=1, canto=2, rcanto=2),
         furo=True, nome_feat="Furo sextavado SW 10", novo_d=12),
    dict(nome="Dois planos no furo", peca=("cubo", 10, 60, 30), pedido=dict(perfil=2),
         furo=True, nome_feat="Furo dois planos SW 10 Ø12", novo_d=12),
    dict(nome="Chanfro no furo", peca=("cubo", 10, 60, 30), pedido=dict(perfil=3, c=1, angc=45),
         furo=True, chanfro=(1, 45), nome_feat="Chanfro do furo 1 x 45°", novo_d=12),
    dict(nome="Raio no furo", peca=("cubo", 10, 60, 30), pedido=dict(perfil=4, r=1),
         furo=True, raio=1, nome_feat="Raio do furo R1 DIN 250", novo_d=12),
    # ---- fase 2 ----
    dict(nome="Canal DIN 471 no eixo", peca=("eixo", 25, 60), pedido=dict(perfil=5),
         vol=math.pi * (12.5**2 - 11.95**2) * 1.3, novo_d=30, vol_novo=math.pi * (15**2 - 14.3**2) * 1.6,
         nome_feat="Canal DIN 471 - 25 (Ø23,9 x 1,3)", editar=dict(l=10)),
    dict(nome="Canal DIN 472 no furo", peca=("cubo", 20, 60, 30), pedido=dict(perfil=5),
         vol=math.pi * (10.5**2 - 10**2) * 1.1, novo_d=22, vol_novo=math.pi * (11.5**2 - 11**2) * 1.1,
         nome_feat="Canal DIN 472 - 20 (Ø21 x 1,1)", editar=dict(modo=1, m=1.5, prof=0.6, l=5)),
    dict(nome="Alívio DIN 509 E no encosto", peca=("ressalto", 25, 60, 40, 20), pedido=dict(perfil=6),
         alivio=("E", 0.8, 0.3, 0.2, 2.5), nome_feat="Alívio DIN 509 - E 0,8 x 0,3", editar=dict(forma=1)),
    dict(nome="Alívio DIN 509 F no encosto", peca=("ressalto", 25, 60, 40, 20), pedido=dict(perfil=6, forma=1),
         alivio=("F", 0.8, 0.3, 0.2, 2.5), nome_feat="Alívio DIN 509 - F 0,8 x 0,3",
         editar=dict(modo=1, medida=1.6, t1=0.3, forma=0)),
    dict(nome="Furo de centro DIN 332 A", peca=("eixo", 25, 60), pedido=dict(perfil=7),
         centro=(2.5, 5.3, 4.6, None), novo_d=30, nome_feat="Centro DIN 332-1 A 2,5 x 5,3", editar=dict(forma=1)),
    dict(nome="Furo de centro DIN 332 B", peca=("eixo", 25, 60), pedido=dict(perfil=7, forma=1),
         centro=(2.5, 5.3, 5.4, 8), novo_d=30, nome_feat="Centro DIN 332-1 B 2,5 x 8",
         editar=dict(modo=1, medida=4, forma=1)),
    # ---- fase 3 ----
    dict(nome="Estriado ISO 14 no eixo", peca=("eixo", 28, 60), pedido=dict(perfil=8, l=20),
         estria={28: ("iso14", 23, 28, 6, 6, 20), 32: ("iso14", 28, 32, 7, 6, 20)}, novo_d=32,
         nome_feat="Estriado ISO 14 - 6 x 23 x 28 x 20", editar=dict(perfil=9)),
    dict(nome="Estriado ISO 14 no furo", peca=("cubo", 23, 60, 30), pedido=dict(perfil=8, passante=1),
         furo=True, estria={23: ("iso14", 23, 26, 6, 6, 30), 26: ("iso14", 26, 30, 6, 6, 30)}, novo_d=26,
         nome_feat="Furo estriado ISO 14 - 6 x 23 x 26", editar=dict(modo=1, medida=26, forma=1)),
    dict(nome="Estriado DIN 5480 no eixo", peca=("eixo", 25, 60), pedido=dict(perfil=9, l=20),
         estria={25: ("din5480", 25, 1.25, 18, 20), 30: ("din5480", 30, 1.5, 18, 20)}, novo_d=30,
         nome_feat="DIN 5480 - W 25 x 1,25 x 18 x 20", editar=dict(modo=1, medida=2)),
    dict(nome="Estriado DIN 5480 no furo", peca=("cubo", 22.5, 60, 30), pedido=dict(perfil=9, passante=1),
         furo=True, estria={22.5: ("din5480", 25, 1.25, 18, 30), 21: ("din5480", 25, 2, 11, 30)}, novo_d=21,
         nome_feat="DIN 5480 - N 25 x 1,25 x 18", editar=dict(modo=1, medida=1.5)),
    # ---- fase 4 ----
    dict(nome="Ponta DIN 748 cilíndrica", peca=("eixo", 30, 120), pedido=dict(perfil=10),
         vol=math.pi * (15**2 - 14**2) * 60, novo_d=35, vol_novo=math.pi * (17.5**2 - 16**2) * 80,
         nome_feat="Ponta DIN 748 - 28 j6 x 60", editar=dict(forma=1)),
    dict(nome="Ponta DIN 748 cilíndrica curta manual", peca=("eixo", 25, 80), pedido=dict(perfil=10, forma=1, modo=1, medida=20),
         vol=math.pi * (12.5**2 - 10**2) * 36, nome_feat="Ponta DIN 748 - 20 j6 x 36 (curta)", editar=dict(modo=0, forma=0)),
    dict(nome="Ponta cônica 1:10 com pino", peca=("eixo", 60, 200), pedido=dict(perfil=10, forma=2),
         vol=None, conica=(140, 105, 35, 42), novo_d=63,
         nome_feat="Ponta cônica 1:10 - 60 x 105 + M42x3 x 35", editar=dict(forma=3)),
    dict(nome="Ponta cônica 1:10 curta sem pino", peca=("eixo", 40, 150), pedido=dict(perfil=10, forma=5),
         vol=None, conica=(54, 54, 0, 0), nome_feat="Ponta cônica 1:10 - 40 x 54 (curta)",
         editar=dict(modo=1, medida=38, forma=0)),
    # ---- fase 5 ----
    dict(nome="O-ring radial no eixo", peca=("eixo", 30, 60), pedido=dict(perfil=11),
         canal={30: ("rad", 24.52 / 2, 4.8, 1), 40: ("rad", 34.52 / 2, 4.8, 1)}, novo_d=40,
         nome_feat="Canal o-ring 23,6 x 3,55 - Ø24,52 x 4,8", editar=dict(forma=1)),
    dict(nome="O-ring radial no furo", peca=("cubo", 20, 60, 30), pedido=dict(perfil=11),
         furo=True, canal={20: ("rad", 24.3 / 2, 3.6, 0.5), 25: ("rad", 29.3 / 2, 3.6, 0.5)}, novo_d=25,
         nome_feat="Canal o-ring 20 x 2,65 - Ø24,3 x 3,6", editar=dict(modo=1, medida=21.2, t1=2.65)),
    dict(nome="O-ring axial na face", peca=("eixo", 50, 60), pedido=dict(perfil=11, forma=1),
         canal={50: ("ax", 29.6 / 2, 39.6 / 2, 2.75, 1), 60: ("ax", 39.6 / 2, 49.6 / 2, 2.75, 1)}, novo_d=60,
         nome_feat="Canal o-ring axial 32,5 x 3,55 - Ø39,6 / Ø29,6 x 2,75", editar=dict(forma=2)),
    dict(nome="Gaxeta ISO 5597 no eixo", peca=("eixo", 50, 80), pedido=dict(perfil=12, forma=1),
         canal={50: ("rad", 20, 8, 0.3), 63: ("rad", 26.5, 8, 0.3)}, novo_d=63,
         nome_feat="Alojamento ISO 5597 - 50 x 40 x 8", editar=dict(z=1, forma=2)),
    dict(nome="Gaxeta manual no furo", peca=("cubo", 40, 60, 30), pedido=dict(perfil=12, modo=1, prof=5, m=6.3),
         furo=True, canal={40: ("rad", 25, 6.3, 0.3), 45: ("rad", 27.5, 6.3, 0.3)}, novo_d=45,
         nome_feat="Alojamento p/ gaxeta - Ø50 x 6,3", editar=dict(l=10)),
    # ---- fase 6 ----
    dict(nome="Rasgo DIN 6885 no eixo", peca=("eixo", 25, 60), pedido=dict(perfil=13, c=5),
         chaveta={25: ("fech", 8, 4, 36), 32: ("fech", 10, 5, 50)}, novo_d=32,
         nome_feat="Rasgo DIN 6885 A - 8 x 7 x 36", editar=dict(forma=2)),
    dict(nome="Rasgo DIN 6885 aberto na ponta", peca=("eixo", 40, 80), pedido=dict(perfil=13, forma=2, angulo=30),
         chaveta={40: ("aberto", 12, 5, 63), 45: ("aberto", 14, 5.5, 70)}, novo_d=45,
         nome_feat="Rasgo DIN 6885 A - 12 x 8 x 63 (aberto)", editar=dict(forma=1)),
    dict(nome="Rasgo manual no meio da face", peca=("eixo", 20, 50), pedido=dict(perfil=13, forma=1, modo=1, m=6, prof=3, l=20),
         chaveta={20: ("fech", 6, 3, 20), 24: ("fech", 6, 3, 20)}, novo_d=24,
         nome_feat="Rasgo 6 x 20 prof 3", editar=dict(modo=0, l=0)),
    dict(nome="Rasgo DIN 6885 no furo", peca=("cubo", 30, 60, 30), pedido=dict(perfil=13),
         furo=True, chaveta={30: ("cubo", 8, 3.3, 30), 35: ("cubo", 10, 3.3, 30)}, novo_d=35,
         nome_feat="Rasgo cubo DIN 6885 - 8 x 3,3", editar=dict(modo=1, m=10, prof=4, passante=0, l=20)),
]

XB = (10 - 3 * math.pi) / (12 - 3 * math.pi)     # centróide do canto de raio r (fração de r)

def vol_canal(R, furo, spec):
    """Canal retangular com raio r nos dois cantos do fundo (Pappus para os cantos)."""
    A = (1 - math.pi / 4)
    if spec[0] == "rad":
        _, rf, b, r = spec
        if furo:
            return math.pi * (rf * rf - R * R) * b - 2 * A * r * r * 2 * math.pi * (rf - XB * r)
        return math.pi * (R * R - rf * rf) * b - 2 * A * r * r * 2 * math.pi * (rf + XB * r)
    _, ri, ro, t, r = spec
    return (math.pi * (ro * ro - ri * ri) * t - A * r * r * 2 * math.pi * (ro - XB * r)
            - A * r * r * 2 * math.pi * (ri + XB * r))

def vol_conica(R, d1, l1, l2, l3, d3):
    """cilindro de raio R por l1 menos o cone 1:10 (d1 no fim) e o pino d3 por l3"""
    r1 = d1 / 2; r0 = r1 - l2 / 20
    tronco = math.pi * l2 * (r1 * r1 + r1 * r0 + r0 * r0) / 3
    return math.pi * R * R * l1 - tronco - math.pi * (d3 / 2) ** 2 * l3

# ---- volumes da fase 3 (seções analíticas x comprimento) ----
def faixa(rho, b):
    """área de {x > 0, |y| < b, x² + y² < rho²}"""
    return b * math.sqrt(rho * rho - b * b) + rho * rho * math.asin(b / rho)

def vol_iso14(R, furo, d, D, B, N, L):
    b = B / 2
    if furo:   # ranhuras de d (= furo) a D
        return N * (faixa(D / 2, b) - faixa(R, b)) * L
    return (math.pi * (R * R - (d / 2) ** 2) - N * (faixa(min(R, D / 2), b) - faixa(d / 2, b))
) * L

def vol_din5480(R, furo, d1, m, z, L):
    a0 = math.radians(30); inv = lambda a: math.tan(a) - a
    xm = (d1 - m * z - 1.1 * m) / 2; r0 = m * z / 2; rb = r0 * math.cos(a0)
    psi0 = (m * math.pi / 2 + 2 * xm * math.tan(a0)) / (2 * r0)
    def beta(r): return psi0 + inv(a0) - (inv(math.acos(rb / r)) if r > rb else 0)
    n = 40000
    def integ(f, a, b):
        h = (b - a) / n; return sum(f(a + (i + .5) * h) for i in range(n)) * h
    if furo:
        return integ(lambda r: 2 * z * beta(r) * r, R, d1 / 2) * L
    ra = (d1 - 0.2 * m) / 2; rf = (d1 - 2.2 * m) / 2
    return integ(lambda r: (2 * math.pi - (2 * z * beta(r) if r <= ra else 0)) * r, rf, R) * L

# ---- volumes da fase 2 por fatias (mesma geometria da macro) ----
def integra(fn, x0, x1, n=20000):
    h = (x1 - x0) / n; s = 0.0
    for i in range(n):
        lo, hi = fn(x0 + (i + 0.5) * h)
        s += math.pi * (hi * hi - lo * lo) * h
    return s

def vol_alivio(R, forma, r, t1, t2, f):
    """DIN 509 no eixo de raio R com encosto em x = 0 (mm³). Negativo = material
    acrescentado (o raio do canto)."""
    T15, T8 = math.tan(math.radians(15)), math.tan(math.radians(8))
    S8, C8 = math.sin(math.radians(8)), math.cos(math.radians(8))
    xs = f - t1 / T15
    if forma == "F":
        xc = r - t2; xT = xc - r * C8; hT = r + r * S8; xmin = xc - r
    else:
        xc = r; xT = 0.0; hT = 0.0; xmin = 0.0
    def baixo(x):
        if x >= xs: return (x - xs) * T15
        if x >= xc: return 0.0
        dx = xc - x; return r - math.sqrt(max(r * r - dx * dx, 0))
    def cima(x):
        if x >= xT: return hT + (x - xT) / T8
        dx = xc - x; return r + math.sqrt(max(r * r - dx * dx, 0))
    rb = R - t1
    def fn(x):
        h = baixo(x)
        if x < 0: return rb + h, rb + cima(x)
        return rb + h, R
    return integra(fn, xmin, f)

def vol_centro(d, DA, t, DB):
    t30, t60, t59 = (math.tan(math.radians(a)) for a in (30, 60, 59))
    h60 = (DA - d) / 2 / t30; h120 = (DB - DA) / 2 / t60 if DB else 0
    def fn(x):
        if x < h120: return 0, DB / 2 - x * t60
        if x < h120 + h60: return 0, DA / 2 - (x - h120) * t30
        if x < t: return 0, d / 2
        return 0, max(0, d / 2 - (x - t) * t59)
    return integra(fn, 0, t + (d / 2) / t59)

def vol_chaveta(R, spec, n=200000):
    """Rasgo: integra na largura y a profundidade (do cilindro ao fundo) vezes o
    comprimento do contorno naquela linha (pontas arredondadas de raio b/2)."""
    tipo, b, t, L = spec
    hw = b / 2; h = b / n; v = 0.0
    for i in range(n):
        y = -hw + (i + 0.5) * h
        c = math.sqrt(R * R - y * y); q = math.sqrt(hw * hw - y * y)
        if tipo == "cubo":
            v += (R + t - c) * L * h
        elif tipo == "aberto":
            v += (c - (R - t)) * (L - hw + q) * h
        else:
            v += (c - (R - t)) * (L - b + 2 * q) * h
    return v

def esperado(caso, d, s=None, e2=None):
    """Volume removido esperado (mm³), ou None quando não há fórmula simples."""
    R = d / 2
    if "chaveta" in caso:
        return vol_chaveta(R, caso["chaveta"][d])
    if "estria" in caso:
        e = caso["estria"][d]
        if e[0] == "iso14": return vol_iso14(R, caso.get("furo"), *e[1:])
        return vol_din5480(R, caso.get("furo"), *e[1:])
    if "canal" in caso:
        return vol_canal(R, caso.get("furo"), caso["canal"][d])
    if "conica" in caso:
        return vol_conica(R, d, *caso["conica"])
    if "vol" in caso:
        return caso["vol"] if d == caso["peca"][1] else caso.get("vol_novo")
    if "alivio" in caso:
        return vol_alivio(R, *caso["alivio"])
    if "centro" in caso:
        return vol_centro(*caso["centro"])
    if "chanfro" in caso:
        c, ang = caso["chanfro"]; h = c * math.tan(math.radians(ang))
        if caso.get("furo"):
            return math.pi * c * (((R + h) ** 2 + (R + h) * R + R * R) / 3 - R * R)
        return math.pi * c * (R * R - (R * R + R * (R - h) + (R - h) ** 2) / 3)
    if "raio" in caso:
        r = caso["raio"]
        # Pappus: área entre o canto vivo e o arco, centróide a x da quina
        area = (1 - math.pi / 4) * r * r
        x = r * (10 - 3 * math.pi) / (12 - 3 * math.pi)
        return area * 2 * math.pi * ((R + x) if caso.get("furo") else (R - x))
    if caso.get("furo") and caso["pedido"]["perfil"] == 0 and s:
        ro = e2 / 2; a = s / 2
        return (math.pi * ro * ro - 4 * seg(ro, a) - math.pi * R * R) * caso["peca"][3]
    if not caso.get("furo") and s:
        return area_poligono_externo(caso["nlados"], s, R) * (caso.get("L") or d)   # L automático = Ø
    return None

# ---------------------------------------------------------------- main ---------
def main():
    ver = sys.argv[1] if len(sys.argv) > 1 else "2024"
    so_pecas = "--pecas" in sys.argv
    filtro = [a for a in sys.argv[2:] if not a.startswith("--")]
    sw = conectar(ver)
    print("SOLIDWORKS", sw.RevisionNumber(), "| macro:", MACRO)
    if not so_pecas and not os.path.exists(MACRO):
        print("Falta o arquivo", MACRO); return 1
    falhas = 0
    for caso in CASOS:
        if filtro and not any(f.lower() in caso["nome"].lower() for f in filtro):
            continue
        print("\n==", caso["nome"])
        p = caso["peca"]
        if p[0] == "eixo": doc = criar_eixo(sw, p[1], p[2])
        elif p[0] == "ressalto": doc = criar_eixo_ressalto(sw, p[1], p[2], p[3], p[4])
        else: doc = criar_cubo(sw, p[1], p[2], p[3])
        titulo = doc.GetTitle()
        try:
            v0 = volume(doc) / MM ** 3
            cil, ponta = faces(doc, p[1] / 2, p[4]) if p[0] == "ressalto" else faces(doc)
            print("   peça ok: volume %.1f mm³, face cilíndrica %s, face da ponta %s" % (v0, cil is not None, ponta is not None))
            if so_pecas:
                continue
            doc.ClearSelection2(True)
            selecionar(doc, cil, 1, False); selecionar(doc, ponta, 2, True)
            res = rodar_macro(sw, caso["pedido"])
            print("   macro:", res)
            if not res.startswith("ok|"):
                falhas += 1; continue
            nome = res[3:]
            if nome.replace(".", ",") != caso["nome_feat"]:
                print("   ! nome esperado:", caso["nome_feat"]); falhas += 1
            e = erro_feature(doc, nome)
            if e:
                print("   ! feature com erro:", e); falhas += 1
            v1 = volume(doc) / MM ** 3
            esp = esperado(caso, p[1], caso.get("s"), caso.get("e2"))
            falhas += conferir("volume removido", v0 - v1, esp)
            # muda o diâmetro e reconstrói
            if caso.get("novo_d"): mudar_diametro(doc, caso["novo_d"])
            e = erro_feature(doc, nome)
            if not caso.get("novo_d"):
                pass
            elif e:
                print("   ! depois de mudar o Ø:", e); falhas += 1
            else:
                v0b = (math.pi * (caso["novo_d"] / 2) ** 2 * p[2] if p[0] == "eixo"
                       else (p[2] ** 2 - math.pi * (caso["novo_d"] / 2) ** 2) * p[3])
                v1b = volume(doc) / MM ** 3
                espb = esperado(caso, caso["novo_d"], caso.get("s_novo"), caso.get("e2_novo"))
                falhas += conferir("Ø%g: volume removido" % caso["novo_d"], v0b - v1b, espb)
            # edição: troca para chanfro 1 x 45 (ou o pedido próprio do caso)
            ed = caso.get("editar", dict(perfil=3, c=1, angc=45))
            res = rodar_macro(sw, dict(acao="editar", feature=nome, **ed))
            print("   editar:", res)
            if not res.startswith("ok|") or erro_feature(doc, res[3:]):
                print("   ! edição falhou"); falhas += 1
        finally:
            sw.CloseDoc(titulo)
    print("\n%s" % ("TUDO OK" if falhas == 0 else "%d FALHA(S)" % falhas))
    return 1 if falhas else 0

def conferir(rotulo, real, esp):
    if esp is None:
        print("   %s = %.1f mm³ (sem valor analítico)" % (rotulo, real))
        return 0 if real > 0.01 else 1
    erro = abs(real - esp) / esp
    print("   %s = %.1f mm³, esperado %.1f (%.3f%%) %s" % (rotulo, real, esp, erro * 100, "OK" if erro < 1e-3 else "FALHA"))
    return 0 if erro < 1e-3 else 1

if __name__ == "__main__":
    sys.exit(main())
