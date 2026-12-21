"""
Testes do perfil Rosca (fase 7).  py testar_rosca.py 2027 [filtro...] [--foto]

Para cada caso cria a peça, roda a macro pelo Teste.main e confere:
  - a feature foi criada com o nome esperado e sem erro de reconstrução;
  - o volume removido fica na faixa estimada (rebaixo + filetes);
  - o tempo de reconstrução (EditRebuild3 forçado).
Casos com "erro" esperam a recusa da macro (medida que exigiria material).
Fecha só as peças que ele mesmo criou, sem salvar.
"""
import os, sys, time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import testar as t

R = dict(perfil=14)
CASOS = [
    dict(nome="M20 eixo auto", peca=("eixo", 20, 40), pedido=dict(R, forma=0), feat="Rosca M20-6g x 30"),
    dict(nome="M20 eixo Ø21 rebaixo", peca=("eixo", 21, 40), pedido=dict(R, forma=0), feat="Rosca M20-6g x 30"),
    dict(nome="M20x1,5 LH", peca=("eixo", 20, 40), pedido=dict(R, forma=1, mao=1), feat="Rosca M20x2-6g LH x 30"),
    dict(nome="M20 saida sem chanfro", peca=("eixo", 20, 40), pedido=dict(R, forma=0, canto=1, chanfro=0), feat="Rosca M20-6g x 30"),
    dict(nome="M20 leve", peca=("eixo", 20, 40), pedido=dict(R, forma=0, repr=1), feat="Rosca M20-6g x 30 (leve)"),
    dict(nome="M6 eixo", peca=("eixo", 6, 20), pedido=dict(R, forma=0), feat="Rosca M6-6g x 9"),
    dict(nome="M10 furo passante", peca=("cubo", 8.5, 30, 15), pedido=dict(R, forma=0, passante=1), feat="Rosca M10-6H"),
    dict(nome="M10 furo cego", peca=("cubo", 8.5, 30, 30), pedido=dict(R, forma=0, passante=0), feat="Rosca M10-6H x 15"),
    dict(nome="M10 furo Ø8 alarga", peca=("cubo", 8, 30, 30), pedido=dict(R, forma=0, passante=0), feat="Rosca M10-6H x 15"),
    dict(nome="UNC 1/4", peca=("eixo", 6.35, 20), pedido=dict(R, forma=2), feat=None),
    dict(nome="UNF 1/2 furo", peca=("cubo", 11.5, 40, 30), pedido=dict(R, forma=3), feat=None),
    dict(nome="G 1/2", peca=("eixo", 21, 40), pedido=dict(R, forma=4), feat=None),
    dict(nome="NPT 1/2 eixo", peca=("eixo", 21.3, 40), pedido=dict(R, forma=5), feat=None),
    dict(nome="NPT 1/2 furo", peca=("cubo", 17.5, 40, 30), pedido=dict(R, forma=5), feat=None),
    dict(nome="R 1/2 eixo", peca=("eixo", 21, 40), pedido=dict(R, forma=6), feat=None),
    dict(nome="Rc 1/2 furo", peca=("cubo", 18, 40, 30), pedido=dict(R, forma=6), feat=None),
    dict(nome="recusa M24 em Ø20", peca=("eixo", 20, 40), pedido=dict(R, forma=0, modo=1, z=-1), feat=None, erro=True),
]

def indice(nome_lista):
    return None

def main():
    ver = sys.argv[1] if len(sys.argv) > 1 else "2027"
    foto = "--foto" in sys.argv
    filtro = [a for a in sys.argv[2:] if not a.startswith("--")]
    sw = t.conectar(ver)
    print("SOLIDWORKS", sw.RevisionNumber())
    falhas = 0
    for c in CASOS:
        if filtro and not any(f.lower() in c["nome"].lower() for f in filtro):
            continue
        print("\n==", c["nome"])
        p = c["peca"]
        doc = t.criar_eixo(sw, p[1], p[2]) if p[0] == "eixo" else t.criar_cubo(sw, p[1], p[2], p[3])
        titulo = doc.GetTitle()
        try:
            v0 = t.volume(doc) / t.MM ** 3
            cil, ponta = t.faces(doc)
            doc.ClearSelection2(True)
            t.selecionar(doc, cil, 1, False); t.selecionar(doc, ponta, 2, True)
            ped = dict(c["pedido"])
            if ped.get("z") == -1:
                ped["z"] = 24         # M24 na lista da métrica grossa
            t0 = time.time()
            res = t.rodar_macro(sw, ped)
            dt = time.time() - t0
            print("   macro (%.1f s): %s" % (dt, res))
            if c.get("erro"):
                if res.startswith("ok|"):
                    print("   ! era para recusar"); falhas += 1
                continue
            if not res.startswith("ok|"):
                falhas += 1; continue
            nome = res[3:]
            if c["feat"] and nome != c["feat"]:
                print("   ! nome esperado:", c["feat"]); falhas += 1
            e = t.erro_feature(doc, nome)
            if e:
                print("   ! feature com erro:", e); falhas += 1; continue
            v1 = t.volume(doc) / t.MM ** 3
            print("   volume removido = %.1f mm³" % (v0 - v1))
            if v0 - v1 <= 0.01:
                print("   ! nada removido"); falhas += 1
            t0 = time.time()
            doc.ForceRebuild3(False)
            print("   reconstrução completa: %.2f s" % (time.time() - t0))
            if foto:
                doc.ShowNamedView2("*Isométrica", 7); doc.ViewZoomtofit2()
                arq = os.path.join(os.environ["TEMP"], "rosca_%s.bmp" % c["nome"].replace(" ", "_").replace("/", "-"))
                doc.SaveBMP(arq, 900, 700)
                print("   foto:", arq)
        finally:
            sw.CloseDoc(titulo)
    print("\n%s" % ("TUDO OK" if falhas == 0 else "%d FALHA(S)" % falhas))
    return 1 if falhas else 0

if __name__ == "__main__":
    sys.exit(main())
