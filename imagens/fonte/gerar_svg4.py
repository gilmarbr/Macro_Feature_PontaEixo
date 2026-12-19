# Figuras cotadas da fase 4 (220x120): ponta DIN 748 e cônica 1:10, vista lateral
import math, os, sys
src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "gerar_svg2.py"), encoding="utf-8").read()
exec(src.split("# ---------------- canal")[0])          # mesmos auxiliares e estilo da fase 2
YC = 58
X0, XS, XT = 8, 70, 196          # início do eixo, ressalto (início da ponta) e fim

def cota_h(xa, xb, y, rot, yt=None):
    return seta(xa, y, xb, y) + txtbg((xa + xb) / 2, (yt if yt else y + 4), rot, 11)

def cota_v(x, r, rot, lado="end"):
    return seta(x, YC - r, x, YC + r) + txtbg(x - 4 if lado == "end" else x + 4, YC + 4, rot, 11, lado)

def cilindrica():
    R, r = 36, 24
    pts = [(X0, YC - R), (XS, YC - R), (XS, YC - r), (XT, YC - r), (XT, YC + r), (XS, YC + r), (XS, YC + R), (X0, YC + R)]
    g = path(P(pts), PECA)
    g += lin(XS, YC + R, XS, YC + R + 14) + lin(XT, YC + r, XT, YC + R + 14) + cota_h(XS, XT, YC + R + 10, "l1", YC + R + 14)
    g += cota_v(XT - 26, r, "Ø d1", "end")
    g += txtbg(XS + 34, YC - 6, "j6 / k6 / m6", 10)
    g += txt(X0 + 4, YC - 8, "Ø do eixo", 9, "start", "#777", False)
    g += rotulo("DIN 748 (cilíndrica)")
    return g + eixo_linha(X0 - 4, XT + 8, YC) + marca_ponta(XT)

def conica(pino):
    R = 36; r1 = 34
    xc1 = XT - (50 if pino else 0)          # fim do cone
    l2px = xc1 - XS
    r0 = r1 - l2px * 0.12                  # conicidade exagerada para ver
    rp = 15
    top = [(X0, YC - R), (XS, YC - R), (XS, YC - r1), (xc1, YC - r0)]
    if pino:
        top += [(xc1, YC - rp), (XT, YC - rp), (XT, YC + rp), (xc1, YC + rp)]
    else:
        top += [(xc1, YC + r0)]
    pts = top + [(xc1, YC + r0)] * pino + [(XS, YC + r1), (XS, YC + R), (X0, YC + R)]
    g = path(P(pts), PECA)
    if pino:   # rosca: linhas finas no pino
        g += lin(xc1 + 2, YC - rp + 3, XT - 2, YC - rp + 3, "#555", 0.8) + lin(xc1 + 2, YC + rp - 3, XT - 2, YC + rp - 3, "#555", 0.8)
    yb = YC + R + 10
    g += lin(XS, YC + R, XS, yb + 4) + lin(xc1, YC + r0, xc1, yb + 4)
    g += cota_h(XS, xc1, yb, "l2", yb + 4)
    if pino:
        g += lin(XT, YC + rp, XT, yb + 4) + cota_h(xc1, XT, yb, "l3", yb + 4)
        g += txtbg((xc1 + XT) / 2, YC + 4, "d3", 11)
        g += rotulo("cônica 1:10 + pino")
    else:
        g += rotulo("cônica 1:10 sem pino")
    g += seta(XS + 8, YC - r1 + 0.96 * 0 + 1, XS + 8, YC + r1 - 1) + txtbg(XS + 12, YC - 8, "Ø d1", 11, "start")
    g += txtbg(XS + l2px * 0.55, YC - r0 - 8, "1:10", 11)
    return g + eixo_linha(X0 - 4, XT + 8, YC) + marca_ponta(XT)

save("Fig_din748_eixo", cilindrica())
save("Fig_din748_eixo_cone", conica(True))
save("Fig_din748_eixo_conesp", conica(False))
print("ok")
