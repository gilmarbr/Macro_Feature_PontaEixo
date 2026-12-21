# Figuras cotadas da fase 7 (220x120): rosca externa (eixo) e interna (furo)
import math, os, sys
src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "gerar_svg2.py"), encoding="utf-8").read()
exec(src.split("# ---------------- canal")[0])          # mesmos auxiliares e estilo da fase 2

def dentes(xa, xb, yc, rr, rc, p, lado):
    """perfil em dente de serra de xb (ponta) até xa; lado = -1 em cima, +1 embaixo"""
    pts, x, i = [], xb, 0
    while x > xa + 1e-6:
        pts.append((x, yc + lado * (rc if i % 2 == 0 else rr)))
        x -= p / 2; i += 1
    pts.append((xa, yc + lado * (rc if i % 2 == 0 else rr)))
    return pts

def fig_eixo():
    x0, x1, yc = 14, 206, 64
    R, rr, p = 30, 25, 10            # Ø d, raiz, passo
    L = 104; xt = x1 - L             # fim da rosca útil
    g2 = 16; xg = xt - g2; rg = 22   # alívio
    ch = R - rr + 1                  # chanfro 45°
    # contorno de cima (da ponta para trás) e de baixo, espelhado
    cima = [(x1, yc - rr + 1), (x1 - ch, yc - R)]
    cima += [(x, y) for x, y in dentes(xt, x1 - ch, yc, rr, R, p, -1)][1:]
    cima += [(xt - 4, yc - R), (xt - 4 - (R - rg) * 0.58, yc - rg), (xg, yc - rg), (xg, yc - R), (x0, yc - R)]
    baixo = [(x, 2 * yc - y) for x, y in reversed(cima)]
    g = path(P(cima + baixo), PECA)
    g += lin(x0, yc - R - 2, x0, yc + R + 2, "#555", 0.6, "4,2")           # continua para dentro
    # L
    g += lin(xt, yc - R, xt, yc - R - 12) + lin(x1, yc - rr, x1, yc - R - 12)
    g += seta(xt, yc - R - 9, x1, yc - R - 9) + txt((xt + x1) / 2, yc - R - 12, "L", 12)
    # passo P, embaixo
    xp = x1 - ch - p
    g += lin(xp, yc + R, xp, yc + R + 13) + lin(xp + p, yc + R, xp + p, yc + R + 13)
    g += seta_ext(xp, yc + R + 10, xp + p, yc + R + 10, 7) + txt(xp - 9, yc + R + 14, "P", 12, "end")
    # Ø d
    xd = 40
    g += seta(xd, yc - R, xd, yc + R) + txtbg(xd + 4, yc + 4, "Ø d", 12, "start")
    g += cinza(xg - 2, yc + R + 14, "alívio ISO 4755", "end", 8)
    g += eixo_linha(x0 - 4, x1 + 6, yc) + marca_ponta(x1)
    g += rotulo("rosca externa")
    return g

def fig_furo():
    x0, x1, yc = 14, 206, 64
    D, d1, p = 26, 20, 10            # raio maior, raio do furo (núcleo)
    L = 110; xt = x1 - L; prof = L + 22
    xf = x1 - prof                   # fundo do furo
    e = 6                            # escareado
    top = 22
    # material de cima: face em x1, furo de raio d1 a partir do fundo
    dz = dentes(xt, x1 - e, yc, D, d1, p, -1)
    cont = [(x1, top), (x1, yc - D - e + 2), (x1 - e, yc - D + 2 - 2)] + dz[1:]
    cont += [(xt, yc - d1), (xf + 6, yc - d1), (xf, yc - d1 + 6 * 0.58), (xf, yc + 0)]
    cont_b = [(x, 2 * yc - y) for x, y in reversed(cont[:-1])]
    # sólido com o furo recortado (um polígono só, de cima e de baixo)
    poli = [(x0, top)] + cont + cont_b + [(x0, 2 * yc - top)]
    g = HATCH + path(P(poli), "url(#h)")
    g += lin(x0, top - 2, x0, 2 * yc - top + 2, "#555", 0.6, "4,2")
    # L (em cima, dentro do furo)
    g += lin(xt, yc - d1, xt, yc - 8) + seta(xt, yc - 5 - 6, x1, yc - 5 - 6) + txtbg((xt + x1) / 2, yc - 13, "L", 12)
    # Ø D
    xd = x1 - e - p * 2.5
    g += seta(xd, yc - D, xd, yc + D) + txtbg(xd - 5, yc + 18, "Ø D", 11, "end")
    g += cinza(x0 + 2, 118, "furo cego (L) ou passante", "start", 8)
    g += eixo_linha(x0 - 4, x1 + 6, yc) + marca_ponta(x1, "face")
    g += rotulo("rosca interna")
    return g

save("Fig_rosca_eixo", fig_eixo())
save("Fig_rosca_furo", fig_furo())
print("ok")
