# Figuras cotadas da fase 5 (220x120): canal de o-ring e alojamento de gaxeta
import math, os, sys
src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "gerar_svg2.py"), encoding="utf-8").read()
exec(src.split("# ---------------- canal")[0])          # mesmos auxiliares e estilo da fase 2
ORING = "#3a3a3a"

def circ(cx, cy, r): return f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{r:.1f}" fill="{ORING}"/>'

def gaxeta_u(x0, x1, yb, yt, pressao_dir):
    """perfil em U: base do lado oposto à pressão, lábios abertos para ela"""
    if pressao_dir > 0:   # pressão à direita: abertura à direita
        xa, xb = x0, x1
    else:
        xa, xb = x1, x0
    xm = xa + (xb - xa) * 0.45
    ym = (yb + yt) / 2
    pts = [(xa, yb), (xb, yb), (xm, ym), (xb, yt), (xa, yt)]
    return path(P(pts), ORING, "#222", 0.8)

def canal_radial(furo, gaxeta):
    x0, x1, yc = 20, 200, 58
    b, t, a = 24, 12, 34
    gx1 = x1 - a; gx0 = gx1 - b
    nome_b = "L" if gaxeta else "b1"
    nome_t = "S" if gaxeta else "t1"
    xd = gx0 + 3                                  # cota do Ø do fundo
    g = ""
    if not furo:
        R = 34
        pts = [(x0, yc-R), (gx0, yc-R), (gx0, yc-R+t), (gx1, yc-R+t), (gx1, yc-R), (x1, yc-R), (x1, yc+R),
               (gx1, yc+R), (gx1, yc+R-t), (gx0, yc+R-t), (gx0, yc+R), (x0, yc+R)]
        g += path(P(pts), PECA)
        g += lin(x0, yc-R-1.5, x1+8, yc-R-1.5, "#999", 0.8, "3,2")      # furo do cilindro
        for ysup, yfun, s in ((yc-R, yc-R+t, -1), (yc+R, yc+R-t, 1)):
            if gaxeta:
                g += gaxeta_u(gx0+7, gx1-1, yfun, ysup - s*1.5, -1)
            else:
                ro = t/2 + 1
                g += circ(gx1 - ro - 2, yfun + s*ro, ro)
        yb = yc - R - 7
        g += lin(gx0, yc-R, gx0, yb-3) + lin(gx1, yc-R, gx1, yb-3) + seta_ext(gx0, yb, gx1, yb, 8) + txt(gx0-12, yb+4, nome_b, 12, "end")
        xt = gx1 + 10
        g += lin(gx1, yc+R-t, xt+4, yc+R-t)
        g += seta_ext(xt, yc+R-t, xt, yc+R, 6) + txt(xt+5, yc+R-t/2+4, nome_t, 12, "start")
        g += lin(x1, yc+R, x1, yc+R+13) + lin(gx1, yc+R, gx1, yc+R+13) + seta(gx1, yc+R+10, x1, yc+R+10)
        g += txt((gx1+x1)/2, yc+R+21, "a", 11)
        g += seta(xd, yc-R+t, xd, yc+R-t) + txtbg(xd-5, yc+4, "Ø d" if gaxeta else "Ø d3", 12, "end")
        g += txt(x0+6, yc-10, "Ø do eixo = D" if gaxeta else "Ø do eixo = d4", 9, "start", "#777", False)
        g += leader(gx0 - 16, yc+R-t+15, gx0 + 1.5, yc+R-t + 1.5) + txt(gx0 - 18, yc+R-t+22, "r" if gaxeta else "r1", 11, "end")
        g += rotulo("ISO 5597 (pistão)" if gaxeta else "o-ring no eixo")
    else:
        R, rf = 37, 15
        top = [(x0, yc-R), (x1, yc-R), (x1, yc-rf), (gx1, yc-rf), (gx1, yc-rf-t), (gx0, yc-rf-t), (gx0, yc-rf), (x0, yc-rf)]
        bot = [(x0, yc+rf), (gx0, yc+rf), (gx0, yc+rf+t), (gx1, yc+rf+t), (gx1, yc+rf), (x1, yc+rf), (x1, yc+R), (x0, yc+R)]
        g += HATCH + path(P(top), "url(#h)") + path(P(bot), "url(#h)")
        g += lin(x0, yc-rf+1.5, x1+8, yc-rf+1.5, "#999", 0.8, "3,2")    # haste
        for yfun, s in ((yc-rf-t, -1), (yc+rf+t, 1)):
            if gaxeta:
                g += gaxeta_u(gx0+7, gx1-1, yfun, yfun - s*(t+1.5), -1)
            else:
                ro = t/2 + 1
                g += circ(gx1 - ro - 2, yfun - s*ro, ro)
        g += seta(xd, yc-rf-t, xd, yc+rf+t) + txtbg(xd-9, yc+4, "Ø D" if gaxeta else "Ø d6", 12, "end")
        yb = yc - R - 7
        g += lin(gx0, yc-R, gx0, yb-3) + lin(gx1, yc-R, gx1, yb-3) + seta_ext(gx0, yb, gx1, yb, 8) + txt(gx0-12, yb+4, nome_b, 12, "end")
        g += lin(gx1, yc+R, gx1, yc+R+12) + lin(x1, yc+R, x1, yc+R+12) + seta(gx1, yc+R+9, x1, yc+R+9) + txt((gx1+x1)/2, yc+R+20, "a", 11)
        xt = gx1 + 12
        g += lin(gx1, yc+rf+t, xt+4, yc+rf+t)
        g += txtbg(xt+8, yc+rf+t/2+5, nome_t, 12, "start")
        g += txtbg(x0+4, yc-3, "furo Ø = haste d" if gaxeta else "furo Ø = haste d8", 9, "start")
        g += rotulo("haste: S e L manuais" if gaxeta else "o-ring no furo")
    return g + eixo_linha(x0-4, x1+6, yc) + marca_ponta(x1)

def canal_face():
    x0, x1, yc, R = 20, 176, 58, 40
    t3, b2 = 14, 14
    ro = 30; ri = ro - b2
    top = [(x0, yc-R), (x1, yc-R), (x1, yc-ro), (x1-t3, yc-ro), (x1-t3, yc-ri), (x1, yc-ri),
           (x1, yc+ri), (x1-t3, yc+ri), (x1-t3, yc+ro), (x1, yc+ro), (x1, yc+R), (x0, yc+R)]
    g = path(P(top), PECA)
    g += lin(x1+1.5, yc-R-4, x1+1.5, yc+R+4, "#999", 0.8, "3,2")      # tampa / flange
    r = t3/2 + 1
    g += circ(x1 - r + 1, yc-ro + r, r) + circ(x1 - r + 1, yc+ro - r, r)
    # b2 e t3 (em cima)
    xb = x1 + 14
    g += lin(x1, yc-ro, xb+4, yc-ro) + lin(x1, yc-ri, xb+4, yc-ri)
    g += seta_ext(xb, yc-ro, xb, yc-ri, 6) + txt(xb+5, yc-(ro+ri)/2+4, "b2", 12, "start")
    yt = yc + R + 9
    g += lin(x1-t3, yc+ro, x1-t3, yt+3) + lin(x1, yc+R, x1, yt+3)
    g += seta_ext(x1-t3, yt, x1, yt, 7) + txt(x1-t3-10, yt+4, "t3", 12, "end")
    # Ø externo (pressão interna)
    xd = x1 - t3 - 22
    g += lin(xd-4, yc-ro, x1-t3, yc-ro, COTA, 0.6) + lin(xd-4, yc+ro, x1-t3, yc+ro, COTA, 0.6)
    g += seta(xd, yc-ro, xd, yc+ro) + txtbg(xd-4, yc-8, "Ø d9 = d1 + 2 d2", 10, "end")
    g += cinza(x0, yc + R + 13, "pressão externa: Ø int. = d1", "start", 8)
    g += rotulo("o-ring axial (face)")
    return g + eixo_linha(x0-4, x1+10, yc) + marca_ponta(x1)

save("Fig_oring_eixo", canal_radial(False, False))
save("Fig_oring_furo", canal_radial(True, False))
save("Fig_oring_face", canal_face())
save("Fig_gaxeta_eixo", canal_radial(False, True))
save("Fig_gaxeta_furo", canal_radial(True, True))
print("ok")
