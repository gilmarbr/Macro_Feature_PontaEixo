# Figuras cotadas da fase 6 (220x120): rasgo de chaveta DIN 6885
import math, os, sys
src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "gerar_svg2.py"), encoding="utf-8").read()
exec(src.split("# ---------------- canal")[0])          # mesmos auxiliares e estilo da fase 2

def secao_eixo(cx, cy, R, hw, t):
    """corte do eixo com o rasgo em cima"""
    ye = cy - math.sqrt(R*R - hw*hw)
    d = (f"M{cx-hw:.2f},{ye:.2f} L{cx-hw:.2f},{cy-R+t:.2f} L{cx+hw:.2f},{cy-R+t:.2f} L{cx+hw:.2f},{ye:.2f} "
         f"A{R},{R} 0 1 1 {cx-hw:.2f},{ye:.2f} Z")
    g = HATCH + path(d, "url(#h)")
    g += lin(cx, cy-R-4, cx, cy+R+4, "#555", 0.7, "8,2,2,2") + lin(cx-R-4, cy, cx+R+4, cy, "#555", 0.7, "8,2,2,2")
    yb = cy - R - 9
    g += lin(cx-hw, cy-R+t, cx-hw, yb-3) + lin(cx+hw, cy-R+t, cx+hw, yb-3)
    g += seta_ext(cx-hw, yb, cx+hw, yb, 8) + txt(cx-hw-11, yb+4, "b", 12, "end")
    xt = cx + R + 8
    g += lin(cx+hw, cy-R, xt+4, cy-R) + lin(cx+hw, cy-R+t, xt+4, cy-R+t)
    g += seta_ext(xt, cy-R, xt, cy-R+t, 6) + txt(xt+5, cy-R+t/2+4, "t1", 12, "start")
    g += txtbg(cx, cy + R*0.45, "Ø d", 11)
    return g

def vista_eixo(aberto):
    x0, x1, yc, R = 112, 204, 64, 28
    hw = 8
    g = path(P([(x0, yc-R), (x1, yc-R), (x1, yc+R), (x0, yc+R)]), PECA)
    g += lin(x0, yc-R-2, x0, yc+R+2, "#555", 0.6, "4,2")             # continua para dentro
    if aberto:
        xs1 = x1 - 58
        d = (f"M{x1:.2f},{yc-hw:.2f} L{xs1+hw:.2f},{yc-hw:.2f} A{hw},{hw} 0 0 0 {xs1+hw:.2f},{yc+hw:.2f} "
             f"L{x1:.2f},{yc+hw:.2f}")
        g += path(d, "#ffffff")
        g += lin(xs1, yc, xs1, yc-R-10) + seta(xs1, yc-R-7, x1, yc-R-7) + txt((xs1+x1)/2, yc-R-10, "L", 12)
    else:
        a, L = 14, 58
        xs2 = x1 - a; xs1 = xs2 - L
        d = (f"M{xs1+hw:.2f},{yc-hw:.2f} L{xs2-hw:.2f},{yc-hw:.2f} A{hw},{hw} 0 0 1 {xs2-hw:.2f},{yc+hw:.2f} "
             f"L{xs1+hw:.2f},{yc+hw:.2f} A{hw},{hw} 0 0 1 {xs1+hw:.2f},{yc-hw:.2f} Z")
        g += path(d, "#ffffff")
        g += lin(xs1, yc, xs1, yc-R-10) + lin(xs2, yc, xs2, yc-R-10)
        g += seta(xs1, yc-R-7, xs2, yc-R-7) + txt((xs1+xs2)/2, yc-R-10, "L", 12)
        g += lin(xs2, yc+hw, xs2, yc+R+13) + lin(x1, yc+R, x1, yc+R+13)
        g += seta_ext(xs2, yc+R+10, x1, yc+R+10, 7) + txt(xs2-10, yc+R+14, "a", 12, "end")
    return g + eixo_linha(x0-4, x1+6, yc) + marca_ponta(x1)

def fig_eixo(aberto):
    g = secao_eixo(48, 66, 32, 8, 11) + vista_eixo(aberto)
    g += rotulo("rasgo aberto na ponta" if aberto else "DIN 6885 forma A")
    return g

def fig_furo():
    cx, cy, Ro, r, hw, t = 62, 66, 44, 25, 8, 10
    ye = cy - math.sqrt(r*r - hw*hw)
    furo = (f"M{cx-hw:.2f},{ye:.2f} L{cx-hw:.2f},{cy-r-t:.2f} L{cx+hw:.2f},{cy-r-t:.2f} L{cx+hw:.2f},{ye:.2f} "
            f"A{r},{r} 0 1 1 {cx-hw:.2f},{ye:.2f} Z")
    fora = f"M{cx-Ro},{cy} A{Ro},{Ro} 0 1 1 {cx+Ro},{cy} A{Ro},{Ro} 0 1 1 {cx-Ro},{cy} Z"
    g = HATCH + path(fora + " " + furo, "url(#h)", extra='fill-rule="evenodd"')
    g += lin(cx, cy-Ro-3, cx, cy+Ro+3, "#555", 0.7, "8,2,2,2") + lin(cx-Ro-3, cy, cx+Ro+3, cy, "#555", 0.7, "8,2,2,2")
    # b dentro do furo, logo abaixo do rasgo
    yb = cy - r + 9
    g += lin(cx-hw, ye, cx-hw, yb+3) + lin(cx+hw, ye, cx+hw, yb+3)
    g += seta_ext(cx-hw, yb, cx+hw, yb, 7) + txtbg(cx-hw-9, yb+4, "b", 12, "end")
    # d + t2
    xt = cx + Ro + 12
    g += lin(cx+hw, cy-r-t, xt+4, cy-r-t) + lin(cx, cy+r, xt+4, cy+r)
    g += seta(xt, cy-r-t, xt, cy+r) + txtbg(xt+4, cy+4, "d + t2", 12, "start")
    g += txtbg(cx, cy + r*0.55, "Ø d", 11)
    g += cinza(140, 98, "passante, ou com", "start", 8) + cinza(140, 108, "L a partir da ponta", "start", 8)
    g += rotulo("rasgo no cubo")
    return g

save("Fig_chaveta_eixo", fig_eixo(False))
save("Fig_chaveta_aberto", fig_eixo(True))
save("Fig_chaveta_furo", fig_furo())
print("ok")
