# Figuras cotadas da fase 2 (220x120), mesmo estilo de gerar_svg.py
import math, os, sys
OUT = sys.argv[1]
W, H = 220, 120
COTA = "#1f5fbf"; PECA, PECA_L = "#d9dee4", "#222"
HATCH = '<defs><pattern id="h" width="6" height="6" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><line x1="0" y1="0" x2="0" y2="6" stroke="#888" stroke-width="1"/></pattern></defs>'
def svg(body): return f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}"><rect width="{W}" height="{H}" fill="#ffffff"/>{body}</svg>\n'
def txt(x, y, s, size=13, anchor="middle", cor=COTA, it=True):
    return f'<text x="{x:.1f}" y="{y:.1f}" font-family="Segoe UI, Arial" font-size="{size}" font-style="{"italic" if it else "normal"}" fill="{cor}" text-anchor="{anchor}">{s}</text>'
def lin(x1, y1, x2, y2, cor=COTA, w=0.8, dash=None):
    d = f' stroke-dasharray="{dash}"' if dash else ""
    return f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" stroke="{cor}" stroke-width="{w}"{d}/>'
def tip(x, y, ang, L=6, w=2.6):
    return f'<polygon points="{x:.1f},{y:.1f} {x-L*math.cos(ang)+w*math.sin(ang):.1f},{y-L*math.sin(ang)-w*math.cos(ang):.1f} {x-L*math.cos(ang)-w*math.sin(ang):.1f},{y-L*math.sin(ang)+w*math.cos(ang):.1f}" fill="{COTA}"/>'
def seta(x1, y1, x2, y2):
    a = math.atan2(y2-y1, x2-x1)
    return lin(x1, y1, x2, y2, COTA, 1) + tip(x2, y2, a) + tip(x1, y1, a+math.pi)
def seta_ext(x1, y1, x2, y2, ext=10):
    """cota curta: setas por fora apontando para dentro"""
    a = math.atan2(y2-y1, x2-x1); c, s = math.cos(a), math.sin(a)
    return lin(x1-ext*c, y1-ext*s, x2+ext*c, y2+ext*s, COTA, 1) + tip(x1, y1, a) + tip(x2, y2, a+math.pi)
def leader(x1, y1, x2, y2):
    return lin(x1, y1, x2, y2, COTA, 1) + tip(x2, y2, math.atan2(y2-y1, x2-x1))
def path(d, fill, stroke=PECA_L, sw=1.4, extra=""):
    return f'<path d="{d}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}" stroke-linejoin="round" {extra}/>'
def P(pts): return "M" + " L".join(f"{x:.2f},{y:.2f}" for x, y in pts) + " Z"
def eixo_linha(x0, x1, yc): return lin(x0, yc, x1, yc, "#555", 0.7, "8,2,2,2")
def marca_ponta(x, rot="ponta"):
    return txt(x+1, 12, rot, 9, "end", "#777", False) + f'<polygon points="{x},16 {x-4},22 {x+4},22" fill="#777"/>'
def cinza(x, y, s, anchor="start", size=9):
    w = 0.55*size*len(s) + 4
    x0 = x - 2 if anchor == "start" else x - w + 2
    return f'<rect x="{x0:.1f}" y="{y-size:.1f}" width="{w:.1f}" height="{size+3:.1f}" fill="#ffffff"/>' + txt(x, y, s, size, anchor, "#666", False)
def rotulo(s): return cinza(6, 13, s, "start", 10)
def txtbg(x, y, s, size=12, anchor="middle"):
    w = 0.62*size*len(s) + 4; h = size + 2
    x0 = x - w/2 if anchor == "middle" else (x - 2 if anchor == "start" else x - w + 2)
    return f'<rect x="{x0:.1f}" y="{y-size+1:.1f}" width="{w:.1f}" height="{h:.1f}" fill="#ffffff" opacity="0.9"/>' + txt(x, y, s, size, anchor)
def save(nome, body): open(os.path.join(OUT, nome + ".svg"), "w", encoding="utf-8").write(svg(body))

# ---------------- canal para anel elástico -----------------------------------
def anel(furo):
    x0, x1, yc = 20, 200, 56
    m, a, t = 13, 36, 7
    gx1 = x1 - a; gx0 = gx1 - m
    g = ""
    if not furo:
        R = 34
        pts = [(x0, yc-R), (gx0, yc-R), (gx0, yc-R+t), (gx1, yc-R+t), (gx1, yc-R), (x1, yc-R), (x1, yc+R),
               (gx1, yc+R), (gx1, yc+R-t), (gx0, yc+R-t), (gx0, yc+R), (x0, yc+R)]
        g += path(P(pts), PECA)
        ytop, ybot = yc-R+t, yc+R-t
        g += lin(gx0, yc-R, gx0, yc-R-13) + lin(gx1, yc-R, gx1, yc-R-13) + seta_ext(gx0, yc-R-9, gx1, yc-R-9) + txt((gx0+gx1)/2, yc-R-13, "m")
        g += lin(gx1, yc+R, gx1, yc+R+12) + lin(x1, yc+R, x1, yc+R+12) + seta(gx1, yc+R+9, x1, yc+R+9) + txt((gx1+x1)/2, yc+R+21, "a (≥ n)", 11)
        g += seta((gx0+gx1)/2, ytop, (gx0+gx1)/2, ybot) + txt(gx0-4, yc+4, "Ø d2", 12, "end")
        g += txt(x0+6, yc-6, "Ø d1", 11, "start", "#777")
        g += rotulo("DIN 471 (eixo)")
    else:
        R, rf = 38, 17
        top = [(x0, yc-R), (x1, yc-R), (x1, yc-rf), (gx1, yc-rf), (gx1, yc-rf-t), (gx0, yc-rf-t), (gx0, yc-rf), (x0, yc-rf)]
        bot = [(x0, yc+rf), (gx0, yc+rf), (gx0, yc+rf+t), (gx1, yc+rf+t), (gx1, yc+rf), (x1, yc+rf), (x1, yc+R), (x0, yc+R)]
        g += HATCH + path(P(top), "url(#h)") + path(P(bot), "url(#h)")
        g += seta((gx0+gx1)/2, yc-rf-t, (gx0+gx1)/2, yc+rf+t) + txt(gx0-4, yc+4, "Ø d2", 12, "end")
        g += lin(gx0, yc-rf-t, gx0, yc-R-12) + lin(gx1, yc-rf-t, gx1, yc-R-12) + seta_ext(gx0, yc-R-8, gx1, yc-R-8) + txt((gx0+gx1)/2, yc-R-11, "m")
        g += lin(gx1, yc+rf+t, gx1, yc+R+12) + lin(x1, yc+R, x1, yc+R+12) + seta(gx1, yc+R+9, x1, yc+R+9) + txt((gx1+x1)/2, yc+R+21, "a (≥ n)", 11)
        g += txt(x0+4, yc-4, "furo Ø d1", 10, "start", "#777")
        g += rotulo("DIN 472 (furo)")
    return g + eixo_linha(x0-4, x1+6, yc) + marca_ponta(x1)

# ---------------- alívio DIN 509 (detalhe do canto) ---------------------------
def alivio(furo, formaF):
    fy = (lambda y: H - y) if furo else (lambda y: y)
    X0, Ys = 72, 58          # face do encosto e superfície do cilindro
    t1, r, f = 15, 13, 92
    xs = f - t1/math.tan(math.radians(15))
    yb = Ys + t1              # fundo
    t2 = 11
    if not formaF:
        start = [(8, 18), (X0, 18), (X0, yb-r)]
        arc_from, arc_c = (X0, yb-r), (X0+r, yb-r)
        arc_to = (X0+r, yb)
    else:
        ywall = Ys - 26
        start = [(8, 18), (X0, 18), (X0, ywall), (X0-t2, yb-r)]
        arc_from, arc_to = (X0-t2, yb-r), (X0-t2+r, yb)
    rest = [(X0+xs, yb), (X0+f, Ys), (212, Ys), (212, 112), (8, 112)]
    def pt(p): return f"{p[0]:.2f},{fy(p[1]):.2f}"
    sweep = 1 if furo else 0
    d = "M" + " L".join(pt(p) for p in start) + f" A{r},{r} 0 0 {sweep} {pt(arc_to)} L" + " L".join(pt(p) for p in rest) + " Z"
    g = HATCH + path(d, "url(#h)")
    # superfície original (tracejada) e face original na forma F
    g += lin(X0, fy(Ys), X0+f, fy(Ys), "#999", 0.8, "3,2")
    if formaF: g += lin(X0, fy(ywall), X0, fy(yb), "#999", 0.8, "3,2")
    # f
    xf0 = X0-t2 if formaF else X0
    yf = Ys - 22
    g += lin(X0+f, fy(Ys), X0+f, fy(yf-4)) + seta(X0, fy(yf), X0+f, fy(yf)) + txt(X0+f/2, fy(yf) + (13 if furo else -3), "f")
    # t1
    xt = X0 + f + 22
    g += lin(X0+xs, fy(yb), xt+4, fy(yb)) + lin(X0+f, fy(Ys), xt+4, fy(Ys))
    g += seta_ext(xt, fy(Ys), xt, fy(yb), 8) + txt(xt+6, fy((Ys+yb)/2)+4, "t1", 13, "start")
    # r
    ca = (arc_to[0], arc_from[1])
    pm = (ca[0] - r*math.cos(math.radians(45)), ca[1] + r*math.sin(math.radians(45)))
    lx, ly = ca[0]+46, yb+20
    g += leader(lx, fy(ly), pm[0], fy(pm[1])) + txtbg(lx+8, fy(ly)+5, "r", 13)
    # 15°
    xa = X0 + f
    g += lin(X0+xs, fy(yb), X0+xs+44, fy(yb), "#999", 0.6)
    g += txt(X0+xs+40, fy(yb) + (-4 if furo else 13), "15°", 11)
    if formaF:
        yt2 = yb + 14
        g += lin(X0-t2, fy(yb), X0-t2, fy(yt2+3)) + lin(X0, fy(yb), X0, fy(yt2+3))
        g += seta_ext(X0-t2, fy(yt2), X0, fy(yt2), 8) + txt(X0+12, fy(yt2) + 4, "t2", 13, "start")
        g += txt(X0-t2-6, fy(Ys-8)+4, "8°", 11, "end")
    g += cinza(12, fy(Ys+40)+4, "encosto", "start")
    g += cinza(208, fy(Ys + 36) + 4, "furo" if furo else "eixo", "end")
    g += rotulo("DIN 509 forma " + ("F" if formaF else "E"))
    return g

# ---------------- furo de centro DIN 332 --------------------------------------
def centro(formaB):
    x1, yc, R, x0 = 188, 60, 44, 20
    k = 8.0
    d, DA, t, DB, tB = 2.5, 5.3, 4.6, 8, 5.4
    rd, rA = d/2*k, DA/2*k
    h60 = (rA - rd)/math.tan(math.radians(30))
    if formaB:
        rB = DB/2*k; h120 = (rB - rA)/math.tan(math.radians(60)); tt = tB*k
        hole = [(x1, yc-rB), (x1-h120, yc-rA), (x1-h120-h60, yc-rd), (x1-tt, yc-rd), (x1-tt-rd*0.6, yc),
                (x1-tt, yc+rd), (x1-h120-h60, yc+rd), (x1-h120, yc+rA), (x1, yc+rB)]
        boca = rB
    else:
        h120 = 0; tt = t*k
        hole = [(x1, yc-rA), (x1-h60, yc-rd), (x1-tt, yc-rd), (x1-tt-rd*0.6, yc), (x1-tt, yc+rd), (x1-h60, yc+rd), (x1, yc+rA)]
        boca = rA
    outer = [(x0, yc-R), (x1, yc-R), (x1, yc+R), (x0, yc+R)]
    g = HATCH + path(P(outer) + " " + P(hole), "url(#h)", PECA_L, 1.4, 'fill-rule="evenodd"')
    xD = x1 + 9
    g += lin(x1, yc-boca, xD+4, yc-boca) + lin(x1, yc+boca, xD+4, yc+boca) + seta_ext(xD, yc-boca, xD, yc+boca, 6)
    g += txt(xD+4, yc+4, "D", 12, "start")
    xd = x1 - h120 - h60 - (tt - h120 - h60)/2
    g += seta_ext(xd, yc-rd, xd, yc+rd, 7) + txtbg(xd, yc+rd+20, "Ø d", 12)
    yt = yc + R + 9
    g += lin(x1-tt, yc+rd, x1-tt, yt+3) + lin(x1, yc+R, x1, yt+3) + seta(x1-tt, yt, x1, yt) + txt(x1-tt/2, yt-3, "t", 12)
    g += txtbg(x1-h120-h60/2-6, yc-rA-6, "60°", 11)
    if formaB: g += txtbg(x1-4, yc-rB-10, "120°", 11, "end")
    g += eixo_linha(x0-4, x1+6, yc)
    g += rotulo("DIN 332-1 forma " + ("B" if formaB else "A"))
    return g

save("Fig_anel_eixo", anel(False)); save("Fig_anel_furo", anel(True))
save("Fig_alivio_eixo", alivio(False, False)); save("Fig_alivio_eixo_f", alivio(False, True))
save("Fig_alivio_furo", alivio(True, False)); save("Fig_alivio_furo_f", alivio(True, True))
save("Fig_centro_eixo", centro(False)); save("Fig_centro_eixo_b", centro(True))
print("ok")
