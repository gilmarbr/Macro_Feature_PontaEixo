import math, os, sys
OUT = sys.argv[1]
CORPO, CORPO_L = "#c3ccd6", "#46505a"
AMAR, AMAR_L = "#f5c330", "#8a6400"
COTA = "#1f5fbf"
def svg(w, h, body, bg=None):
    b = f'<rect width="{w}" height="{h}" fill="{bg}"/>' if bg else ""
    return f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="0 0 {w} {h}">{b}{body}</svg>\n'
def poly(pts, fill, stroke, sw=2.5, extra=""):
    return f'<polygon points="{" ".join(f"{x:.2f},{y:.2f}" for x,y in pts)}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}" stroke-linejoin="round" {extra}/>'
def ngon(cx, cy, a, n, rot=0):
    rv = a/math.cos(math.pi/n)
    return [(cx+rv*math.cos(rot+math.pi/n+2*math.pi*k/n), cy+rv*math.sin(rot+math.pi/n+2*math.pi*k/n)) for k in range(n)]
def clip_shape(cx, cy, a, n, ro, rot=0):
    """n-gono (apotema a) recortado por circulo raio ro: path com linhas e arcos"""
    t = math.sqrt(ro*ro-a*a); d = ""
    for k in range(n):
        th = rot+2*math.pi*k/n
        p1 = (cx+a*math.cos(th)+t*math.sin(th), cy+a*math.sin(th)-t*math.cos(th))
        p2 = (cx+a*math.cos(th)-t*math.sin(th), cy+a*math.sin(th)+t*math.cos(th))
        d += (f"M{p1[0]:.2f},{p1[1]:.2f} " if k == 0 else f"L{p1[0]:.2f},{p1[1]:.2f} ")
        d += f"L{p2[0]:.2f},{p2[1]:.2f} "
        th1 = rot+2*math.pi*(k+1)/n
        q1 = (cx+a*math.cos(th1)+t*math.sin(th1), cy+a*math.sin(th1)-t*math.cos(th1))
        d += f"A{ro:.2f},{ro:.2f} 0 0 1 {q1[0]:.2f},{q1[1]:.2f} "
    return d + "Z"
def rounded_ngon(cx, cy, a, n, r, rot=0):
    pn = math.pi/n; cc = (a-r)/math.cos(pn); d = ""
    for k in range(n):
        th = rot+2*math.pi*k/n
        c1 = (cx+cc*math.cos(th+pn), cy+cc*math.sin(th+pn))
        cp = (cx+cc*math.cos(th-pn), cy+cc*math.sin(th-pn))
        p1 = (cp[0]+r*math.cos(th), cp[1]+r*math.sin(th))
        p2 = (c1[0]+r*math.cos(th), c1[1]+r*math.sin(th))
        th1 = th+2*pn
        q1 = (c1[0]+r*math.cos(th1), c1[1]+r*math.sin(th1))
        d += (f"M{p1[0]:.2f},{p1[1]:.2f} " if k == 0 else f"L{p1[0]:.2f},{p1[1]:.2f} ")
        d += f"L{p2[0]:.2f},{p2[1]:.2f} A{r:.2f},{r:.2f} 0 0 1 {q1[0]:.2f},{q1[1]:.2f} "
    return d + "Z"
def path(d, fill, stroke, sw=2.5, extra=""):
    return f'<path d="{d}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}" stroke-linejoin="round" {extra}/>'
def circ(cx, cy, r, fill, stroke, sw=2.5, extra=""):
    return f'<circle cx="{cx}" cy="{cy}" r="{r}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}" {extra}/>'
def save(nome, s):
    open(os.path.join(OUT, nome + ".svg"), "w", encoding="utf-8").write(s)

# ---------------- ícones 64x64 (botões e árvore) -----------------------------
c = 32
save("Perfil_quadrado", svg(64, 64, circ(c, c, 28, CORPO, CORPO_L) + path(clip_shape(c, c, 19, 4, 24.5, math.pi/4*0), AMAR, AMAR_L)))
save("Perfil_sextavado", svg(64, 64, circ(c, c, 28, CORPO, CORPO_L) + poly(ngon(c, c, 21, 6, -math.pi/2+math.pi/6*0), AMAR, AMAR_L)))
save("Perfil_doisplanos", svg(64, 64, circ(c, c, 28, CORPO, CORPO_L) + path(clip_shape(c, c, 19, 2, 25.5), AMAR, AMAR_L)))
# chanfro e raio: vista lateral da ponta do eixo
def lateral(destaque):
    y0, y1, x0, x1, k = 14, 50, 3, 61, 10
    if destaque == "chanfro":
        corpo = poly([(x0, y0), (x1-k, y0), (x1, y0+k), (x1, y1-k), (x1-k, y1), (x0, y1)], CORPO, CORPO_L)
        hl = f'<polyline points="{x1-k},{y0} {x1},{y0+k}" stroke="{AMAR}" stroke-width="7" stroke-linecap="round" fill="none"/>' \
             f'<polyline points="{x1},{y1-k} {x1-k},{y1}" stroke="{AMAR}" stroke-width="7" stroke-linecap="round" fill="none"/>'
    else:
        d = f"M{x0},{y0} L{x1-k},{y0} A{k},{k} 0 0 1 {x1},{y0+k} L{x1},{y1-k} A{k},{k} 0 0 1 {x1-k},{y1} L{x0},{y1} Z"
        corpo = path(d, CORPO, CORPO_L)
        hl = f'<path d="M{x1-k},{y0} A{k},{k} 0 0 1 {x1},{y0+k}" stroke="{AMAR}" stroke-width="7" stroke-linecap="round" fill="none"/>' \
             f'<path d="M{x1},{y1-k} A{k},{k} 0 0 1 {x1-k},{y1}" stroke="{AMAR}" stroke-width="7" stroke-linecap="round" fill="none"/>'
    eixo = f'<line x1="{x0}" y1="32" x2="{x1}" y2="32" stroke="{CORPO_L}" stroke-width="1.5" stroke-dasharray="6,3,2,3"/>'
    return svg(64, 64, corpo + hl + eixo)
save("Perfil_chanfro", lateral("chanfro"))
save("Perfil_raio", lateral("raio"))
# cantos do furo: placa com furo quadrado
placa = f'<rect x="3" y="3" width="58" height="58" rx="3" fill="{CORPO}" stroke="{CORPO_L}" stroke-width="2.5"/>'
save("Canto_padrao", svg(64, 64, placa + path(clip_shape(c, c, 18, 4, 21), "#ffffff", AMAR_L, 2.5) + circ(c, c, 21, "none", AMAR_L, 1.2, 'stroke-dasharray="2.5,2"')))
save("Canto_raio", svg(64, 64, placa + path(rounded_ngon(c, c, 17, 4, 7), "#ffffff", AMAR_L, 2.5)))
alivio = poly(ngon(c, c, 17, 4), "#ffffff", AMAR_L, 2.5) + "".join(circ(x, y, 4.5, "#ffffff", AMAR_L, 2.5) for x, y in ngon(c, c, 17, 4)) \
         + poly(ngon(c, c, 17, 4), "#ffffff", "none", 0)
save("Canto_alivio", svg(64, 64, alivio and placa + alivio))
# árvore / botão da barra: eixo com ponta sextavada (vista lateral)
arv = poly([(3, 18), (34, 18), (34, 46), (3, 46)], CORPO, CORPO_L) \
    + f'<ellipse cx="3" cy="32" rx="2.5" ry="14" fill="{CORPO}" stroke="{CORPO_L}" stroke-width="2.5"/>' \
    + poly([(34, 21), (52, 21), (52, 43), (34, 43)], AMAR, AMAR_L) \
    + f'<line x1="34" y1="27.5" x2="52" y2="27.5" stroke="{AMAR_L}" stroke-width="2"/><line x1="34" y1="36.5" x2="52" y2="36.5" stroke="{AMAR_L}" stroke-width="2"/>' \
    + poly([(52, 21), (57, 24.5), (61, 32), (57, 39.5), (52, 43)], "#fde69a", AMAR_L)
save("PontaArvore", svg(64, 64, arv))

# ---------------- figuras cotadas 220x120 -------------------------------------
W, H = 220, 120
def txt(x, y, s, size=13, anchor="middle", cor=COTA, it=True):
    st = "italic" if it else "normal"
    return f'<text x="{x:.1f}" y="{y:.1f}" font-family="Segoe UI, Arial" font-size="{size}" font-style="{st}" fill="{cor}" text-anchor="{anchor}">{s}</text>'
def seta(x1, y1, x2, y2):
    a = math.atan2(y2-y1, x2-x1); L = 6; w = 2.6
    def tip(x, y, ang):
        return f'<polygon points="{x:.1f},{y:.1f} {x-L*math.cos(ang)+w*math.sin(ang):.1f},{y-L*math.sin(ang)-w*math.cos(ang):.1f} {x-L*math.cos(ang)-w*math.sin(ang):.1f},{y-L*math.sin(ang)+w*math.cos(ang):.1f}" fill="{COTA}"/>'
    return f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" stroke="{COTA}" stroke-width="1"/>' + tip(x2, y2, a) + tip(x1, y1, a+math.pi)
def lin(x1, y1, x2, y2, cor=COTA, w=0.8, dash=None):
    d = f' stroke-dasharray="{dash}"' if dash else ""
    return f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" stroke="{cor}" stroke-width="{w}"{d}/>'
PECA, PECA_L, CORTE = "#d9dee4", "#222", "#f5c330"
def centro(cx, cy, r):
    return lin(cx-r, cy, cx+r, cy, "#555", 0.7, "8,2,2,2") + lin(cx, cy-r, cx, cy+r, "#555", 0.7, "8,2,2,2")
def vista_topo(perfil, furo, canto):
    cx, cy, R = 58, 62, 40
    g = ""
    if not furo:
        g += circ(cx, cy, R, "#ffffff", "#999", 1, 'stroke-dasharray="3,2"')
        if perfil == "quadrado": g += path(clip_shape(cx, cy, 29, 4, R), PECA, PECA_L, 1.4)
        if perfil == "sextavado": g += poly(ngon(cx, cy, 33, 6, -math.pi/2), PECA, PECA_L, 1.4)
        if perfil == "doisplanos": g += path(clip_shape(cx, cy, 30, 2, R), PECA, PECA_L, 1.4)
        a = {"quadrado": 29, "sextavado": 33, "doisplanos": 30}[perfil]
        g += seta(cx-a, cy+R+8, cx+a, cy+R+8) + lin(cx-a, cy, cx-a, cy+R+11) + lin(cx+a, cy, cx+a, cy+R+11) + txt(cx, cy+R+4, "s")
        g += txt(cx+R-4, cy-R+8, "Ø d", 12, "start", "#777")
        if perfil == "quadrado": g += txt(cx, cy-2, "e1", 11, "middle", "#777")
    else:
        g += f'<rect x="{cx-R-8}" y="{cy-R-8}" width="{2*R+16}" height="{2*R+16}" fill="{PECA}" stroke="{PECA_L}" stroke-width="1.4"/>'
        a = 26
        if perfil == "quadrado":
            if canto == "raio": shape = path(rounded_ngon(cx, cy, a, 4, 9), "#ffffff", PECA_L, 1.4)
            elif canto == "alivio":
                shape = "".join(circ(x, y, 6, "#ffffff", PECA_L, 1.4) for x, y in ngon(cx, cy, a, 4)) + poly(ngon(cx, cy, a, 4), "#ffffff", PECA_L, 1.4) \
                        + "".join(circ(x, y, 5.3, "#ffffff", "none", 0) for x, y in ngon(cx, cy, a, 4))
            else: shape = path(clip_shape(cx, cy, a, 4, 33), "#ffffff", PECA_L, 1.4)
        elif perfil == "sextavado":
            if canto == "raio": shape = path(rounded_ngon(cx, cy, a, 6, 7, -math.pi/2), "#ffffff", PECA_L, 1.4)
            elif canto == "alivio":
                shape = "".join(circ(x, y, 5, "#ffffff", PECA_L, 1.4) for x, y in ngon(cx, cy, a, 6, -math.pi/2)) + poly(ngon(cx, cy, a, 6, -math.pi/2), "#ffffff", PECA_L, 1.4) \
                        + "".join(circ(x, y, 4.3, "#ffffff", "none", 0) for x, y in ngon(cx, cy, a, 6, -math.pi/2))
            else: shape = poly(ngon(cx, cy, a, 6, -math.pi/2), "#ffffff", PECA_L, 1.4)
        else:
            shape = path(clip_shape(cx, cy, a, 2, 33), "#ffffff", PECA_L, 1.4)
        g += shape + circ(cx, cy, a-1, "none", "#999", 1, 'stroke-dasharray="3,2"')
        if perfil == "sextavado":
            g += seta(cx-a, cy, cx+a, cy) + txt(cx, cy-4, "s")
        else:
            g += seta(cx-a, cy+12, cx+a, cy+12) + txt(cx, cy+8, "s")
        if perfil == "quadrado" and canto == "padrao": g += txt(cx-30, cy-25, "e2", 11, "middle")
        if perfil == "doisplanos": g += seta(cx-23.3, cy-23.3, cx+23.3, cy+23.3) + txt(cx+16, cy-4, "D", 12)
        if canto == "raio": g += txt(cx+a-4, cy-a+16, "r", 12)
        if canto == "alivio": g += txt(cx+a+12, cy-a-2, "Ø", 12)
        g += txt(cx-R-4, cy-R-12, "furo Ø d", 11, "start", "#777")
    return g + centro(cx, cy, R+6)
def vista_lado(perfil, furo):
    x0, x1, yc, R = 128, 208, 62, 34
    g = ""
    if perfil in ("chanfro", "raio"):
        x0, x1 = 20, 200
    if not furo:
        if perfil in ("quadrado", "sextavado", "doisplanos"):
            a = {"quadrado": 0.72, "sextavado": 0.80, "doisplanos": 0.74}[perfil]*R
            xl = 170
            g += poly([(x0, yc-R), (xl, yc-R), (xl, yc-a), (x1, yc-a), (x1, yc+a), (xl, yc+a), (xl, yc+R), (x0, yc+R)], PECA, PECA_L, 1.4)
            if perfil == "sextavado": g += lin(xl, yc-a/2, x1, yc-a/2, PECA_L, 1) + lin(xl, yc+a/2, x1, yc+a/2, PECA_L, 1)
            g += seta(xl, yc+R+9, x1, yc+R+9) + lin(xl, yc+R, xl, yc+R+12) + lin(x1, yc+a, x1, yc+R+12) + txt((xl+x1)/2, yc+R+6, "L")
        elif perfil == "chanfro":
            k = 22
            g += poly([(x0, yc-R), (x1-k, yc-R), (x1, yc-R+k), (x1, yc+R-k), (x1-k, yc+R), (x0, yc+R)], PECA, PECA_L, 1.4)
            g += seta(x1-k, yc-R-8, x1, yc-R-8) + lin(x1-k, yc-R, x1-k, yc-R-11) + lin(x1, yc-R+k, x1, yc-R-11) + txt(x1-k/2, yc-R-12, "c")
            g += lin(x1-k-18, yc+R-0, x1-k, yc+R, COTA, 0.8) + f'<path d="M{x1-k-14},{yc+R} A14,14 0 0 0 {x1-k+(-14)*math.cos(math.radians(45))+0:.1f},{yc+R-14*math.sin(math.radians(45)):.1f}" fill="none" stroke="{COTA}" stroke-width="1"/>' + txt(x1-k-22, yc+R-6, "α")
        else:
            k = 22
            d = f"M{x0},{yc-R} L{x1-k},{yc-R} A{k},{k} 0 0 1 {x1},{yc-R+k} L{x1},{yc+R-k} A{k},{k} 0 0 1 {x1-k},{yc+R} L{x0},{yc+R} Z"
            g += path(d, PECA, PECA_L, 1.4)
            cxr, cyr = x1-k, yc-R+k
            g += seta(cxr, cyr, cxr+k*math.cos(-math.pi/4), cyr+k*math.sin(-math.pi/4)) + txt(cxr-6, cyr+4, "r")
        g += lin(x0-4, yc, x1+6, yc, "#555", 0.7, "8,2,2,2")
    else:
        # corte longitudinal do cubo (duas metades)
        rf = 18 if perfil not in ("chanfro", "raio") else 10
        top = [(x0, yc-R), (x1, yc-R), (x1, yc-rf), (x0, yc-rf)]
        bot = [(x0, yc+rf), (x1, yc+rf), (x1, yc+R), (x0, yc+R)]
        hatch = '<pattern id="h" width="6" height="6" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><line x1="0" y1="0" x2="0" y2="6" stroke="#888" stroke-width="1"/></pattern>'
        if perfil == "chanfro":
            k = 14
            top = [(x0, yc-R), (x1, yc-R), (x1, yc-rf-k), (x1-k, yc-rf), (x0, yc-rf)]
            bot = [(x0, yc+rf), (x1-k, yc+rf), (x1, yc+rf+k), (x1, yc+R), (x0, yc+R)]
            g += f'<defs>{hatch}</defs>' + poly(top, "url(#h)", PECA_L, 1.4) + poly(bot, "url(#h)", PECA_L, 1.4)
            g += seta(x1-k, yc+R+9, x1, yc+R+9) + lin(x1-k, yc+rf, x1-k, yc+R+12) + lin(x1, yc+R, x1, yc+R+12) + txt(x1-k/2, yc+R+6, "c")
            g += txt(x1-k-12, yc-rf+16, "α")
        elif perfil == "raio":
            k = 14
            d1 = f"M{x0},{yc-R} L{x1},{yc-R} L{x1},{yc-rf-k} A{k},{k} 0 0 1 {x1-k},{yc-rf} L{x0},{yc-rf} Z"
            d2 = f"M{x0},{yc+rf} L{x1-k},{yc+rf} A{k},{k} 0 0 1 {x1},{yc+rf+k} L{x1},{yc+R} L{x0},{yc+R} Z"
            g += f'<defs>{hatch}</defs>' + path(d1, "url(#h)", PECA_L, 1.4) + path(d2, "url(#h)", PECA_L, 1.4)
            g += txt(x1-k-6, yc-rf+16, "r")
        else:
            xl = 150
            top = [(x0, yc-R), (x1, yc-R), (x1, yc-rf-6), (xl, yc-rf-6), (xl, yc-rf), (x0, yc-rf)]
            bot = [(x0, yc+rf), (xl, yc+rf), (xl, yc+rf+6), (x1, yc+rf+6), (x1, yc+R), (x0, yc+R)]
            g += f'<defs>{hatch}</defs>' + poly(top, "url(#h)", PECA_L, 1.4) + poly(bot, "url(#h)", PECA_L, 1.4)
            g += seta(xl, yc+R+9, x1, yc+R+9) + lin(xl, yc+rf+6, xl, yc+R+12) + lin(x1, yc+R, x1, yc+R+12) + txt((xl+x1)/2, yc+R+6, "L")
            g += txt(x0+2, yc+4, "(ou passante)", 9, "start", "#777", False)
        g += lin(x0-4, yc, x1+6, yc, "#555", 0.7, "8,2,2,2")
    g += txt(x1+1, 12, "ponta", 9, "end", "#777", False) + f'<polygon points="{x1},{16} {x1-4},{22} {x1+4},{22}" fill="#777"/>'
    return g
for perfil in ("quadrado", "sextavado", "doisplanos", "chanfro", "raio"):
    for furo in (False, True):
        cantos = ["padrao", "raio", "alivio"] if furo and perfil in ("quadrado", "sextavado") else ["padrao"]
        for canto in cantos:
            body = (vista_topo(perfil, furo, canto) if perfil not in ("chanfro", "raio") else "") + vista_lado(perfil, furo)
            nome = f"Fig_{perfil}_{'furo' if furo else 'eixo'}" + ("" if canto == "padrao" else "_" + canto)
            save(nome, svg(W, H, body, "#ffffff"))
print("ok")
