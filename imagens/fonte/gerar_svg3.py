# Figuras cotadas da fase 3 (220x120): estriados vistos de topo (corte na ponta)
import math, os, sys
src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "gerar_svg2.py"), encoding="utf-8").read()
exec(src.split("# ---------------- canal")[0])          # mesmos auxiliares e estilo da fase 2
CX, CY = 66, 60
def rotulo(s): return cinza(214, 13, s, "end", 10)

def pol(pts): return "M" + " L".join(f"{CX+x:.2f},{CY-y:.2f}" for x, y in pts) + " Z"
def circ(r): return f"M{CX+r:.2f},{CY:.2f} A{r},{r} 0 1 0 {CX-r:.2f},{CY:.2f} A{r},{r} 0 1 0 {CX+r:.2f},{CY:.2f} Z"
def polar(r, a): return (r*math.cos(a), r*math.sin(a))

def perfil_reto(N, ri, ro, b, furo):
    """contorno do eixo estriado (furo=False) ou do furo estriado (furo=True), dente/ranhura centrado em 90°"""
    pts = []
    for k in range(N):
        tc = math.pi + 2*math.pi*k/N
        if furo:   # ranhura: sai do círculo ri até ro com largura 2b
            a_in, a_out = math.asin(b/ri), math.asin(b/ro)
            nxt = tc + 2*math.pi/N
            pts += [polar(ri, tc - a_in), polar(ro, tc - a_out)]
            pts += [polar(ro, tc - a_out + (2*a_out)*i/6) for i in range(1, 7)]
            pts += [polar(ri, tc + a_in)]
            pts += [polar(ri, tc + a_in + (nxt - a_in - (tc + a_in))*i/10) for i in range(1, 10)]
        else:
            a_in, a_out = math.asin(b/ri), math.asin(b/ro)
            nxt = tc + 2*math.pi/N
            pts += [polar(ri, tc - a_in), polar(ro, tc - a_out)]
            pts += [polar(ro, tc - a_out + (2*a_out)*i/6) for i in range(1, 7)]
            pts += [polar(ri, tc + a_in)]
            pts += [polar(ri, tc + a_in + (nxt - a_in - (tc + a_in))*i/10) for i in range(1, 10)]
    return pts

def perfil_evolvente(z, m, xm, rtop, rroot, furo):
    a0 = math.radians(30); inv = lambda a: math.tan(a) - a
    r0 = m*z/2; rb = r0*math.cos(a0); psi0 = (m*math.pi/2 + 2*xm*math.tan(a0))/(2*r0)
    def beta(r): return psi0 + inv(a0) - (inv(math.acos(rb/r)) if r > rb else 0)
    pts = []
    rs = [rroot + (rtop - rroot)*i/10 for i in range(11)]
    for k in range(z):
        tc = math.pi/2 + 2*math.pi*k/z
        nxt = tc + 2*math.pi/z
        # eixo: dente sobe de rroot a rtop; furo: o vão do cubo tem a forma do dente
        pts += [polar(r, tc - beta(r)) for r in rs]
        pts += [polar(rtop, tc - beta(rtop) + 2*beta(rtop)*i/4) for i in range(1, 4)]
        pts += [polar(r, tc + beta(r)) for r in reversed(rs)]
        a1, a2 = tc + beta(rroot), nxt - beta(rroot)
        pts += [polar(rroot, a1 + (a2 - a1)*i/6) for i in range(1, 6)]
    return pts

def cota_d(r, ang, rot, ty):
    """chamada para um diâmetro: seta até o círculo r no ângulo ang, texto à direita na altura ty"""
    x, y = polar(r, ang)
    tx = 150
    return leader(tx - 4, ty - 4, CX + x, CY - y) + txt(tx, ty, rot, 12, "start")

def iso14(furo):
    N, ri, ro, b = 6, 31, 43, 7
    g = ""
    if furo:
        g += HATCH + path(circ(53) + " " + pol(perfil_reto(N, ri, ro, b, True)), "url(#h)", extra='fill-rule="evenodd"')
        g += rotulo("ISO 14 (furo)")
        g += cota_d(ro, math.radians(4), "Ø D", 48) + cota_d(ri, math.radians(-30), "Ø d (= furo)", 88)
    else:
        g += path(pol(perfil_reto(N, ri, ro, b, False)), PECA)
        g += f'<circle cx="{CX}" cy="{CY}" r="{ro}" fill="none" stroke="#999" stroke-width="0.7" stroke-dasharray="3,2"/>'
        g += rotulo("ISO 14 (eixo)")
        g += cota_d(ro, math.radians(4), "Ø D (= eixo)", 40) + cota_d(ri, math.radians(-30), "Ø d", 88)
    # largura B na estria de cima
    # largura B na estria da esquerda (as estrias estão em 90° + k.60°: girar 30° põe uma em 180°)
    xb = CX - ro - 6
    g += lin(CX - ro + 2, CY - b, xb - 3, CY - b) + lin(CX - ro + 2, CY + b, xb - 3, CY + b)
    g += seta_ext(xb, CY - b, xb, CY + b, 8) + txt(xb - 4, CY - b - 10, "B", 12, "middle")
    g += txt(150, 112, "N estrias", 11, "start", "#666", False)
    g += lin(CX - 58, CY, CX + 58, CY, "#555", 0.6, "8,2,2,2") + lin(CX, CY - 56, CX, CY + 56, "#555", 0.6, "8,2,2,2")
    return g

def din5480(furo):
    z = 12; m = 6.6; xm = 0.2*m
    d1 = m*z + 1.1*m + 2*xm
    g = ""
    if furo:
        rtop, rroot = d1/2, d1/2 - m
        g += HATCH + path(circ(53) + " " + pol(perfil_evolvente(z, m, xm, rtop, rroot, True)), "url(#h)", extra='fill-rule="evenodd"')
        g += rotulo("DIN 5480 (furo)")
        g += cota_d(rtop, math.radians(25), "Ø d1", 36) + cota_d(rroot, math.radians(-50), "Ø d2 (= furo)", 88)
        g += txt(150, 112, "N d1 x m x z", 11, "start", "#666", False)
    else:
        rtop, rroot = d1/2 - 0.1*m, d1/2 - 1.1*m
        g += path(pol(perfil_evolvente(z, m, xm, rtop, rroot, False)), PECA)
        g += f'<circle cx="{CX}" cy="{CY}" r="{d1/2}" fill="none" stroke="#999" stroke-width="0.7" stroke-dasharray="3,2"/>'
        g += rotulo("DIN 5480 (eixo)")
        g += cota_d(d1/2, math.radians(25), "Ø d1 (= eixo)", 36) + cota_d(rroot, math.radians(-50), "Ø d4", 88)
        g += txt(150, 112, "W d1 x m x z", 11, "start", "#666", False)
    g += txt(150, 62, "α = 30°", 11, "start", "#666", False)
    g += lin(CX - 58, CY, CX + 58, CY, "#555", 0.6, "8,2,2,2") + lin(CX, CY - 56, CX, CY + 56, "#555", 0.6, "8,2,2,2")
    return g

save("Fig_iso14_eixo", iso14(False)); save("Fig_iso14_furo", iso14(True))
save("Fig_din5480_eixo", din5480(False)); save("Fig_din5480_furo", din5480(True))
print("ok")
