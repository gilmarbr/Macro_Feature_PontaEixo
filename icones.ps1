param([string]$Pasta = $PSScriptRoot, [switch]$SoIcones)
# Gera as imagens da macro a partir dos SVGs de imagens\fonte (requer Inkscape):
#   Fig_*.bmp                      figuras cotadas da janela (24 bits, fundo branco)
#   Fig_*_mask.bmp                 máscara de cada figura (toda preta = imagem inteira visível)
#   PontaArvore_*.bmp              ícones da árvore: 20, 32, 40 px x normal/_suprimido/_realce
#   PontaEixo_20/32/40.bmp         botão da barra de ferramentas (fundo cinza 192)
# Os ícones saem de imagens\fonte\PontaEixo.svg (desenho do Inkscape). -SoIcones pula as figuras.
Add-Type -AssemblyName System.Drawing
$ink = "C:\Program Files\Inkscape\bin\inkscape.exe"
$fonte = Join-Path $Pasta "imagens\fonte"
$saida = Join-Path $Pasta "imagens"
$tmp = Join-Path $env:TEMP "PontaEixo_icones"
New-Item -ItemType Directory -Force $tmp | Out-Null

function Png([string]$svg, [string]$png, [int]$larg) {
    & $ink $svg --export-type=png --export-width=$larg --export-filename=$png 2>$null | Out-Null
}

function Salvar24([Drawing.Bitmap]$b, [string]$p) {
    $o = New-Object Drawing.Bitmap $b.Width, $b.Height, ([Drawing.Imaging.PixelFormat]::Format24bppRgb)
    $g = [Drawing.Graphics]::FromImage($o); $g.DrawImage($b, 0, 0, $b.Width, $b.Height); $g.Dispose()
    $o.Save($p, [Drawing.Imaging.ImageFormat]::Bmp); $o.Dispose()
}

# Ícone opaco: fora da silhueta = cor-chave exata (o SolidWorks a trata como
# transparente); dentro, mistura com branco quase puro para nunca coincidir
# com a chave. $apagado = versão cinza (feature suprimida).
# Pixels fora da silhueta, calculados numa renderização grande ($hi, quadrada, lado
# múltiplo de N): o contorno do desenho é fino e, renderizado direto em 20 px, deixa
# o preenchimento "vazar" para dentro. Um pixel pequeno fica fora se a maior parte
# do bloco correspondente estiver fora.
function Fora([Drawing.Bitmap]$hi) {
    $M = $hi.Width
    $alfa = New-Object 'int[,]' $M, $M
    for ($y = 0; $y -lt $M; $y++) { for ($x = 0; $x -lt $M; $x++) { $alfa[$x, $y] = $hi.GetPixel($x, $y).A } }
    $fora = New-Object 'bool[,]' $M, $M
    $fila = New-Object 'System.Collections.Generic.Queue[int]'
    for ($i = 0; $i -lt $M; $i++) { foreach ($q in @(@($i,0),@($i,($M-1)),@(0,$i),@(($M-1),$i))) {
        if ($alfa[$q[0],$q[1]] -lt 128 -and -not $fora[$q[0],$q[1]]) { $fora[$q[0],$q[1]] = $true; $fila.Enqueue($q[1]*$M+$q[0]) } } }
    while ($fila.Count) { $k = $fila.Dequeue(); $x = $k % $M; $y = [int][math]::Floor($k / $M)
        foreach ($d in @(@(1,0),@(-1,0),@(0,1),@(0,-1))) { $nx = $x+$d[0]; $ny = $y+$d[1]
            if ($nx -ge 0 -and $ny -ge 0 -and $nx -lt $M -and $ny -lt $M -and -not $fora[$nx,$ny] -and $alfa[$nx,$ny] -lt 128) {
                $fora[$nx,$ny] = $true; $fila.Enqueue($ny*$M+$nx) } } }
    return ,$fora
}

function Reduzir($fora, [int]$M, [int]$N) {
    $f = $M / $N; $out = New-Object 'bool[,]' $N, $N
    for ($y = 0; $y -lt $N; $y++) { for ($x = 0; $x -lt $N; $x++) { $cont = 0
        for ($j = 0; $j -lt $f; $j++) { for ($i = 0; $i -lt $f; $i++) { if ($fora[($x*$f+$i), ($y*$f+$j)]) { $cont++ } } }
        $out[$x, $y] = ($cont * 2 -ge $f * $f) } }
    return ,$out
}

# Quadrado transparente com a imagem centralizada (o SVG não é exatamente quadrado)
function Quadrado([string]$png, [int]$N) {
    $b = [Drawing.Bitmap]::FromFile($png); $q = New-Object Drawing.Bitmap $N, $N
    $g = [Drawing.Graphics]::FromImage($q); $g.Clear([Drawing.Color]::Transparent)
    $g.DrawImage($b, [int][math]::Floor(($N - $b.Width) / 2), [int][math]::Floor(($N - $b.Height) / 2), $b.Width, $b.Height); $g.Dispose(); $b.Dispose()
    return $q
}

# Ícone opaco: fora da silhueta = cor-chave exata (o SolidWorks a trata como
# transparente); dentro, mistura com branco quase puro para nunca coincidir
# com a chave. $apagado = versão cinza (feature suprimida).
function Compor([Drawing.Bitmap]$src, $fora, [Drawing.Color]$chave, [bool]$apagado) {
    $N = $src.Width
    $out = New-Object Drawing.Bitmap $N, $N
    for ($y = 0; $y -lt $N; $y++) { for ($x = 0; $x -lt $N; $x++) {
        if ($fora[$x,$y]) { $out.SetPixel($x, $y, $chave); continue }
        $c = $src.GetPixel($x, $y); $a = $c.A / 255.0
        $r = $c.R*$a + 254*(1-$a); $gg = $c.G*$a + 254*(1-$a); $bb = $c.B*$a + 254*(1-$a)
        if ($apagado) { $l = 0.3*$r + 0.59*$gg + 0.11*$bb; $l = 110 + $l*0.55; $r = $l; $gg = $l; $bb = $l }
        $px = [Drawing.Color]::FromArgb([int][math]::Min(254,$r), [int][math]::Min(254,$gg), [int][math]::Min(254,$bb))
        if ($px.R -eq $chave.R -and $px.G -eq $chave.G -and $px.B -eq $chave.B) { $px = [Drawing.Color]::FromArgb($px.R, $px.G, [math]::Max(0,$px.B-1)) }
        $out.SetPixel($x, $y, $px) } }
    return $out
}

# Figuras cotadas: BMP 24 bits com fundo branco
if (-not $SoIcones) { Get-ChildItem $fonte -Filter "Fig_*.svg" | ForEach-Object {
    $png = Join-Path $tmp "$($_.BaseName).png"
    & $ink $_.FullName --export-type=png --export-width=220 --export-background=white --export-background-opacity=1 --export-filename=$png 2>$null | Out-Null
    $b = [Drawing.Bitmap]::FromFile($png); $w = $b.Width; $h = $b.Height; Salvar24 $b (Join-Path $saida "$($_.BaseName).bmp"); $b.Dispose()
    $m = New-Object Drawing.Bitmap $w, $h; $g = [Drawing.Graphics]::FromImage($m); $g.Clear([Drawing.Color]::Black); $g.Dispose()
    Salvar24 $m (Join-Path $saida "$($_.BaseName)_mask.bmp"); $m.Dispose()
    "figura $($_.BaseName)"
} }

# Árvore e barra de ferramentas
$branco = [Drawing.Color]::FromArgb(255,255,255)
$cinza  = [Drawing.Color]::FromArgb(192,192,192)
$svgArv = Join-Path $fonte "PontaEixo.svg"
$M = 320
$pngHi = Join-Path $tmp "arvore_hi.png"; Png $svgArv $pngHi $M
$hi = Quadrado $pngHi $M; $foraHi = Fora $hi; $hi.Dispose()
foreach ($N in 20, 32, 40) {
    $png = Join-Path $tmp "arvore_$N.png"; Png $svgArv $png $N
    $src = Quadrado $png $N; $fora = Reduzir $foraHi $M $N
    $reg = Compor $src $fora $branco $false
    Salvar24 $reg (Join-Path $saida "PontaArvore_$N.bmp"); Salvar24 $reg (Join-Path $saida "PontaArvore_${N}_realce.bmp"); $reg.Dispose()
    $sup = Compor $src $fora $branco $true;  Salvar24 $sup (Join-Path $saida "PontaArvore_${N}_suprimido.bmp"); $sup.Dispose()
    $bot = Compor $src $fora $cinza $false;  Salvar24 $bot (Join-Path $saida "PontaEixo_$N.bmp"); $bot.Dispose()
    $src.Dispose()
    "árvore $N"
}
