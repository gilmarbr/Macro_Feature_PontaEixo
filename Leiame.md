# Macro Feature – Ponta de eixo e perfil de cubo

<img src="imagens/PontaArvore_40.bmp" width="64" align="right" alt="Ícone">

Macro feature para SOLIDWORKS, escrita em VBA. Ela gera na ponta de um eixo, ou na entrada do furo de um cubo, um destes perfis ou detalhes:

| Perfil | No eixo (externo) | No furo (interno) |
|---|---|---|
| **Quadrado DIN 79** | quadrado com os cantos arredondados pelo próprio cilindro (diagonal e1) | quadrado com os cantos no Ø e2 da norma, com raio de canto ou com alívio circular |
| **Sextavado** (medidas ISO 272 / DIN 475) | sextavado de cantos vivos | sextavado de cantos vivos, com raio de canto ou com alívio circular |
| **Dois planos de chave** (ISO 272 / DIN 475) | duas faces paralelas | furo "duplo D": dois planos e dois arcos |
| **Chanfro** | chanfro c × ângulo na aresta da ponta | escareado na entrada do furo |
| **Raio DIN 250** | arredondamento da aresta da ponta | arredondamento da entrada do furo |
| **Canal para anel elástico** | canal DIN 471 a uma distância da ponta (padrão: n mínimo) | canal DIN 472 no furo |
| **Alívio de retífica DIN 509** (formas E e F) | alívio no encosto de um ressalto, com o raio do fundo | alívio no encosto de um furo escalonado |
| **Furo de centro DIN 332-1** (formas A e B) | furo de centro na face da ponta | (só no eixo) |
| **Estriado reto ISO 14** (séries leve e média, centragem interna) | N estrias de largura B entre Ø d e Ø D, por L a partir da ponta | N ranhuras no furo (Ø d) até Ø D, passante ou por L |
| **Estriado de evolvente DIN 5480** (30°, módulos 1 a 10) | z dentes de evolvente entre Ø d4 e Ø d3 | z vãos de evolvente no furo (Ø d2) até Ø d1 |
| **Ponta DIN 748 / cônica 1:10** (ISO/R 775, séries longa e curta) | cilíndrica: rebaixo para Ø d1 por l1; cônica: cone 1:10 de Ø d1 por l2, com ou sem pino roscado d3 × l3 | (só no eixo) |
| **Canal de o-ring** (série métrica ISO 3601-1 / DIN 3771, seções 1,80 a 7,00) | canal de pistão Ø d3 × b1, com raio r1 no fundo; ou canal axial na face da ponta | canal de haste Ø d6 × b1; ou canal axial na face |
| **Alojamento de gaxeta ISO 5597** (vedação de pistão de simples efeito) | alojamento S × L pela tabela de pistões (comprimento curto, médio ou longo) | alojamento com S e L informados |
| **Rasgo de chaveta DIN 6885-1** (chaveta paralela, Ø acima de 6 até 500) | rasgo b × t1 de pontas arredondadas (forma A): fechado a uma distância a da face da ponta, no meio da face ou aberto na ponta | rasgo b × t2 saindo na face da ponta, passante ou por L |
| **Rosca** por remoção de material: métrica grossa e fina ISO 261, UNC/UNF, G (ISO 228-1), NPT e R/Rc (ISO 7-1), direita ou esquerda | filete externo a partir da ponta, sempre numa medida padrão (o eixo fora do padrão é rebaixado, com aviso), com alívio ISO 4755 ou saída de rosca e chanfro de 45° | filete interno a partir da face, cego ou passante (o furo menor que o núcleo é alargado, com aviso), com escareado de 90° |

As linhas até o raio são a **fase 1**; canal, alívio e centro, a **fase 2**; os estriados, a **fase 3**; a ponta DIN 748, a **fase 4**; o-ring e gaxeta, a **fase 5**; o rasgo de chaveta, a **fase 6**; a rosca, a **fase 7** de uma família de macros de pontas de eixo. Os perfis poligonais DIN 32711/32712 não foram feitos (ver Limitações).

Como no [Rasgo de chaveta](https://github.com/gilmarbr/Macro_Feature_Chaveta), o resultado é uma **feature de verdade** no FeatureManager, com ícone próprio. A feature:

- **reconstrói sozinha:** se o diâmetro mudar, a medida é recalculada pela norma no próximo rebuild;
- **pode ser editada:** *Editar recurso* reabre a janela com os valores salvos;
- **mostra erros como o SOLIDWORKS:** fica vermelha e explica o problema em *"O que há de errado?"*.

A janela lateral (PropertyManager) escolhe o perfil numa lista. Ela mostra uma figura cotada do perfil escolhido e só exibe os campos que valem para ele. A pré-visualização aparece em laranja.

## Conteúdo do repositório

| Arquivo | O que é |
|---|---|
| `Ponta de Eixo.swp` | **A macro pronta.** Contém os módulos abaixo e a referência à biblioteca `swpublished`. Para usar, bastam este arquivo, a pasta `imagens` e, para o botão **?**, o `Ajuda.html`. |
| `Inserir.bas` | Módulo de entrada |
| `PontaEixo.bas` | Callbacks da feature e geometria |
| `PaginaPonta.cls` | Janela do PropertyManager |
| `Normas.bas` | Tabelas DIN 79, série de medidas entre faces, raios DIN 250, DIN 471/472, DIN 509, DIN 332, ISO 14, DIN 5480, DIN 748 / cônica 1:10, o-rings IS 9975 / ISO 3601, ISO 5597 e DIN 6885 (rasgo de chaveta), com a fonte de cada uma |
| `Roscas.bas` | Tabelas de rosca (ISO 261/262/965-1, UNC/UNF, G, NPT, R/Rc, alívio ISO 4755), regra da medida padrão e designações, com a fonte de cada uma |
| `Teste.bas` | Entrada para os testes automáticos (opcional) |
| `Ajuda.html` | Ajuda aberta pelo botão **?** da janela, na seção do perfil escolhido (usa as figuras de `imagens`) |
| `imagens/` | Ícones da árvore (`PontaArvore_*.bmp`), figuras cotadas (`Fig_*.bmp`, com a máscara `Fig_*_mask.bmp`) e botão da barra (`PontaEixo_20/32/40.bmp`) |
| `imagens/fonte/` | Desenhos originais (SVG) de todas as imagens e os scripts Python que os geram (`gerar_svg.py`, fase 1; `gerar_svg2.py`, fase 2; `gerar_svg3.py`, fase 3; `gerar_svg4.py`, fase 4; `gerar_svg5.py`, fase 5; `gerar_svg6.py`, fase 6; `gerar_svg7.py`, fase 7). O ícone da árvore e do botão vem de `PontaEixo.svg`, desenhado à mão no Inkscape |
| `icones.ps1` / `icones.cmd` | Geram as imagens a partir dos SVG (requer Inkscape) |
| `testes/testar.py` | Testes automáticos no SOLIDWORKS (Python + pywin32) |

Os `.bas` e `.cls` são cópias exportadas da macro. Servem para ler o código, acompanhar as mudanças no Git e montar o `.swp`.

## Módulos

### `Inserir.bas`: ponto de entrada

- **`main()`** é chamado pelo botão ou por *Executar macro*. Ele verifica se há uma peça aberta e abre a janela. O que já estiver selecionado (face cilíndrica, face da ponta, plano) entra preenchido.
- **`InserirFeature(...)`** é chamado quando você confirma a janela (✓). Ele:
  1. valida a geometria;
  2. grava as referências: face cilíndrica = marca 1, face da ponta = marca 2, plano de orientação = marca 4;
  3. cria a feature com `FeatureManager.InsertMacroFeature3`, passando os 9 ícones da árvore;
  4. dá à feature um nome com a designação, por exemplo `Quadrado DIN 79 - 19 x 20` ou `Furo sextavado SW 10`.
- **`EMBUTIR_MACRO`**: com `True`, o código vai dentro de cada peça e a feature funciona em máquinas sem o `.swp`.

### `PontaEixo.bas`: a feature

- **Callbacks:** `swmRebuild` (recalcula e aplica o perfil), `swmEditDefinition` (abre a janela de edição) e `swmSecurity`.
- **Parâmetros** guardados na feature (`ParamsPonta`): perfil, eixo/cubo/detectar, automático/manual, s, Ø dos arcos, comprimento L (no canal de anel, a distância da ponta), passante, ângulo, tipo e medida do canto, chanfro c e ângulo, raio. Fase 2: forma (E/F ou A/B), medida da linha escolhida (r do alívio ou d do furo de centro), t1 do alívio, largura m e profundidade t do canal manual. Features antigas, sem esses nomes, leem os valores padrão.
- **Geometria:**
  - `CalcularPonta` acha o eixo e o raio da face cilíndrica, a posição da ponta pela face plana e o sentido para dentro da peça. Depois calcula as medidas pela norma.
  - `FaceEhFuro` decide entre eixo e cubo pelas normais da tesselação.
  - `ConstruirFerramentas` monta os corpos de corte com o `IModeler`:
    - no eixo, um bloco por face plana;
    - no furo, um prisma com a seção do furo (linhas e arcos), mais um cilindro por canto no alívio;
    - no chanfro, cilindro menos cone (eixo) ou cone (furo).
    - no canal de anel, um anel (cilindro menos cilindro) no eixo ou um cilindro no furo;
    - no alívio, fundo cilíndrico, saída cônica a 15° e, na forma F, um anel cônico com parede a 8° que entra t2 no encosto;
    - no furo de centro, chanfro de 120° (forma B), cone de 60°, piloto d até t e a ponta da broca;
    - no canal de o-ring e no alojamento de gaxeta, o mesmo anel do canal de anel elástico; no o-ring axial, um anel (cilindro menos cilindro) entrando t3 na face da ponta;
    - no rasgo de chaveta, o contorno do rasgo (retângulo com pontas em semicírculo) numa folha plana fora do eixo, extrudada t1 para dentro; no cubo, um retângulo na corda de largura b dentro do furo, extrudado até R + t2.
  - O raio usa `Body2.AddConstantFillets` na aresta circular da ponta. O raio r do fundo do alívio também é um filete, feito depois do corte, na aresta entre o fundo e o encosto (ou o pé da parede de 8°). Os raios do fundo do canal de o-ring (r1) e do alojamento de gaxeta (r) são filetes nas duas arestas circulares do fundo.
  - No **alívio**, a "face da ponta" é a face do encosto: o alívio começa nela e corre pelo cilindro.

### `PaginaPonta.cls`: janela do PropertyManager

Implementa `PropertyManagerPage2Handler9`. Grupos:

| Grupo | Conteúdo | Aparece em |
|---|---|---|
| **Perfil** | lista dos 14 perfis, figura cotada e a designação (ou o erro) | sempre |
| **Referências** | face cilíndrica, face da ponta, plano de orientação (opcional) | sempre |
| **Aplicar em** | lista: detectar, eixo ou cubo | sempre |
| **Medida entre faces** | "Automática pela norma" (desmarcada = s manual); Ø dos arcos dos dois planos no furo | quadrado, sextavado, dois planos |
| **Comprimento e orientação** | passante (furo), L automático (= Ø) ou manual, ângulo em torno do eixo | quadrado, sextavado, dois planos, estriados |
| **Cantos do furo** | lista: padrão, raio de canto, alívio; e a medida | quadrado, sextavado |
| **Chanfro** | comprimento c e ângulo com o eixo | chanfro |
| **Raio** | "Série DIN 250" com a lista (série 1 e 2); desmarcada = raio manual | raio |
| **Canal para anel elástico** | "Pela DIN 471 / 472" (desmarcada = m e t manuais); distância da ponta = n mínimo ou manual | canal de anel |
| **Alívio de retífica** | forma E ou F; "Automático pelo Ø" ou uma linha da tabela (r × t1, f, faixa de Ø) | alívio |
| **Furo de centro** | forma A ou B; "Automático pelo Ø da peça" ou um d da tabela | furo de centro |
| **Estriado reto ISO 14** | série preferida (leve ou média); "Automático pelo Ø" ou uma linha N × d × D da tabela | ISO 14 |
| **Estriado evolvente DIN 5480** | "Módulo automático" ou um módulo da lista; z (0 = pela tabela) | DIN 5480 |
| **Ponta de eixo DIN 748** | forma (cilíndrica ou cônica, longa ou curta, cônica com ou sem pino); "Automático pelo Ø" ou um d1 da lista (com tolerância e l1) | ponta DIN 748 |
| **Canal de o-ring** | posição (radial, axial com pressão interna ou externa); "Automático pelo Ø" ou um o-ring d1 × d2 da lista (com as faixas de Ø do eixo e do furo); distância da ponta = b1 ou manual | canal de o-ring |
| **Alojamento de gaxeta** | "Pela ISO 5597 (pistão)" (desmarcada = S e L manuais); seção S menor ou maior; comprimento L1, L2 ou L3; distância da ponta = L ou manual | gaxeta |
| **Rasgo de chaveta** | "Pela DIN 6885" (desmarcada = b e t manuais); posição (fechado a uma distância a da ponta, fechado no meio da face, aberto na ponta); comprimento preferido ou L manual; passante (furo); ângulo em torno do eixo | rasgo de chaveta |
| **Rosca** | sistema; "Medida pelo Ø da face" ou uma medida da lista; fim da rosca (alívio ISO 4755 ou saída); sentido; representação completa ou leve (sem hélice); chanfro de entrada; comprimento automático ou L; passante (furo); início da hélice | rosca |

Digitar um valor num campo automático, ou escolher uma linha nas listas do alívio, do furo de centro, dos estriados, da ponta DIN 748 e do o-ring, passa esse campo para manual.

### `Normas.bas`: as tabelas e suas fontes

As normas DIN são pagas. Os valores foram copiados das fontes públicas abaixo, citadas também no código.

| Tabela | Fonte |
|---|---|
| **DIN 79** (s, d máx do furo, e1 mín/máx, e2 mín), s = 4 a 55 | ELESA+GANTER, *Technical Data*, folha A16, item 10.2 "DIN 79 Square holes and shafts" (2018): <https://elesa-ganter.be/operatinginstructions/--technical_annex--DIN79_Square_Holes_Shafts.pdf/en> |
| **Medidas entre faces** (3,2 a 65) | Série ISO 272 da tabela "Schlüsselweiten für Sechskantmuttern und -schrauben" da Wikipédia alemã: <https://de.wikipedia.org/wiki/Schl%C3%BCsselweite>. Inclui as medidas DIN antigas 17, 19, 22 e 32, ainda comuns. A DIN 475-1 não tem tabela pública. |
| **Raios DIN 250** (séries 1 e 2, 0,2 a 200) | IS 3457:2009, tabela 1 (pág. 1 da norma, pág. 6 do PDF), que declara ter sido feita com base na DIN 250:2002: <https://law.resource.org/pub/in/bis/S01/is.3457.2009.pdf> |
| **DIN 471** (anéis para eixos, tipo normal: d1 3 a 300; s, d2, m, t, n) | IS 3075 (Part 1):1986, tabela 1 (págs. 9 e 10 do PDF), baseada na DIN 471 (1981): <https://law.resource.org/pub/in/bis/S01/is.3075.1.1986.pdf>. Na linha d1 = 34 o PDF imprime d2 = 31,3; com t = 0,85 o correto é 32,3, o valor usado. |
| **DIN 472** (anéis para furos, tipo normal: d1 8 a 300; d2, m, t, n) | IS 3075 (Part 2):1986, tabela 1 (págs. 5 a 8 do PDF), baseada na DIN 472 (1981): <https://law.resource.org/pub/in/bis/S01/is.3075.2.1986.pdf>. Na linha d1 = 78 o PDF imprime m = 2,85; as demais linhas com s = 2,5 têm m = 2,65, o valor usado. |
| **DIN 509** (alívios formas E e F: r, t1, t2, f, g, faixa de Ø) | IS 3428:2009, tabela 1 (pág. 9 do PDF), feita com auxílio da DIN 509:2006: <https://law.resource.org/pub/in/bis/S01/is.3428.2009.pdf> |
| **DIN 332-1** (furos de centro formas A e B, d 0,5 a 10; faixa de Ø da peça) | IS 2473:1975 (reafirmada em 2002), alinhada à ISO 866/2540: forma A item 2.1 (pág. 4 do PDF), forma B item 2.2 (pág. 5), apêndice A (pág. 7): <https://law.resource.org/pub/in/bis/S01/is.2473.1975.pdf> |
| **ISO 14** (estriados retos, centragem interna: d 11 a 112, séries leve e média; N, D, B) | IS 2327:1993, tabela 1 (pág. 6 do PDF), idêntica à ISO 14:1982 segundo o prefácio: <https://archive.org/details/gov.in.is.2327.1993> |
| **DIN 5480** (estriados de evolvente 30°, módulos 1 a 10, d1 8 a 500; z e medidas não preferenciais) | IS 3665:1966 (reafirmada em 2005), tabelas 1 a 11 (págs. 19 a 29 do PDF) e fórmulas dos itens 5.2 a 5.8, baseada no projeto DIN 5480-1964: <https://law.resource.org/pub/in/bis/S01/is.3665.1966.pdf>. As 361 linhas foram conferidas pela faixa de deslocamento −0,05m ≤ xm ≤ +0,45m. A DIN 5480:2006 atual usa outra série de d1 (referência = Ø do eixo, folga de pé diferente); as medidas desta macro seguem a edição transcrita na IS. |
| **DIN 748** (pontas cilíndricas d1 6 a 630, tolerância j6/k6/m6, l1 das séries longa e curta) e **cônicas 1:10** (d1 6 a 630, l1/l2/l3 longa e curta, rosca d3) | IS 3688:1990 (reafirmada em 2006), idêntica à ISO/R 775:1969 segundo o prefácio: cilíndricas item 2.1 (pág. 7 do PDF), cônicas itens 3.1.1, 3.1.2 e 3.2 (págs. 11, 13 e 15): <https://law.resource.org/pub/in/bis/S01/is.3688.1990.pdf>. A DIN 748-1 e as DIN 1448 / 1449 (cônicas longa / curta) seguem a ISO/R 775. O d2 da norma (Ø no meio do cone) = d1 − l2/20 foi conferido em todas as linhas. |

| **O-rings e canais** (série métrica ISO 3601-1 / DIN 3771: 234 o-rings, d1 8 a 670, seções 1,80 / 2,65 / 3,55 / 5,30 / 7,00; faixas de Ø, b1, t1, r1, chanfro Z, canal axial t3 e b2) | IS 9975 (Part 1):1981, tabela 1 (tamanhos): <https://law.resource.org/pub/in/bis/S08/is.9975.1.1981.pdf>; IS 9975 (Part 3):1984 (reafirmada em 2009), feita a partir da ISO/DP 3601-2 e da BS 1806: tabelas 1, 2, 3 e 5 e cláusula 4.2 (págs. 4 a 8 e 12 do PDF): <https://law.resource.org/pub/in/bis/S08/is.9975.3.1984.pdf>. O texto do PDF vem de reconhecimento de caracteres: 33 valores da tabela 1 fora da curva de cada coluna foram corrigidos (quase todos um dígito trocado, como 31,36 → 81,36) e conferidos nas imagens das páginas; os dois exemplos do anexo A batem. Na tabela 5, t3 = 6,72 impresso para d2 = 7,00 foi lido como 5,72 (as outras linhas têm aperto de 18 a 29 %). A ISO 3601-2 atual (2016, revisada em 2025) e a DIN 3771-5 são pagas e podem ter medidas de canal um pouco diferentes. |
| **ISO 5597** (alojamentos de gaxeta de pistão: furo D 16 a 400, S, d, L1/L2/L3, raio máximo; chanfro de entrada C mínimo) | ISO 5597/1-1980, tabelas 2 e 1 (págs. 5 e 3), amostra pública: <https://cdn.standards.iteh.ai/samples/11667/1b9eca03b675422f9ea34189bc3e363b/ISO-5597-1-1980.pdf>. A edição atual é a ISO 5597:2018 (= IS 10983:2021), sem cópia pública, que pode ter mais diâmetros. A tabela de hastes (tabela 3) não está na amostra; os fabricantes (Parker/Prädifa, Merkel e outros) declaram seguir estes alojamentos. |
| **DIN 6885-1** (rasgo de chaveta paralela: faixa de Ø, b × h, t1, t2, faixa de comprimentos l por b, comprimentos preferidos) | IS 2048:1983 (2ª revisão, emendas 1 e 2), equivalente à DIN 6885-1 / ISO 773: tabelas 3, 1 e 4 (págs. 8, 6 e 9 do PDF): <https://law.resource.org/pub/in/bis/S01/is.2048.1983.pdf>. Até Ø230 os valores são os mesmos da tabela `DIN6885.bas` da macro [Rasgo de chaveta](https://github.com/gilmarbr/Macro_Feature_Chaveta); a IS 2048 vai até Ø500 (chaveta 100 × 50). Valores conferidos na imagem da página. |
| **Roscas** (ISO 261 com 1ª/2ª/3ª escolha e passos finos; passo fino preferido ISO 262; desvios e tolerâncias ISO 965-1; UNC/UNF; G; R/Rc; NPT; alívio ISO 4755) | IS 4218 (Parts 2 e 4):2001 = ISO 261/262: <https://law.resource.org/pub/in/bis/S01/is.4218.2.2001.pdf>, <https://law.resource.org/pub/in/bis/S01/is.4218.4.2001.pdf>; IS 14962 (Part 1):2001 = ISO 965-1; IS 10952:1984 (UNC/UNF, tabelas 3 e 4); IS 2643:2005 = ISO 228-1 (tabela 1): <https://law.resource.org/pub/in/bis/S01/is.2643.2005.pdf>; IS 554:1999 = ISO 7-1 (tabela 1): <https://law.resource.org/pub/in/bis/S01/is.554.1999.pdf>; NBS Handbook H28 (1957), parte II, tabela VII.2 (NPT): <https://nvlpubs.nist.gov/nistpubs/Legacy/hb/nbshandbook28supp1957pt2.pdf>; IS 1369 (Part 2):1993 = ISO 4755: <https://law.resource.org/pub/in/bis/S01/is.1369.2.1993.pdf>. Valores conferidos na imagem das páginas. Sem fonte pública: DIN 76 (alívio forma B) e ISO 3508 (saída de rosca), por isso a saída é uma representação de um passo. |

Todas as linhas das tabelas DIN 471 e 472 foram conferidas pela relação d2 = d1 ∓ 2·t.

**Regras de escolha automática:**

| Perfil | No eixo (Ø d) | No furo (Ø d) |
|---|---|---|
| Quadrado DIN 79 | linha em que e1 mín ≤ d ≤ e1 máx (a maior s, se duas servirem) | menor s cujo d máx aceite o furo; cantos no Ø e2 mín |
| Sextavado | maior s com os cantos dentro do eixo (s / cos 30° ≤ d) | menor s ≥ d |
| Dois planos | maior s ≤ 0,85·d (convenção da macro) | menor s ≥ d; arcos com Ø s / 0,85, arredondado para cima a 0,5 mm |
| Canal para anel | linha da DIN 471 com d1 = d (Ø fora da tabela: use m e t manuais) | linha da DIN 472 com d1 = d |
| Alívio DIN 509 | linha de solicitação normal cuja faixa contém d, preferindo a série 1 (ex.: Ø25 → E 0,8 × 0,3) | idem |
| Estriado ISO 14 | linha com D = d na série escolhida, depois na outra | linha com d = Ø do furo, idem |
| Estriado DIN 5480 | d1 = d; entre os módulos cuja tabela tem esse d1, o de z mais perto de 18 (convenção da macro; ex.: Ø25 → 25 × 1,25 × 18). Com o módulo manual fora da tabela, z vem da fórmula (menor z com xm ≤ 0,45m) | d1 = d + 2m, mesma regra (ex.: furo Ø22,5 → 25 × 1,25 × 18) |
| Ponta DIN 748 | cilíndrica: maior d1 **menor** que o Ø (o eixo é rebaixado; ex.: Ø30 → 28 j6 × 60); cônica: maior d1 **até** o Ø (o cone pode começar no próprio Ø; ex.: Ø60 → 60 × 105 + M42x3 × 35). Na série curta, só linhas que a tenham. | (não se aplica) |
| Canal de o-ring radial | o-ring cuja faixa d4 (furo do cilindro, tomado igual ao Ø do eixo) contém o Ø; havendo mais de um, a **maior seção** (nota do anexo A), e nela o Ø mais perto do meio da faixa. Fora de todas as faixas, o mais próximo, com "(fora da faixa)" no nome. d3 = Ø − 2·t1 (ex.: Ø30 → 23,6 × 3,55, Ø24,52 × 4,8) | faixa d8 (haste = Ø do furo), mesma regra; d6 = Ø + 2·t1 (ex.: furo Ø20 → 20 × 2,65, Ø24,3 × 3,6) |
| Canal de o-ring axial | começa pela seção do canal radial e desce até caber: o maior o-ring com o canal dentro do Ø, deixando uma parede igual a b2 (convenção da macro; ex.: Ø50 → 32,5 × 3,55, canal Ø39,6 / Ø29,6 × 2,75) | o menor o-ring com o canal fora do furo, com a mesma parede |
| Gaxeta ISO 5597 | o Ø do eixo deve ser um furo D da tabela (aceita até 1 mm abaixo); seção menor ou maior; L1, L2 ou L3 (ex.: Ø50, L2 → 50 × 40 × 8) | sem tabela pública: S e L manuais |
| Rasgo de chaveta DIN 6885 | linha cuja faixa contém o Ø (acima de / até); profundidade t1. Comprimento: o preferido mais perto de 1,5 × Ø que caiba na face a partir da distância a, dentro da faixa de l da largura b; se nenhum couber na faixa, o maior preferido ≥ b que caiba, como na macro Rasgo de chaveta (ex.: Ø25, a = 5 → 8 × 7 × 36) | mesma linha, profundidade t2; passante (ex.: furo Ø30 → 8 × 3,3) |
| Rosca | maior medida (métrica: 1ª escolha) cujo Ø mínimo da rosca cabe no eixo; eixo acima de d é rebaixado para d. Fina: primeiro passo da ISO 262 (M20 → M20x2). Comprimento 1,5 × d limitado pela face (ex.: Ø20 → M20-6g x 30; Ø21 → M20, rebaixado) | menor medida cujo núcleo aceita o furo; furo abaixo de D1 é alargado (ex.: Ø8,5 → M10-6H). Cônicas: aceito até o núcleo no comprimento de aperto manual / calibre (Ø17,5 → 1/2-14 NPT; Ø18 → Rc 1/2) |
| Furo de centro | d pelo apêndice A da IS 2473 (ex.: Ø16 a 40 → d = 2,5). Acima de Ø80 a norma escolhe pelo peso da peça; a macro usa 6,3 (até 1600 kg). A forma B começa em d = 1. | (não se aplica) |

## Montar o `.swp` (uma vez)

O `.swp` é binário e não pode ser gerado por script. Monte-o no editor VBA do SOLIDWORKS:

1. No SOLIDWORKS, abra **Ferramentas › Macro › Nova…** e salve como `Ponta de Eixo.swp` **nesta pasta**, ao lado de `Inserir.bas`. O editor VBA abre com um módulo vazio (`Module1`).
2. Em **Ferramentas › Referências…** do editor VBA:
   - confira se estão marcadas `SldWorks <versão> Type Library` e `SOLIDWORKS <versão> Constant type library`;
   - clique em **Procurar…** e abra `C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\swpublished.tlb`, que aparece como *SOLIDWORKS <versão> exposed type libraries for add-in use*. Marque e dê **OK**.
3. **Arquivo › Importar arquivo…** (Ctrl+M), um de cada vez: `Inserir.bas`, `PontaEixo.bas`, `Normas.bas`, `PaginaPonta.cls` e, se for rodar os testes, `Teste.bas`.
   > Os arquivos precisam estar em Windows-1252 com CRLF. É assim que eles ficam na pasta. Não abra e salve em editores que convertam para UTF-8.
4. Apague o `Module1` vazio: botão direito › **Remover Module1** › **Não** (não exportar).
5. **Depurar › Compilar VBAProject**. Não deve aparecer nenhum erro.
6. Salve (Ctrl+S) e feche o editor.

Se o editor tiver dois projetos abertos, confira se está importando no projeto `Ponta de Eixo`.

## Instalação

1. Baixe o repositório para uma **pasta fixa**, por exemplo `C:\Macros\PontaEixo`.
   > As features guardam o caminho do `.swp`. Se a pasta for movida, as features existentes deixam de reconstruir até o arquivo voltar ao lugar.
2. A pasta `imagens` precisa ficar ao lado do `.swp`. Sem ela, a feature usa o ícone padrão de macro feature e a janela fica sem as figuras.

### Botão na aba Recursos (opcional)

1. **Ferramentas › Personalizar…**, aba **Comandos**, categoria **Macro**.
2. Arraste o *botão de macro personalizado* para a aba **Recursos** do CommandManager.
3. Preencha os campos:
   - **Imagem:** `imagens\PontaEixo_20.bmp`
   - **Dica:** `Ponta de eixo`
   - **Macro:** `Ponta de Eixo.swp`
   - **Método:** `Inserir.main`

## Como usar

1. Abra uma peça. Se quiser, selecione antes a face cilíndrica e a face plana da ponta.
2. Clique no botão, ou use **Ferramentas › Macro › Executar…** e escolha `Ponta de Eixo.swp`.
3. Escolha o **perfil** na lista. A figura mostra as medidas envolvidas.
4. Confira as **referências**:
   - **face cilíndrica** do eixo ou do furo;
   - **face da ponta**: a face plana da extremidade, perpendicular ao eixo. O perfil começa nela e entra na peça. No **alívio DIN 509**, selecione aqui a face do **encosto** (o ressalto);
   - **plano de orientação** (opcional): plano ou face plana que contenha o eixo. A primeira face do perfil fica voltada para a normal dele. Sem ele, vale o eixo Y global.
5. Ajuste as medidas. A designação aparece embaixo da figura, ou o motivo do erro. O botão **?** da janela abre o `Ajuda.html` no navegador, na seção do perfil escolhido.
6. Confirme com **✓**. Para alterar depois, use **Editar recurso** na feature.

### Exemplo

Eixo Ø25 × 60 mm:

1. Insira um quadrado DIN 79 com L = 20: a feature fica `Quadrado DIN 79 - 19 x 20`, porque Ø25 está entre e1 = 22,8 e 25.
2. Mude o diâmetro do esboço para Ø30 e reconstrua (Ctrl+B). O quadrado passa para s = 24 sozinho. O nome na árvore só muda na próxima edição.
3. Num cubo com furo Ø10, o quadrado DIN 79 no furo fica com s = 10 e os cantos no Ø 13,1.
4. No mesmo eixo Ø25, o canal para anel fica `Canal DIN 471 - 25 (Ø23,9 x 1,3)`, a 1,7 mm (n) da ponta, e o furo de centro fica `Centro DIN 332-1 A 2,5 x 5,3`.
5. Ainda no Ø25 com L = 20, o estriado de evolvente fica `DIN 5480 - W 25 x 1,25 x 18 x 20`. Num eixo Ø28, o estriado reto fica `Estriado ISO 14 - 6 x 23 x 28 x 20` (série média, porque a leve não tem D = 28).
6. Num eixo Ø30, a ponta DIN 748 automática fica `Ponta DIN 748 - 28 j6 x 60`; num eixo Ø60, a cônica longa com pino fica `Ponta cônica 1:10 - 60 x 105 + M42x3 x 35`.
7. No eixo Ø30, o canal de o-ring fica `Canal o-ring 23,6 x 3,55 - Ø24,52 x 4,8`, a 4,8 mm da ponta. Num eixo Ø50, o canal axial na face fica `Canal o-ring axial 32,5 x 3,55 - Ø39,6 / Ø29,6 x 2,75`, e o alojamento de gaxeta, com L2, fica `Alojamento ISO 5597 - 50 x 40 x 8`.
8. No eixo Ø25, o rasgo de chaveta a 5 mm da ponta fica `Rasgo DIN 6885 A - 8 x 7 x 36`; num eixo Ø40, aberto na ponta, `Rasgo DIN 6885 A - 12 x 8 x 63 (aberto)`. Num cubo com furo Ø30, `Rasgo cubo DIN 6885 - 8 x 3,3`, passante.
9. No eixo Ø20, a rosca automática fica `Rosca M20-6g x 30`, com alívio ISO 4755; num eixo Ø21 o eixo é rebaixado para Ø20 e a janela avisa. Num furo Ø8,5 cego, `Rosca M10-6H x 15`; num eixo Ø21,3 com NPT, `Rosca 1/2-14 NPT`. Escolher M24 à mão num eixo Ø20 é recusado.

## Testes automáticos

`testes\testar.py` cria peças novas (eixo Ø25, cubo com furo Ø10 ou Ø20 e eixo Ø25 com ressalto Ø40) e insere cada perfil pela entrada `Teste.main`, sem janela. Em cada caso ele confere:

- o nome da feature e a ausência de erro;
- o volume removido contra o cálculo analítico (no alívio, no furo de centro e na evolvente, integração do perfil em fatias);
- a reconstrução depois de mudar o diâmetro;
- a edição da feature.

Ele só fecha as peças que criou, sem salvar.

```powershell
py testes\testar.py 2024
```

```powershell
py testes\testar.py 2027
```

## Notas técnicas

Valem as mesmas da macro de chaveta. Em resumo:

- `InsertMacroFeature3` exige **arrays tipados** (`String()` / `Long()`). Com `Array(...)` a feature não é criada.
- No PropertyManager em VBA:
  - os grupos e controles ficam em variáveis da classe;
  - nada de alterar controles em `AfterActivation` nem usar laço `DoEvents`;
  - converter controles para `PropertyManagerPageControl` e mudar `Enabled` durante os eventos trava o SOLIDWORKS 2024, por isso não é usado. Os grupos são escondidos pela propriedade `Visible` do próprio grupo (constante `OCULTAR_GRUPOS`). Se a janela travar ao abrir, mude essa constante para `False` no topo de `PaginaPonta.cls`;
  - `SetBitmapsByName3` (botões com ícone) e `SetBitmapByName` (figura) exigem a lista ou o arquivo de máscara. Com a máscara vazia, o primeiro trava o SOLIDWORKS 2024 e o segundo não mostra nada. Por isso a escolha do perfil é feita numa lista, e cada figura tem a sua máscara (toda preta = imagem inteira visível);
  - os botões de opção formam um grupo só na página inteira: marcar um desmarca os dos outros grupos. A janela usa listas e caixas de marcar no lugar deles;
  - o controle de imagem só ajusta a altura ao bitmap. A largura é posta por `PropertyManagerPageControl.Width`, só na montagem da página (constante `LARGURA_FIGURA`, em unidades de diálogo; 0 desliga);
  - com `GRAVAR_RASTRO = True`, cada passo da janela vai para `%TEMP%\PontaEixo_janela.log`, com o arquivo fechado a cada linha. Se o SOLIDWORKS travar, a última linha mostra onde.
- Evite gravar o resultado de uma função direto no campo de um `Type` passado por referência (erro 10 do VBA). Use uma variável intermediária.
- **Ícones da árvore:** 9 bitmaps de 24 bits, com branco puro como cor transparente. O SOLIDWORKS guarda os ícones em cache, então só mostra bitmaps trocados depois de reiniciado.
- **Figuras:** BMP de 24 bits, 220 × 120 px, mais a máscara (`PropertyManagerPageBitmap.SetBitmapByName`).
- O `IModeler` não tem corpo de revolução a partir de um perfil (só superfície). Por isso os perfis da fase 2 são montados com cilindros e cones (`CreateBodyFromCyl` / `CreateBodyFromCone`) e operações booleanas; os raios são filetes.
- **Estriados:** cada vão é uma folha plana (`CreatePlanarSurface2` + `CreateTrimmedSheet4`) extrudada. O laço de curvas precisa estar em sequência (flanco, arco, flanco, arco ao contrário). A evolvente é uma B-spline cúbica (`CreateBsplineCurve`) de 8 trechos de Bézier, montada por Hermite no parâmetro u = t² (t = ângulo de rolamento): no círculo de base a derivada em t é nula, em u não. O erro fica abaixo de 0,1 µm por mm de módulo; abaixo do círculo de base o flanco é radial. O `Props` da B-spline são dois inteiros de 32 bits num `Double` (`LSet` entre dois `Type`).
- **Edição dos fontes:** `.bas` e `.cls` em Windows-1252 com CRLF. O `.gitattributes` converte automaticamente.

## Limitações

- O nome da feature é atualizado só na inserção e na edição, não a cada rebuild.
- Não há tolerâncias (H11/h11) como propriedade nem cotas arrastáveis na tela.
- O raio usa o filete do próprio SOLIDWORKS. Se ele falhar (raio grande demais para a geometria vizinha), a feature mostra o erro.
- No alívio forma F, a parede de 8° sai na face do encosto a cerca de 2 a 3 mm do fundo (r = 0,8). Se o ressalto for mais baixo que isso, o corte passa da quina dele.
- O canal de anel não confere a borda mínima n quando a distância é digitada.
- Os estriados não têm os raios de pé (0,16m na DIN 5480) nem chanfros de entrada; os cantos do fundo são vivos e o pé do dente do eixo é o círculo d4. Não há tolerâncias de encaixe (classes 7/8, H/f).
- Perfis poligonais DIN 32711/32712: não achei fonte pública com as tabelas.
- O canal de o-ring e o alojamento de gaxeta tomam o Ø nominal do eixo como o furo do cilindro (pistão) e o Ø do furo como a haste. A folga diametral máxima (C) e o chanfro de entrada (Z no o-ring, C na gaxeta) não são modelados: o chanfro vai na outra peça; use o perfil *Chanfro* se for o caso. Os lados do canal são retos (a norma admite 0 a 5°) e a quebra das bordas r2 não é feita. As medidas valem para borracha 70 IRHD até 10 MPa (IS 9975-3).
- As medidas de canal de o-ring em polegadas (AS568, tabelas de catálogo como a da Parker) não estão incluídas.
- Na ponta DIN 748 o pino roscado é um cilindro liso de Ø d3 (use *Rosca cosmética* se quiser), sem garganta de saída; o raio de concordância do ressalto (detalhe A da norma, "a especificar") não é feito; aplique o *Alívio DIN 509* no encosto, se precisar. O rasgo de chaveta da ponta é o perfil *Rasgo de chaveta*; o furo roscado interno d4 fica por conta do Assistente de furação.
- O rasgo de chaveta não tem o raio r do fundo (0,08 a 2,5 mm na tabela 3 da IS 2048) nem as tolerâncias de largura (ajuste livre, normal ou forçado); os cantos do fundo são vivos, como na macro Rasgo de chaveta. No cubo, a profundidade t2 é medida a partir do cilindro do furo na linha de centro (cota d + t2). O rasgo fechado no meio da face usa o comprimento da face cilíndrica a partir da ponta.
- A rosca é um filete de perfil trapezoidal (fundo plano, sem o raio da raiz) que corta só o necessário: sem tolerância nem classe de ajuste física, e o nome indica a classe usual (6g/6H, 2A/2B, A). A *Rosca cosmética* do SOLIDWORKS não pode ser criada pela macro; use a representação leve e aplique-a à parte. A saída de rosca é uma rampa de um passo (a ISO 3508 não tem fonte pública), e o alívio DIN 76 forma B não está incluído. Na UNC/UNF a faixa do eixo usa a tolerância métrica equivalente da ISO 965-1. O escareado de 90° até 1,05 × D e o chanfro de 45° são prática usual, não tabela.

## Licença

Veja [LICENSE](LICENSE).
