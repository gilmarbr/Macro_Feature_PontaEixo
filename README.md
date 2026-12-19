# Macro Feature – Ponta de eixo e perfil de cubo

<img src="imagens/PontaArvore_40.bmp" width="64" align="right" alt="Ícone">

Macro feature em VBA para SOLIDWORKS. Ela gera na ponta de um eixo, ou no furo de um cubo:

- **quadrado DIN 79**, **sextavado** e **dois planos de chave** (medidas ISO 272 / DIN 475);
- **chanfro** e **raio DIN 250**;
- **canal para anel elástico DIN 471/472**, **alívio de retífica DIN 509** e **furo de centro DIN 332-1**;
- **estriado reto ISO 14** e **estriado de evolvente DIN 5480**;
- **ponta de eixo DIN 748** e **cônica 1:10**;
- **canal de o-ring** (série métrica ISO 3601 / DIN 3771, radial ou na face) e **alojamento de gaxeta ISO 5597**;
- **rasgo de chaveta DIN 6885-1**, medido a partir da face da ponta (fechado, no meio da face ou aberto na ponta) ou no furo do cubo.

As tabelas vêm de fontes públicas, citadas no código e no Leiame.

O perfil vira uma feature na árvore, com ícone próprio. Ele é recalculado pela norma quando o diâmetro muda e pode ser editado numa janela do PropertyManager. A janela tem a lista de perfis, figura cotada e pré-visualização.

**Uso rápido:**

1. Baixe o repositório para uma pasta fixa.
2. Abra uma peça e selecione a face cilíndrica e a face plana da ponta.
3. Vá em **Ferramentas › Macro › Executar…** e escolha `Ponta de Eixo.swp`.

📖 **Documentação completa (módulos, fontes das tabelas, montagem do .swp, uso e notas técnicas): [Leiame.md](Leiame.md)**
