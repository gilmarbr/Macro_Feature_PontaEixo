# Macro Feature – Ponta de eixo e perfil de cubo

<img src="imagens/PontaArvore_40.bmp" width="64" align="right" alt="Ícone">

Macro feature em VBA para SOLIDWORKS. Ela gera na ponta de um eixo, ou no furo de um cubo:

- **quadrado DIN 79**, **sextavado** e **dois planos de chave** (medidas ISO 272 / DIN 475);
- **chanfro** e **raio DIN 250**;
- **canal para anel elástico DIN 471/472**, **alívio de retífica DIN 509** e **furo de centro DIN 332-1**;
- **estriado reto ISO 14** e **estriado de evolvente DIN 5480**;
- **ponta de eixo DIN 748** e **cônica 1:10**;
- **canal de o-ring** (série métrica ISO 3601 / DIN 3771, radial ou na face) e **alojamento de gaxeta ISO 5597**;
- **rasgo de chaveta DIN 6885-1**, medido a partir da face da ponta (fechado, no meio da face ou aberto na ponta) ou no furo do cubo;
- **rosca** por remoção de material (métrica ISO 261, UNC/UNF, G, NPT e R/Rc), sempre numa medida padrão, com alívio ISO 4755 ou saída e chanfro de entrada.

As tabelas vêm de fontes públicas, citadas no código e no Leiame.

O perfil vira uma feature na árvore, com ícone próprio. Ele é recalculado pela norma quando o diâmetro muda e pode ser editado numa janela do PropertyManager. A janela tem a lista de perfis, figura cotada e pré-visualização.

## Perfis

Figuras cotadas que a janela mostra para cada perfil (no eixo e no furo do cubo):

<table>
<tr><th>Perfil</th><th>No eixo</th><th>No furo</th></tr>
<tr><td><b>Quadrado DIN 79</b></td><td><img src="imagens/fonte/Fig_quadrado_eixo.svg" width="264" alt="Fig_quadrado_eixo"></td><td><img src="imagens/fonte/Fig_quadrado_furo.svg" width="264" alt="Fig_quadrado_furo"><br><img src="imagens/fonte/Fig_quadrado_furo_raio.svg" width="264" alt="Fig_quadrado_furo_raio"><br><img src="imagens/fonte/Fig_quadrado_furo_alivio.svg" width="264" alt="Fig_quadrado_furo_alivio"></td></tr>
<tr><td><b>Sextavado (ISO 272 / DIN 475)</b></td><td><img src="imagens/fonte/Fig_sextavado_eixo.svg" width="264" alt="Fig_sextavado_eixo"></td><td><img src="imagens/fonte/Fig_sextavado_furo.svg" width="264" alt="Fig_sextavado_furo"><br><img src="imagens/fonte/Fig_sextavado_furo_raio.svg" width="264" alt="Fig_sextavado_furo_raio"><br><img src="imagens/fonte/Fig_sextavado_furo_alivio.svg" width="264" alt="Fig_sextavado_furo_alivio"></td></tr>
<tr><td><b>Dois planos de chave</b></td><td><img src="imagens/fonte/Fig_doisplanos_eixo.svg" width="264" alt="Fig_doisplanos_eixo"></td><td><img src="imagens/fonte/Fig_doisplanos_furo.svg" width="264" alt="Fig_doisplanos_furo"></td></tr>
<tr><td><b>Chanfro</b></td><td><img src="imagens/fonte/Fig_chanfro_eixo.svg" width="264" alt="Fig_chanfro_eixo"></td><td><img src="imagens/fonte/Fig_chanfro_furo.svg" width="264" alt="Fig_chanfro_furo"></td></tr>
<tr><td><b>Raio DIN 250</b></td><td><img src="imagens/fonte/Fig_raio_eixo.svg" width="264" alt="Fig_raio_eixo"></td><td><img src="imagens/fonte/Fig_raio_furo.svg" width="264" alt="Fig_raio_furo"></td></tr>
<tr><td><b>Canal p/ anel DIN 471 / 472</b></td><td><img src="imagens/fonte/Fig_anel_eixo.svg" width="264" alt="Fig_anel_eixo"></td><td><img src="imagens/fonte/Fig_anel_furo.svg" width="264" alt="Fig_anel_furo"></td></tr>
<tr><td><b>Alívio DIN 509 (E e F)</b></td><td><img src="imagens/fonte/Fig_alivio_eixo.svg" width="264" alt="Fig_alivio_eixo"><br><img src="imagens/fonte/Fig_alivio_eixo_f.svg" width="264" alt="Fig_alivio_eixo_f"></td><td><img src="imagens/fonte/Fig_alivio_furo.svg" width="264" alt="Fig_alivio_furo"><br><img src="imagens/fonte/Fig_alivio_furo_f.svg" width="264" alt="Fig_alivio_furo_f"></td></tr>
<tr><td><b>Furo de centro DIN 332-1 (A e B)</b></td><td><img src="imagens/fonte/Fig_centro_eixo.svg" width="264" alt="Fig_centro_eixo"><br><img src="imagens/fonte/Fig_centro_eixo_b.svg" width="264" alt="Fig_centro_eixo_b"></td><td><i>só no eixo</i></td></tr>
<tr><td><b>Estriado reto ISO 14</b></td><td><img src="imagens/fonte/Fig_iso14_eixo.svg" width="264" alt="Fig_iso14_eixo"></td><td><img src="imagens/fonte/Fig_iso14_furo.svg" width="264" alt="Fig_iso14_furo"></td></tr>
<tr><td><b>Estriado evolvente DIN 5480</b></td><td><img src="imagens/fonte/Fig_din5480_eixo.svg" width="264" alt="Fig_din5480_eixo"></td><td><img src="imagens/fonte/Fig_din5480_furo.svg" width="264" alt="Fig_din5480_furo"></td></tr>
<tr><td><b>Ponta DIN 748 / cônica 1:10</b></td><td><img src="imagens/fonte/Fig_din748_eixo.svg" width="264" alt="Fig_din748_eixo"><br><img src="imagens/fonte/Fig_din748_eixo_cone.svg" width="264" alt="Fig_din748_eixo_cone"><br><img src="imagens/fonte/Fig_din748_eixo_conesp.svg" width="264" alt="Fig_din748_eixo_conesp"></td><td><i>só no eixo</i></td></tr>
<tr><td><b>Canal de o-ring ISO 3601</b></td><td><img src="imagens/fonte/Fig_oring_eixo.svg" width="264" alt="Fig_oring_eixo"><br><img src="imagens/fonte/Fig_oring_face.svg" width="264" alt="Fig_oring_face"></td><td><img src="imagens/fonte/Fig_oring_furo.svg" width="264" alt="Fig_oring_furo"></td></tr>
<tr><td><b>Alojamento de gaxeta ISO 5597</b></td><td><img src="imagens/fonte/Fig_gaxeta_eixo.svg" width="264" alt="Fig_gaxeta_eixo"></td><td><img src="imagens/fonte/Fig_gaxeta_furo.svg" width="264" alt="Fig_gaxeta_furo"></td></tr>
<tr><td><b>Rasgo de chaveta DIN 6885-1</b></td><td><img src="imagens/fonte/Fig_chaveta_eixo.svg" width="264" alt="Fig_chaveta_eixo"><br><img src="imagens/fonte/Fig_chaveta_aberto.svg" width="264" alt="Fig_chaveta_aberto"></td><td><img src="imagens/fonte/Fig_chaveta_furo.svg" width="264" alt="Fig_chaveta_furo"></td></tr>
<tr><td><b>Rosca</b></td><td><img src="imagens/fonte/Fig_rosca_eixo.svg" width="264" alt="Fig_rosca_eixo"></td><td><img src="imagens/fonte/Fig_rosca_furo.svg" width="264" alt="Fig_rosca_furo"></td></tr>
</table>

**Uso rápido:**

1. Baixe o repositório para uma pasta fixa.
2. Abra uma peça e selecione a face cilíndrica e a face plana da ponta.
3. Vá em **Ferramentas › Macro › Executar…** e escolha `Ponta de Eixo.swp`.

O botão **?** da janela abre a ajuda ([Ajuda.html](Ajuda.html)) na seção do perfil escolhido: campos, regras automáticas, exemplos e mensagens de erro. No GitHub, o link mostra o código da página; ela é lida no navegador, a partir da pasta da macro.

📖 **Documentação completa (módulos, fontes das tabelas, montagem do .swp, uso e notas técnicas): [Leiame.md](Leiame.md)**
