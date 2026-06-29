const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType,
  VerticalAlign, PageBreak, LevelFormat, Header, Footer, PageNumber
} = require('docx');
const fs = require('fs');

const FONT = 'Calibri';
const W = 9360;
const border = { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' };
const borders = { top: border, bottom: border, left: border, right: border };
const noBorder = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

function heading1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 120 },
    children: [new TextRun({ text, font: FONT, size: 28, bold: true, color: '1F3864' })]
  });
}
function heading2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 240, after: 80 },
    children: [new TextRun({ text, font: FONT, size: 24, bold: true, color: '2E4F90' })]
  });
}
function body(text, opts = {}) {
  return new Paragraph({
    spacing: { before: 80, after: 80, line: 276 },
    children: [new TextRun({ text, font: FONT, size: 22, bold: opts.bold||false, color: opts.color||'000000', italics: opts.italics||false })]
  });
}
function bodyRuns(runs) {
  return new Paragraph({
    spacing: { before: 80, after: 80, line: 276 },
    children: runs.map(r => new TextRun({ text: r.text, font: FONT, size: 22, bold: r.bold||false, color: r.color||'000000', italics: r.italics||false }))
  });
}
function bullet(text, opts = {}) {
  return new Paragraph({
    numbering: { reference: 'bullets', level: 0 },
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, font: FONT, size: 22, bold: opts.bold||false, color: opts.color||'000000' })]
  });
}
function numbered(text, opts = {}) {
  return new Paragraph({
    numbering: { reference: 'numbers', level: 0 },
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, font: FONT, size: 22, bold: opts.bold||false, color: opts.color||'000000' })]
  });
}
function spacer() { return new Paragraph({ spacing: { before: 80, after: 80 }, children: [new TextRun('')] }); }
function divider() {
  return new Paragraph({
    spacing: { before: 160, after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: '1F3864', space: 1 } },
    children: [new TextRun('')]
  });
}
function callout(paragraphs, fillColor) {
  return new Table({
    width: { size: W, type: WidthType.DXA },
    columnWidths: [W],
    rows: [new TableRow({ children: [new TableCell({
      borders: noBorders,
      shading: { fill: fillColor, type: ShadingType.CLEAR },
      margins: { top: 120, bottom: 120, left: 160, right: 160 },
      width: { size: W, type: WidthType.DXA },
      children: paragraphs
    })]})],
  });
}
function makeTable(headers, rows, colWidths) {
  const hRow = new TableRow({
    tableHeader: true,
    children: headers.map((h, i) => new TableCell({
      borders, shading: { fill: '1F3864', type: ShadingType.CLEAR },
      margins: { top: 80, bottom: 80, left: 120, right: 120 },
      width: { size: colWidths[i], type: WidthType.DXA },
      verticalAlign: VerticalAlign.CENTER,
      children: [new Paragraph({ alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: h, font: FONT, size: 20, bold: true, color: 'FFFFFF' })] })]
    }))
  });
  const dRows = rows.map((row, ri) => new TableRow({
    children: row.map((cell, ci) => {
      const even = ri % 2 === 0 ? 'F5F7FA' : 'FFFFFF';
      const fill = cell === '🔴 ALTO' ? 'FDECEA' : cell === '🟡 MÉDIO' ? 'FEF9E7' : cell === '🟢 BAIXO' ? 'E8F8F0' : even;
      return new TableCell({
        borders, shading: { fill, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        width: { size: colWidths[ci], type: WidthType.DXA },
        verticalAlign: VerticalAlign.CENTER,
        children: [new Paragraph({ children: [new TextRun({ text: cell, font: FONT, size: 20 })] })]
      });
    })
  }));
  return new Table({ width: { size: colWidths.reduce((a,b)=>a+b,0), type: WidthType.DXA }, columnWidths: colWidths, rows: [hRow, ...dRows] });
}
function cp(text, color) {
  return new Paragraph({ spacing: { before: 60, after: 60 }, children: [new TextRun({ text, font: FONT, size: 22, color })] });
}
function cpb(text, color) {
  return new Paragraph({ spacing: { before: 60, after: 60 }, children: [new TextRun({ text, font: FONT, size: 22, bold: true, color })] });
}

// ── Document ─────────────────────────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [
      { reference: 'bullets', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 360 } } } }] },
      { reference: 'numbers', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 360 } } } }] },
    ]
  },
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 28, bold: true, font: FONT, color: '1F3864' },
        paragraph: { spacing: { before: 360, after: 120 }, outlineLevel: 0 } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 24, bold: true, font: FONT, color: '2E4F90' },
        paragraph: { spacing: { before: 240, after: 80 }, outlineLevel: 1 } },
    ]
  },
  sections: [{
    properties: {
      page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } }
    },
    headers: { default: new Header({ children: [new Paragraph({
      border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: '1F3864', space: 1 } },
      children: [
        new TextRun({ text: 'ANÁLISE AMBIENTAL COMPARATIVA  |  TERRENO 12049 × TRANCOSO SPOT [1634]', font: FONT, size: 18, color: '1F3864', bold: true }),
        new TextRun({ text: '   |   26/06/2026', font: FONT, size: 18, color: '888888' })
      ]
    })]}) },
    footers: { default: new Footer({ children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      border: { top: { style: BorderStyle.SINGLE, size: 4, color: '1F3864', space: 1 } },
      children: [
        new TextRun({ text: 'Seazone Investimentos  |  Confidencial  |  Pág. ', font: FONT, size: 18, color: '888888' }),
        new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 18, color: '888888' })
      ]
    })]}) },

    children: [

      // ── CAPA ──────────────────────────────────────────────────────────────
      new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun('')] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 800, after: 200 },
        children: [new TextRun({ text: 'ANÁLISE AMBIENTAL COMPARATIVA', font: FONT, size: 44, bold: true, color: '1F3864' })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 80 },
        children: [new TextRun({ text: 'Terreno 12049  ×  Trancoso Spot [1634]', font: FONT, size: 30, color: '2E4F90' })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 40 },
        children: [new TextRun({ text: 'Porto Seguro, BA — Trancoso', font: FONT, size: 24, color: '555555', italics: true })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 800 },
        children: [new TextRun({ text: '26 de junho de 2026', font: FONT, size: 22, color: '888888' })] }),
      divider(),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 200, after: 80 },
        children: [new TextRun({ text: 'SKILL — Análise Ambiental Comparativa  |  ID Skill: 1519 / Terreno: 12049', font: FONT, size: 20, color: '888888', italics: true })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 },
        children: [new TextRun({ text: 'Executada por: Claude Sonnet 4.6  |  Confidencial — Uso interno Seazone', font: FONT, size: 20, color: '888888', italics: true })] }),

      new Paragraph({ children: [new PageBreak()] }),

      // ── 1. RESUMO EXECUTIVO ───────────────────────────────────────────────
      heading1('1. Resumo Executivo'),
      body('O Terreno 12049 (Rua do Telégrafo, 500 — Trancoso, Porto Seguro-BA) é um lote de 3.214,79 m² localizado no Condomínio Porto Livre, Zona de Turismo (ZT), aprovação tipo Hotelaria, com potencial para até 79 unidades, 2 pavimentos, IA 0,80 e TO 40%. O imóvel está integralmente dentro da APA Caraíva-Trancoso (Decreto 2215/1993), no bioma Mata Atlântica, sem corpos d\'água e sem APP hídrica identificada formalmente.'),
      spacer(),
      body('O levantamento topográfico (jan/2023) contém o inventário individual de todas as árvores do terreno, com marcação de espécie, DAP (diâmetro do tronco em cm), altura (m) e raio de copa (m). A análise desse inventário revelou um cenário radicalmente diferente do Trancoso Spot [1634], com predominância de espécies NATIVAS da Mata Atlântica — Biriba, Amescla, Ingá-mirim, Juerana e Copaíba — e ausência quase total de espécies exóticas cultivadas.'),
      spacer(),
      body('Essa diferença é determinante: o Trancoso Spot possuía vegetação secundária antropizada dominada por espécies exóticas (mangueira, jaqueira, bambuzal), o que facilitou a caracterização como estágio sucessional inicial e a obtenção rápida da autorização de supressão. O Terreno 12049, com flora predominantemente nativa, aponta para um estágio sucessional mais avançado — o que pode elevar significativamente o grau de restrição legal para supressão vegetal.'),
      spacer(),
      callout([
        cpb('RECOMENDAÇÃO FINAL: GO COM RESSALVAS — com ressalva crítica elevada', '7B3F00'),
        cp('O terreno tem potencial real de desenvolvimento, mas a vegetação nativa identificada no inventário topográfico representa um risco significativamente maior do que o Trancoso Spot. A contratação imediata de um biólogo para levantamento de campo e enquadramento do estágio sucessional (Lei 11.428/2006) é obrigatória ANTES de qualquer decisão de compra. Se o laudo confirmar estágio médio ou avançado em área significativa do lote, a recomendação muda para NO GO.', '7B3F00'),
      ], 'FEF3CD'),
      spacer(),

      new Paragraph({ children: [new PageBreak()] }),

      // ── 2. O QUE É VEGETAÇÃO SECUNDÁRIA ANTROPIZADA ──────────────────────
      heading1('2. O que é Vegetação Secundária Antropizada?'),
      body('Este conceito é central para entender o risco ambiental comparativo. A diferença entre os dois terrenos começa aqui.'),
      spacer(),

      heading2('2.1 Como funciona a regeneração florestal na Mata Atlântica'),
      body('Quando uma área de floresta é desmatada — para agricultura, pastagem ou construção — e depois abandonada, a vegetação começa a crescer novamente espontaneamente. Esse processo de recuperação é chamado de sucessão ecológica e ocorre em estágios progressivos:'),
      spacer(),
      makeTable(
        ['Estágio', 'Características', 'Espécies típicas', 'Regime legal (Lei 11.428/2006)'],
        [
          ['Inicial\n(secundária jovem)', 'Até ~15 anos de regeneração. Vegetação baixa, aberta, herbácea/arbustiva. Alta proporção de espécies exóticas e pioneiras.', 'Capim, samambaia, embaúba, tiririca, bambu, espécies cultivadas (mangueira, coqueiro)', 'Supressão autorizada com compensação de replantio 12:1. Processo mais ágil.'],
          ['Médio\n(secundária estabelecida)', 'Entre ~15-50 anos. Dossel fechado em formação. Espécies nativas pioneiras e secundárias estabelecidas. DAP médio entre 10-25 cm.', 'Ingá, Embaúba, Biriba, Amescla jovem, Juerana, Araçá, Pau-ferro', 'Supressão condicionada a autorização especial do órgão ambiental. Compensação obrigatória. Processo mais lento.'],
          ['Avançado\n(secundária matura)', 'Acima de ~50 anos. Dossel denso e estratificado. DAP médio elevado. Alta diversidade de espécies nativas. Presença de espécies climáticas.', 'Biriba de grande porte, Amescla adulta, Copaíba, Jacarandá, Cedro, Jequitibá', 'Supressão PROIBIDA em área urbana da Mata Atlântica. Requer processo excepcional com justificativa de utilidade pública.'],
          ['Primário\n(floresta original)', 'Floresta sem perturbação significativa. Máxima diversidade, árvores centenárias. Estrato múltiplos.', 'Todas as espécies acima + endêmicas, epífitas, lianas abundantes', 'Supressão ABSOLUTAMENTE PROIBIDA. Inviabiliza o projeto.'],
        ],
        [1300, 2500, 2800, 2760]
      ),
      spacer(),

      heading2('2.2 A situação do Trancoso Spot [1634] — o cenário ideal'),
      body('O Trancoso Spot possuía vegetação que os laudos ambientais classificaram como secundária em estágio inicial, fortemente antropizada. As espécies dominantes encontradas foram:'),
      bullet('Mangueira (Mangifera indica) — exótica de origem asiática, plantada por humanos'),
      bullet('Jaqueira (Artocarpus heterophyllus) — exótica asiática, presença humana histórica'),
      bullet('Bambuzal/Poaceae — indicador clássico de área perturbada ou plantio antigo'),
      bullet('Ficus sp. — crescimento oportunista em áreas alteradas'),
      bullet('Coqueiro (Arecaceae) — presença humana histórica'),
      bullet('Biriba (Eschweilera ovata) — nativa, mas em contexto urbano antropizado'),
      spacer(),
      body('Esse conjunto de espécies, com predominância de exóticas cultivadas, é um sinal inequívoco de que a área foi usada intensamente por humanos no passado — e a floresta que cresceu depois disso é de baixa diversidade nativa e estágio inicial. Resultado: autorização de supressão obtida sem grandes entraves.'),
      spacer(),

      heading2('2.3 A situação do Terreno 12049 — o problema'),
      body('O levantamento topográfico do Terreno 12049 revela um perfil florístico completamente diferente. As espécies identificadas são:'),
      spacer(),
      makeTable(
        ['Espécie no Topográfico', 'Nome Científico (provável)', 'Origem', 'Indicador de Estágio', 'Status Ameaça (MMA 148/2022)'],
        [
          ['AMESCLA (dominante)', 'Protium heptaphyllum / Trattinnickia rhoifolia', 'NATIVA — Mata Atlântica', 'Secundário médio a avançado', 'Não listada'],
          ['BIRIBA', 'Eschweilera ovata', 'NATIVA — Mata Atlântica endêmica', 'Secundário inicial a médio', 'Não listada'],
          ['COPUBA / COPIBA (Copaíba)', 'Copaifera sp.', 'NATIVA — Mata Atlântica', 'Secundário avançado / climácica', 'Verificar — algumas spp. protegidas'],
          ['INGA-MIRIM', 'Inga sp.', 'NATIVA — Mata Atlântica', 'Secundário inicial a médio', 'Não listada (gênero amplo)'],
          ['JUERANA', 'Piptadenia / Anadenanthera sp.', 'NATIVA — Mata Atlântica', 'Secundário inicial a médio', 'Não listada'],
          ['JAMBORAO', 'Syzygium jambos (provável)', 'Exótica (introduzida)', 'N/A — espécie cultivada', 'N/A'],
          ['ARVORE (não identificadas)', 'Múltiplas spp. não determinadas', 'Desconhecida', 'Desconhecido', 'Desconhecido'],
        ],
        [1800, 2200, 1600, 1900, 1860]
      ),
      spacer(),
      callout([
        cpb('Por que Amescla ser dominante é relevante?', '1F3864'),
        cp('A Amescla (Protium heptaphyllum ou Trattinnickia rhoifolia) é uma espécie característica da Mata Atlântica que aparece com frequência em florestas secundárias estabelecidas a avançadas. Sua dominância no inventário topográfico, combinada com a presença de Copaíba (indicador de floresta mais matura), Ingá e Juerana — todos nativos — e a ausência de exóticas cultivadas como mangueira e jaqueira, aponta para um estágio de regeneração mais avançado do que o Trancoso Spot.', '1F3864'),
        cp('Isso NÃO significa que a supressão é proibida — significa que o laudo técnico de campo é a única forma de determinar o estágio real e, consequentemente, o regime legal aplicável. Sem esse laudo, o risco permanece ALTO.', 'C62828'),
      ], 'EBF5FB'),
      spacer(),

      heading2('2.4 Leitura do inventário topográfico — como interpretar os códigos'),
      body('O levantamento topográfico usa a seguinte nomenclatura para cada árvore mapeada:'),
      spacer(),
      callout([
        cp('Formato: NOMEDAESPECIE + DAP + ALTURA + RAIO_DE_COPA', '1F3864'),
        cp('Exemplo: AMESCLA4062 = Amescla com DAP de 40 cm, Altura de 6 m, Raio de copa de 2 m', '1F3864'),
        cp('Exemplo: COPUBA2053 = Copaíba com DAP de 20 cm, Altura de 5 m, Raio de copa de 3 m', '1F3864'),
        cp('Exemplo: INGA-MIRIM3042 = Ingá-mirim com DAP de 30 cm, Altura de 4 m, Raio de copa de 2 m', '1F3864'),
        cp('Onde DAP é o Diâmetro à Altura do Peito (1,30 m do solo) — parâmetro padrão de inventários florestais', '555555'),
      ], 'F0F4F8'),
      spacer(),
      body('Exemplos de indivíduos com DAP expressivo identificados no topográfico: AMESCLA4062 (DAP 40 cm), AMESCLA3053 (DAP 30 cm), COPUBA2053 (DAP 20 cm), INGA-MIRIM3042 (DAP 30 cm), COPIBA3062 (DAP 30 cm). DAPs acima de 20-30 cm indicam árvores com 20+ anos de desenvolvimento, compatíveis com estágio médio a avançado.'),
      spacer(),

      new Paragraph({ children: [new PageBreak()] }),

      // ── 3. COMPARATIVO AMBIENTAL ──────────────────────────────────────────
      heading1('3. Comparativo Ambiental — 12049 × Trancoso Spot [1634]'),
      makeTable(
        ['Parâmetro', 'Terreno 12049', 'Trancoso Spot [1634]'],
        [
          ['Área total', '3.214,79 m²', '2.246,01 m²'],
          ['Zoneamento', 'ZT — Zona de Turismo', 'AOP-1 — Área de Ocupação Prioritária'],
          ['APA', 'APA Caraíva-Trancoso', 'APA Caraíva-Trancoso'],
          ['Órgão licenciador', 'Prefeitura Porto Seguro', 'Prefeitura Porto Seguro'],
          ['APP hídrica', '0,00 m² (confirmado)', '0,00 m² (confirmado)'],
          ['Área de Marinha', '0,00 m²', '0,00 m²'],
          ['Outorga Onerosa', 'Não (0,00)', 'Não (0,00)'],
          ['Topografia', 'Declive significativo na porção de fundos', 'Plano — sem declive relevante'],
          ['Cobertura vegetal', 'Floresta fechada — canopy denso em ~100% do lote', 'Vegetação secundária antropizada (esparsa)'],
          ['Espécie dominante', 'AMESCLA (Protium sp.) — NATIVA', 'Ficus sp. / Biriba — em contexto antropizado'],
          ['Outras espécies nativas', 'Biriba, Copaíba, Ingá-mirim, Juerana', 'Biriba (contexto antropizado)'],
          ['Espécies exóticas cultivadas', 'JAMBORAO (1 ind. visível) — presença mínima', 'Mangueira, Jaqueira, Bambú, Coqueiro — dominantes'],
          ['Grau de antropização', 'BAIXO — floresta nativa predominante', 'ALTO — flora exótica cultivada dominante'],
          ['Estágio successional estimado', 'Secundário médio a avançado (A CONFIRMAR)', 'Secundário inicial — confirmado nos laudos'],
          ['Inventário florestal completo', 'Parcial no topográfico (espécies + DAP)', 'Laudo fitossociológico completo (jun/2023)'],
          ['Laudo ambiental', 'NÃO EXISTE', '3 laudos completos'],
          ['Licença ambiental', 'NÃO OBTIDA', 'Obtida'],
          ['Autorização supressão vegetal', 'NÃO OBTIDA', 'Obtida'],
          ['Espécies ameaçadas verificadas', 'NÃO VERIFICADO', 'Nenhuma (Portaria MMA 148/2022)'],
        ],
        [3200, 3080, 3080]
      ),
      spacer(),

      new Paragraph({ children: [new PageBreak()] }),

      // ── 4. ANÁLISE DO TERRENO 12049 ───────────────────────────────────────
      heading1('4. Análise Ambiental do Terreno 12049'),

      heading2('4.1 Inventário Florístico — o que o Topográfico Revela'),
      body('Diferentemente do que foi inicialmente avaliado, o levantamento topográfico (jan/2023) SIM contém identificação de espécies para a maioria dos indivíduos arbóreos mapeados, usando a convenção: ESPÉCIE + DAP(cm) + Altura(m) + Raio Copa(m). Os indivíduos sem identificação de espécie aparecem genericamente como ARVORE.'),
      spacer(),
      body('O inventário topográfico NÃO constitui, por si só, um laudo fitossociológico para fins de licenciamento ambiental — ele não calcula IVI (Índice de Valor de Importância), não avalia cobertura de dossel, não classifica o estágio sucessional e não tem assinatura de profissional habilitado em biologia/engenharia florestal. Mas fornece dados preliminares valiosos para esta análise de risco.'),
      spacer(),
      makeTable(
        ['Espécie', 'Indivíduos visíveis (amostra)', 'DAP observado', 'Indicação de estágio', 'Observação'],
        [
          ['Amescla (Protium sp.)', '6+ (dominante em todos os setores)', '15-40 cm', 'Médio a avançado', 'Espécie dominante — maior frequência no inventário'],
          ['Biriba (Eschweilera ovata)', '4+ indivíduos', '15-20 cm', 'Inicial a médio', 'Mesma sp. dominante do Trancoso Spot, nativa'],
          ['Copaíba (Copaifera sp.)', '3 indivíduos', '20-30 cm', 'Avançado (indicador climácico)', 'Espécie de alto valor ecológico; verificar status de proteção'],
          ['Ingá-mirim (Inga sp.)', '2 indivíduos', '30 cm', 'Inicial a médio', 'Nativa, pioneira a climáxica conforme a espécie'],
          ['Juerana (Piptadenia sp.)', '1 indivíduo', '8 cm', 'Inicial', 'Nativa, pequeno DAP — árvore mais jovem'],
          ['Jamborão (Syzygium jambos?)', '1 indivíduo', '20 cm', 'Exótica', 'Única exótica cultivada identificada no inventário'],
          ['Árvore (não identificadas)', 'Múltiplos — em todos os setores', 'Variado', 'Desconhecido', 'Exige laudo técnico para identificação'],
        ],
        [1800, 2000, 1400, 1800, 2360]
      ),
      spacer(),
      callout([
        cpb('Alerta: Copaíba como indicador de estágio avançado', 'C62828'),
        cp('A presença de Copaifera sp. (Copaíba) é particularmente relevante. A Copaíba é uma espécie de longa vida, valorizada economicamente (óleo de copaíba), que aparece tipicamente em florestas maduras de Mata Atlântica. Sua presença junto com Amescla de DAP 30-40 cm sugere que a floresta pode estar em estágio secundário médio-avançado — o que impõe o regime de licenciamento mais restritivo antes da proibição absoluta. Além disso, algumas espécies do gênero Copaifera podem ter proteção específica em legislação estadual baiana.', 'C62828'),
      ], 'FDECEA'),
      spacer(),

      heading2('4.2 APP Hídrica — Confirmado Sem Restrição'),
      body('O Estudo Preliminar (ARQ_EP_R00, 12/06/2026) registra formalmente "Outras áreas non aedificandi (APP, curso de rio): 0,00". A Planilha CPC confirma "Área de Proteção Ambiental: 0,00". O levantamento topográfico não identifica nascentes, cursos d\'água ou áreas úmidas no interior do terreno. Resultado: sem APP hídrica.'),
      spacer(),

      heading2('4.3 Risco de APP por Declividade'),
      body('O levantamento topográfico mostra curvas de nível densas com variação de cota expressiva entre o limite da Rua do Telégrafo (~42 m) e a porção de fundos (~36-37 m) — queda de ~5-6 m ao longo de ~60 m lineares. O Estudo Preliminar registra explicitamente: "O lote possui um declive em uma porção dos fundos."'),
      spacer(),
      body('A declividade média estimada na porção de fundos é de ~8-10%, abaixo do limite de 45° (100%) que gera APP por lei. Contudo, a análise formal por profissional habilitado a partir do levantamento topográfico é necessária para confirmação legal.'),
      spacer(),

      heading2('4.4 Áreas Verdes Adjacentes — Natureza Jurídica Indefinida'),
      body('O levantamento topográfico delimita "ÁREA VERDE" ao norte, ao leste e ao sul do terreno. A natureza jurídica dessas áreas — se são bens de uso comum do Condomínio Porto Livre, áreas verdes municipais, ou áreas de preservação — não foi determinada nos documentos disponíveis e representa um fator de risco residual que requer consulta à Prefeitura de Porto Seguro e ao Condomínio.'),
      spacer(),

      new Paragraph({ children: [new PageBreak()] }),

      // ── 5. BENCHMARK ─────────────────────────────────────────────────────
      heading1('5. Benchmark com Trancoso Spot [1634]'),
      makeTable(
        ['Item de Benchmark', 'Trancoso Spot [1634]', 'Terreno 12049'],
        [
          ['Inventário florestal', 'Laudo completo: 58 ind., 13 sp. (jun/2023)', 'Parcial no topográfico — laudo formal pendente'],
          ['Espécie dominante', 'Mangueira/Bambú (EXÓTICAS)', 'Amescla (NATIVA)'],
          ['Presença de Copaíba', 'NÃO identificada', 'SIM — 3+ indivíduos'],
          ['Estágio classificado', 'Secundário INICIAL — confirmado', 'Provavelmente médio a avançado — A CONFIRMAR'],
          ['Regime de supressão aplicado', 'Autorizado — processo simples', 'A determinar pelo laudo de campo'],
          ['Espécies ameaçadas verificadas', 'Nenhuma — confirmado', 'Não verificado'],
          ['Licença ambiental', 'Obtida — Prefeitura Porto Seguro', 'Pendente'],
          ['Autorização de Supressão Vegetal', 'Obtida', 'Pendente'],
          ['Prazo total de licenciamento', '~4-6 meses (estudos + aprovação)', 'Estimado 8-18 meses dependendo do estágio'],
          ['Precedente na APA', 'SIM — referência positiva', 'Usa este precedente, mas com vegetação diferente'],
        ],
        [3120, 3120, 3120]
      ),
      spacer(),
      body('Lição central do benchmark: o fator determinante no Trancoso Spot foi a vegetação exótica/antropizada, que simplificou todo o processo. O Terreno 12049, com vegetação nativa predominante, não pode se beneficiar do mesmo caminho.'),
      spacer(),

      new Paragraph({ children: [new PageBreak()] }),

      // ── 6. MATRIZ DE RISCOS ───────────────────────────────────────────────
      heading1('6. Matriz de Riscos Ambientais'),
      makeTable(
        ['#', 'Risco', 'Classificação', 'Impacto em Prazo', 'Impacto em Custo'],
        [
          ['R1', 'Vegetação nativa predominante — estágio sucessional desconhecido. Se confirmado médio/avançado, supressão é severamente restrita ou proibida.', '🔴 ALTO', '+3 a 9 meses adicionais', 'Potencial inviabilidade de área edificável'],
          ['R2', 'Ausência de laudo ambiental formal — inventário topográfico é base de análise, mas não substitui laudo fitossociológico para licenciamento.', '🔴 ALTO', '+6 a 12 meses (processo do zero)', 'R$ 30-80k (estudos) + carrying do terreno (R$ 7M)'],
          ['R3', 'Copaíba (Copaifera sp.) identificada — indicador de estágio avançado. Verificar proteção específica em legislação baiana.', '🔴 ALTO', '+1 a 3 meses se protegida', 'Compensação especial / supressão individual proibida'],
          ['R4', 'Indivíduos ARVORE não identificados — risco residual de espécies ameaçadas ou de alto DAP não catalogadas.', '🟡 MÉDIO', '+1 a 3 meses (se encontradas)', 'Compensação e replantio obrigatórios'],
          ['R5', 'Declive na porção de fundos — análise formal de APP por declividade pendente.', '🟡 MÉDIO', '+1 a 2 meses', 'Redução potencial de área edificável'],
          ['R6', 'Natureza jurídica das Áreas Verdes em 3 lados indefinida.', '🟡 MÉDIO', '+1 mês', 'Possível perda de área útil'],
          ['R7', 'Atraso no licenciamento ambiental — processo inicia do zero sem nenhum documento prévio.', '🟡 MÉDIO', '+3 a 6 meses (mínimo)', 'Custo de carrying financeiro'],
          ['R8', 'Supressão vegetal significativa: área 43% maior que o Spot + floresta mais densa.', '🟡 MÉDIO', '+1 a 2 meses', 'Compensação: replantio 12:1 mínimo (pode ser maior dependendo do estágio)'],
          ['R9', 'Análise formal de declividade não consta no Estudo Preliminar.', '🟢 BAIXO', 'Até 1 mês', 'R$ 5-15k'],
          ['R10', 'Diferença de zoneamento (ZT vs AOP-1) pode trazer condicionantes distintas.', '🟢 BAIXO', 'Até 1 mês', 'Desprezível'],
        ],
        [340, 3700, 1200, 1700, 2420]
      ),
      spacer(),
      makeTable(['Legenda'], [
        ['🔴 ALTO — Pode inviabilizar ou atrasar significativamente o projeto. Ação obrigatória antes da decisão de compra.'],
        ['🟡 MÉDIO — Risco real mas gerenciável com diligência adequada. Requer plano de mitigação claro.'],
        ['🟢 BAIXO — Risco controlável com baixo impacto em prazo e custo.'],
      ], [W]),
      spacer(),

      new Paragraph({ children: [new PageBreak()] }),

      // ── 7. CHECKLIST ─────────────────────────────────────────────────────
      heading1('7. Checklist de Pendências'),

      heading2('A. PRÉ-NEGOCIAÇÃO — Obrigatório antes de fechar qualquer acordo'),
      numbered('Contratar biólogo/engenheiro florestal habilitado para levantamento preliminar de campo: identificar estágio sucessional pela Resolução CONAMA 05/1994 (parâmetros para Mata Atlântica). Prazo: 2-4 semanas. Custo estimado: R$ 15-30k. ESTE PASSO É BLOQUEANTE — sem ele, o risco de comprar terreno com vegetação em estágio avançado (supressão proibida) é real.'),
      numbered('Consultar espécies identificadas como Copaifera sp. contra a Lista de Espécies Ameaçadas da Bahia (Portaria SEMA-BA) e contra Portaria MMA 148/2022 — verificar se alguma das espécies do topográfico tem proteção especial.'),
      numbered('Identificar a natureza jurídica das Áreas Verdes adjacentes (norte, leste e sul) — consulta ao Condomínio Porto Livre e à Secretaria de Meio Ambiente de Porto Seguro.'),
      numbered('Gerar análise de declividade formal a partir do levantamento topográfico existente — confirmar ausência de APP por declive. Prazo: 1 semana. Custo mínimo.'),
      numbered('Solicitar certidão de uso e ocupação do solo (ZT) e histórico de licenciamentos similares na Quadra 15 de Trancoso junto à Prefeitura.'),
      spacer(),

      heading2('B. PRÉ-LANÇAMENTO — Documentação ambiental obrigatória para licenciamento'),
      bullet('Laudo de Caracterização de Vegetação completo: inventário fitossociológico com DAP, altura, IVI, identificação taxonômica de todas as espécies (inclusive os "ARVORE" do topográfico) e classificação do estágio sucessional'),
      bullet('Verificação de espécies ameaçadas (Portaria MMA 148/2022 + lista estadual Bahia)'),
      bullet('RCE — Relatório de Caracterização do Empreendimento ambiental'),
      bullet('Relatório Ambiental de Conformidade assinado por profissional habilitado'),
      bullet('PGRCC — Plano de Gerenciamento de Resíduos da Construção Civil'),
      bullet('Autorização de Supressão Vegetal — Prefeitura Porto Seguro'),
      bullet('Licença Ambiental Municipal (regime APA Caraíva-Trancoso)'),
      spacer(),

      heading2('C. Lacunas Documentais — não encontradas nos documentos disponíveis'),
      bullet('Matrícula do imóvel — não localizada em 00.Documentação'),
      bullet('Due diligence jurídica / certidão de ônus reais'),
      bullet('Histórico de uso anterior do terreno (essencial para avaliar grau de antropização histórica)'),
      bullet('Confirmação de infraestrutura (energia, saneamento público)'),
      bullet('Certidão de cadastro imobiliário municipal'),
      spacer(),

      new Paragraph({ children: [new PageBreak()] }),

      // ── 8. RECOMENDAÇÃO FINAL ─────────────────────────────────────────────
      heading1('8. Recomendação Final'),
      callout([
        cpb('GO COM RESSALVAS — Ressalva crítica: vegetação nativa identificada', '7B3F00'),
        cp('', '000000'),
        cpb('Fundamento positivo:', '2E7D32'),
        cp('O Terreno 12049 tem potencial real: mesma APA, mesmo órgão licenciador, mesmo regime urbanístico do Trancoso Spot (que foi licenciado com sucesso), sem APP hídrica confirmada, sem outorga onerosa, zoneamento favorável e projeto de 79 unidades já estruturado.', '2E7D32'),
        cp('', '000000'),
        cpb('Ressalva crítica (não ignorar):', 'C62828'),
        cp('A vegetação identificada no inventário topográfico é predominantemente nativa (Amescla, Copaíba, Ingá, Juerana, Biriba) com ausência de exóticas cultivadas — perfil radicalmente diferente do Trancoso Spot. Esse cenário indica estágio sucessional mais avançado e restrições legais potencialmente muito maiores para supressão. A decisão de compra sem laudo de campo prévio é o principal risco operacional desta negociação.', 'C62828'),
      ], 'FEF3CD'),
      spacer(),

      heading2('Condições para GO sem ressalvas'),
      numbered('Laudo de campo (biólogo habilitado) classifica a vegetação como secundária estágio inicial — mesmo padrão do Trancoso Spot. Probabilidade atual: incerta, requer verificação.'),
      numbered('Nenhuma espécie ameaçada identificada no inventário completo de campo.'),
      numbered('Análise de declividade confirma ausência de APP por declive.'),
      numbered('Áreas Verdes adjacentes confirmadas como uso comum do Condomínio Porto Livre, sem restrições adicionais.'),
      spacer(),

      heading2('Condições que convertem para NO GO'),
      numbered('Vegetação classificada como secundária estágio MÉDIO em mais de 50% da área — supressão condicionada e processo muito mais lento (12-18 meses adicionais) e custoso.'),
      numbered('Vegetação classificada como secundária estágio AVANÇADO ou primária em qualquer proporção significativa — supressão proibida pela Lei 11.428/2006, art. 26-30.'),
      numbered('Copaíba (Copaifera sp.) identificada como espécie protegida em legislação estadual baiana — proíbe supressão individual dos exemplares.'),
      numbered('Espécies ameaçadas (Portaria MMA 148/2022) em densidade que inviabilize o projeto construtivo.'),
      numbered('Áreas Verdes adjacentes classificadas como área de preservação permanente municipal que imponham recuos inviabilizadores.'),
      spacer(),

      divider(),

      new Paragraph({ spacing: { before: 160, after: 80 },
        children: [new TextRun({ text: 'Documentos consultados', font: FONT, size: 20, bold: true, color: '888888' })] }),
      new Paragraph({ spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: 'Terreno 12049: Levantamento Topográfico com Inventário Florístico (jan/2023, CREA 26353/D-BA) | polgono.png — imagem satelital | Estudo Preliminar ARQ_EP_R00 (12/06/2026, Thais Lee Cleaver Brock) | Planilha Geral [ID-12049] (23/06/2026)', font: FONT, size: 20, color: '888888', italics: true })] }),
      new Paragraph({ spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: 'Trancoso Spot [1634]: Laudo de Caracterização de Vegetação (jun/2023, Juliana Santana Gobbi, CRBio 122.654/08-D) | RCE (set/2023) | Relatório de Conformidade Ambiental (jun/2023, Leonardo Cachoeira Botelho, CREA 86928)', font: FONT, size: 20, color: '888888', italics: true })] }),
      new Paragraph({ spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: 'Legislação: Lei Federal 11.428/2006 (Mata Atlântica) | Lei Federal 12.651/2012 (Código Florestal) | Resolução CONAMA 05/1994 (estágios sucessionais) | Decreto 2215/1993 (APA Caraíva-Trancoso) | Portaria MMA 148/2022 (espécies ameaçadas)', font: FONT, size: 20, color: '888888', italics: true })] }),
      new Paragraph({ spacing: { before: 40, after: 80 },
        children: [new TextRun({ text: 'Lacunas: laudo fitossociológico formal, classificação oficial de estágio sucessional, licenças ambientais, matrícula do imóvel e histórico de uso anterior — todos ausentes para o Terreno 12049.', font: FONT, size: 20, color: 'C62828', italics: true })] }),

    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync('Analise_Ambiental_12049_vs_1634.docx', buffer);
  console.log('OK');
}).catch(err => { console.error('ERRO:', err.message); });
