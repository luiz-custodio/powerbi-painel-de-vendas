// Gera as páginas e os visuais (PBIR) do painel de vendas.
// Tema claro/escuro controlado pelo seletor "Tema" (tabela Tema) por medidas de cor.
// Uso: node _gerador/gerar-relatorio.js [escuro]
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const REPORT = path.resolve(__dirname, '..', 'Vendas.Report');
const PAGES = path.join(REPORT, 'definition', 'pages');

const S_VC = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json';
const S_PAGE = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json';
const S_PAGES = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json';

const TEMA_INICIAL = process.argv[2] === 'escuro' ? 'Escuro' : 'Claro';
const ANO_INICIAL = 2026;
const SKY = '#BCE4FF', NEUTRAL = '#7A8BA0', GRID = '#8A97A8', AZUL = '#4A90D9', CINZA = '#9AA8B8';
const IDS = { p1: 'a1c4e7f20b3d5a6c8e91', p2: 'b2d5f8a31c4e6b7d9fa2' };

const hex = (n) => crypto.randomBytes(n).toString('hex');
const vid = () => hex(10);
const lit = (v) => ({ expr: { Literal: { Value: v } } });
const str = (s) => lit(`'${s}'`);
const num = (n) => lit(`${n}D`);
const int = (n) => lit(`${n}L`);
const bool = (b) => lit(b ? 'true' : 'false');
const color = (h) => ({ solid: { color: { expr: { Literal: { Value: `'${h}'` } } } } });
const col = (entity, prop) => ({ Column: { Expression: { SourceRef: { Entity: entity } }, Property: prop } });
const meas = (entity, prop) => ({ Measure: { Expression: { SourceRef: { Entity: entity } }, Property: prop } });
const pcol = (entity, prop, extra = {}) => ({ field: col(entity, prop), queryRef: `${entity}.${prop}`, nativeQueryRef: prop, ...extra });
const pmeas = (entity, prop, extra = {}) => ({ field: meas(entity, prop), queryRef: `${entity}.${prop}`, nativeQueryRef: prop, ...extra });
// cor ligada a uma medida da tabela Tema (muda com o seletor Claro/Escuro)
const mcolor = (prop) => ({ solid: { color: { expr: meas('Tema', prop) } } });
const wild = (metadata) => ({ data: [{ dataViewWildcard: { matchingOption: 1 } }], ...(metadata ? { metadata } : {}) });

let z = 0;
const nextZ = () => { z += 1000; return z; };

function writeVisual(pageId, v) {
  const dir = path.join(PAGES, pageId, 'visuals', v.name);
  fs.mkdirSync(dir, { recursive: true });
  fs.writeFileSync(path.join(dir, 'visual.json'), JSON.stringify(v, null, 2), 'utf8');
  return v.name;
}

function container(pos, visual, extra = {}) {
  return { $schema: S_VC, name: vid(), position: { x: pos.x, y: pos.y, z: nextZ(), height: pos.h, width: pos.w, tabOrder: z }, visual, ...extra };
}

const vcoFlat = () => ({
  background: [{ properties: { show: bool(false) } }],
  border: [{ properties: { show: bool(false) } }],
  visualHeader: [{ properties: { show: bool(false) } }],
  padding: [{ properties: { top: num(0), bottom: num(0), left: num(0), right: num(0) } }]
});

// container transparente com título (o "cartão" é um shape por trás)
const vcoTransparent = (title) => ({
  background: [{ properties: { show: bool(false) } }],
  border: [{ properties: { show: bool(false) } }],
  padding: [{ properties: { top: num(12), bottom: num(12), left: num(14), right: num(14) } }],
  title: [{ properties: { show: bool(true), text: str(title), fontSize: num(12), fontFamily: str('Segoe UI Semibold'), fontColor: mcolor('Cor Título') } }]
});

// ---------- fábricas ----------
function shapeRect(pos, fillMeasure, rounded = 0) {
  return container(pos, {
    visualType: 'shape',
    objects: {
      shape: [{ properties: rounded ? { tileShape: str('rectangleRoundedByPixel'), rectangleRoundedCurve: int(rounded) } : { tileShape: str('rectangle') } }],
      fill: [{ properties: { show: bool(true), fillColor: mcolor(fillMeasure), transparency: num(0) }, selector: { id: 'default' } }],
      outline: [{ properties: { show: bool(false) } }, { properties: { show: bool(false) }, selector: { id: 'default' } }]
    },
    visualContainerObjects: vcoFlat()
  });
}

function textStatic(pos, text, style) {
  return container(pos, {
    visualType: 'textbox',
    objects: { general: [{ properties: { paragraphs: [{ textRuns: [{ value: text, textStyle: style }], horizontalTextAlignment: 'left' }] } }] },
    visualContainerObjects: vcoFlat()
  });
}

const selectionFilter = (entity, column, selected, numeric = false) => ({ filter: { filter: {
  Version: 2,
  From: [{ Name: 's', Entity: entity, Type: 0 }],
  Where: [{ Condition: { In: {
    Expressions: [{ Column: { Expression: { SourceRef: { Source: 's' } }, Property: column } }],
    Values: (Array.isArray(selected) ? selected : [selected]).map(v => [{ Literal: { Value: numeric ? `${v}L` : `'${v}'` } }])
  } } }]
} } });

function dropdownSlicer(pos, { entity, column, header, single = true, selected = null, numeric = false, syncGroup = null }) {
  const objects = {
    data: [{ properties: { mode: str('Dropdown') } }],
    header: [{ properties: { show: bool(true), text: str(header), fontColor: color('#FFFFFF'), textSize: num(10), fontFamily: str('Segoe UI Semibold') } }],
    items: [{ properties: { fontColor: color('#1F2A37'), background: color('#FFFFFF'), textSize: num(10) } }],
    selection: [{ properties: { singleSelect: bool(single), selectAllCheckboxEnabled: bool(false) } }]
  };
  if (selected !== null) objects.general = [{ properties: selectionFilter(entity, column, selected, numeric) }];
  const visual = { visualType: 'slicer', query: { queryState: { Values: { projections: [pcol(entity, column)] } } }, objects, visualContainerObjects: vcoFlat() };
  if (syncGroup) visual.syncGroup = { groupName: syncGroup, fieldChanges: true, filterChanges: true };
  return container(pos, visual);
}

// seletor de tema em blocos (Claro | Escuro), sincronizado entre as páginas
function themeTiles(pos) {
  return container(pos, {
    visualType: 'advancedSlicerVisual',
    syncGroup: { groupName: 'Tema', fieldChanges: true, filterChanges: true },
    query: { queryState: { Values: { projections: [pcol('Tema', 'Opção')] } } },
    objects: {
      general: [{ properties: selectionFilter('Tema', 'Opção', TEMA_INICIAL) }],
      selection: [{ properties: { singleSelect: bool(true), strictSingleSelect: bool(true), selectAllCheckboxEnabled: bool(false) } }],
      layout: [{ properties: { maxTiles: int(2), cellPadding: int(4), orientation: lit('0D') } }],
      padding: [{ properties: { paddingSelection: str('Custom'), leftMargin: int(4), topMargin: int(2), bottomMargin: int(2), rightMargin: int(4) }, selector: { id: 'default' } }],
      shapeCustomRectangle: [{ properties: { tileShape: str('pill') }, selector: { id: 'default' } }],
      fillCustom: [
        { properties: { show: bool(true), fillColor: color('#FFFFFF'), transparency: num(88) }, selector: { id: 'default' } },
        { properties: { show: bool(true), fillColor: color(AZUL), transparency: num(0) }, selector: { id: 'selection:selected' } },
        { properties: { show: bool(true), fillColor: color('#FFFFFF'), transparency: num(70) }, selector: { id: 'interaction:hover' } }
      ],
      outline: [
        { properties: { show: bool(false) }, selector: { id: 'default' } },
        { properties: { show: bool(false) }, selector: { id: 'selection:selected' } }
      ],
      value: [
        { properties: { fontSize: num(9), fontFamily: str('Segoe UI Semibold'), fontColor: color('#FFFFFF'), horizontalAlignment: str('center') }, selector: { id: 'default' } },
        { properties: { fontSize: num(9), fontFamily: str('Segoe UI Semibold'), fontColor: color('#FFFFFF'), horizontalAlignment: str('center') }, selector: { id: 'selection:selected' } }
      ],
      label: [{ properties: { show: bool(false) }, selector: { id: 'default' } }],
      selectionIcon: [{ properties: { show: bool(false) }, selector: { id: 'default' } }]
    },
    visualContainerObjects: { ...vcoFlat(), title: [{ properties: { show: bool(false) } }] }
  });
}

function card(pos, { measure, label, colorMeasure = 'Cor Título' }) {
  return container(pos, {
    visualType: 'cardVisual',
    query: { queryState: { Data: { projections: [pmeas('Vendas', measure)] } } },
    objects: {
      value: [{ properties: { fontSize: num(24), fontFamily: str('Segoe UI Semibold'), fontColor: mcolor(colorMeasure), horizontalAlignment: str('left'), labelDisplayUnits: lit('1D') }, selector: { id: 'default' } }],
      label: [{ properties: { show: bool(true), text: str(label), position: str('belowValue'), fontSize: num(10), fontColor: mcolor('Cor Texto Suave'), horizontalAlignment: str('left') }, selector: { id: 'default' } }],
      outline: [{ properties: { show: bool(false) }, selector: { id: 'default' } }],
      fillCustom: [{ properties: { show: bool(true), fillColor: color('#FFFFFF'), transparency: num(100) }, selector: { id: 'default' } }],
      accentBar: [{ properties: { show: bool(true), position: str('Left'), width: num(4), color: mcolor('Cor Destaque') }, selector: { id: 'default' } }],
      padding: [{ properties: { paddingIndividual: bool(true), topMargin: int(10), bottomMargin: int(8), leftMargin: int(18), rightMargin: int(12) }, selector: { id: 'default' } }],
      layout: [{ properties: { topOuterMargin: int(0), bottomOuterMargin: int(0), leftOuterMargin: int(0), rightOuterMargin: int(0), paddingUniform: int(0) }, selector: { id: 'default' } }],
      spacing: [{ properties: { verticalSpacing: num(4) }, selector: { id: 'default' } }]
    },
    visualContainerObjects: {
      background: [{ properties: { show: bool(false) } }],
      border: [{ properties: { show: bool(false) } }],
      padding: [{ properties: { top: num(0), bottom: num(0), left: num(0), right: num(0) } }],
      title: [{ properties: { show: bool(false) } }]
    }
  });
}

// formatação de tabela com cores ligadas ao tema
function tableObjects(projections, colorOf = {}) {
  const values = [{ properties: { fontSize: num(10), outlineStyle: int(0) } }];
  for (const p of projections) {
    values.push({ properties: { fontColor: mcolor(colorOf[p.queryRef] || 'Cor Texto'), backColor: mcolor('Cor Cartão') }, selector: wild(p.queryRef) });
  }
  return {
    columnHeaders: [{ properties: { columnAdjustment: str('growToFit'), autoSizeColumnWidth: bool(true), fontSize: num(10), fontColor: mcolor('Cor Título'), backColor: mcolor('Cor Cabeçalho Tabela'), fontFamily: str('Segoe UI Semibold'), outlineStyle: int(0) } }],
    values,
    grid: [{ properties: { gridHorizontal: bool(true), gridHorizontalColor: color(GRID), gridHorizontalWeight: num(1), gridVertical: bool(false), outlineColor: color(GRID), rowPadding: num(3) } }],
    total: [{ properties: { totals: bool(false) } }]
  };
}

function table(pos, title, projections, sortMeasure, colorOf) {
  return container(pos, {
    visualType: 'tableEx',
    query: {
      queryState: { Values: { projections } },
      sortDefinition: { sort: [{ field: meas('Vendas', sortMeasure), direction: 'Descending' }], isDefaultSort: false }
    },
    objects: tableObjects(projections, colorOf),
    visualContainerObjects: { ...vcoTransparent(title), stylePreset: [{ properties: { name: str('None') } }] },
    drillFilterOtherVisuals: true
  });
}

function barChart(pos, title, entity, column, measure) {
  return container(pos, {
    visualType: 'clusteredBarChart',
    query: {
      queryState: {
        Category: { projections: [pcol(entity, column, { active: true })] },
        Y: { projections: [pmeas('Vendas', measure)] },
        Tooltips: { projections: [pmeas('Vendas', 'Variação %'), pmeas('Vendas', 'Margem %')] }
      },
      sortDefinition: { sort: [{ field: meas('Vendas', measure), direction: 'Descending' }], isDefaultSort: false }
    },
    objects: {
      categoryAxis: [{ properties: { show: bool(true), fontSize: num(10), labelColor: color(NEUTRAL), maxMarginFactor: int(40), innerPadding: int(35) } }],
      valueAxis: [{ properties: { show: bool(false), gridlineShow: bool(false) } }],
      dataPoint: [{ properties: { fill: mcolor('Cor Destaque') }, selector: wild() }],
      labels: [{ properties: { show: bool(true), labelPosition: str('OutsideEnd'), fontSize: num(9), color: mcolor('Cor Texto') } }]
    },
    visualContainerObjects: vcoTransparent(title),
    drillFilterOtherVisuals: true
  });
}

// linha do ano selecionado contra o mesmo período do ano anterior, mês a mês
function lineChart(pos, title) {
  return container(pos, {
    visualType: 'lineChart',
    query: {
      queryState: {
        Category: { projections: [pcol('Calendário', 'Mês', { active: true })] },
        Y: { projections: [pmeas('Vendas', 'Faturamento', { displayName: 'Ano selecionado' }), pmeas('Vendas', 'Faturamento Ano Anterior', { displayName: 'Ano anterior' })] }
      }
    },
    objects: {
      categoryAxis: [{ properties: { axisType: str('Categorical'), fontSize: num(10), labelColor: color(NEUTRAL) } }],
      valueAxis: [{ properties: { show: bool(true), fontSize: num(9), labelColor: color(NEUTRAL), gridlineColor: color(GRID) } }],
      legend: [{ properties: { show: bool(true), position: str('Top'), fontSize: num(10), labelColor: color(NEUTRAL) } }],
      dataPoint: [
        { properties: { fill: color(AZUL) }, selector: { metadata: 'Vendas.Faturamento' } },
        { properties: { fill: color(CINZA) }, selector: { metadata: 'Vendas.Faturamento Ano Anterior' } }
      ],
      lineStyles: [
        { properties: { strokeWidth: num(3), showMarker: bool(true), markerShape: str('circle'), markerSize: num(5) } },
        { properties: { lineStyle: str('dashed'), strokeWidth: num(2) }, selector: { metadata: 'Vendas.Faturamento Ano Anterior' } }
      ],
      labels: [{ properties: { show: bool(false) } }]
    },
    visualContainerObjects: vcoTransparent(title),
    drillFilterOtherVisuals: true
  });
}

// ---------- montagem ----------
const slAno = (x, w) => ({ x, w, entity: 'Calendário', column: 'Ano', header: 'Ano', single: true, selected: ANO_INICIAL, numeric: true, syncGroup: 'Ano' });
const slCategoria = (x, w) => ({ x, w, entity: 'Produto', column: 'Categoria', header: 'Categoria', single: false, syncGroup: 'Categoria' });

function header(pageId, title, subtitle) {
  writeVisual(pageId, shapeRect({ x: 0, y: 0, w: 1280, h: 88 }, 'Cor Cabeçalho'));
  writeVisual(pageId, textStatic({ x: 28, y: 14, w: 560, h: 36 }, title, { fontFamily: 'Segoe UI Semibold', fontSize: '22px', color: '#FFFFFF' }));
  writeVisual(pageId, textStatic({ x: 28, y: 50, w: 560, h: 24 }, subtitle, { fontFamily: 'Segoe UI', fontSize: '12px', color: SKY }));
  for (const s of [slCategoria(672, 236), slAno(924, 140)]) writeVisual(pageId, dropdownSlicer({ x: s.x, y: 6, w: s.w, h: 76 }, s));
  writeVisual(pageId, themeTiles({ x: 1080, y: 22, w: 176, h: 44 }));
}

function writePage(id, displayName) {
  const page = {
    $schema: S_PAGE, name: id, displayName, displayOption: 'FitToPage', height: 720, width: 1280,
    objects: { background: [{ properties: { color: color('#F3F6FA'), transparency: num(0) } }] }
  };
  fs.mkdirSync(path.join(PAGES, id, 'visuals'), { recursive: true });
  fs.writeFileSync(path.join(PAGES, id, 'page.json'), JSON.stringify(page, null, 2), 'utf8');
}

const pageBackground = (pageId) => writeVisual(pageId, shapeRect({ x: 0, y: 0, w: 1280, h: 720 }, 'Cor Fundo'));
const cardBack = (pageId, pos) => writeVisual(pageId, shapeRect(pos, 'Cor Cartão', 10));

function cards(pageId, itens) {
  itens.forEach((c, i) => {
    const pos = { x: 24 + i * 312, y: 104, w: 296, h: 100 };
    cardBack(pageId, pos);
    writeVisual(pageId, card(pos, c));
  });
}

// limpa o conteúdo das páginas (sem remover a pasta raiz, que o Desktop pode manter aberta)
fs.mkdirSync(PAGES, { recursive: true });
for (const entry of fs.readdirSync(PAGES)) fs.rmSync(path.join(PAGES, entry), { recursive: true, force: true, maxRetries: 10, retryDelay: 300 });

// ---- Página 1: Visão geral
z = 0;
writePage(IDS.p1, 'Visão geral');
pageBackground(IDS.p1);
header(IDS.p1, 'Painel de vendas', 'Ano selecionado comparado ao mesmo período do ano anterior');
cards(IDS.p1, [
  { measure: 'Faturamento', label: 'Faturamento no ano' },
  { measure: 'Variação %', label: 'Variação sobre o ano anterior', colorMeasure: 'Cor Variação' },
  { measure: 'Margem %', label: 'Margem sobre o faturamento' },
  { measure: 'Ticket Médio', label: 'Ticket médio por pedido' }
]);
cardBack(IDS.p1, { x: 24, y: 220, w: 760, h: 480 });
writeVisual(IDS.p1, lineChart({ x: 24, y: 220, w: 760, h: 480 }, 'Faturamento por mês'));
cardBack(IDS.p1, { x: 800, y: 220, w: 456, h: 480 });
writeVisual(IDS.p1, barChart({ x: 800, y: 220, w: 456, h: 480 }, 'Faturamento por categoria', 'Produto', 'Categoria', 'Faturamento'));

// ---- Página 2: Vendedores e produtos
z = 0;
writePage(IDS.p2, 'Vendedores e produtos');
pageBackground(IDS.p2);
header(IDS.p2, 'Vendedores e produtos', 'Quem vendeu, o que vendeu e onde');
cards(IDS.p2, [
  { measure: 'Pedidos', label: 'Pedidos no ano' },
  { measure: 'Clientes Ativos', label: 'Clientes com pedido' },
  { measure: 'Itens Vendidos', label: 'Itens vendidos' },
  { measure: 'Margem', label: 'Margem em reais' }
]);
const variacao = { 'Vendas.Variação %': 'Cor Variação' };
cardBack(IDS.p2, { x: 24, y: 220, w: 760, h: 240 });
writeVisual(IDS.p2, table({ x: 24, y: 220, w: 760, h: 240 }, 'Vendedores', [
  pcol('Vendedor', 'Vendedor'), pmeas('Vendas', 'Faturamento'), pmeas('Vendas', 'Pedidos'),
  pmeas('Vendas', 'Ticket Médio'), pmeas('Vendas', 'Margem %'), pmeas('Vendas', 'Variação %')
], 'Faturamento', variacao));
cardBack(IDS.p2, { x: 24, y: 476, w: 760, h: 224 });
writeVisual(IDS.p2, table({ x: 24, y: 476, w: 760, h: 224 }, 'Produtos mais vendidos', [
  pcol('Produto', 'Produto'), pcol('Produto', 'Categoria'), pmeas('Vendas', 'Faturamento'),
  pmeas('Vendas', 'Itens Vendidos'), pmeas('Vendas', 'Margem %'), pmeas('Vendas', 'Variação %')
], 'Faturamento', variacao));
cardBack(IDS.p2, { x: 800, y: 220, w: 456, h: 480 });
writeVisual(IDS.p2, barChart({ x: 800, y: 220, w: 456, h: 480 }, 'Faturamento por cidade', 'Cliente', 'Cidade', 'Faturamento'));

fs.writeFileSync(path.join(PAGES, 'pages.json'), JSON.stringify({ $schema: S_PAGES, pageOrder: [IDS.p1, IDS.p2], activePageName: IDS.p1 }, null, 2), 'utf8');
console.log(JSON.stringify({ ...IDS, temaInicial: TEMA_INICIAL }));
