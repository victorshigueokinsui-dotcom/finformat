/*
 * FinFormat – motor dos ciclos de formatação
 * Sem macros: usa Office.js, então cada clique/atalho vira UM passo de Ctrl+Z.
 *
 * As cores, formatos e atalhos agora são configurados no painel
 * "Configurar" dentro do Excel. Os valores abaixo são só o padrão de fábrica.
 */

var FINFORMAT_DEFAULTS = {
  fontColors: ["#000000", "#0000FF", "#008000", "#FF0000"],
  fillColors: [null, "#FFF2CC", "#F2F2F2"],
  numberFormats: [
    "#,##0;(#,##0);-",
    "#,##0.0;(#,##0.0);-",
    "0.0%;(0.0%);-",
    '0.0"x";(0.0"x");-'
  ],
  shortcuts: {
    fontCycle: "Ctrl+Shift+C",
    fillCycle: "Ctrl+Shift+V",
    numberCycle: "Ctrl+Shift+N"
  }
};

var FINFORMAT_STORAGE_KEY = "finformat.config.v1";

function finformatClone(obj) {
  return JSON.parse(JSON.stringify(obj));
}

// Garante que uma configuração lida do armazenamento tem tudo o que precisa.
function finformatSanitize(cfg) {
  var d = FINFORMAT_DEFAULTS;
  var out = finformatClone(d);
  if (!cfg || typeof cfg !== "object") return out;
  var isHex = function (c) { return typeof c === "string" && /^#[0-9A-Fa-f]{6}$/.test(c); };

  if (Array.isArray(cfg.fontColors)) {
    var f = cfg.fontColors.filter(isHex);
    if (f.length) out.fontColors = f;
  }
  if (Array.isArray(cfg.fillColors)) {
    var fl = cfg.fillColors.filter(function (c) { return c === null || isHex(c); });
    if (fl.length) out.fillColors = fl;
  }
  if (Array.isArray(cfg.numberFormats)) {
    var n = cfg.numberFormats.filter(function (s) { return typeof s === "string" && s.trim() !== ""; });
    if (n.length) out.numberFormats = n;
  }
  if (cfg.shortcuts && typeof cfg.shortcuts === "object") {
    ["fontCycle", "fillCycle", "numberCycle"].forEach(function (k) {
      if (typeof cfg.shortcuts[k] === "string" && cfg.shortcuts[k]) out.shortcuts[k] = cfg.shortcuts[k];
    });
  }
  return out;
}

function finformatLoadConfig() {
  try {
    var raw = window.localStorage.getItem(FINFORMAT_STORAGE_KEY);
    if (raw) return finformatSanitize(JSON.parse(raw));
  } catch (e) { /* armazenamento indisponível: usa o padrão */ }
  return finformatClone(FINFORMAT_DEFAULTS);
}

function finformatSaveConfig(cfg) {
  var clean = finformatSanitize(cfg);
  window.FINFORMAT_CONFIG = clean;
  try { window.localStorage.setItem(FINFORMAT_STORAGE_KEY, JSON.stringify(clean)); } catch (e) { /* ignora */ }
  return clean;
}

window.FINFORMAT_CONFIG = finformatLoadConfig();

// ---------- utilitários ----------

function norm(value) {
  return value == null ? "" : String(value).replace(/\s/g, "").toUpperCase();
}

/*
 * O Excel às vezes guarda um formato de um jeito diferente do que foi aplicado
 * (ex.: "0,0.0%" vira "#,##0.0%"). Para o ciclo não "voltar ao início", depois de
 * aplicar um item lemos como o Excel o guardou e memorizamos a equivalência.
 */
var FINFORMAT_ALIAS_KEY = "finformat.aliases.v1";
var finformatAliases = (function () {
  try { return JSON.parse(window.localStorage.getItem(FINFORMAT_ALIAS_KEY)) || {}; } catch (e) { return {}; }
})();

function rememberAlias(cycleName, storedValue, listItem) {
  var key = norm(storedValue);
  if (!key || key === norm(listItem)) return;
  finformatAliases[cycleName] = finformatAliases[cycleName] || {};
  if (finformatAliases[cycleName][key] === listItem) return;
  finformatAliases[cycleName][key] = listItem;
  try { window.localStorage.setItem(FINFORMAT_ALIAS_KEY, JSON.stringify(finformatAliases)); } catch (e) { /* ignora */ }
}

// Posição do valor atual na lista (considerando as equivalências memorizadas).
function indexInList(cycleName, list, current) {
  var n = norm(current);
  var i = list.findIndex(function (item) { return norm(item) === n; });
  if (i >= 0) return i;
  var alias = finformatAliases[cycleName] && finformatAliases[cycleName][n];
  if (alias !== undefined) {
    i = list.findIndex(function (item) { return norm(item) === norm(alias); });
  }
  return i;
}

// Próximo item da lista; se o atual não estiver nela, volta para o primeiro.
function nextItem(list, current, cycleName) {
  var i = indexInList(cycleName || "", list, current);
  return list[(i + 1) % list.length];
}

/*
 * Executa um ciclo:
 *  1. lê o formato da célula ativa (referência)
 *  2. calcula o próximo item do ciclo
 *  3. aplica em todas as áreas selecionadas (inclui seleções com Ctrl+clique)
 *  4. lê como o Excel guardou o item e memoriza a equivalência
 * mergeUndoGroup garante que tudo vire um único Ctrl+Z.
 */
async function runCycle(event, cycle) {
  window.FINFORMAT_CONFIG = finformatLoadConfig();   // sempre a configuração mais recente
  try {
    await Excel.run({ mergeUndoGroup: true }, async function (context) {
      var selection = context.workbook.getSelectedRanges();
      selection.areas.load("items");
      var active = context.workbook.getActiveCell();
      cycle.load(active);
      await context.sync();

      var next = cycle.next(active);
      selection.areas.items.forEach(function (range) { cycle.apply(range, next); });
      await context.sync();

      if (cycle.name && cycle.read) {
        var after = context.workbook.getActiveCell();
        cycle.load(after);
        await context.sync();
        rememberAlias(cycle.name, cycle.read(after), next);
      }
    });
  } catch (error) {
    console.error("FinFormat:", error);
  } finally {
    if (event && event.completed) event.completed();
  }
}

// ---------- os 3 ciclos ----------

var fontCycleDef = {
  name: "font",
  load: function (cell) { cell.load("format/font/color"); },
  read: function (cell) { return cell.format.font.color; },
  next: function (cell) { return nextItem(window.FINFORMAT_CONFIG.fontColors, cell.format.font.color, "font"); },
  apply: function (range, color) { range.format.font.color = color; }
};

var fillCycleDef = {
  name: "fill",
  load: function (cell) { cell.load("format/fill/color"); },
  read: function (cell) { return cell.format.fill.color; },
  next: function (cell) {
    var list = window.FINFORMAT_CONFIG.fillColors;
    var current = cell.format.fill.color;
    // Excel devolve #FFFFFF para "sem preenchimento"; só tratamos assim se o
    // branco não for, ele próprio, uma cor escolhida no ciclo.
    var hasWhite = list.some(function (c) { return norm(c) === "#FFFFFF"; });
    if (!hasWhite && norm(current) === "#FFFFFF") current = null;
    return nextItem(list, current, "fill");
  },
  apply: function (range, color) {
    if (color == null) range.format.fill.clear();
    else range.format.fill.color = color;
  }
};

var numberCycleDef = {
  name: "number",
  load: function (cell) { cell.load("numberFormat"); },
  read: function (cell) { return cell.numberFormat[0][0]; },
  next: function (cell) { return nextItem(window.FINFORMAT_CONFIG.numberFormats, cell.numberFormat[0][0], "number"); },
  apply: function (range, format) { range.numberFormat = format; } // valor único vale para todas as células
};

function fontCycle(event)   { return runCycle(event, fontCycleDef); }
function fillCycle(event)   { return runCycle(event, fillCycleDef); }
function numberCycle(event) { return runCycle(event, numberCycleDef); }

function openSettings(event) {
  Office.addin.showAsTaskpane()
    .catch(function (e) { console.error("FinFormat:", e); })
    .then(function () { if (event && event.completed) event.completed(); });
}

// Registro dos botões e atalhos
Office.onReady(function () {
  if (Office.actions && Office.actions.associate) {
    Office.actions.associate("fontCycle", fontCycle);
    Office.actions.associate("fillCycle", fillCycle);
    Office.actions.associate("numberCycle", numberCycle);
    Office.actions.associate("openSettings", openSettings);
  }
});

// Compatibilidade com versões mais antigas do Excel
window.fontCycle = fontCycle;
window.fillCycle = fillCycle;
window.numberCycle = numberCycle;
window.openSettings = openSettings;
