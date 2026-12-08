/*
 * FinFormat – painel de configurações (abre dentro do Excel)
 * Edita uma cópia da configuração; só grava ao clicar em Salvar.
 */
(function () {
  "use strict";

  var ACTIONS = {
    font:   { id: "fontCycle",   key: "fontColors",    title: "Cor da fonte" },
    fill:   { id: "fillCycle",   key: "fillColors",    title: "Preenchimento" },
    number: { id: "numberCycle", key: "numberFormats", title: "Números" }
  };

  var PRESETS = [
    { label: "Inteiro: 1,235 / (1,235) / -",        code: "#,##0;(#,##0);-" },
    { label: "1 casa: 1,234.5 / (1,234.5) / -",     code: "#,##0.0;(#,##0.0);-" },
    { label: "2 casas: 1,234.50 / (1,234.50) / -",  code: "#,##0.00;(#,##0.00);-" },
    { label: "Percentual 1 casa: 12.3%",            code: "0.0%;(0.0%);-" },
    { label: "Percentual inteiro: 12%",             code: "0%;(0%);-" },
    { label: "Múltiplo: 8.5x",                      code: '0.0"x";(0.0"x");-' },
    { label: "Milhares: 1.2k",                      code: '#,##0.0,"k";(#,##0.0,"k");-' },
    { label: "Milhões: 1.2m",                       code: '#,##0.0,,"m";(#,##0.0,,"m");-' },
    { label: "bps: 125 bps",                        code: '#,##0" bps";(#,##0" bps");-' },
    { label: "Data: Jan-26",                        code: "mmm-yy" },
    { label: "Ano: FY26",                           code: '"FY"yy' }
  ];

  var draft = null;          // cópia em edição
  var saved = null;          // o que está gravado
  var recording = null;      // tab cujo atalho está sendo gravado
  var shortcutApi = false;   // Excel suporta trocar atalhos?
  var panels = {};

  // ---------- utilidades ----------

  function $(sel, root) { return (root || document).querySelector(sel); }
  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text != null) e.textContent = text;
    return e;
  }
  function clone(o) { return JSON.parse(JSON.stringify(o)); }
  function isHex(c) { return typeof c === "string" && /^#[0-9A-Fa-f]{6}$/.test(c); }
  function same(a, b) { return JSON.stringify(a) === JSON.stringify(b); }

  function setStatus(msg, kind) {
    var s = $("#status");
    s.textContent = msg || "";
    s.className = "status" + (kind ? " " + kind : "");
  }
  function markDirty() {
    if (!same(draft, saved)) setStatus("Alterações não salvas", "dirty");
    else setStatus("");
    $("#backupText").value = JSON.stringify(draft, null, 1);
  }

  // ---------- prévia aproximada de formato numérico ----------

  function splitSections(code) {
    var out = [], cur = "", q = false;
    for (var i = 0; i < code.length; i++) {
      var ch = code[i];
      if (ch === '"') q = !q;
      if (ch === ";" && !q) { out.push(cur); cur = ""; continue; }
      cur += ch;
    }
    out.push(cur);
    return out;
  }

  function renderSection(sec, value) {
    // remove cores [Red] e condições, trata _x (espaço) e \x (literal)
    sec = sec.replace(/\[[^\]]*\]/g, "");
    var lit = function (s) {
      return s.replace(/"([^"]*)"/g, "$1").replace(/_./g, " ").replace(/\\(.)/g, "$1").replace(/\*./g, "");
    };
    var unquoted = sec.replace(/"[^"]*"/g, "");
    if (/general/i.test(unquoted)) return String(Math.round(value * 1e6) / 1e6);
    if (/[dmyhs]/i.test(unquoted)) return null;              // datas/horas: sem prévia
    var m = sec.match(/[#0?][#0?,]*(\.[#0?]+)?,*/);
    if (!m) return lit(sec);                                  // ex.: "-"
    var core = m[0];
    var before = sec.slice(0, m.index), after = sec.slice(m.index + core.length);
    var pct = (unquoted.match(/%/g) || []).length;
    var decimals = m[1] ? m[1].length - 1 : 0;
    var trailing = (core.match(/,+$/) || [""])[0].length;     // , no fim = ÷1000
    var thousands = /,/.test(core.replace(/,+$/, "").split(".")[0]);
    var v = value * Math.pow(100, pct) / Math.pow(1000, trailing);
    var s = v.toFixed(decimals);
    if (thousands) {
      var parts = s.split(".");
      parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ",");
      s = parts.join(".");
    }
    return lit(before) + s + lit(after);
  }

  function previewFormat(code, value) {
    var secs = splitSections(code);
    var sec, v = Math.abs(value);
    if (value < 0 && secs.length > 1) { sec = secs[1]; }
    else if (value === 0 && secs.length > 2) { sec = secs[2]; }
    else { sec = secs[0]; }
    var r = renderSection(sec, v);
    if (r == null) return null;
    if (value < 0 && secs.length === 1) r = "-" + r;
    return r;
  }

  // ---------- atalhos ----------

  var CODE_MAP = { Minus: "-", NumpadSubtract: "-" };
  function comboFromEvent(e) {
    var key = null;
    if (/^Key[A-Z]$/.test(e.code)) key = e.code.slice(3);
    else if (/^Digit[0-9]$/.test(e.code)) key = e.code.slice(5);
    else if (CODE_MAP[e.code]) key = CODE_MAP[e.code];
    if (!key) return { pending: true };
    var mods = [];
    if (e.ctrlKey) mods.push("Ctrl");
    if (e.altKey) mods.push("Alt");
    if (e.shiftKey) mods.push("Shift");
    return { combo: mods.concat(key).join("+"), mods: mods, key: key };
  }

  function validateCombo(c) {
    if (c.mods.indexOf("Ctrl") < 0 && c.mods.indexOf("Alt") < 0)
      return "Use Ctrl ou Alt na combinação (Shift sozinho não vale).";
    return null;
  }

  function softWarnings(combo) {
    var w = [];
    if (/^Ctrl\+Alt\+[^+]+$/.test(combo))
      w.push("No teclado ABNT2, Ctrl+Alt funciona como AltGr e pode digitar símbolos (¹ ² ³ / ? °).");
    return w;
  }

  function duplicateOf(tab, combo) {
    for (var t in ACTIONS) {
      if (t !== tab && draft.shortcuts[ACTIONS[t].id] === combo) return ACTIONS[t].title;
    }
    return null;
  }

  function showShortcutWarnings(tab) {
    var p = panels[tab], combo = draft.shortcuts[ACTIONS[tab].id], box = $(".warn", p);
    var msgs = softWarnings(combo);
    var dup = duplicateOf(tab, combo);
    box.classList.remove("error");
    if (dup) { box.textContent = "Esse atalho já está em uso no ciclo " + dup + "."; box.classList.add("error"); box.hidden = false; return; }
    var render = function (extra) {
      var all = msgs.concat(extra || []);
      box.hidden = all.length === 0;
      box.textContent = all.join(" ");
    };
    render();
    if (shortcutApi && Office.actions.areShortcutsInUse && combo !== saved.shortcuts[ACTIONS[tab].id]) {
      Office.actions.areShortcutsInUse([combo]).then(function (res) {
        if (draft.shortcuts[ACTIONS[tab].id] !== combo) return;
        if (res && res[0] && res[0].inUse)
          render(["Já usado pelo Excel ou por outro suplemento: na primeira vez, o Excel vai perguntar qual ação usar."]);
      }).catch(function () {});
    }
  }

  function startRecording(tab) {
    stopRecording();
    recording = tab;
    var b = $(".keys", panels[tab]);
    b.classList.add("recording");
    b.textContent = "Pressione as teclas…";
  }
  function stopRecording() {
    if (!recording) return;
    var b = $(".keys", panels[recording]);
    b.classList.remove("recording");
    b.textContent = draft.shortcuts[ACTIONS[recording].id];
    recording = null;
  }

  document.addEventListener("keydown", function (e) {
    if (!recording) return;
    e.preventDefault(); e.stopPropagation();
    if (e.key === "Escape") { stopRecording(); return; }
    var c = comboFromEvent(e);
    if (c.pending) return;                    // ainda só modificadores
    var tab = recording, box = $(".warn", panels[tab]);
    var err = validateCombo(c);
    if (err) { box.textContent = err; box.classList.add("error"); box.hidden = false; return; }
    draft.shortcuts[ACTIONS[tab].id] = c.combo;
    stopRecording();
    showShortcutWarnings(tab);
    markDirty();
  }, true);

  // ---------- montagem das listas ----------

  function moveItem(list, i, d) {
    var j = i + d;
    if (j < 0 || j >= list.length) return;
    var t = list[i]; list[i] = list[j]; list[j] = t;
  }

  function toolButtons(tab, list, i) {
    var tools = el("div", "tools");
    var up = el("button", "icon", "↑"); up.type = "button"; up.title = "Subir"; up.disabled = i === 0;
    var down = el("button", "icon", "↓"); down.type = "button"; down.title = "Descer"; down.disabled = i === list.length - 1;
    var apply = el("button", "icon", "▶"); apply.type = "button"; apply.title = "Aplicar este item à seleção (para testar)";
    var del = el("button", "icon", "✕"); del.type = "button"; del.title = "Remover"; del.disabled = list.length <= 1;
    up.onclick = function () { moveItem(list, i, -1); renderList(tab); markDirty(); };
    down.onclick = function () { moveItem(list, i, 1); renderList(tab); markDirty(); };
    del.onclick = function () { list.splice(i, 1); renderList(tab); markDirty(); };
    apply.onclick = function () { applyOne(tab, list[i]); };
    tools.append(up, down, apply, del);
    return tools;
  }

  function colorRow(tab, list, i) {
    var li = el("li", "item");
    var main = el("div", "main");
    var value = list[i];
    if (value === null) {
      main.append(el("span", "nofill"), el("span", "label", "Sem preenchimento"));
    } else {
      var pick = el("input", "swatch"); pick.type = "color"; pick.value = value.toLowerCase();
      pick.title = "Escolher cor";
      var hex = el("input", "text"); hex.value = value.toUpperCase(); hex.maxLength = 7;
      hex.setAttribute("aria-label", "Código da cor");
      pick.oninput = function () { list[i] = pick.value.toUpperCase(); hex.value = list[i]; hex.classList.remove("invalid"); markDirty(); };
      hex.oninput = function () {
        var v = hex.value.trim(); if (v && v[0] !== "#") v = "#" + v;
        if (isHex(v)) { list[i] = v.toUpperCase(); pick.value = v.toLowerCase(); hex.classList.remove("invalid"); markDirty(); }
        else hex.classList.add("invalid");
      };
      main.append(pick, hex);
    }
    li.append(el("span", "idx", String(i + 1)), main, toolButtons(tab, list, i));
    return li;
  }

  function numberRow(tab, list, i) {
    var li = el("li", "item");
    var main = el("div", "main");
    var code = el("input", "text"); code.value = list[i]; code.spellcheck = false;
    code.setAttribute("aria-label", "Código do formato");
    var prev = el("div", "preview");
    function updatePreview() {
      prev.textContent = "";
      var samples = [1234.5, -1234.5, 0, 0.1234];
      var any = false;
      samples.forEach(function (n) {
        var r = previewFormat(list[i], n);
        if (r == null) return;
        any = true;
        var s = el("span"); s.append(el("b", null, r));
        prev.append(s);
      });
      if (!any) prev.textContent = "Sem prévia para este formato — use ▶ para testar.";
    }
    code.oninput = function () {
      if (code.value.trim()) { list[i] = code.value; code.classList.remove("invalid"); updatePreview(); markDirty(); }
      else code.classList.add("invalid");
    };
    main.append(code);
    li.append(el("span", "idx", String(i + 1)), main, toolButtons(tab, list, i), prev);
    updatePreview();
    return li;
  }

  function renderAddButtons(tab) {
    var p = panels[tab], box = $(".add", p), list = draft[ACTIONS[tab].key];
    box.textContent = "";
    if (tab === "number") {
      var sel = el("select", "btn");
      sel.append(new Option("+ Adicionar formato…", ""));
      PRESETS.forEach(function (pr) { sel.append(new Option(pr.label, pr.code)); });
      sel.append(new Option("Personalizado (em branco)", "__custom__"));
      sel.onchange = function () {
        if (!sel.value) return;
        list.push(sel.value === "__custom__" ? "General" : sel.value);
        renderList(tab); markDirty();
        var inputs = p.querySelectorAll(".items .text");
        if (inputs.length) inputs[inputs.length - 1].focus();
      };
      box.append(sel);
    } else {
      var add = el("button", "btn", "+ Adicionar cor"); add.type = "button";
      add.onclick = function () { list.push("#808080"); renderList(tab); markDirty(); };
      box.append(add);
      if (tab === "fill" && list.indexOf(null) < 0) {
        var none = el("button", "btn", "+ Sem preenchimento"); none.type = "button";
        none.onclick = function () { list.push(null); renderList(tab); markDirty(); };
        box.append(none);
      }
    }
  }

  function renderList(tab) {
    var p = panels[tab], ol = $(".items", p), list = draft[ACTIONS[tab].key];
    ol.textContent = "";
    list.forEach(function (_, i) { ol.append(tab === "number" ? numberRow(tab, list, i) : colorRow(tab, list, i)); });
    $(".count", p).textContent = list.length + (list.length === 1 ? " item" : " itens");
    renderAddButtons(tab);
  }

  function renderShortcut(tab) {
    var p = panels[tab], b = $(".keys", p);
    b.textContent = draft.shortcuts[ACTIONS[tab].id];
    b.disabled = !shortcutApi;
    if (!shortcutApi) {
      $(".shortcut-help", p).textContent = "Este Excel não permite trocar atalhos pelo suplemento (precisa do Microsoft 365 atualizado).";
    }
    $(".warn", p).hidden = true;
  }

  function renderAll() {
    Object.keys(ACTIONS).forEach(function (t) { renderShortcut(t); renderList(t); });
    markDirty();
  }

  function buildPanels() {
    var tpl = $("#tplPanel"), host = $("#panels");
    var hints = {
      font: "O ciclo segue esta ordem. Se a cor da célula ativa não estiver na lista, começa pelo primeiro item.",
      fill: "O ciclo segue esta ordem. Se o preenchimento da célula ativa não estiver na lista, começa pelo primeiro item.",
      number: "Códigos em notação americana (vírgula = milhar, ponto = decimal). Partes: positivo;negativo;zero. A prévia mostra, nesta ordem, 1234.5 · −1234.5 · 0 · 0.1234 (aproximada)."
    };
    Object.keys(ACTIONS).forEach(function (t, idx) {
      var node = tpl.content.firstElementChild.cloneNode(true);
      node.hidden = idx !== 0;
      node.dataset.tab = t;
      $(".list-hint", node).textContent = hints[t];
      $(".keys", node).onclick = function () { if (shortcutApi) startRecording(t); };
      host.append(node);
      panels[t] = node;
    });
    document.querySelectorAll(".tabs button").forEach(function (b) {
      b.onclick = function () {
        stopRecording();
        document.querySelectorAll(".tabs button").forEach(function (x) { x.setAttribute("aria-selected", x === b ? "true" : "false"); });
        Object.keys(panels).forEach(function (t) { panels[t].hidden = t !== b.dataset.tab; });
      };
    });
  }

  // ---------- ações ----------

  function applyOne(tab, value) {
    var def = { font: fontCycleDef, fill: fillCycleDef, number: numberCycleDef }[tab];
    var oneShot = { name: def.name, load: def.load, read: def.read, next: function () { return value; }, apply: def.apply };
    runCycle(null, oneShot).then(function () { setStatus("Aplicado à seleção (Ctrl+Z desfaz).", "ok"); });
  }

  function validateDraft() {
    for (var t in ACTIONS) {
      var list = draft[ACTIONS[t].key];
      if (!list.length) return "O ciclo " + ACTIONS[t].title + " precisa de pelo menos um item.";
      if (t !== "number" && list.some(function (c) { return c !== null && !isHex(c); })) return "Há uma cor inválida em " + ACTIONS[t].title + ".";
      if (t === "number" && list.some(function (s) { return !s.trim(); })) return "Há um formato vazio em Números.";
      if (duplicateOf(t, draft.shortcuts[ACTIONS[t].id])) return "Dois ciclos estão com o mesmo atalho.";
    }
    return null;
  }

  function save() {
    stopRecording();
    var err = validateDraft();
    if (err) { setStatus(err, "error"); return; }
    var shortcutsChanged = !same(draft.shortcuts, saved.shortcuts);
    saved = finformatSaveConfig(draft);
    draft = clone(saved);
    if (!shortcutsChanged || !shortcutApi) { renderAll(); setStatus("Salvo.", "ok"); return; }
    Office.actions.replaceShortcuts(clone(saved.shortcuts))
      .then(function () { renderAll(); setStatus("Salvo. Novos atalhos já valem.", "ok"); })
      .catch(function (e) {
        renderAll();
        setStatus("Cores e formatos salvos, mas o Excel recusou o atalho (" + (e && e.message ? e.message : e) + ").", "error");
      });
  }

  function resetDefaults() {
    stopRecording();
    draft = clone(FINFORMAT_DEFAULTS);
    renderAll();
    setStatus("Padrão carregado. Clique em Salvar para confirmar.", "dirty");
  }

  function doImport() {
    try {
      var parsed = JSON.parse($("#backupText").value);
      draft = finformatSanitize(parsed);
      renderAll();
      setStatus("Importado. Clique em Salvar para confirmar.", "dirty");
    } catch (e) {
      setStatus("Texto de backup inválido.", "error");
    }
  }

  function doCopy() {
    var t = $("#backupText");
    t.select();
    var ok = false;
    try { ok = document.execCommand("copy"); } catch (e) { ok = false; }
    setStatus(ok ? "Copiado." : "Selecione o texto e use Ctrl+C.", ok ? "ok" : "");
  }

  // Mostra o que o Excel tem registrado e reaplica os atalhos salvos quando faltam.
  function showDiagnostics() {
    var out = $("#diagText");
    var lines = ["KeyboardShortcuts 1.1: " + (shortcutApi ? "sim" : "não")];
    if (!shortcutApi || !Office.actions.getShortcuts) { out.textContent = lines.join("\n"); return Promise.resolve(); }
    return Office.actions.getShortcuts().then(function (cur) {
      Object.keys(ACTIONS).forEach(function (t) {
        var id = ACTIONS[t].id, v = cur ? cur[id] : undefined;
        lines.push(ACTIONS[t].title + ": " + (v === null ? "nenhum (Excel/outro escolhido)" : (v || "nenhum")) +
                   "   salvo: " + saved.shortcuts[id]);
      });
      out.textContent = lines.join("\n");
      return cur;
    }).catch(function (e) {
      lines.push("Erro ao ler atalhos: " + (e && e.message ? e.message : e));
      out.textContent = lines.join("\n");
    });
  }

  function reapplyShortcuts(silent) {
    if (!shortcutApi) { if (!silent) setStatus("Este Excel não permite registrar atalhos pelo suplemento.", "error"); return Promise.resolve(); }
    return Office.actions.replaceShortcuts(clone(saved.shortcuts))
      .then(function () { if (!silent) setStatus("Atalhos registrados.", "ok"); return showDiagnostics(); })
      .catch(function (e) {
        if (!silent) setStatus("O Excel recusou os atalhos: " + (e && e.message ? e.message : e), "error");
        return showDiagnostics();
      });
  }

  // Se o Office perdeu os atalhos (cache limpo, Office "zerado"), registra de novo os salvos.
  function syncShortcutsFromSaved() {
    if (!shortcutApi || !Office.actions.getShortcuts) return;
    Office.actions.getShortcuts().then(function (current) {
      var need = Object.keys(saved.shortcuts).some(function (k) {
        var v = current ? current[k] : undefined;
        return v !== null && v !== saved.shortcuts[k];   // null = usuário escolheu outra ação: respeita
      });
      if (need) return reapplyShortcuts(true);
      return showDiagnostics();
    }).catch(function () { showDiagnostics(); });
  }

  function applyOfficeTheme() {
    try {
      var th = Office.context.officeTheme;
      if (th && th.bodyBackgroundColor) {
        var c = th.bodyBackgroundColor.replace("#", "");
        var lum = (parseInt(c.substr(0, 2), 16) * 299 + parseInt(c.substr(2, 2), 16) * 587 + parseInt(c.substr(4, 2), 16) * 114) / 1000;
        document.documentElement.setAttribute("data-theme", lum < 128 ? "dark" : "light");
      }
    } catch (e) { /* mantém o tema do sistema */ }
  }

  Office.onReady(function () {
    shortcutApi = !!(Office.context.requirements && Office.context.requirements.isSetSupported("KeyboardShortcuts", "1.1")
      && Office.actions && Office.actions.replaceShortcuts);
    saved = clone(window.FINFORMAT_CONFIG);
    draft = clone(saved);
    applyOfficeTheme();
    buildPanels();
    renderAll();
    $("#btnSave").onclick = save;
    $("#btnReset").onclick = resetDefaults;
    $("#btnImport").onclick = doImport;
    $("#btnCopy").onclick = doCopy;
    $("#btnDiag").onclick = function () { showDiagnostics(); };
    $("#btnReapply").onclick = function () { reapplyShortcuts(false); };
    syncShortcutsFromSaved();
  });
})();
