/* Aufgabenbereich: Einstellungen, Verbindungstest, Übersetzen per Klick. */
/* global Office, PrevodCore */
(function () {
  "use strict";

  var FIELDS = [
    "provider", "claudeModel", "claudeKey", "translatorKey", "translatorRegion", "translatorEndpoint",
    "aoaiEndpoint", "aoaiDeployment", "aoaiKey", "color"
  ];

  function el(id) { return document.getElementById(id); }

  function setStatus(kind, message) {
    var box = el("status");
    box.className = kind;
    box.textContent = message;
  }

  function readForm() {
    var settings = {};
    FIELDS.forEach(function (id) { settings[id] = el(id).value.trim(); });
    if (!settings.translatorEndpoint) settings.translatorEndpoint = PrevodCore.DEFAULTS.translatorEndpoint;
    return settings;
  }

  function fillForm(settings) {
    FIELDS.forEach(function (id) { el(id).value = settings[id]; });
    if (!el("claudeModel").value) el("claudeModel").value = PrevodCore.DEFAULTS.claudeModel;
    if (!el("provider").value) el("provider").value = PrevodCore.DEFAULTS.provider;
    toggleProvider();
  }

  function toggleProvider() {
    var provider = el("provider").value;
    el("claudeFields").classList.toggle("hidden", provider !== "claude");
    el("aoaiFields").classList.toggle("hidden", provider !== "aoai");
    el("translatorFields").classList.toggle("hidden", provider !== "translator");
  }

  async function withBusy(button, work) {
    button.disabled = true;
    try { await work(); }
    catch (error) { setStatus("err", error && error.message ? error.message : String(error)); }
    finally { button.disabled = false; }
  }

  async function save() {
    var settings = readForm();
    PrevodCore.validateSettings(settings);
    await PrevodCore.saveSettings(settings);
    return settings;
  }

  Office.onReady(function () {
    fillForm(PrevodCore.loadSettings());
    el("provider").addEventListener("change", toggleProvider);

    el("btnSave").addEventListener("click", function () {
      withBusy(el("btnSave"), async function () {
        await save();
        setStatus("ok", "Gespeichert.");
      });
    });

    el("btnTest").addEventListener("click", function () {
      withBusy(el("btnTest"), async function () {
        var settings = readForm();
        PrevodCore.validateSettings(settings);
        setStatus("info", "Teste …");
        var sample = "Guten Tag, anbei erhalten Sie die Pläne zur Prüfung.";
        var translated = await PrevodCore.translate(sample, settings);
        setStatus("ok", sample + "\n→ " + translated);
      });
    });

    el("btnTranslate").addEventListener("click", function () {
      withBusy(el("btnTranslate"), async function () {
        await save();
        setStatus("info", "Übersetze …");
        var result = await PrevodCore.run();
        setStatus("ok", PrevodCore.describeResult(result));
      });
    });
  });
})();
