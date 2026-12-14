/* Prevod DE→SR – gemeinsame Logik für Ribbon-Befehl und Aufgabenbereich. */
/* global Office */
var PrevodCore = (function () {
  "use strict";

  var SETTINGS_KEY = "prevodSettings";

  var DEFAULTS = {
    provider: "claude", // "claude" | "translator" | "aoai"
    claudeKey: "",
    claudeModel: "claude-haiku-5-5",
    translatorEndpoint: "https://api.cognitive.microsofttranslator.com",
    translatorKey: "",
    translatorRegion: "westeurope",
    aoaiEndpoint: "",
    aoaiDeployment: "",
    aoaiKey: "",
    color: "#0070C0"
  };

  // Ab hier beginnt nicht mehr der eigene Entwurf (zitierte Mail, Signatur).
  var CUT_SELECTOR = [
    "#divRplyFwdMsg",
    "#appendonsend",
    "[id^='mail-editor-reference-message-container']",
    "[id*='signature' i]",
    "[class*='signature' i]",
    "blockquote",
    ".gmail_quote",
    "hr"
  ].join(",");

  var BLOCK_TAGS = /^(P|DIV|LI|TR|H[1-6]|UL|OL|TABLE|BLOCKQUOTE|PRE)$/;
  var SKIP_TAGS = /^(STYLE|SCRIPT|HEAD|TITLE|META|LINK)$/;

  // ---------- Einstellungen ----------

  function loadSettings() {
    var stored = Office.context.roamingSettings.get(SETTINGS_KEY) || {};
    var merged = {};
    Object.keys(DEFAULTS).forEach(function (k) {
      merged[k] = stored[k] !== undefined && stored[k] !== null ? stored[k] : DEFAULTS[k];
    });
    return merged;
  }

  function saveSettings(settings) {
    return new Promise(function (resolve, reject) {
      Office.context.roamingSettings.set(SETTINGS_KEY, settings);
      Office.context.roamingSettings.saveAsync(function (res) {
        if (res.status === Office.AsyncResultStatus.Succeeded) resolve();
        else reject(new Error(res.error.message));
      });
    });
  }

  function validateSettings(s) {
    if (s.provider === "claude") {
      if (!s.claudeKey || !s.claudeModel) {
        throw new Error("Claude ist nicht eingerichtet: API-Schlüssel und Modell fehlen (Einstellungen öffnen).");
      }
    } else if (s.provider === "aoai") {
      if (!s.aoaiEndpoint || !s.aoaiDeployment || !s.aoaiKey) {
        throw new Error("Azure OpenAI ist nicht vollständig eingerichtet (Einstellungen öffnen).");
      }
    } else if (!s.translatorKey || !s.translatorRegion) {
      throw new Error("Azure Translator ist nicht eingerichtet (Einstellungen öffnen).");
    }
    if (!/^#[0-9a-fA-F]{6}$/.test(s.color)) {
      throw new Error("Farbe muss ein Hex-Wert wie #0070C0 sein.");
    }
  }

  // ---------- HTML-Helfer ----------

  function escapeHtml(text) {
    return text
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function htmlToText(root) {
    var out = "";
    (function walk(node) {
      for (var i = 0; i < node.childNodes.length; i++) {
        var c = node.childNodes[i];
        if (c.nodeType === 3) {
          out += c.nodeValue.replace(/\s+/g, " ");
        } else if (c.nodeType === 1) {
          if (c.tagName === "BR") { out += "\n"; continue; }
          if (SKIP_TAGS.test(c.tagName)) continue;
          var block = BLOCK_TAGS.test(c.tagName);
          if (block && out && !/\n$/.test(out)) out += "\n";
          walk(c);
          if (block && !/\n$/.test(out)) out += "\n";
        }
      }
    })(root);
    return out
      .replace(/ /g, " ")
      .replace(/[ \t]+\n/g, "\n")
      .replace(/\n[ \t]+/g, "\n")
      .replace(/\n{3,}/g, "\n\n")
      .trim();
  }

  function removeFromNodeOnwards(node, root) {
    var current = node;
    var first = true;
    while (current && current !== root) {
      var parent = current.parentNode;
      while (current.nextSibling) parent.removeChild(current.nextSibling);
      if (first) { parent.removeChild(current); first = false; }
      current = parent;
    }
  }

  /** Eigener Entwurfstext: ohne frühere Übersetzungen, Signatur und zitierte Mail. */
  function extractOwnText(html) {
    var doc = new DOMParser().parseFromString(html, "text/html");
    var old = doc.querySelectorAll("[lang='sr-Latn']");
    for (var i = 0; i < old.length; i++) {
      if (old[i].parentNode) old[i].parentNode.removeChild(old[i]);
    }
    var cut = doc.body.querySelector(CUT_SELECTOR);
    if (cut) removeFromNodeOnwards(cut, doc.body);
    return htmlToText(doc.body);
  }

  /** Übersetzung als blaue, kursive Absätze. */
  function buildTranslationHtml(text, color) {
    var style = "color:" + color + ";font-style:italic;";
    var lines = text.replace(/\r\n?/g, "\n").split("\n");
    var html = lines.map(function (line) {
      var inner = line.trim() ? escapeHtml(line) : "&nbsp;";
      return '<p lang="sr-Latn" style="margin:0;' + style + '">' +
        '<span lang="sr-Latn" style="' + style + '"><i>' + inner + "</i></span></p>";
    }).join("");
    return '<div lang="sr-Latn">' + html + "</div>";
  }

  function textToHtml(text) {
    return text.replace(/\r\n?/g, "\n").split("\n").map(function (line) {
      return '<p style="margin:0">' + (line.trim() ? escapeHtml(line) : "&nbsp;") + "</p>";
    }).join("");
  }

  // ---------- Übersetzungsdienste ----------

  async function readError(response) {
    var detail = "";
    try {
      var body = await response.json();
      detail = (body.error && (body.error.message || body.error.code)) || "";
    } catch (e) { /* kein JSON */ }
    return "HTTP " + response.status + (detail ? " – " + detail : "");
  }

  var SYSTEM_PROMPT =
    "Du bist ein professioneller Übersetzer. Übersetze den deutschen Text des Nutzers " +
    "ins Serbische: lateinische Schrift (latinica), ekavische Standardsprache, gleicher " +
    "Ton und gleiche Anrede (Sie → Vi, du → ti) wie im Original. Behalte Zeilenumbrüche, " +
    "Namen, Zahlen, Maße, Normbezeichnungen und Produktnamen unverändert bei. " +
    "Gib ausschließlich die Übersetzung aus, ohne Anführungszeichen oder Kommentar.";

  async function translateWithClaude(text, s) {
    var response = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-api-key": s.claudeKey,
        "anthropic-version": "2023-06-01",
        "anthropic-dangerous-direct-browser-access": "true"
      },
      body: JSON.stringify({
        model: s.claudeModel,
        max_tokens: 8192,
        system: SYSTEM_PROMPT,
        messages: [{ role: "user", content: text }]
      })
    });
    if (!response.ok) throw new Error("Claude: " + (await readError(response)));
    var data = await response.json();
    var parts = (data && data.content) || [];
    var out = parts.filter(function (p) { return p.type === "text"; })
      .map(function (p) { return p.text; }).join("").trim();
    if (!out) throw new Error("Claude: leere Antwort.");
    if (data.stop_reason === "max_tokens") {
      throw new Error("Claude: Text zu lang für eine Antwort. Bitte einen kürzeren Abschnitt markieren.");
    }
    return out;
  }

  async function translateWithTranslator(text, s) {
    var url = s.translatorEndpoint.replace(/\/+$/, "") +
      "/translate?api-version=3.0&from=de&to=sr-Latn&textType=plain";
    var response = await fetch(url, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "Ocp-Apim-Subscription-Key": s.translatorKey,
        "Ocp-Apim-Subscription-Region": s.translatorRegion
      },
      body: JSON.stringify([{ Text: text }])
    });
    if (!response.ok) throw new Error("Azure Translator: " + (await readError(response)));
    var data = await response.json();
    var result = data && data[0] && data[0].translations && data[0].translations[0];
    if (!result || !result.text) throw new Error("Azure Translator: leere Antwort.");
    return result.text;
  }

  async function translateWithAoai(text, s) {
    var url = s.aoaiEndpoint.replace(/\/+$/, "") + "/openai/v1/chat/completions";
    var response = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json", "api-key": s.aoaiKey },
      body: JSON.stringify({
        model: s.aoaiDeployment,
        messages: [
          {
            role: "system",
            content: SYSTEM_PROMPT
          },
          { role: "user", content: text }
        ]
      })
    });
    if (!response.ok) throw new Error("Azure OpenAI: " + (await readError(response)));
    var data = await response.json();
    var content = data && data.choices && data.choices[0] && data.choices[0].message &&
      data.choices[0].message.content;
    if (!content) throw new Error("Azure OpenAI: leere Antwort.");
    return content.trim();
  }

  function translate(text, settings) {
    if (text.length > 40000) {
      throw new Error("Text ist zu lang (über 40.000 Zeichen). Bitte einen Abschnitt markieren.");
    }
    if (settings.provider === "claude") return translateWithClaude(text, settings);
    return settings.provider === "aoai"
      ? translateWithAoai(text, settings)
      : translateWithTranslator(text, settings);
  }

  // ---------- Outlook-Zugriffe ----------

  function officeCall(fn) {
    return new Promise(function (resolve, reject) {
      fn(function (res) {
        if (res.status === Office.AsyncResultStatus.Succeeded) resolve(res.value);
        else reject(new Error(res.error.message));
      });
    });
  }

  function getBodyType() {
    return officeCall(function (cb) { Office.context.mailbox.item.body.getTypeAsync(cb); });
  }

  function getSelected(coercion) {
    return officeCall(function (cb) {
      Office.context.mailbox.item.body.getSelectedDataAsync(coercion, cb);
    }).then(function (value) { return (value && value.data) || ""; });
  }

  function getBody(coercion) {
    return officeCall(function (cb) { Office.context.mailbox.item.body.getAsync(coercion, cb); });
  }

  function insertAtSelection(data, coercion) {
    return officeCall(function (cb) {
      Office.context.mailbox.item.body.setSelectedDataAsync(data, { coercionType: coercion }, cb);
    });
  }

  /**
   * Markierung vorhanden → Markierung übersetzen, Übersetzung direkt darunter.
   * Keine Markierung → eigenen Entwurf übersetzen, Übersetzung an der Cursorposition.
   */
  async function run() {
    var settings = loadSettings();
    validateSettings(settings);

    var isHtml = (await getBodyType()) === Office.CoercionType.Html;
    var selectedText = (await getSelected(Office.CoercionType.Text)).trim();

    if (selectedText) {
      var translated = await translate(selectedText, settings);
      if (!isHtml) {
        await insertAtSelection(selectedText + "\n" + translated + "\n", Office.CoercionType.Text);
        return { mode: "selection", formatted: false };
      }
      var selectedHtml = "";
      try { selectedHtml = await getSelected(Office.CoercionType.Html); } catch (e) { selectedHtml = ""; }
      var original = selectedHtml.trim() ? selectedHtml : textToHtml(selectedText);
      await insertAtSelection(
        original + buildTranslationHtml(translated, settings.color),
        Office.CoercionType.Html
      );
      return { mode: "selection", formatted: true };
    }

    var ownText = isHtml
      ? extractOwnText(await getBody(Office.CoercionType.Html))
      : (await getBody(Office.CoercionType.Text)).trim();
    if (!ownText) throw new Error("Kein deutscher Text im Entwurf gefunden.");

    var translatedDraft = await translate(ownText, settings);
    if (!isHtml) {
      await insertAtSelection("\n" + translatedDraft + "\n", Office.CoercionType.Text);
      return { mode: "draft", formatted: false };
    }
    await insertAtSelection(
      buildTranslationHtml(translatedDraft, settings.color),
      Office.CoercionType.Html
    );
    return { mode: "draft", formatted: true };
  }

  function describeResult(result) {
    var what = result.mode === "selection" ? "Markierung übersetzt" : "Entwurf übersetzt";
    return result.formatted
      ? what + "."
      : what + ". Nur-Text-Mail: blau/kursiv geht erst im HTML-Format.";
  }

  return {
    DEFAULTS: DEFAULTS,
    loadSettings: loadSettings,
    saveSettings: saveSettings,
    validateSettings: validateSettings,
    translate: translate,
    run: run,
    describeResult: describeResult,
    // für Tests
    extractOwnText: extractOwnText,
    buildTranslationHtml: buildTranslationHtml
  };
})();

if (typeof module !== "undefined" && module.exports) module.exports = PrevodCore;
