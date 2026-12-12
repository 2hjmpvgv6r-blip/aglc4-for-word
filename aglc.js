/* AGLC4 for Word 1.0.0. Styles for assignments under the Australian Guide to Legal Citation (4th ed). */
(function () {
  "use strict";

  var VERSION = "1.0.0";
  var PROBE_STYLE = "AGLC Heading 1";
  // Word's own styles that "Add AGLC styles" brings into line with the assignment layout.
  var BUILT_IN = ["Normal", "Footnote Text", "Footnote Reference"];

  // builtIn = Word's own style; name = AGLC style. Rule references are to AGLC4.
  var STYLES = {
    title: { name: "AGLC Title" },                     // r 1.12.1
    author: { name: "AGLC Author" },                   // r 1.12.1
    heading1: { name: "AGLC Heading 1" },              // r 1.12.2: I, large and small capitals, centred
    heading2: { name: "AGLC Heading 2" },              // A, italic, centred
    heading3: { name: "AGLC Heading 3" },              // 1, italic, left
    heading4: { name: "AGLC Heading 4" },              // (a), italic, left
    heading5: { name: "AGLC Heading 5" },              // (i), italic, left
    body: { builtIn: "Normal" },
    quote: { name: "AGLC Long Quotation" },            // r 1.5.1
    bibTitle: { name: "AGLC Bibliography Title" },     // r 1.13
    bibSection: { name: "AGLC Bibliography Section" },
    bibEntry: { name: "AGLC Bibliography Entry" }
  };

  if (typeof Office === "undefined") {
    // Opened in a browser, or Office could not be reached.
    var note = document.getElementById("status");
    if (note) { note.textContent = "This panel only works inside Word."; note.className = "status error"; }
    return;
  }

  // ------------------------------------------------------------------ helpers
  function supports(set, version) {
    try { return Office.context.requirements.isSetSupported(set, version); } catch (e) { return false; }
  }

  function Friendly(message) { this.message = message; this.friendly = true; }

  function setStatus(text, isError) {
    var el = document.getElementById("status");
    if (!el) return;
    el.textContent = text || "";
    el.className = text ? (isError ? "status error" : "status ok") : "status";
  }

  function showPanel() {
    try { if (Office.addin && Office.addin.showAsTaskpane) Office.addin.showAsTaskpane(); } catch (e) { /* panel not available */ }
  }

  function report(error) {
    var message;
    if (error && error.friendly) message = error.message;
    else if (error && error.code === "ItemNotFound") message = "Word could not find what this button needs in the document.";
    else message = "Word could not do that here. " + ((error && error.message) || "");
    setStatus(message, true);
    // Ribbon buttons have no place to show a message, so open the panel.
    showPanel();
  }

  // Runs one batch against the document. Never rejects: failures go to the status line.
  function run(task, done) {
    setStatus("", false);
    return Word.run(task).then(function () { if (done) setStatus(done, false); }, report);
  }

  // Stops a button from half-working in a document that does not have the AGLC styles.
  async function requireStyle(context, name) {
    if (!supports("WordApi", "1.5")) return;
    var styles = context.document.getStyles();
    var probe = styles.getByNameOrNullObject(PROBE_STYLE);
    var style = name === PROBE_STYLE ? probe : styles.getByNameOrNullObject(name);
    probe.load("nameLocal");
    style.load("nameLocal");
    await context.sync();
    if (probe.isNullObject) {
      throw new Friendly("This document does not have the AGLC styles. Start from New assignment, or use Add AGLC styles in the panel.");
    }
    if (style.isNullObject) {
      throw new Friendly("This document does not have the " + name + " style. Use Add AGLC styles in the panel.");
    }
  }

  // ------------------------------------------------------------------ actions
  function applyStyle(key) {
    var spec = STYLES[key];
    return run(async function (context) {
      await requireStyle(context, spec.name || PROBE_STYLE);
      var paragraphs = context.document.getSelection().paragraphs;
      paragraphs.load("items");
      await context.sync();
      paragraphs.items.forEach(function (p) {
        if (spec.builtIn) p.styleBuiltIn = spec.builtIn; else p.style = spec.name;
      });
      await context.sync();
    });
  }

  function newAssignment() {
    return run(async function (context) {
      var file = window.AGLC_TEMPLATES && window.AGLC_TEMPLATES.assignment;
      if (!file) throw new Friendly("The assignment template is not included in this version.");
      context.application.createDocument(file).open();
      await context.sync();
    });
  }

  // Adds the AGLC styles (with heading and bibliography numbering) to the open document.
  function addStyles() {
    return run(async function (context) {
      var pkg = window.AGLC_TEMPLATES && window.AGLC_TEMPLATES.stylesPackage;
      if (!pkg) throw new Friendly("The AGLC styles are not included in this version.");
      // Inserting content that uses a style brings the style, and its numbering, into the document.
      // The package holds one paragraph per AGLC style; those paragraphs are deleted straight away.
      var added = context.document.body.insertOoxml(pkg, "End");
      await context.sync();
      added.delete();
      await context.sync();
      // Word for Windows and Mac can also restyle Normal and the footnote styles to the assignment layout.
      var layout = false;
      if (supports("WordApi", "1.6") && supports("WordApiDesktop", "1.1")) {
        try {
          var result = context.application.retrieveStylesFromBase64(window.AGLC_TEMPLATES.assignment);
          await context.sync();
          var json = JSON.parse(result.value);
          json.styles = (json.styles || []).filter(function (s) { return BUILT_IN.indexOf(s.nameLocal) >= 0; });
          if (json.styles.length) {
            context.document.importStylesFromJson(JSON.stringify(json), "Overwrite");
            await context.sync();
            layout = true;
          }
        } catch (e) { layout = false; }
      }
      setStatus(layout
        ? "AGLC styles added. Body text and footnotes now use the assignment layout."
        : "AGLC styles added. Body text and footnotes keep this document's layout.", false);
    });
  }

  // ------------------------------------------------------------------ registry
  var ACTIONS = {
    newAssignment: newAssignment,
    addStyles: addStyles
  };
  Object.keys(STYLES).forEach(function (key) {
    ACTIONS[key] = function () { return applyStyle(key); };
  });

  // Ribbon buttons. Each FunctionName in the manifest is "aglc_" + the action name.
  Object.keys(ACTIONS).forEach(function (name) {
    Office.actions.associate("aglc_" + name, function (event) {
      var finish = function () { event.completed(); };
      ACTIONS[name]().then(finish, finish);
    });
  });

  // Panel buttons.
  Office.onReady(function () {
    var buttons = document.querySelectorAll("[data-run]");
    Array.prototype.forEach.call(buttons, function (button) {
      button.addEventListener("click", function () {
        var action = ACTIONS[button.getAttribute("data-run")];
        if (action) action();
      });
    });
    var version = document.getElementById("version");
    if (version) version.textContent = VERSION;
  });

  window.AGLC = { actions: ACTIONS, version: VERSION };
})();
