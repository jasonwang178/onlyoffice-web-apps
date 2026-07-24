/* Manufact Automation — headless system plugin baked into the DS image.
 *
 * Transport + dispatch only; product logic stays in the desktop shell. The
 * shell's Office app cannot script into the cross-origin editor iframe, so
 * document-model automation flows through this plugin:
 *
 *   inbound:  shim page (backend /office/editor, which owns the DocsAPI object)
 *             calls docEditor.serviceCommand("manufact:automation", req)
 *             -> api.js posts {command:"internalCommand", data:{command,data}}
 *             -> web-apps Gateway re-emits it as an 'internalcommand' event
 *             -> this plugin (same-origin child of the editor frame) subscribes
 *   outbound: window.parent.parent.postMessage(...) — the editor frame's
 *             parent is the shim page, which relays to the shell with its own
 *             origin/source checks.
 *
 * Everything here is document-model level (office-js-api executeMethod);
 * literal UI clicks inside the editor are not possible on any channel.
 * Distributed with the public web-apps fork (AGPL §13).
 */
(function (window) {
  "use strict";

  function post(msg) {
    try {
      msg.type = "manufact:automation";
      window.parent.parent.postMessage(msg, "*");
    } catch (e) { /* shim gone — nothing to report to */ }
  }

  function done(id, ok, data, error) {
    var msg = { kind: "result", id: id, ok: !!ok };
    if (data !== undefined && data !== null) msg.data = data;
    if (error) msg.error = error;
    post(msg);
  }

  function handle(req) {
    if (!req || typeof req !== "object") return;
    var id = typeof req.id === "string" ? req.id : "";
    var op = req.op;
    try {
      if (op === "insert_text") {
        window.Asc.plugin.executeMethod("PasteText", [String(req.text == null ? "" : req.text)], function () {
          done(id, true);
        });
      } else if (op === "paste_html") {
        window.Asc.plugin.executeMethod("PasteHtml", [String(req.html == null ? "" : req.html)], function () {
          done(id, true);
        });
      } else if (op === "get_selected_text") {
        window.Asc.plugin.executeMethod("GetSelectedText", [{ Numbering: true, Math: true }], function (text) {
          done(id, true, { text: typeof text === "string" ? text : "" });
        });
      } else {
        done(id, false, null, "unsupported");
      }
    } catch (e) {
      done(id, false, null, "internal");
    }
  }

  window.Asc.plugin.init = function () {
    // Subscribe to shim commands relayed through the editor frame's Gateway.
    // The plugin iframe is a same-origin child of the editor frame, so its
    // Common.Gateway is reachable; a build where it is not simply leaves the
    // channel dark (the shell degrades to file-API-only, fail-safe).
    try {
      var gw = window.parent.Common && window.parent.Common.Gateway;
      if (gw && typeof gw.on === "function") {
        gw.on("internalcommand", function (data) {
          if (data && data.command === "manufact:automation") handle(data.data);
        });
        post({ kind: "ready" });
      }
    } catch (e) { /* channel unavailable */ }
  };

  window.Asc.plugin.button = function () {};
})(window);
