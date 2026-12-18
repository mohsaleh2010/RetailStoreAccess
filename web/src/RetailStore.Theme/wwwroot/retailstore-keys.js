// The keyboard shortcuts and the downloads of the web (docs/93); the warning before leaving a form is Blazor's NavigationLock.
// Loaded from the package (never a CDN). The rule of a key is the same as RetailStore.Domain.Lists.Shortcuts.CommandOf: in a
// field only the shortcuts with Ctrl / Alt or Escape run, so "/" and "?" stay letters there.
(function () {
    "use strict";
    let target = null;
    let keys = [];

    function nameOf(e) {
        return (e.ctrlKey || e.metaKey ? "ctrl+" : "") + (e.altKey ? "alt+" : "") + (e.key || "").toLowerCase();
    }

    function inField(e) {
        const el = e.target;
        if (!el || !el.tagName) { return false; }
        const tag = el.tagName.toLowerCase();
        return tag === "input" || tag === "textarea" || tag === "select" || el.isContentEditable;
    }

    document.addEventListener("keydown", function (e) {
        if (!target) { return; }
        const name = nameOf(e);
        if (keys.indexOf(name) < 0) { return; }
        const field = inField(e);
        if (field && !(e.ctrlKey || e.metaKey || e.altKey) && e.key !== "Escape") { return; }
        if (e.key !== "Escape") { e.preventDefault(); }
        target.invokeMethodAsync("OnShortcut", e.key || "", e.ctrlKey || e.metaKey, e.altKey, e.shiftKey, field);
    });

    window.rsKeys = {
        register: function (dotnet, names) { target = dotnet; keys = names || []; },
        unregister: function () { target = null; },
        focus: function (selector) {
            const el = document.querySelector(selector);
            if (el) { el.focus(); if (el.select) { el.select(); } }
        },
        download: function (name, mime, base64) {
            const bytes = Uint8Array.from(atob(base64), function (c) { return c.charCodeAt(0); });
            const url = URL.createObjectURL(new Blob([bytes], { type: mime }));
            const a = document.createElement("a");
            a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
            setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
        },
        print: function () { window.print(); }
    };
})();
