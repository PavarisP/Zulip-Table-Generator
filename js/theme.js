/* Light/dark theme toggle.
 *
 * Sets data-bs-theme on <html> — the attribute every --cz-* dark override in
 * css/csv-zulip.css keys off. The choice is remembered in localStorage; with no
 * stored choice we follow the OS preference.
 */
(function () {
  "use strict";
  var KEY = "cz-standalone-theme";
  var root = document.documentElement;

  function apply(theme) {
    root.setAttribute("data-bs-theme", theme);
    var label = document.getElementById("cz-theme-label");
    if (label) label.textContent = theme === "dark" ? "Light" : "Dark";
  }

  var stored = null;
  try { stored = localStorage.getItem(KEY); } catch (e) { /* private mode */ }
  var prefersDark = window.matchMedia &&
                    window.matchMedia("(prefers-color-scheme: dark)").matches;
  apply(stored === "dark" || stored === "light" ? stored : (prefersDark ? "dark" : "light"));

  document.getElementById("cz-theme").addEventListener("click", function () {
    var next = root.getAttribute("data-bs-theme") === "dark" ? "light" : "dark";
    apply(next);
    try { localStorage.setItem(KEY, next); } catch (e) { /* ignore */ }
  });
})();
