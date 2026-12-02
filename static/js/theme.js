(function () {
  const STORAGE_KEY = "nourish_theme_mode";

  function applyTheme(mode) {
    const isDark = mode === "dark";
    document.body.classList.toggle("dark-mode", isDark);
    const toggle = document.getElementById("darkModeSwitch");
    if (toggle) {
      toggle.checked = isDark;
    }
    window.dispatchEvent(new CustomEvent("nourish-theme-change", { detail: { isDark } }));
  }

  const saved = localStorage.getItem(STORAGE_KEY) || "light";
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", () => applyTheme(saved));
  } else {
    applyTheme(saved);
  }

  window.toggleDarkMode = function (checkboxEl) {
    const mode = checkboxEl && checkboxEl.checked ? "dark" : "light";
    localStorage.setItem(STORAGE_KEY, mode);
    applyTheme(mode);
  };

  window.toggleMobileSidebar = function () {
    const sidebar = document.getElementById("appSidebar");
    const backdrop = document.getElementById("sidebarBackdrop");
    if (!sidebar) return;
    const isOpen = sidebar.classList.toggle("open");
    if (backdrop) backdrop.classList.toggle("open", isOpen);
  };

  window.filterPageTables = function (queryText) {
    const q = (queryText || "").trim().toLowerCase();
    document.querySelectorAll("table tbody tr").forEach((tr) => {
      if (tr.querySelector("td[colspan]")) return;
      const text = tr.textContent.toLowerCase();
      tr.style.display = !q || text.includes(q) ? "" : "none";
    });
  };
})();

