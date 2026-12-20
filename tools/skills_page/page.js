(() => {
  "use strict";

  const cards = Array.from(document.querySelectorAll(".skill-card"));
  const filters = Array.from(document.querySelectorAll("[data-filter]"));
  const search = document.getElementById("skillSearch");
  const resultCount = document.getElementById("resultCount");
  const emptyState = document.getElementById("emptyState");
  const resetFilters = document.getElementById("resetFilters");
  const total = cards.length;
  let activeCategory = "all";

  function normalize(value) {
    return String(value || "").toLowerCase().replace(/\s+/g, " ").trim();
  }

  function updateUrl(values) {
    try {
      const url = new URL(window.location.href);
      Object.entries(values).forEach(([key, value]) => {
        if (value === null || value === undefined || value === "") {
          url.searchParams.delete(key);
        } else {
          url.searchParams.set(key, value);
        }
      });
      window.history.replaceState(null, "", url);
    } catch (_) {
      /* file:// 环境中若浏览器限制历史 API，不影响搜索与详情使用。 */
    }
  }

  function applyFilters() {
    const terms = normalize(search.value).split(" ").filter(Boolean);
    let visible = 0;

    cards.forEach((card) => {
      const matchesCategory =
        activeCategory === "all" || card.dataset.category === activeCategory;
      const haystack = normalize(card.dataset.search);
      const matchesQuery = terms.every((term) => haystack.includes(term));
      const show = matchesCategory && matchesQuery;
      card.hidden = !show;
      if (show) visible += 1;
    });

    const filtering = activeCategory !== "all" || terms.length > 0;
    resultCount.textContent = filtering
      ? `找到 ${visible} 个工作流`
      : `共 ${total} 个工作流`;
    emptyState.hidden = visible !== 0;
  }

  function selectCategory(category) {
    activeCategory = category;
    filters.forEach((button) => {
      button.setAttribute(
        "aria-pressed",
        button.dataset.filter === category ? "true" : "false"
      );
    });
    applyFilters();
  }

  filters.forEach((button) => {
    button.addEventListener("click", () => selectCategory(button.dataset.filter));
  });

  search.addEventListener("input", () => {
    applyFilters();
    updateUrl({ q: search.value.trim() || null });
  });

  resetFilters.addEventListener("click", () => {
    search.value = "";
    selectCategory("all");
    updateUrl({ q: null });
    search.focus();
  });

  document.addEventListener("keydown", (event) => {
    if (
      event.key !== "/" ||
      event.ctrlKey ||
      event.metaKey ||
      event.altKey ||
      event.isComposing
    ) {
      return;
    }
    const target = event.target;
    if (
      target instanceof Element &&
      target.closest(
        'input, textarea, select, [contenteditable="true"], [contenteditable=""]'
      )
    ) {
      return;
    }
    if (document.querySelector(".skill-dialog[open]")) return;
    event.preventDefault();
    search.focus();
    search.select();
  });

  function openSkill(slug, updateAddress = true) {
    const dialog = document.getElementById(`detail-${slug}`);
    if (!(dialog instanceof HTMLDialogElement)) return;
    if (typeof dialog.showModal === "function") {
      if (!dialog.open) dialog.showModal();
    } else {
      dialog.setAttribute("open", "");
    }
    if (updateAddress) updateUrl({ view: slug });
  }

  document.querySelectorAll("[data-open]").forEach((trigger) => {
    trigger.addEventListener("click", () => openSkill(trigger.dataset.open));
  });

  document.querySelectorAll(".skill-dialog").forEach((dialog) => {
    dialog.addEventListener("click", (event) => {
      if (event.target === dialog) dialog.close();
    });
    dialog.addEventListener("close", () => {
      if (dialog.dataset.skill) updateUrl({ view: null });
    });
    dialog.querySelectorAll("[data-close]").forEach((button) => {
      button.addEventListener("click", () => dialog.close());
    });
  });

  async function copyText(text) {
    if (navigator.clipboard && window.isSecureContext) {
      try {
        await navigator.clipboard.writeText(text);
        return true;
      } catch (_) {
        /* 回退到选中文本复制。 */
      }
    }

    const area = document.createElement("textarea");
    area.value = text;
    area.setAttribute("readonly", "");
    area.style.position = "fixed";
    area.style.top = "0";
    area.style.left = "-9999px";
    area.style.opacity = "0";
    document.body.appendChild(area);
    area.focus();
    area.select();
    let copied = false;
    try {
      copied = document.execCommand("copy");
    } catch (_) {
      copied = false;
    }
    area.remove();
    return copied;
  }

  const copyTimers = new WeakMap();
  document.querySelectorAll("[data-copy-text]").forEach((button) => {
    const label =
      button.querySelector(".copy-state, .copy-label") || button;
    const initialLabel = label.textContent;

    button.addEventListener("click", async () => {
      const copied = await copyText(button.dataset.copyText || "");
      window.clearTimeout(copyTimers.get(button));
      button.classList.toggle("copied", copied);
      label.textContent = copied ? "已复制" : "请手动选择文字";
      copyTimers.set(
        button,
        window.setTimeout(() => {
          label.textContent = initialLabel;
          button.classList.remove("copied");
        }, 1800)
      );
    });
  });

  const initialParams = new URLSearchParams(window.location.search);
  const initialQuery = initialParams.get("q");
  if (initialQuery) search.value = initialQuery;
  applyFilters();

  const initialView = initialParams.get("view");
  if (initialView) {
    window.requestAnimationFrame(() => openSkill(initialView, false));
  }
})();
