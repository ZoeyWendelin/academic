// Progressive enhancements only. No requests, persistent storage, or translation APIs.
(() => {
  "use strict";

  // Discourage casual copying. The published HTML remains readable in source.
  function insideTemplate(node) {
    return (node?.nodeType === Node.ELEMENT_NODE ? node : node?.parentElement)?.closest(".sample pre");
  }
  function restrictCopy(event) {
    if (event.target.closest?.("input")) return;
    const selection = window.getSelection();
    const template = insideTemplate(selection?.anchorNode);
    if (template && template === insideTemplate(selection.focusNode) && selection.rangeCount === 1) {
      return;
    }
    event.preventDefault();
  }
  document.addEventListener("copy", restrictCopy);
  document.addEventListener("cut", restrictCopy);
  document.addEventListener("dragstart", event => {
    if (!event.target.closest?.("a, input, .sample pre")) event.preventDefault();
  });

  function currentLeaf() {
    const target = document.getElementById(location.hash.slice(1));
    return target?.closest(".leaf") || document.querySelector(".leaf");
  }

  // Carry the current section into the equivalent translated page.
  function updateLanguageLink() {
    const leaf = currentLeaf();
    document.title = leaf.dataset.title;
    document.documentElement.lang = leaf.lang;
    const alternate = leaf.querySelector(".lang");
    const portable = document.body.classList.contains("portable");
    const hash = location.hash.slice(1);
    const section = portable ? hash.split("--")[1] : hash;
    const base = alternate.getAttribute("href").split(portable ? "--" : "#")[0];
    let target = base;
    if (section && /^[a-z][a-z0-9-]*$/.test(section) && document.getElementById(hash)) {
      target += (portable ? "--" : "#") + section;
    }
    alternate.setAttribute("href", target);
  }
  updateLanguageLink();
  window.addEventListener("hashchange", updateLanguageLink);

  for (const demo of document.querySelectorAll("[data-demo]")) {
    const english = demo.closest(".leaf").lang === "en";
    const fields = [...demo.querySelectorAll("input")];
    const equation = demo.querySelector("[data-equation]");
    const rate = demo.querySelector("[data-rate]");
    const format = new Intl.NumberFormat(english ? "en" : "zh-Hans", {
      maximumFractionDigits: 4, useGrouping: false
    });

    function calculate() {
      const [start, end, depreciation] = fields.map(input => input.valueAsNumber);
      const invalid = fields.some(input => !Number.isFinite(input.valueAsNumber) || !input.validity.valid);
      const ratio = (end - start + depreciation) / start * 100;
      if (invalid || start <= 0 || !Number.isFinite(ratio)) {
        rate.textContent = "—";
        equation.textContent = start === 0
          ? (english ? "Opening net PPE must be positive." : "期初净额为零，无法计算投资率。")
          : (english ? "Use valid amounts between 0 and 1 billion." : "请填写 0 到 10 亿之间的有效金额。");
        return;
      }
      equation.textContent = "(" + end + " − " + start + " + " + depreciation + ") ÷ " + start;
      rate.textContent = format.format(Math.abs(ratio) < 0.00005 ? 0 : ratio) + "%";
    }
    fields.forEach(input => {
      input.disabled = false;
      input.addEventListener("input", calculate);
    });
    function setValues(values) {
      fields.forEach((field, i) => { field.value = values[i]; });
      calculate();
    }
    demo.querySelector("[data-reset]").addEventListener("click", () => setValues(fields.map(f => f.defaultValue)));
    demo.querySelector("[data-preset]").addEventListener("click", () => setValues([100, 95, 12]));
    demo.querySelectorAll("button").forEach(b => { b.hidden = false; });
    calculate();
  }

  for (const copy of document.querySelectorAll("[data-copy]")) {
    copy.hidden = false;
    const english = copy.closest(".leaf").lang === "en";
    const text = copy.closest(".sample").querySelector("pre");
    const status = copy.parentElement.querySelector('[role="status"]');
    copy.addEventListener("click", async () => {
      try {
        await navigator.clipboard.writeText(text.textContent);
        status.textContent = english ? "Copied" : "已复制";
      } catch {
        const details = text.closest("details");
        if (details) details.open = true;
        const range = document.createRange();
        range.selectNodeContents(text);
        const selection = window.getSelection();
        selection.removeAllRanges();
        selection.addRange(range);
        status.textContent = english ? "Text selected. Copy it manually." : "已选中文字，请手动复制。";
      }
    });
  }

  // Save exactly the displayed version, including offline. The static href also works without JS.
  for (const save of document.querySelectorAll("[data-save]")) {
    if (!URL.createObjectURL) continue;
    save.hidden = false;
    save.addEventListener("click", event => {
      const code = save.closest(".script-sample").querySelector("pre code").textContent;
      const url = URL.createObjectURL(new Blob([code], {type: "text/plain;charset=utf-8"}));
      event.preventDefault();
      const link = document.createElement("a");
      link.href = url;
      link.download = save.dataset.save;
      document.body.appendChild(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 30000);
    });
  }
})();
