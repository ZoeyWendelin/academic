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

  // Local, fictional sample rows. No personal data or Google service is used.
  for (const book of document.querySelectorAll("[data-workbook]")) {
    const english = book.closest(".leaf").lang === "en";
    const find = selector => book.querySelector(selector);
    const all = selector => [...book.querySelectorAll(selector)];
    const entries = all("[data-entry]");
    const initialStates = entries.map(row => [...row.querySelectorAll(".status")].map(cell => cell.dataset.state));
    const reviews = all(".review-state select");
    let current = entries[0];
    function pick(row) {
      current = row;
      for (const entry of entries) entry.querySelector("[data-pick]").setAttribute("aria-pressed", String(entry === row));
      const label = english ? "Row " + row.dataset.entry : "第 " + row.dataset.entry + " 行";
      find("[data-row-title]").textContent = label + " · " + row.querySelector(".c-B").textContent;
      for (const key of ["decision", "who", "owner"]) {
        find("[data-" + key + "-text]").textContent = row.dataset[key];
      }
      row.querySelectorAll(".status").forEach((cell, i) => { reviews[i].value = cell.dataset.state; });
    }
    function paint(cell, select) {
      cell.dataset.state = select.value;
      cell.title = select.selectedOptions[0].textContent;
      cell.setAttribute("aria-label", cell.title);
      cell.textContent = select.value === "5" ? "✓" : "";
    }
    for (const row of entries) {
      const button = row.querySelector("[data-pick]");
      button.disabled = false;
      button.addEventListener("click", () => pick(row));
    }
    reviews.forEach((select, i) => {
      select.disabled = false;
      select.addEventListener("change", () => paint(current.querySelectorAll(".status")[i], select));
    });
    const time = find(".time-grid");
    const meeting = find('[data-task="meeting"]');
    const absence = find('[data-task="leave"]');
    const firstDate = meeting.dataset.start;
    const originalPeople = meeting.querySelector(".c-B").textContent;
    const extra = absence.querySelector(".c-B").textContent;
    const tabs = all("[data-sheet]");
    const logDates = [...new Set(all(".log-grid time").map(el => el.dateTime))].sort();
    const months = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(" ");
    function offset(iso, days, months = 0) {
      const d = new Date(iso + "T00:00:00Z");
      d.setUTCMonth(d.getUTCMonth() + months);
      d.setUTCDate(d.getUTCDate() + days);
      return d.toISOString().slice(0, 10);
    }
    function short(iso) {
      return iso.slice(8) + " " + months[Number(iso.slice(5, 7)) - 1];
    }
    function switchSheet(id) {
      for (const pane of all("[data-pane]")) pane.hidden = pane.dataset.pane !== id;
      for (const tab of tabs) tab.setAttribute("aria-pressed", String(tab.dataset.sheet === id));
    }
    function refresh() {
      const expanded = find("[data-wide]").checked;
      book.classList.toggle("expanded", expanded);
      const monthly = find("[data-month]").checked;
      const invited = find("[data-invite]").checked;
      const date = find("[data-move]").checked ? offset(firstDate, 7) : firstDate;
      const clash = invited && absence.dataset.start <= date && date <= (absence.dataset.end || absence.dataset.start);
      meeting.dataset.start = date;
      meeting.querySelector(".c-B").textContent = originalPeople + (invited ? ", " + extra : "");
      meeting.querySelector(".c-D").textContent = date;
      meeting.querySelector(".c-G").textContent = clash ? "Availability overlap" : "";
      meeting.classList.toggle("conflict", clash);
      const message = find(".availability");
      message.classList.toggle("conflict", clash);
      const people = invited ? "A, B, C" : "A, B";
      const summary = english ? short(date) : Number(date.slice(5,7)) + " 月 " + Number(date.slice(8)) + " 日";
      message.textContent = summary + " · " + people + " · " + (clash
        ? (english ? "C is unavailable" : "导师 C 休假，时间冲突")
        : (english ? "No conflict" : "无冲突"));
      time.querySelector(".scale td:nth-of-type(4)").textContent = monthly ? "Month" : "Week";
      const headings = [...time.querySelectorAll(".columns th")].slice(8);
      const marks = [...time.querySelectorAll(".date-row td")].slice(-headings.length);
      const rows = all("[data-task]").map(row => ({
        row, cells: [...row.querySelectorAll("td")].slice(-headings.length)
      }));
      let start = time.dataset.window;
      headings.forEach((cell, i) => {
        const end = monthly ? offset(start, 0, 1) : offset(start, 7);
        cell.textContent = short(start) + " " + start.slice(2, 4);
        marks[i].textContent = logDates.filter(d => d >= start && d < end).map(short).join(" · ");
        for (const {row, cells} of rows) {
          const from = row.dataset.start;
          const to = row.dataset.end || from;
          cells[i].classList.toggle("bar", from < end && to >= start);
        }
        start = end;
      });
    }
    for (const control of all("input")) {
      control.addEventListener("change", refresh);
    }
    for (const tab of tabs) tab.addEventListener("click", () => switchSheet(tab.dataset.sheet));
    function reset() {
      all("input").forEach(el => { el.checked = el.defaultChecked; });
      entries.forEach((row, r) => row.querySelectorAll(".status").forEach((cell, c) => {
        reviews[c].value = initialStates[r][c];
        paint(cell, reviews[c]);
      }));
      pick(entries[0]);
      all(".sheet-scroll").forEach(el => { el.scrollLeft = el.scrollTop = 0; });
      refresh();
    }
    find("[data-restore]").addEventListener("click", reset);
    switchSheet("log");
    reset();
    book.classList.add("ready");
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
