(function () {
  "use strict";

  const KNOWN_KEYWORDS = {
    order: "k/order/",
    profit: "k/profit/",
    staff: "k/staff/",
    n8n: "k/n8n/",
    hook: "k/hook/"
  };

  function showToast(msg) {
    let el = document.getElementById("pc-toast");
    if (!el) {
      el = document.createElement("div");
      el.id = "pc-toast";
      el.className = "toast";
      el.setAttribute("role", "status");
      document.body.appendChild(el);
    }
    el.textContent = msg;
    el.hidden = false;
    clearTimeout(showToast._timer);
    showToast._timer = setTimeout(() => { el.hidden = true; }, 2600);
  }

  function initKeywordLookup() {
    const form = document.getElementById("keyword-lookup-form");
    const input = document.getElementById("keyword-input");
    const feedback = document.getElementById("keyword-feedback");
    if (!form || !input) return;

    form.addEventListener("submit", (e) => {
      e.preventDefault();
      const raw = (input.value || "").trim().toLowerCase().replace(/^\/?k\//, "").replace(/\/+$/, "");
      if (!raw) {
        if (feedback) feedback.textContent = "กรุณาพิมพ์รหัส เช่น ORDER, PROFIT, STAFF, N8N หรือ HOOK";
        input.focus();
        return;
      }
      if (KNOWN_KEYWORDS[raw]) {
        const base = form.getAttribute("data-root-prefix") || "./";
        window.location.href = base + KNOWN_KEYWORDS[raw];
      } else {
        if (feedback) {
          feedback.textContent = `ยังไม่พบรหัส "${raw.toUpperCase()}" — ลองเลือก ORDER, PROFIT, STAFF, N8N หรือ HOOK ด้านล่างครับ`;
        }
      }
    });
  }

  function initPromptBuilder() {
    const templateEl = document.getElementById("prompt-template");
    const outputEl = document.getElementById("prompt-output");
    if (!templateEl || !outputEl) return;

    let template = templateEl.textContent || "";
    if (templateEl.getAttribute("type") === "application/json") {
      try {
        template = JSON.parse(template);
      } catch (_err) {
        /* fallback to raw text */
      }
    }
    const fields = Array.from(document.querySelectorAll("[data-var]"));

    function render() {
      let text = template;
      fields.forEach((f) => {
        const key = f.getAttribute("data-var");
        const fallback = f.getAttribute("data-default") || `[${key}]`;
        const val = (f.value || "").trim() || fallback;
        text = text.split(`{{${key}}}`).join(val);
      });
      outputEl.textContent = text;
    }

    fields.forEach((f) => {
      f.addEventListener("input", render);
      f.addEventListener("change", render);
    });
    render();

    const copyBtn = document.getElementById("btn-copy-prompt");
    if (copyBtn) {
      copyBtn.addEventListener("click", async () => {
        const txt = outputEl.textContent || "";
        try {
          if (navigator.clipboard && navigator.clipboard.writeText) {
            await navigator.clipboard.writeText(txt);
          } else {
            const ta = document.createElement("textarea");
            ta.value = txt;
            document.body.appendChild(ta);
            ta.select();
            document.execCommand("copy");
            ta.remove();
          }
          const orig = copyBtn.textContent;
          copyBtn.textContent = "คัดลอกแล้ว ✓ เปิดวางใน Gemini ได้เลย";
          copyBtn.classList.add("btn-copy-ok");
          showToast("คัดลอกคำสั่ง Gemini เรียบร้อยแล้ว");
          setTimeout(() => {
            copyBtn.textContent = orig;
            copyBtn.classList.remove("btn-copy-ok");
          }, 2200);
        } catch (_err) {
          showToast("ไม่สามารถคัดลอกอัตโนมัติได้ กรุณาลากคลุมแล้วกด Ctrl+C");
        }
      });
    }
  }

  function initChecklist() {
    const list = document.querySelector("[data-checklist-key]");
    if (!list) return;
    const storageKey = "promptcraft_chk_" + list.getAttribute("data-checklist-key");
    const boxes = Array.from(list.querySelectorAll("input[type='checkbox']"));
    const countEl = document.getElementById("checklist-count");
    const fillEl = document.getElementById("checklist-fill");

    let saved = {};
    try {
      saved = JSON.parse(localStorage.getItem(storageKey) || "{}") || {};
    } catch (_err) {
      saved = {};
    }

    function sync() {
      let done = 0;
      boxes.forEach((b) => {
        const li = b.closest(".check-item");
        if (b.checked) {
          done += 1;
          if (li) li.classList.add("done");
        } else if (li) {
          li.classList.remove("done");
        }
      });
      if (countEl) countEl.textContent = `ทำไปแล้ว ${done} จาก ${boxes.length} ขั้น`;
      if (fillEl) fillEl.style.width = `${boxes.length ? (done / boxes.length) * 100 : 0}%`;
    }

    boxes.forEach((b) => {
      const id = b.getAttribute("data-step");
      b.checked = Boolean(saved[id]);
      b.addEventListener("change", () => {
        saved[id] = b.checked;
        try {
          localStorage.setItem(storageKey, JSON.stringify(saved));
        } catch (_err) {
          /* ignore storage quota issues */
        }
        sync();
      });
    });
    sync();
  }

  function initProductUpsells() {
    const catalog = window.PROMPTCRAFT_PRODUCTS || {};
    const modal = document.getElementById("product-preview-modal");
    const closeBtn = document.getElementById("btn-close-modal");

    document.querySelectorAll("[data-product-buy]").forEach((btn) => {
      const pid = btn.getAttribute("data-product-buy");
      const prod = catalog[pid];
      if (!prod) return;

      btn.addEventListener("click", (e) => {
        if (prod.gumroadUrl && /^https?:\/\//i.test(prod.gumroadUrl)) {
          e.preventDefault();
          const url = prod.gumroadUrl.includes("?")
            ? prod.gumroadUrl
            : `${prod.gumroadUrl}?wanted=true`;
          window.open(url, "_blank", "noopener,noreferrer");
          return;
        }
        e.preventDefault();
        if (!modal) return;
        const t = document.getElementById("modal-prod-title");
        const s = document.getElementById("modal-prod-summary");
        const f = document.getElementById("modal-fastwork-link");
        if (t) t.textContent = `${prod.title} (${prod.priceUsd} / ${prod.priceThbApprox})`;
        if (s) s.textContent = `${prod.fileSummary} — ขณะนี้ชุดไฟล์พร้อมเปิดขายแล้ว สามารถทักขอรับลิงก์ชำระเงินหรือสั่งปรับให้เข้ากับร้านของคุณโดยตรงได้ที่ Fastwork`;
        if (f && prod.fastworkUrl) f.setAttribute("href", prod.fastworkUrl);
        modal.hidden = false;
      });
    });

    if (closeBtn && modal) {
      closeBtn.addEventListener("click", () => { modal.hidden = true; });
      modal.addEventListener("click", (e) => {
        if (e.target === modal) modal.hidden = true;
      });
    }
  }

  document.addEventListener("DOMContentLoaded", () => {
    initKeywordLookup();
    initPromptBuilder();
    initChecklist();
    initProductUpsells();
  });
})();
