(function () {
  "use strict";

  const cfg = window.PORTFOLIO_CONFIG || {};

  function applyConfig() {
    document.querySelectorAll("[data-config]").forEach((el) => {
      const key = el.getAttribute("data-config");
      const value = (cfg[key] || "").trim();
      if (!value) {
        el.classList.add("config-missing");
        return;
      }
      if (key === "name") {
        el.textContent = value;
      } else if (key === "email") {
        el.href = "mailto:" + value;
      } else {
        el.href = value;
        el.target = "_blank";
        el.rel = "noreferrer";
      }
    });

    const releases = document.querySelector('[data-config="releases"]');
    if (releases && !(cfg.releases || "").trim()) {
      releases.classList.remove("config-missing");
      releases.classList.add("is-disabled");
      releases.setAttribute("aria-disabled", "true");
      releases.textContent = "Releases 待配置";
    }
  }

  function setupLightbox() {
    const box = document.getElementById("lightbox");
    const image = document.getElementById("lightboxImage");
    if (!box || !image) return;

    function open(src, alt) {
      image.src = src;
      image.alt = alt || "项目截图";
      box.hidden = false;
      document.body.style.overflow = "hidden";
      box.querySelector(".lightbox-close").focus();
    }

    function close() {
      box.hidden = true;
      image.src = "";
      document.body.style.overflow = "";
    }

    document.querySelectorAll(".shot").forEach((button) => {
      button.addEventListener("click", () => {
        const img = button.querySelector("img");
        open(button.dataset.full || img.src, img ? img.alt : "项目截图");
      });
    });

    box.addEventListener("click", (event) => {
      if (event.target === box) close();
    });
    box.querySelector(".lightbox-close").addEventListener("click", close);
    document.addEventListener("keydown", (event) => {
      if (event.key === "Escape" && !box.hidden) close();
    });
  }

  function setupCopy() {
    const button = document.getElementById("copyResume");
    const text = document.getElementById("resumeText");
    if (!button || !text) return;
    button.addEventListener("click", async () => {
      const value = text.innerText.trim();
      try {
        await navigator.clipboard.writeText(value);
        const old = button.textContent;
        button.textContent = "已复制";
        setTimeout(() => { button.textContent = old; }, 1600);
      } catch (error) {
        const range = document.createRange();
        range.selectNodeContents(text);
        const selection = window.getSelection();
        selection.removeAllRanges();
        selection.addRange(range);
        button.textContent = "已选中，请按 Ctrl+C";
        setTimeout(() => { button.textContent = "复制项目条目"; }, 2400);
      }
    });
  }

  document.addEventListener("DOMContentLoaded", () => {
    applyConfig();
    setupLightbox();
    setupCopy();
  });
})();
