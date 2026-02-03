(() => {
  if (window.__bs_full_auto_injected) return;
  window.__bs_full_auto_injected = true;

  const btn = document.createElement("div");
  btn.textContent = "BS ▶";
  btn.title = "Full Auto: gửi cURL -> mở app";

  Object.assign(btn.style, {
    position: "fixed",
    right: "16px",
    bottom: "16px",
    zIndex: 999999,
    padding: "10px 12px",
    background: "#111",
    color: "#fff",
    borderRadius: "999px",
    fontFamily: "system-ui, sans-serif",
    fontWeight: "700",
    cursor: "pointer",
    boxShadow: "0 6px 18px rgba(0,0,0,0.25)",
    userSelect: "none"
  });

  const setState = (t) => (btn.textContent = t);

  btn.addEventListener("click", () => {
    setState("BS…");
    chrome.runtime.sendMessage({ type: "FULL_AUTO_RUN" }, (resp) => {
      const lastErr = chrome.runtime.lastError;
      if (resp && resp.ok) {
        setState("BS ✓");
        btn.title = "Full Auto: OK — mở app";
        // Mở app (trong tab mới). Vì nằm trong click event nên không bị chặn pop-up.
        try { window.open("http://127.0.0.1:8501", "_blank"); } catch (e) {}
      } else {
        const msg = resp?.error || lastErr?.message || "Unknown error";
        setState("BS !");
        btn.title = "Full Auto lỗi: " + msg;
        console.error("[BS Full Auto] Error:", msg, resp);
      }
      setTimeout(() => setState("BS ▶"), 1200);
    });
  });

  document.documentElement.appendChild(btn);
})();
