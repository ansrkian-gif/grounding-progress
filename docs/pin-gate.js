(function () {
  var pin = window.DASHBOARD_PIN || "";
  if (!pin) return;
  if (sessionStorage.getItem("gi-pin") === pin) return;
  var wrap = document.createElement("div");
  wrap.id = "pinGate";
  wrap.style.cssText =
    "position:fixed;inset:0;z-index:99999;background:#0a3d3c;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:12px;color:#fff;font-family:system-ui,sans-serif;padding:max(1rem,env(safe-area-inset-top)) max(1rem,env(safe-area-inset-right)) max(1rem,env(safe-area-inset-bottom)) max(1rem,env(safe-area-inset-left));box-sizing:border-box";
  wrap.innerHTML =
    '<div style="font-weight:800;font-size:1.35rem;text-align:center">GI grounding</div>' +
    '<input id="pinIn" type="password" inputmode="numeric" maxlength="8" placeholder="PIN" autocomplete="off" style="font-size:1.25rem;padding:12px 16px;border-radius:12px;border:0;width:min(190px,80vw);text-align:center">' +
    '<button id="pinGo" type="button" style="padding:12px 28px;border:0;border-radius:999px;font-weight:800;font-size:1rem;min-height:44px">Open</button>';
  document.documentElement.appendChild(wrap);
  function go() {
    var v = document.getElementById("pinIn").value;
    if (v === pin) {
      sessionStorage.setItem("gi-pin", v);
      wrap.remove();
    } else {
      document.getElementById("pinIn").style.outline = "2px solid #fca5a5";
    }
  }
  document.getElementById("pinGo").onclick = go;
  document.getElementById("pinIn").addEventListener("keydown", function (e) {
    if (e.key === "Enter") go();
  });
})();
