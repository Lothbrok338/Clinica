document.getElementById("f").addEventListener("submit", async (e) => {
  e.preventDefault();
  const err = document.getElementById("err");
  const btn = e.target.querySelector("button");
  err.hidden = true; btn.disabled = true;
  try {
    const r = await fetch("/login", { method: "POST", body: new FormData(e.target) });
    if (r.ok) { location.href = "/"; return; }
    const j = await r.json().catch(() => ({}));
    err.textContent = j.error || "No se pudo ingresar."; err.hidden = false;
  } catch { err.textContent = "Sin conexión con el servidor."; err.hidden = false; }
  btn.disabled = false;
});
