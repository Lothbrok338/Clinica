"use strict";
const $ = (s) => document.querySelector(s);
const fmt = (n) => (n === null || n === undefined || n === "") ? "" : Number(n).toLocaleString("es-BO", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const fdate = (s) => s ? s.slice(8, 10) + "/" + s.slice(5, 7) + "/" + s.slice(0, 4) : "";
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

const ESTADOS = {
  "CONCILIADO AUTOMÁTICO": "b-ok", "CONFIRMADO MANUALMENTE": "b-ok", "OBSERVADO": "b-warn",
  "PENDIENTE DE EXTRACTO": "b-warn", "DIFERENCIA DE IMPORTE": "b-bad", "PENDIENTE DE REGULARIZACIÓN": "b-gray",
};
const RESUELTOS = ["CONCILIADO AUTOMÁTICO", "CONFIRMADO MANUALMENTE"];
let archivos = [], archivos2 = [], estado = null, decisiones = {}, filtro = "TODOS";

function b64Url(b64, mime) {
  const bin = atob(b64), arr = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
  return URL.createObjectURL(new Blob([arr], { type: mime }));
}
const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

function zona(dropSel, inpSel, listaSel, arr, onChange) {
  const drop = $(dropSel), inp = $(inpSel);
  const add = (fs) => { for (const f of fs) if (!arr.some((a) => a.name === f.name)) arr.push(f); pintar(); onChange(); };
  const pintar = () => {
    $(listaSel).innerHTML = arr.map((f, i) =>
      `<li><span>${esc(f.name)} <span class="muted">· ${(f.size / 1024).toFixed(0)} KB</span></span>
       <span><span class="tag" data-tag="${esc(f.name)}"></span> <button class="x" data-i="${i}" aria-label="Quitar">×</button></span></li>`).join("");
    $(listaSel).querySelectorAll(".x").forEach((b) => b.onclick = () => { arr.splice(+b.dataset.i, 1); pintar(); onChange(); });
  };
  inp.onchange = () => { add(inp.files); inp.value = ""; };
  ["dragenter", "dragover"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
  ["dragleave", "drop"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
  drop.addEventListener("drop", (e) => add(e.dataTransfer.files));
  return pintar;
}
zona("#drop", "#inp", "#lista", archivos, () => { $("#procesar").disabled = archivos.length < 4; });
zona("#drop2", "#inp2", "#lista2", archivos2, () => {});

const TIPOS = { NETVALLE: "NETVALLE", ATC: "CSV ATC", BANCO: "Extracto", HOJA: "Hoja de trabajo", SAP: "Plantilla SAP", SAP_PREVIO: "Asiento anterior" };
function etiquetar(tipos, etiquetas) {
  document.querySelectorAll("[data-tag]").forEach((el) => {
    const n = el.dataset.tag, t = tipos?.[n];
    if (t) el.textContent = (TIPOS[t] || t) + (etiquetas?.[n] ? " · " + etiquetas[n] : "");
  });
}

async function llamar(url, fd, btn, errSel) {
  const err = $(errSel); err.hidden = true;
  const txt = btn.textContent; btn.disabled = true; btn.textContent = "Procesando…";
  try {
    const r = await fetch(url, { method: "POST", body: fd });
    if (r.status === 401) { location.href = "/login"; return null; }
    const j = await r.json().catch(() => ({ error: "Respuesta inválida del servidor." }));
    if (!r.ok) throw new Error(j.error || "Error al procesar.");
    return j;
  } catch (e) { err.textContent = e.message; err.hidden = false; return null; }
  finally { btn.disabled = false; btn.textContent = txt; }
}

$("#procesar").onclick = async () => {
  const fd = new FormData();
  archivos.forEach((f) => fd.append("archivos", f));
  fd.append("corte", $("#corte").value);
  const j = await llamar("/api/procesar", fd, $("#procesar"), "#err1");
  if (!j) return;
  decisiones = {};
  etiquetar(j.tipos, j.etiquetas);
  mostrar(j);
  $("#paso2").scrollIntoView({ behavior: "smooth" });
};

$("#aplicar").onclick = async () => {
  const fd = new FormData();
  const hojaEditada = archivos2.find((f) => /HOJA_TRABAJO/i.test(f.name));
  if (hojaEditada) fd.append("hoja", hojaEditada); else fd.append("hoja_b64", estado.hoja_b64);
  archivos2.filter((f) => f !== hojaEditada).forEach((f) => fd.append("extras", f));
  fd.append("decisiones", JSON.stringify(decisiones));
  fd.append("corte", $("#corte").value || estado.corte || "");
  fd.append("permitir", $("#permitir").checked ? "1" : "");
  const j = await llamar("/api/aplicar", fd, $("#aplicar"), "#err5");
  if (!j) return;
  etiquetar(j.tipos);
  mostrar(j);
  $("#controles").innerHTML = (j.controles || []).map((c) =>
    `<li class="${/NO OK|BLOQUEADO|BORRADOR|no se genera/i.test(c) ? "bad" : (/OK|DEFINITIVO/.test(c) ? "ok" : "")}">${esc(c)}</li>`).join("");
  $("#descargas").innerHTML = "";
  if (j.sap_b64) {
    const a = document.createElement("a");
    a.className = "btn " + (j.definitivo ? "gold" : "sec"); a.href = b64Url(j.sap_b64, XLSX); a.download = j.sap_nombre;
    a.textContent = (j.definitivo ? "Descargar asiento SAP · " : "Descargar BORRADOR · ") + j.sap_nombre;
    $("#descargas").appendChild(a);
  }
  const h = document.createElement("a");
  h.className = "btn sec"; h.href = b64Url(j.hoja_b64, XLSX); h.download = j.hoja_nombre; h.textContent = "Hoja de trabajo actualizada";
  $("#descargas").appendChild(h);
  $("#paso5").scrollIntoView({ behavior: "smooth" });
};

function mostrar(j) {
  estado = j;
  if (j.corte && !$("#corte").value) $("#corte").value = j.corte;
  const cq = j.cuadre, t = j.tot;
  $("#titulo-res").textContent = `Cuadre · cierres del ${fdate(j.desde)} al ${fdate(j.hasta)}`;
  $("#sub-res").textContent = "Extractos usados: " + Object.entries(j.cobertura).map(([b, r]) => `${b} (${fdate(r[0])} al ${fdate(r[1])})`).join(" · ");
  const nAcc = cq.problemas.filter((p) => p.accion).length;
  const v = $("#veredicto");
  if (cq.cuadra) {
    v.className = "veredicto ok";
    v.innerHTML = `<b>✔ Cuadra</b>Todo lo facturado en NETVALLE (Bs ${fmt(cq.total.esperado)}) está respaldado en el banco.`;
  } else {
    v.className = "veredicto bad";
    v.innerHTML = `<b>✘ No cuadra · diferencia Bs ${fmt(cq.total.diferencia)}</b>` +
      `${cq.problemas.length} partida(s) explican la diferencia` + (nAcc ? `; ${nAcc} necesita(n) su revisión en el paso 3.` : ".");
  }
  const fila = (f, total) => {
    const ok = Math.abs(f.diferencia) < 0.005;
    return `<tr class="${total ? "total" : ""}"><td>${esc(f.concepto)}</td><td class="num">${fmt(f.esperado)}</td><td class="num">${fmt(f.banco)}</td>
      <td class="num ${ok ? "difok" : "difbad"}">${ok ? "0,00" : fmt(f.diferencia)}</td><td class="ic ${ok ? "ok" : "bad"}">${ok ? "✔" : "✘"}</td></tr>`;
  };
  $("#cuadre").innerHTML = cq.filas.map((f) => fila(f, false)).join("") + fila(cq.total, true);
  $("#problemas").innerHTML = cq.problemas.length ? `<div class="problemas"><h3>Qué no cuadra</h3>` + cq.problemas.map((p) => `
    <div class="prob ${p.accion ? "" : "info"}">
      <span class="que">${fdate(p.fecha)}<br><span class="muted" style="font-weight:400">${esc(p.modalidad)}</span></span>
      <span><span class="que">Esperado ${fmt(p.esperado)} · en banco ${p.banco === null ? "—" : fmt(p.banco)} · diferencia ${fmt(p.diferencia)}</span><br><span class="por">${esc(p.motivo)}</span></span>
      ${p.accion ? `<a href="#paso3">Revisar ↓</a>` : ""}</div>`).join("") + `</div>` : "";
  $("#alertas").innerHTML = j.alertas.map((a) => `<li class="${/CONFLICTO|negativo/.test(a) ? "fuerte" : ""}">${esc(a)}</li>`).join("");
  const dl = $("#dl-hoja"); dl.href = b64Url(j.hoja_b64, XLSX); dl.download = j.hoja_nombre;
  ["#paso2", "#paso3", "#paso4", "#paso5"].forEach((s) => $(s).hidden = false);
  revision(j); tabla(j);
}

function revision(j) {
  const items = j.items.filter((r) => !RESUELTOS.includes(r.estado) && r.estado !== "PENDIENTE DE REGULARIZACIÓN");
  const manuales = j.items.filter((r) => r.estado === "CONFIRMADO MANUALMENTE");
  const cont = $("#rev");
  if (!items.length && !manuales.length) { cont.innerHTML = `<div class="vacio">Sin partidas pendientes de revisión.</div>`; return; }
  cont.innerHTML = items.map((r) => tarjeta(r, j.bancos)).join("") +
    (manuales.length ? `<p class="muted" style="margin:6px 0 0">Ya confirmadas manualmente:</p>` +
      manuales.map((r) => `<div class="rev-item confirmado"><div class="rev-top"><h3>${fdate(r.fecha)} · ${esc(r.modalidad)}</h3>
        <span class="badge b-ok">CONFIRMADO</span></div><div class="rev-obs">${esc(r.banco)} · op ${esc(r.asignacion)} · ${fmt(r.monto_banco)} · dif <span class="dif">${fmt(r.diferencia)}</span></div></div>`).join("") : "");
  cont.querySelectorAll(".rev-item[data-key]").forEach(enlazar);
}

function tarjeta(r, bancos) {
  const d = decisiones[r.key] || (r.sugerencia ? { banco: r.sugerencia.banco, op: r.sugerencia.op, fecha: r.sugerencia.fecha, importe: r.sugerencia.importe, glosa: "" } : {});
  const cands = r.candidatos.map((c, i) => `
    <label class="cand"><input type="radio" name="c-${esc(r.key)}" data-i="${i}" ${d.op === c.op ? "checked" : ""}>
      <span><b>${esc(c.banco)}</b> · ${fdate(c.fecha)} · op <span class="mono">${esc(c.op)}</span> ${c.depositante ? "· " + esc(c.depositante) : ""}
      <small>${esc(c.nota ? c.nota + " · " : "")}${esc(c.glosa)}</small></span>
      <span class="num">${fmt(c.importe)}</span></label>`).join("");
  return `<div class="rev-item ${decisiones[r.key] ? "confirmado" : ""}" data-key="${esc(r.key)}">
    <div class="rev-top"><h3>${fdate(r.fecha)} · ${esc(r.modalidad)} · <span class="mono">${fmt(r.esperado)}</span></h3>
      <span class="badge ${ESTADOS[r.estado] || "b-gray"}">${esc(r.estado)}</span></div>
    <div class="rev-obs">${esc(r.obs)}<br><span class="muted">${esc(r.nota)}</span></div>
    ${cands ? `<div class="cands">${cands}</div>` : ""}
    <div class="manual">
      <label>Banco<input list="bancos-${esc(r.key)}" data-f="banco" value="${esc(d.banco || "")}">
        <datalist id="bancos-${esc(r.key)}">${bancos.map((b) => `<option value="${esc(b)}">`).join("")}</datalist></label>
      <label>Nº operación / asignación<input type="text" data-f="op" maxlength="18" value="${esc(d.op || "")}"></label>
      <label>Fecha bancaria<input type="date" data-f="fecha" value="${esc(d.fecha || "")}"></label>
      <label>Importe confirmado<input type="number" step="0.01" data-f="importe" value="${d.importe ?? ""}"></label>
      <label>Glosa / observación<input type="text" data-f="glosa" value="${esc(d.glosa || "")}"></label>
    </div>
    <div class="rev-foot"><span>Diferencia: <span class="dif" data-dif></span></span>
      <label class="check"><input type="checkbox" data-conf ${decisiones[r.key] ? "checked" : ""}> Confirmar</label></div>
  </div>`;
}

function enlazar(el) {
  const key = el.dataset.key, r = estado.items.find((x) => x.key === key);
  const campo = (f) => el.querySelector(`[data-f="${f}"]`);
  const leer = () => ({ banco: campo("banco").value.trim(), op: campo("op").value.trim(), fecha: campo("fecha").value,
    importe: campo("importe").value === "" ? null : Number(campo("importe").value), glosa: campo("glosa").value.trim() });
  const dif = () => { const v = campo("importe").value; el.querySelector("[data-dif]").textContent = v === "" ? "—" : fmt(Number(v) - r.esperado); };
  const sync = () => {
    dif();
    if (el.querySelector("[data-conf]").checked) { decisiones[key] = leer(); el.classList.add("confirmado"); }
    else { delete decisiones[key]; el.classList.remove("confirmado"); }
  };
  el.querySelectorAll(".cand input").forEach((rb) => rb.onchange = () => {
    const c = r.candidatos[+rb.dataset.i];
    campo("banco").value = c.banco; campo("op").value = c.op; campo("fecha").value = c.fecha; campo("importe").value = c.importe;
    sync();
  });
  el.querySelectorAll("[data-f]").forEach((i) => i.oninput = sync);
  el.querySelector("[data-conf]").onchange = (e) => {
    if (e.target.checked && !campo("op").value.trim()) { alert("Indique el Nº de operación / asignación."); e.target.checked = false; }
    sync();
  };
  dif();
}

function tabla(j) {
  const cuenta = {};
  j.items.forEach((r) => cuenta[r.estado] = (cuenta[r.estado] || 0) + 1);
  const ops = ["TODOS", ...Object.keys(cuenta)];
  if (!ops.includes(filtro)) filtro = "TODOS";
  $("#filtros").innerHTML = ops.map((o) => `<button class="${o === filtro ? "on" : ""}" data-f="${esc(o)}">${esc(o)} ${o === "TODOS" ? j.items.length : cuenta[o]}</button>`).join("");
  $("#filtros").querySelectorAll("button").forEach((b) => b.onclick = () => { filtro = b.dataset.f; tabla(j); });
  $("#tabla").innerHTML = j.items.filter((r) => filtro === "TODOS" || r.estado === filtro).map((r) => `
    <tr class="${r.esperado < 0 ? "neg" : ""}">
      <td>${fdate(r.fecha)}</td><td>${esc(r.modalidad)}</td><td class="num esp">${fmt(r.esperado)}</td><td>${esc(r.banco)}</td>
      <td>${fdate(r.fecha_abono)}</td><td class="mono">${esc(r.asignacion)}</td><td class="num">${fmt(r.monto_banco)}</td>
      <td class="num">${r.diferencia ? fmt(r.diferencia) : ""}</td>
      <td><span class="badge ${ESTADOS[r.estado] || "b-gray"}">${esc(r.estado)}</span></td>
      <td class="muted" style="min-width:260px">${esc(r.obs || r.nota)}</td></tr>`).join("");
}
