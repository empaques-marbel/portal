// API del Portal Marbel (clientes + panel de operación).
// Toda la información vive en un Durable Object con SQLite: responde en milisegundos.
// El Excel (Inventario_Clientes.xlsx) se sincroniza cada 30 minutos a través del flujo de Power Automate existente.
import { DurableObject } from "cloudflare:workers";
import { crearLibro } from "./excel.js";
import { main as portalApi } from "./portal_api.js";

const CORS = { "Access-Control-Allow-Origin": "*", "Access-Control-Allow-Methods": "POST, GET, OPTIONS", "Access-Control-Allow-Headers": "Content-Type" };
const json = (o, status = 200) => new Response(JSON.stringify(o), { status, headers: { "Content-Type": "application/json; charset=utf-8", ...CORS } });

// Tablas que vienen del Excel (el Excel manda) y tablas que viven aquí (la base de datos manda).
const MAESTRAS = { contactos: "TablaContactosInv", productos: "TablaProductos", edo: "TablaEdoCuenta", equipo: "TablaEquipo", produccion: "TablaProduccion" };
const HOJAS_MAESTRAS = { config: "Config", existencias: "Existencias" };
const HOJA_DE = { TablaContactosInv: "Contactos", TablaProductos: "Productos", TablaEdoCuenta: "EdoCuenta", TablaEquipo: "Equipo", TablaProduccion: "Produccion", TablaPedidos: "Pedidos", TablaSeguridad: "Seguridad", TablaAccesos: "Accesos" };

export default {
  async fetch(request, env) {
    if (request.method === "OPTIONS") return new Response(null, { headers: CORS });
    const url = new URL(request.url);
    const stub = env.MARBEL.get(env.MARBEL.idFromName("principal"));
    if (url.pathname === "/salud") return stub.fetch("https://do/salud");
    if (url.pathname === "/sincronizar") return stub.fetch("https://do/sincronizar", { method: "POST", body: await request.text() });
    if (url.pathname === "/prueba-ia") return stub.fetch("https://do/prueba-ia", { method: "POST", body: await request.text() });
    if (request.method !== "POST") return json({ ok: false, error: "metodo" }, 405);
    return stub.fetch("https://do/api", { method: "POST", body: await request.text() });
  },
  async scheduled(_ev, env, ctx) {
    const stub = env.MARBEL.get(env.MARBEL.idFromName("principal"));
    ctx.waitUntil(stub.fetch("https://do/sincronizar", { method: "POST", body: JSON.stringify({ key: env.SYNC_KEY || "" }) }));
  },
};

export class Marbel extends DurableObject {
  constructor(ctx, env) {
    super(ctx, env);
    this.sql = ctx.storage.sql;
    this.sql.exec("CREATE TABLE IF NOT EXISTS t (nombre TEXT PRIMARY KEY, datos TEXT NOT NULL)");
    this.estado = null;
  }

  cargar() {
    if (this.estado) return this.estado;
    const est = { tablas: {}, hojas: {}, meta: { sigId: 1, bloqueos: [], ultMarcaAcc: 0, ultSync: "" } };
    for (const r of this.sql.exec("SELECT nombre, datos FROM t").toArray()) {
      const v = JSON.parse(r.datos);
      if (r.nombre === "__meta") est.meta = Object.assign(est.meta, v);
      else if (r.nombre.startsWith("hoja:")) est.hojas[r.nombre.slice(5)] = v;
      else est.tablas[r.nombre] = v;
    }
    this.estado = est;
    return est;
  }

  guardar(nombres) {
    const est = this.estado;
    for (const n of nombres) {
      let clave, valor;
      if (n === "__meta") { clave = n; valor = est.meta; }
      else if (n.startsWith("hoja:")) { clave = n; valor = est.hojas[n.slice(5)]; }
      else { clave = n; valor = est.tablas[n]; }
      if (valor === undefined) this.sql.exec("DELETE FROM t WHERE nombre = ?", clave);
      else this.sql.exec("INSERT OR REPLACE INTO t (nombre, datos) VALUES (?, ?)", clave, JSON.stringify(valor));
    }
  }

  // Asigna IdBD a los pedidos nuevos y recorta bitácoras.
  mantenimiento(sucias) {
    const est = this.estado;
    const P = est.tablas.TablaPedidos;
    if (P) {
      const h = P.datos[0].map((x) => String(x).trim().toLowerCase());
      let i = h.indexOf("idbd");
      if (i < 0) { P.datos[0].push("IdBD"); P.datos.slice(1).forEach((r) => r.push("")); i = P.datos[0].length - 1; sucias.add("TablaPedidos"); }
      const vistos = new Set();
      for (let k = 1; k < P.datos.length; k++) {
        const id = String(P.datos[k][i]).trim();
        if (id !== "" && vistos.has(id)) P.datos[k][i] = "";
        else if (id !== "") vistos.add(id);
        if (String(P.datos[k][0]).trim() !== "" && String(P.datos[k][i]).trim() === "") { P.datos[k][i] = "B" + String(est.meta.sigId++).padStart(6, "0"); sucias.add("TablaPedidos"); sucias.add("__meta"); }
      }
    }
    const ahora = Date.now();
    const A = est.tablas.TablaAccesos;
    if (A && A.datos.length > 20000) { A.datos.splice(1, A.datos.length - 15001); sucias.add("TablaAccesos"); }
    const S = est.tablas.TablaSeguridad;
    if (S && S.datos.length > 300) {
      const antes = S.datos.length;
      S.datos = [S.datos[0], ...S.datos.slice(1).filter((r) => Number(r[3]) > ahora - 2 * 86400000)];
      if (S.datos.length < 2) S.datos.push(S.datos[0].map(() => ""));
      if (S.datos.length !== antes) sucias.add("TablaSeguridad");
    }
  }

  async fetch(request) {
    const url = new URL(request.url);
    if (url.pathname === "/salud") {
      const est = this.cargar();
      const P = est.tablas.TablaPedidos;
      const C = est.tablas.TablaContactosInv; const hc = C ? C.datos[0].map((x) => String(x)) : []; const it = hc.map((x) => x.toLowerCase()).indexOf("token");
      return json({ ok: true, columnasContactos: hc, conToken: C && it >= 0 ? C.datos.slice(1).filter((r) => String(r[it]).trim().length >= 24).length : 0, tablas: Object.fromEntries(Object.entries(est.tablas).map(([k, v]) => [k, String(v.datos[0].slice(0, 3)) + " (" + (v.datos.length - 1) + ")"])), hojas: Object.keys(est.hojas), pedidos: P ? P.datos.length - 1 : 0, contactos: est.tablas.TablaContactosInv ? est.tablas.TablaContactosInv.datos.length - 1 : 0, ultimaSincronizacion: est.meta.ultSync || "nunca" });
    }
    if (url.pathname === "/sincronizar") return this.sincronizar(await request.text());
    if (url.pathname === "/prueba-ia") {
      let pet = {}; try { pet = JSON.parse(await request.text()); } catch (e) {}
      if (!this.env.SYNC_KEY || pet.key !== this.env.SYNC_KEY) return json({ ok: false, error: "key" }, 403);
      const est = this.cargar(); const C = est.tablas.TablaContactosInv; const h = C.datos[0].map((x) => String(x).trim().toLowerCase());
      const fila = C.datos.find((r, i) => i > 0 && String(r[h.indexOf("nocliente")]).trim() === String(pet.no));
      if (!fila) return json({ ok: false, error: "cliente" });
      const s = "prueba" + crypto.randomUUID().replace(/-/g, "") + crypto.randomUUID().replace(/-/g, "");
      const S = est.tablas.TablaSeguridad; S.datos.push(["Sesion", String(pet.no), s, Date.now() + 120000, 0, "Activa", Date.now()]);
      const t0 = Date.now();
      const r = await this.leerOC({ c: String(fila[h.indexOf("token")]), s, archivo: pet.archivo, b64: pet.b64 });
      S.datos = S.datos.filter((x) => x[2] !== s);
      return json(Object.assign({ ms: Date.now() - t0 }, r));
    }
    return this.api(await request.text());
  }

  async api(texto) {
    const est = this.cargar();
    if (!est.tablas.TablaContactosInv || !est.hojas.Config) return json({ ok: false, error: "red", mensaje: "El portal se está preparando. Intente en unos minutos." });
    let pet = {};
    try { pet = JSON.parse(texto || "{}"); } catch (e) { return json({ ok: false, error: "peticion" }); }
    const accion = String(pet.accion || "").toLowerCase();
    if (accion === "exportar" || accion === "importar" || accion === "correo") return json({ ok: false, error: "peticion" });
    if (accion === "leeroc") return json(await this.leerOC(pet));

    // Corre el mismo script del Excel sobre la copia en memoria. Es síncrono: nadie más escribe mientras corre.
    const sucias = new Set();
    const respaldo = JSON.stringify({ tablas: est.tablas, hojas: est.hojas });
    const col = (tabla, nombre) => { const T = est.tablas[tabla]; return T ? T.datos[0].map((x) => String(x).trim().toLowerCase()).indexOf(nombre) : -1; };
    const libro = crearLibro(est, (nombre, celda) => {
      sucias.add(nombre);
      if (celda && (nombre === "TablaContactosInv" && celda.col === col(nombre, "portalbloqueado") || nombre === "TablaEquipo" && celda.col === col(nombre, "activo"))) {
        const T = est.tablas[nombre]; const tok = String(T.datos[celda.fila][col(nombre, "token")] || "");
        if (tok) { est.meta.bloqueos.push({ tabla: nombre, token: tok, col: T.datos[0][celda.col], valor: String(celda.valor) }); sucias.add("__meta"); }
      }
    });
    const semilla = [...crypto.getRandomValues(new Uint8Array(32))].map((b) => b.toString(16).padStart(2, "0")).join("");
    let salida;
    try {
      salida = portalApi(libro, texto, semilla);
    } catch (e) {
      const r = JSON.parse(respaldo); est.tablas = r.tablas; est.hojas = r.hojas;
      return json({ ok: false, error: "interno", mensaje: "Ocurrió un error. Intente de nuevo." });
    }
    // Tablas creadas por el script (Seguridad/Accesos la primera vez) quedan con su nombre final.
    for (const n of Object.keys(est.tablas)) if (n.startsWith("__tabla_")) delete est.tablas[n];
    this.mantenimiento(sucias);
    this.guardar([...sucias].map((n) => n));

    // Correos: se mandan desde ventas@ por el flujo de Power Automate, sin hacer esperar al usuario.
    if (salida.correos && salida.correos.length) {
      this.ctx.waitUntil(this.flujo({ accion: "correo", key: this.env.SYNC_KEY, correos: salida.correos, archivo: salida.archivo || "", b64: salida.archivo ? (pet.b64 || "") : "" }).catch(() => {}));
    }
    if (salida.bind) return json(await this.bind(salida.bind));
    return new Response(salida.respuesta, { headers: { "Content-Type": "application/json; charset=utf-8", ...CORS } });
  }

  // Lee una orden de compra (PDF o foto) con Workers AI y la convierte en renglones del catálogo del cliente.
  async leerOC(pet) {
    const est = this.cargar();
    let datos;
    try { datos = JSON.parse(portalApi(crearLibro(est, () => {}), JSON.stringify({ accion: "datos", c: pet.c, s: pet.s }), "0".repeat(64)).respuesta); } catch (e) { return { ok: false, error: "interno" }; }
    if (!datos.ok) return datos;
    if (datos.eq) {
      const c = (datos.clientes || []).find((x) => x.no === String(pet.no || ""));
      if (!c) return { ok: false, error: "ia", mensaje: "Elija primero el cliente." };
      datos = { ok: true, no: "EQ:" + c.no, productos: c.prods.concat(datos.lisas || []) };
    }
    const hoy = new Date().toISOString().slice(0, 10);
    this.usoIA = this.usoIA && this.usoIA.dia === hoy ? this.usoIA : { dia: hoy, n: {} };
    const n = (this.usoIA.n[datos.no] || 0) + 1; this.usoIA.n[datos.no] = n;
    if (n > 25) return { ok: false, error: "ia", mensaje: "Alcanzó el límite de lecturas automáticas de hoy. Capture su pedido a mano." };
    if (!this.env.AI) return { ok: false, error: "ia", mensaje: "La lectura automática no está disponible." };
    const nombre = String(pet.archivo || "oc.pdf"); const ext = (nombre.split(".").pop() || "").toLowerCase();
    let bytes; try { const b = atob(String(pet.b64 || "")); bytes = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) bytes[i] = b.charCodeAt(i); } catch (e) { return { ok: false, error: "ia", mensaje: "No pude abrir el archivo." }; }
    if (bytes.length < 100 || bytes.length > 6 * 1024 * 1024) return { ok: false, error: "ia", mensaje: "El archivo está vacío o es demasiado grande." };
    let texto = "";
    try {
      if (["png", "jpg", "jpeg", "webp"].includes(ext)) {
        const pide = { messages: [{ role: "user", content: "Transcribe completo y en orden el texto de esta orden de compra: encabezado (número de orden, fecha, cliente) y cada renglón de la tabla de productos con código, descripción, cantidad y unidad. Solo transcribe, no resumas." }], image: [...bytes], max_tokens: 2048 };
        let r;
        try { r = await this.env.AI.run("@cf/meta/llama-3.2-11b-vision-instruct", pide); }
        catch (e) { if (/agree/i.test(String(e && e.message))) { await this.env.AI.run("@cf/meta/llama-3.2-11b-vision-instruct", { prompt: "agree" }); r = await this.env.AI.run("@cf/meta/llama-3.2-11b-vision-instruct", pide); } else throw e; }
        texto = String((r && (r.response || r.description)) || "");
      } else {
        const tipos = { pdf: "application/pdf", xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", xls: "application/vnd.ms-excel", docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" };
        const r = await this.env.AI.toMarkdown([{ name: nombre, blob: new Blob([bytes], { type: tipos[ext] || "application/octet-stream" }) }]);
        texto = String((r && r[0] && r[0].data) || "");
      }
    } catch (e) { return { ok: false, error: "ia", mensaje: "No pude leer el archivo automáticamente. Capture su pedido a mano.", detalle: String(e && e.message || e).slice(0, 200) }; }
    texto = texto.replace(/\s+\n/g, "\n").slice(0, 14000);
    if (texto.replace(/\W/g, "").length < 20) return { ok: false, error: "ia", mensaje: "El archivo parece ser una imagen escaneada sin texto. Suba una foto clara (JPG/PNG) o capture a mano." };
    const prods = datos.productos || [];
    // 1) La IA solo extrae los renglones de la OC (descripción, cantidad, unidad).
    const esquema = { type: "object", properties: { oc: { type: "string" }, fecha_requerida: { type: "string" }, renglones: { type: "array", items: { type: "object", properties: { codigo: { type: "string" }, descripcion: { type: "string" }, cantidad: { type: "number" }, unidad: { type: "string" } }, required: ["descripcion", "cantidad", "unidad"] } } }, required: ["oc", "renglones"] };
    const sistema = "Extraes datos de órdenes de compra de empaques. Devuelve: oc = solo el número o folio de la orden (por ejemplo 'OC-58213' o '4471'), sin nombre de empresa; fecha_requerida = fecha de entrega solicitada en formato AAAA-MM-DD (vacío si no hay); renglones = cada producto pedido con su código si lo trae, descripción completa tal como viene (incluye medidas), cantidad numérica y unidad tal como viene (pzas, cajas, millares, paquetes, etc.). No incluyas notas, totales, impuestos ni direcciones. Responde solo JSON.";
    let out;
    try {
      const r = await this.env.AI.run("@cf/meta/llama-3.3-70b-instruct-fp8-fast", { messages: [{ role: "system", content: sistema }, { role: "user", content: texto }], response_format: { type: "json_schema", json_schema: esquema }, max_tokens: 1500, temperature: 0 });
      out = r && r.response; if (typeof out === "string") out = JSON.parse(out.replace(/^```(json)?|```$/g, ""));
    } catch (e) { return { ok: false, error: "ia", mensaje: "No pude interpretar la orden de compra. Capture su pedido a mano.", detalle: String(e && e.message || e).slice(0, 200) }; }
    // 2) El sistema relaciona cada renglón con el catálogo del cliente (medidas + palabras clave).
    const norm = (t) => String(t || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
    const medidas = (t) => { const m = norm(t).replace(/,/g, ".").match(/\d+(?:\.\d+)?\s*(?:x\s*\d+(?:\.\d+)?){1,2}/g) || []; return m.map((x) => x.replace(/\s/g, "").split("x").map(Number).sort((a, b) => a - b).join("x")); };
    const palabras = (t) => new Set(norm(t).split(/[^a-z0-9]+/).filter((w) => w.length >= 3 && !/^\d+$/.test(w) && !["con", "para", "papel", "grs", "pzas", "pzs", "impresion", "tinta"].includes(w)));
    const idx = prods.map((p) => ({ p, med: medidas(p.d), pal: palabras(p.c + " " + p.d) }));
    const items = []; const otros = [];
    for (const r0 of (out && Array.isArray(out.renglones) ? out.renglones : []).slice(0, 40)) {
      const desc = String(r0.descripcion || ""); const cod = String(r0.codigo || "").trim().toUpperCase();
      const q0 = Number(r0.cantidad) || 0; const un = norm(r0.unidad);
      if (q0 <= 0) continue;
      let mejor = null, pts = 0;
      for (const x of idx) {
        let s = 0;
        if (cod && String(x.p.c).toUpperCase() === cod) s += 100;
        const md = medidas(desc); if (md.length && x.med.length) { if (md.some((m) => x.med.includes(m))) s += 50; else s -= 20; }
        const pw = palabras(desc); let comun = 0; pw.forEach((w) => { if (x.pal.has(w)) comun++; }); s += comun * 6;
        if (/lisa/.test(norm(desc)) !== /lisa/.test(norm(x.p.d))) s -= 15;
        if (s > pts) { pts = s; mejor = x.p; }
      }
      const texto0 = (desc + " · " + q0 + " " + (r0.unidad || "")).slice(0, 140);
      if (!mejor || pts < 30) { otros.push(texto0); continue; }
      const enCajas = /caj|cj|box/.test(un); const enMillar = /millar|mil\b/.test(un);
      const uP = norm(mejor.u); let q = q0;
      if (enMillar) q = q0 * 1000;
      if (enCajas && !uP.startsWith("caj")) { if (mejor.f) q = q0 * mejor.f; else { otros.push(mejor.c + ": la OC pide " + q0 + " " + (r0.unidad || "cajas") + "; indique la cantidad en " + mejor.u + "s"); continue; } }
      if (!enCajas && uP.startsWith("caj") && /pz|pieza|bolsa/.test(un)) { const f = Number((String(mejor.d).match(/(\d{2,5})\s*(pz|pzas|pzs)\b/i) || [])[1]) || 0; if (f) q = Math.ceil(q0 / f); else { otros.push(mejor.c + ": la OC pide " + q0 + " " + r0.unidad + "; indique la cantidad en cajas"); continue; } }
      q = Math.round(q);
      const ya = items.find((x) => x.c === mejor.c); if (ya) ya.q += q; else items.push({ c: mejor.c, q, txt: texto0 });
    }
    const f = String((out && out.fecha_requerida) || "").match(/^\d{4}-\d{2}-\d{2}$/) ? out.fecha_requerida : "";
    return { ok: true, oc: ((String((out && out.oc) || "").match(/[A-Za-z]{0,5}[-\s]?\d[\w\-\/]*/) || [""])[0]).trim().slice(0, 40), fecha: f, items, otros };
  }

  async flujo(cuerpo) {
    const r = await fetch(this.env.FLOW_URL, { method: "POST", headers: { "Content-Type": "text/plain" }, body: JSON.stringify(cuerpo) });
    const t = await r.text();
    let j; try { j = JSON.parse(t); if (typeof j === "string") j = JSON.parse(j); } catch (e) { j = { ok: false, error: "flujo", detalle: t.slice(0, 300) }; }
    return j;
  }

  async bind(filtro) {
    const k = String(this.env.BIND_KEY || "");
    if (!k) return { ok: false, error: "bind", mensaje: "Falta la llave de Bind." };
    const auth = /^bearer /i.test(k) ? k : "Bearer " + k;
    const base = "https://api.bind.com.mx/api/Invoices";
    const b64 = (buf) => { const u = new Uint8Array(buf); let s = ""; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); };
    try {
      const r = await fetch(base + "?$top=5&$filter=" + encodeURIComponent(filtro), { headers: { Authorization: auth } });
      if (!r.ok) return { ok: false, f: "", lista: [], mensaje: "Bind no respondió (" + r.status + ")." };
      const lista = ((await r.json()).value) || [];
      if (!lista.length) return { ok: false, f: "", lista: [] };
      const v = lista[0];
      const [pdf, xml] = await Promise.all([fetch(base + "/" + v.ID + "/pdf", { headers: { Authorization: auth } }), fetch(base + "/" + v.ID + "/xml", { headers: { Authorization: auth } })]);
      return { ok: pdf.ok && xml.ok, f: String(v.Serie || "") + String(v.Number ?? ""), uuid: v.UUID || "", lista, pdf: pdf.ok ? b64(await pdf.arrayBuffer()) : "", xml: xml.ok ? b64(await xml.arrayBuffer()) : "" };
    } catch (e) {
      return { ok: false, f: "", lista: [], mensaje: "No se pudo conectar con Bind." };
    }
  }

  // Excel -> base de datos (catálogos, inventario, estado de cuenta, equipo, pedidos nuevos hechos fuera del portal)
  // Base de datos -> Excel (tabla de pedidos completa, bitácora de accesos, bloqueos)
  async sincronizar(texto) {
    let pet = {}; try { pet = JSON.parse(texto || "{}"); } catch (e) {}
    if (!this.env.SYNC_KEY || String(pet.key || "") !== this.env.SYNC_KEY) return json({ ok: false, error: "key" }, 403);
    const ex = await this.flujo({ accion: "exportar", key: this.env.SYNC_KEY });
    if (!ex || !ex.ok) return json({ ok: false, paso: "exportar", detalle: ex });
    const est = this.cargar();
    const sucias = new Set(["__meta"]);
    for (const [k, n] of Object.entries(MAESTRAS)) if (Array.isArray(ex[k]) && ex[k].length) { est.tablas[n] = { hoja: HOJA_DE[n] || n, datos: ex[k] }; sucias.add(n); }
    for (const [k, n] of Object.entries(HOJAS_MAESTRAS)) if (Array.isArray(ex[k]) && ex[k].length) { est.hojas[n] = ex[k]; sucias.add("hoja:" + n); }

    // Pedidos: la primera vez se importan todos; después solo los hechos fuera del portal (sin IdBD).
    const encX = (ex.encabezado || []).map((x) => String(x));
    if (!est.tablas.TablaPedidos) { est.tablas.TablaPedidos = { hoja: "Pedidos", datos: [encX.slice()] }; }
    const P = est.tablas.TablaPedidos;
    encX.forEach((h) => { if (!P.datos[0].map((x) => String(x).toLowerCase()).includes(h.toLowerCase())) { P.datos[0].push(h); P.datos.slice(1).forEach((r) => r.push("")); } });
    const hP = P.datos[0].map((x) => String(x).toLowerCase());
    const yaFolioCod = new Set(P.datos.slice(1).map((r) => String(r[0]).trim() + "|" + String(r[hP.indexOf("codigo")]).trim() + "|" + String(r[hP.indexOf("cantidad")])));
    let nuevos = 0;
    for (const f of ex.nuevos || []) {
      const fila = P.datos[0].map((h) => { const k = encX.findIndex((x) => x.toLowerCase() === String(h).toLowerCase()); return k >= 0 ? f[k] : ""; });
      const clave = String(fila[0]).trim() + "|" + String(fila[hP.indexOf("codigo")]).trim() + "|" + String(fila[hP.indexOf("cantidad")]);
      if (yaFolioCod.has(clave)) continue;
      P.datos.push(fila); yaFolioCod.add(clave); nuevos++;
    }
    if (P.datos.length < 2) P.datos.push(P.datos[0].map(() => ""));
    sucias.add("TablaPedidos");
    this.mantenimiento(sucias);

    // Bloqueos pendientes: se vuelven a aplicar sobre la copia nueva hasta que el Excel los tenga.
    const pend = [];
    for (const b of est.meta.bloqueos || []) {
      const T = est.tablas[b.tabla]; if (!T) continue;
      const h = T.datos[0].map((x) => String(x).trim().toLowerCase()); const it = h.indexOf("token"), ic = h.indexOf(String(b.col).toLowerCase());
      const fila = T.datos.find((r, i) => i > 0 && String(r[it]).trim() === b.token);
      if (!fila || ic < 0) continue;
      if (String(fila[ic]) === b.valor) continue;
      fila[ic] = b.valor; pend.push(b);
    }
    est.meta.bloqueos = pend;
    const A = est.tablas.TablaAccesos;
    const accN = A ? A.datos.slice(1).filter((r) => Number(r[6]) > Number(est.meta.ultMarcaAcc || 0)) : [];
    this.guardar([...sucias]);

    const filas = P.datos.slice(1).filter((r) => String(r[0]).trim() !== "");
    const im = await this.flujo({ accion: "importar", key: this.env.SYNC_KEY, encabezado: P.datos[0], filas, accesos: accN, bloqueos: pend });
    if (im && im.ok) {
      if (accN.length) est.meta.ultMarcaAcc = Math.max(...accN.map((r) => Number(r[6]) || 0));
      est.meta.ultSync = new Date().toISOString();
      this.guardar(["__meta"]);
    }
    return json({ ok: !!(im && im.ok), nuevos, pedidos: filas.length, importar: im });
  }
}
