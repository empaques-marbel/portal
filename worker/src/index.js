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
    return this.api(await request.text());
  }

  async api(texto) {
    const est = this.cargar();
    if (!est.tablas.TablaContactosInv || !est.hojas.Config) return json({ ok: false, error: "red", mensaje: "El portal se está preparando. Intente en unos minutos." });
    let pet = {};
    try { pet = JSON.parse(texto || "{}"); } catch (e) { return json({ ok: false, error: "peticion" }); }
    const accion = String(pet.accion || "").toLowerCase();
    if (accion === "exportar" || accion === "importar" || accion === "correo") return json({ ok: false, error: "peticion" });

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
