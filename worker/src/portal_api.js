// Generado desde portal_api.ts (Office Script "Portal API"). No editar a mano.
const ExcelScript = { SheetVisibility: { hidden: "hidden", visible: "visible" }, ClearApplyTo: { contents: "contents" } };
function main(wb, peticion, semilla) {
    const ahora = Date.now();
    const correos = [];
    let archivo = "";
    let bind = "";
    const fin = (r) => ({ respuesta: JSON.stringify(r), correos: correos, archivo: archivo, bind: bind });
    const cfv = wb.getWorksheet("Config").getUsedRange().getValues();
    const cfg = (k) => { for (let i = 0; i < cfv.length; i++) {
        if (String(cfv[i][0]).trim().toLowerCase() === k.toLowerCase()) {
            return String(cfv[i][1]).trim();
        }
    } return ""; };
    const modoPrueba = !cfg("ModoPrueba").toLowerCase().startsWith("n");
    const correoPrueba = cfg("CorreoPrueba");
    const cob = cfg("CorreoCobranza");
    const logi = cfg("CorreoLogistica");
    const prodMail = cfg("CorreoProduccion");
    const alertas = cfg("CorreoAlertas") || "ventas@marbel.mx";
    const esc = (s) => s.split("&").join("&amp;").split("<").join("&lt;").split(">").join("&gt;").split("\"").join("&quot;");
    const num = (n) => String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
    const mx = new Date(ahora - 6 * 3600000);
    const p2 = (n) => String(n).padStart(2, "0");
    const fechaTxt = p2(mx.getUTCDate()) + "/" + p2(mx.getUTCMonth() + 1) + "/" + mx.getUTCFullYear() + " " + p2(mx.getUTCHours()) + ":" + p2(mx.getUTCMinutes());
    const aMs = (v) => { if (typeof v === "number") {
        return (v - 25569) * 86400000;
    } const m = String(v).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/); return m ? Date.UTC(Number(m[3]), Number(m[2]) - 1, Number(m[1])) : 0; };
    const meses = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
    const fCorta = (ms) => { if (!ms) {
        return "";
    } const d = new Date(ms); return d.getUTCDate() + " " + meses[d.getUTCMonth()] + " " + d.getUTCFullYear(); };
    let hex = String(semilla || "").replace(/[^0-9a-fA-F]/g, "").toLowerCase();
    while (hex.length < 64) {
        hex += Math.floor(Math.random() * 16).toString(16);
    }
    const hoja = (nombre, tabla, enc) => { let t = wb.getTable(tabla); if (!t) {
        let ws = wb.getWorksheet(nombre);
        if (!ws) {
            ws = wb.addWorksheet(nombre);
        }
        const r = ws.getRangeByIndexes(0, 0, 1, enc.length);
        r.setValues([enc]);
        t = ws.addTable(r.getAddress(), true);
        t.setName(tabla);
        ws.setVisibility(ExcelScript.SheetVisibility.hidden);
    } return t; };
    const tSeg = hoja("Seguridad", "TablaSeguridad", ["Tipo", "NoCliente", "Valor", "Expira", "Intentos", "Estado", "Creado"]);
    const tAcc = hoja("Accesos", "TablaAccesos", ["Fecha", "NoCliente", "Cliente", "Accion", "Resultado", "Detalle", "Marca"]);
    const seg = tSeg.getRange().getValues();
    const acc = tAcc.getRange().getValues();
    const bitacora = (no, cli, accion, res, det) => { const f = [fechaTxt, no, cli, accion, res, det.slice(0, 200), ahora]; if (acc.length === 2 && String(acc[1][0]) === "" && String(acc[1][6]) === "") {
        tAcc.getRange().getRow(1).setValues([f]);
        acc[1] = f;
    }
    else {
        tAcc.addRow(-1, f);
        acc.push(f);
    } };
    const guardarSeg = (f) => { for (let i = 1; i < seg.length; i++) {
        if (String(seg[i][0]) === "" || Number(seg[i][3]) < ahora - 86400000) {
            tSeg.getRange().getRow(i).setValues([f]);
            seg[i] = f;
            return;
        }
    } tSeg.addRow(-1, f); seg.push(f); };
    const celdaSeg = (i, j, v) => { tSeg.getRange().getCell(i, j).setValue(v); seg[i][j] = v; };
    let p = { accion: "", c: "" };
    try {
        p = JSON.parse(String(peticion || "{}"));
    }
    catch (e) {
        return fin({ ok: false, error: "peticion" });
    }
    const accion = String(p.accion || "").toLowerCase();
    if (accion === "correo" || accion === "exportar" || accion === "importar") {
        let sk = cfg("SyncKey");
        if (sk === "" && String(p.key || "").length >= 30 && accion === "exportar") {
            sk = String(p.key);
            wb.getWorksheet("Config").getRangeByIndexes(cfv.length, 0, 1, 3).setValues([["SyncKey", sk, "Clave de sincronización con la base de datos (la registró el sistema). No compartir."]]);
        }
        if (sk.length < 20 || String(p.key || "") !== sk) {
            return fin({ ok: false, error: "key" });
        }
        if (accion === "correo") {
            (Array.isArray(p.correos) ? p.correos : []).slice(0, 20).forEach(c => { correos.push({ para: String(c.para || ""), cc: String(c.cc || ""), responder: String(c.responder || ""), asunto: String(c.asunto || ""), cuerpo: String(c.cuerpo || "") }); });
            archivo = String(p.archivo || "");
            return fin({ ok: true });
        }
        const tPe = wb.getTable("TablaPedidos");
        if (tPe.getHeaderRowRange().getValues()[0].map(x => String(x).trim().toLowerCase()).indexOf("idbd") < 0) {
            tPe.addColumn(-1, undefined, "IdBD");
        }
        const pe = tPe.getRange().getValues();
        const hpe = pe[0].map(x => String(x).trim());
        const iId = hpe.map(x => x.toLowerCase()).indexOf("idbd");
        if (accion === "exportar") {
            const vals = (n) => { const t = wb.getTable(n); return t ? t.getRange().getValues() : []; };
            const hojaV = (n) => { const w = wb.getWorksheet(n); if (!w) {
                return [];
            } const u = w.getUsedRange(); return u ? u.getValues() : []; };
            const nuevos = pe.slice(1).filter(r => String(r[iId]).trim() === "" && String(r[0]).trim() !== "");
            const partes = ["\"ok\":true"];
            [["config", "Config"], ["existencias", "Existencias"]].forEach(x => { partes.push("\"" + x[0] + "\":" + JSON.stringify(hojaV(x[1]))); });
            [["contactos", "TablaContactosInv"], ["productos", "TablaProductos"], ["edo", "TablaEdoCuenta"], ["equipo", "TablaEquipo"], ["produccion", "TablaProduccion"]].forEach(x => { partes.push("\"" + x[0] + "\":" + JSON.stringify(vals(x[1]))); });
            partes.push("\"encabezado\":" + JSON.stringify(hpe));
            partes.push("\"nuevos\":" + JSON.stringify(nuevos));
            return { respuesta: "{" + partes.join(",") + "}", correos: correos, archivo: archivo, bind: bind };
        }
        const enc = (Array.isArray(p.encabezado) ? p.encabezado : []).map(x => String(x).trim().toLowerCase());
        const filas = Array.isArray(p.filas) ? p.filas : [];
        if (enc.length === 0 || enc.indexOf("folio") < 0) {
            return fin({ ok: false, error: "importar" });
        }
        const conId = pe.slice(1).filter(r => String(r[iId]).trim() !== "").length;
        if (filas.length < conId * 0.8) {
            return fin({ ok: false, error: "importar", mensaje: "La base de datos trae menos pedidos que el Excel; no se sobrescribe." });
        }
        const kF = enc.indexOf("folio"), kC = enc.indexOf("codigo"), kQ = enc.indexOf("cantidad");
        const hl = hpe.map(x => x.toLowerCase());
        const yaEn = new Set();
        filas.forEach(f => { yaEn.add(String(f[kF]).trim() + "|" + String(f[kC]).trim() + "|" + String(f[kQ])); });
        const conservar = pe.slice(1).filter(r => String(r[iId]).trim() === "" && String(r[0]).trim() !== "" && !yaEn.has(String(r[hl.indexOf("folio")]).trim() + "|" + String(r[hl.indexOf("codigo")]).trim() + "|" + String(r[hl.indexOf("cantidad")])));
        const salidaF = filas.map(f => hpe.map(h => { const k = enc.indexOf(h.toLowerCase()); return k >= 0 && f[k] !== undefined && f[k] !== null ? f[k] : ""; }));
        conservar.forEach(r => { salidaF.push(r); });
        const nr = tPe.getRowCount();
        if (nr > 0) {
            tPe.deleteRowsAt(0, nr);
        }
        for (let i = 0; i < salidaF.length; i += 500) {
            tPe.addRows(-1, salidaF.slice(i, i + 500));
        }
        const accN = Array.isArray(p.accesos) ? p.accesos : [];
        if (accN.length > 0) {
            const filasA = accN.map(r => { const g = r.slice(0, 7); while (g.length < 7) {
                g.push("");
            } return g; });
            if (acc.length === 2 && String(acc[1][0]) === "" && String(acc[1][6]) === "") {
                tAcc.getRange().getRow(1).setValues([filasA[0]]);
                filasA.shift();
            }
            if (filasA.length > 0) {
                tAcc.addRows(-1, filasA);
            }
        }
        let nb = 0;
        (Array.isArray(p.bloqueos) ? p.bloqueos : []).forEach(b => { const t = wb.getTable(String(b.tabla)); if (!t) {
            return;
        } const v = t.getRange().getValues(); const h = v[0].map(x => String(x).trim().toLowerCase()); const it = h.indexOf("token"); const ic = h.indexOf(String(b.col).toLowerCase()); if (it < 0 || ic < 0) {
            return;
        } for (let i = 1; i < v.length; i++) {
            if (String(v[i][it]).trim() === String(b.token)) {
                t.getRange().getCell(i, ic).setValue(String(b.valor));
                nb++;
            }
        } });
        return fin({ ok: true, mensaje: salidaF.length + " pedidos, " + accN.length + " accesos, " + nb + " bloqueos" });
    }
    const tk = String(p.c || "").trim();
    const finE = (r) => ({ respuesta: JSON.stringify(r), correos: correos, archivo: archivo, bind: bind });
    const LOGO = "data:image/png;base64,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";
    const tEq = hoja("Equipo", "TablaEquipo", ["Nombre", "Correo", "Area", "Token", "Activo"]);
    let eqv = tEq.getRange().getValues();
    if (eqv.length === 2 && String(eqv[1][1]).trim() === "" && String(eqv[1][0]).trim() === "") {
        const abc = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789";
        let hk = 0;
        const tok = () => { let t = ""; for (let j = 0; j < 32; j++) {
            const hv = parseInt(hex.charAt(hk % 64), 16);
            hk++;
            t += abc.charAt((Math.floor(Math.random() * abc.length) + hv * 7) % abc.length);
        } return t; };
        const base = [["Enrique Díaz", "enrique@marbel.mx", "Dirección"], ["Jacob", "planning@marbel.mx", "Almacén"], ["Logística", "logisticaoro@marbel.mx", "Logística"], ["Cobranza", "facturas@marbel.mx", "Cobranza"], ["Ana", "ventas@marbel.mx", "Cobranza"], ["Leo", "ventas2@marbel.mx", "Cobranza"], ["Producción", "produccion@marbel.mx", "Producción"]];
        const filasEq = base.map(b => [b[0], b[1], b[2], tok(), "Sí"]);
        tEq.getRange().getRow(1).setValues([filasEq[0]]);
        tEq.addRows(-1, filasEq.slice(1));
        eqv = tEq.getRange().getValues();
    }
    let ei = -1;
    if (tk.length >= 24 && /^[A-Za-z0-9]+$/.test(tk)) {
        for (let i = 1; i < eqv.length; i++) {
            if (String(eqv[i][3]).trim() === tk && !String(eqv[i][4]).trim().toLowerCase().startsWith("n")) {
                ei = i;
            }
        }
    }
    if (ei >= 0) {
        const eNom = String(eqv[ei][0]).trim();
        const eMail = String(eqv[ei][1]).trim();
        const eArea = String(eqv[ei][2]).trim().toLowerCase();
        const eNo = "EQ-" + eMail.split("@")[0];
        const puede = (a) => eArea.indexOf("direc") >= 0 || eArea.indexOf(a) >= 0;
        const maskE = (m) => { const a = m.split("@"); return a.length === 2 ? a[0].slice(0, 2) + "*****@" + a[1] : ""; };
        const fallaE = (det) => {
            bitacora(eNo, eNom, accion, "Fallido", det);
            let n = 0;
            acc.forEach(r => { if (String(r[1]) === eNo && String(r[4]) === "Fallido" && Number(r[6]) > ahora - 86400000) {
                n++;
            } });
            if (n >= 10) {
                tEq.getRange().getCell(ei, 4).setValue("No (bloqueado)");
                bitacora(eNo, eNom, "bloqueo", "Bloqueado", "10 intentos fallidos en 24 h");
                correos.push({ para: alertas, cc: "", responder: alertas, asunto: "ALERTA panel de operación: acceso bloqueado - " + eNom, cuerpo: "<p>La liga del panel de <b>" + esc(eNom) + "</b> (" + esc(eMail) + ") se bloqueó por 10 intentos fallidos en 24 horas. Para reactivarla escriba \"Sí\" en la columna Activo de la hoja Equipo; si cree que la liga se filtró, cambie también su Token.</p>" });
            }
        };
        if (accion === "codigo") {
            let n = 0;
            for (let i = 1; i < seg.length; i++) {
                if (String(seg[i][0]) === "Codigo" && String(seg[i][1]) === eNo && Number(seg[i][6]) > ahora - 3600000) {
                    n++;
                }
            }
            if (n >= 5) {
                fallaE("Demasiadas solicitudes de código");
                return finE({ ok: false, error: "limite", mensaje: "Se solicitaron demasiados códigos. Intente de nuevo en una hora." });
            }
            for (let i = 1; i < seg.length; i++) {
                if (String(seg[i][0]) === "Codigo" && String(seg[i][1]) === eNo && String(seg[i][5]) === "Pendiente") {
                    celdaSeg(i, 5, "Reemplazado");
                }
            }
            const codigo = String(parseInt(hex.slice(0, 8), 16) % 1000000).padStart(6, "0");
            guardarSeg(["Codigo", eNo, codigo, ahora + 600000, 0, "Pendiente", ahora]);
            bitacora(eNo, eNom, accion, "OK", "Código enviado a " + maskE(eMail));
            correos.push({ para: eMail, cc: "", responder: alertas, asunto: "Su código de acceso: " + codigo + " - Panel de operación Marbel", cuerpo: "<table width=\"100%\" cellpadding=\"0\" cellspacing=\"0\" style=\"background:#F3F5F8;padding:24px 0;font-family:Montserrat,Segoe UI,Arial,sans-serif\"><tr><td align=\"center\"><table width=\"520\" cellpadding=\"0\" cellspacing=\"0\" style=\"max-width:520px;background:#FFFFFF;border-radius:14px\"><tr><td style=\"background:#002856;padding:20px 28px;border-radius:14px 14px 0 0;color:#FFFFFF;font-size:15px;font-weight:700;letter-spacing:4px\">MARBEL · OPERACIÓN</td></tr><tr><td style=\"padding:26px 28px;color:#374151;font-size:14px;line-height:1.5\">Hola " + esc(eNom) + ", su código para entrar al panel de operación es:<div style=\"margin:16px 0;font-size:34px;font-weight:700;letter-spacing:10px;color:#002856\">" + codigo + "</div>Vence en 10 minutos. Si usted no lo solicitó, avise a Dirección.</td></tr></table></td></tr></table>" });
            return finE({ ok: true, enviadoA: maskE(eMail) });
        }
        if (accion === "verificar") {
            const cod = String(p.codigo || "").replace(/\D/g, "");
            let k = -1;
            for (let i = 1; i < seg.length; i++) {
                if (String(seg[i][0]) === "Codigo" && String(seg[i][1]) === eNo && String(seg[i][5]) === "Pendiente") {
                    k = i;
                }
            }
            if (k < 0 || Number(seg[k][3]) < ahora) {
                fallaE("Código vencido o inexistente");
                return finE({ ok: false, error: "vencido", mensaje: "El código venció. Solicite uno nuevo." });
            }
            if (String(seg[k][2]).padStart(6, "0") !== cod) {
                const it = Number(seg[k][4]) + 1;
                celdaSeg(k, 4, it);
                if (it >= 5) {
                    celdaSeg(k, 5, "Agotado");
                }
                fallaE("Código incorrecto (intento " + it + ")");
                return finE({ ok: false, error: it >= 5 ? "vencido" : "codigo", mensaje: it >= 5 ? "Demasiados intentos. Solicite un código nuevo." : "Código incorrecto. Le quedan " + (5 - it) + " intento(s)." });
            }
            celdaSeg(k, 5, "Usado");
            const dias = p.recordar ? 30 : 1;
            const s = hex.slice(8, 64);
            guardarSeg(["Sesion", eNo, s, ahora + dias * 86400000, 0, "Activa", ahora]);
            bitacora(eNo, eNom, accion, "OK", "Sesión de " + dias + " día(s)");
            return finE({ ok: true, s: s, dias: dias });
        }
        let sesOk = false;
        {
            const s = String(p.s || "");
            if (s.length >= 40) {
                for (let i = 1; i < seg.length; i++) {
                    if (String(seg[i][0]) === "Sesion" && String(seg[i][1]) === eNo && String(seg[i][2]) === s && String(seg[i][5]) === "Activa" && Number(seg[i][3]) > ahora) {
                        sesOk = true;
                    }
                }
            }
        }
        if (!sesOk) {
            bitacora(eNo, eNom, accion, "Sesión", "Sesión vencida o inválida");
            return finE({ ok: false, error: "sesion" });
        }
        if (accion === "salir") {
            for (let i = 1; i < seg.length; i++) {
                if (String(seg[i][0]) === "Sesion" && String(seg[i][2]) === String(p.s)) {
                    celdaSeg(i, 5, "Cerrada");
                }
            }
            bitacora(eNo, eNom, accion, "OK", "");
            return finE({ ok: true });
        }
        const tP = wb.getTable("TablaPedidos");
        {
            const hh = tP.getHeaderRowRange().getValues()[0].map(x => String(x).trim().toLowerCase());
            ["CantidadSurtida", "FechaSurtido", "SurtidoPor", "FechaEntrega", "AvisoEntrega", "LiberadoPor", "PackingList", "Factura", "DocsImpresos", "OCProg"].forEach(c => { if (hh.indexOf(c.toLowerCase()) < 0) {
                tP.addColumn(-1, undefined, c);
            } });
        }
        const rgP = tP.getRange();
        const pd = rgP.getValues();
        const hp = pd[0].map(x => String(x).trim().toLowerCase());
        const q = (k) => hp.indexOf(k);
        const sv = (i, k) => String(pd[i][q(k)] == null ? "" : pd[i][q(k)]).trim();
        const pon = (i, k, v) => { rgP.getCell(i, q(k)).setValue(v); pd[i][q(k)] = v; };
        const hoyC = fechaTxt.slice(0, 10);
        const firma = eNom + " · " + fechaTxt;
        const tc = wb.getTable("TablaContactosInv");
        const cv = tc.getRange().getValues();
        const hc = cv[0].map(x => String(x).trim().toLowerCase());
        const venc = new Map();
        const ccor = new Map();
        for (let i = 1; i < cv.length; i++) {
            const nn = String(cv[i][hc.indexOf("nocliente")]).trim();
            if (nn === "") {
                continue;
            }
            if (hc.indexOf("cobranzavencida") >= 0 && String(cv[i][hc.indexOf("cobranzavencida")]).trim().toLowerCase().startsWith("s")) {
                venc.set(nn, true);
            }
            if (hc.indexOf("correocompras") >= 0) {
                ccor.set(nn, String(cv[i][hc.indexOf("correocompras")]).trim());
            }
        }
        const antes = (e) => { const x = e.toLowerCase(); return x === "" || x === "recibido" || x === "producido"; };
        const activo = (e) => { const x = e.toLowerCase(); return x !== "embarcado" && x !== "cancelado" && x !== "entregado"; };
        const filasDe = (fo) => { const r = []; for (let i = 1; i < pd.length; i++) {
            if (sv(i, "folio").toUpperCase() === fo) {
                r.push(i);
            }
        } return r; };
        const fo = String(p.folio || "").trim().toUpperCase().slice(0, 12);
        const tPr = wb.getTable("TablaProductos");
        const pv = tPr.getRange().getValues();
        const hpr = pv[0].map(x => String(x).trim().toLowerCase());
        const iFE = hpr.indexOf("factorempaque");
        const factor = (cod, desc, uni) => { if (iFE >= 0) {
            for (let i = 1; i < pv.length; i++) {
                if (String(pv[i][0]).trim().toUpperCase() === cod.toUpperCase()) {
                    const f = Number(pv[i][iFE]);
                    if (f > 1) {
                        return f;
                    }
                }
            }
        } const u = uni.toLowerCase(); if (u.startsWith("bolsa") || u.startsWith("pieza")) {
            const m = desc.match(/C\s*\/\s*(\d{2,5})/i);
            if (m) {
                return Number(m[1]);
            }
        } return 0; };
        const fTxt = (v) => { if (typeof v === "number") {
            return fCorta(aMs(v));
        } const s = String(v).trim(); const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) {
            return fCorta(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
        } const m2 = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); return m2 ? fCorta(Date.UTC(Number(m2[3]), Number(m2[2]) - 1, Number(m2[1]))) : s; };
        const cajaMail = (titulo, sub, cuerpoHtml, firmaV) => "<table width=\"100%\" cellpadding=\"0\" cellspacing=\"0\" style=\"background:#F3F5F8;padding:24px 0;font-family:Montserrat,Segoe UI,Arial,sans-serif\"><tr><td align=\"center\"><table width=\"640\" cellpadding=\"0\" cellspacing=\"0\" style=\"max-width:640px;background:#FFFFFF;border-radius:14px\"><tr><td style=\"background:#002856;padding:22px 28px;border-radius:14px 14px 0 0;color:#FFFFFF;font-size:16px;font-weight:700;letter-spacing:4px\">MARBEL</td></tr><tr><td style=\"padding:26px 28px 0\"><span style=\"display:inline-block;background:#EAF1FA;color:#002856;font-size:11px;font-weight:700;letter-spacing:1.5px;padding:5px 11px;border-radius:20px\">" + sub + "</span><h1 style=\"margin:14px 0 6px;font-size:22px;color:#111827\">" + titulo + "</h1></td></tr>" + cuerpoHtml + "<tr><td style=\"padding:22px 28px 26px;color:#111827;font-size:14px;font-weight:600;line-height:1.5\">Saludos,<br>" + esc(firmaV) + "<br><span style=\"color:#6B7280;font-weight:400\">Empaques Marbel</span></td></tr></table></td></tr></table>";
        const tablaMail = (fs) => { const td = "padding:10px 12px;border-bottom:1px solid #EEF1F5;font-size:14px;color:#111827"; const th = "padding:8px 12px;color:#7A8597;font-size:11px;font-weight:700;letter-spacing:1px;background:#F7F9FC;text-align:left"; return "<table width=\"100%\" cellpadding=\"0\" cellspacing=\"0\" style=\"border:1px solid #EEF1F5;border-radius:10px\"><tr><td style=\"" + th + "\">CÓDIGO</td><td style=\"" + th + "\">DESCRIPCIÓN</td><td style=\"" + th + ";text-align:right\">CANTIDAD</td></tr>" + fs.map(i => { const cant = Number(pd[i][q("cantidad")]) || 0; const f = factor(sv(i, "codigo"), sv(i, "descripcion"), sv(i, "unidad")); return "<tr><td style=\"" + td + ";font-weight:600;white-space:nowrap\">" + esc(sv(i, "codigo")) + "</td><td style=\"" + td + ";color:#4B5563\">" + esc(sv(i, "descripcion").slice(0, 90)) + "</td><td style=\"" + td + ";text-align:right;white-space:nowrap\">" + num(cant) + " " + esc(sv(i, "unidad").toLowerCase()) + (f > 0 ? " (" + num(Math.ceil(cant / f)) + " cajas)" : "") + "</td></tr>"; }).join("") + "</table>"; };
        const mandar = (i0, asunto, cuerpo) => { const no = sv(i0, "nocliente"); const correoCli = sv(i0, "correocliente") || ccor.get(no) || ""; const correoVend = sv(i0, "correovendedor") || "ventas@marbel.mx"; const ccs = []; [correoVend, cfg("CorreoCobranza"), cfg("CorreoLogistica")].forEach(x => { if (x !== "" && ccs.indexOf(x) < 0 && x !== correoCli) {
            ccs.push(x);
        } }); correos.push(modoPrueba ? { para: correoPrueba, cc: "", responder: correoVend, asunto: "[PRUEBA - iría a: " + (correoCli || "SIN CORREO") + " | CC: " + ccs.join(", ") + "] " + asunto, cuerpo: cuerpo } : { para: correoCli !== "" ? correoCli : correoVend, cc: ccs.join(";"), responder: correoVend, asunto: asunto, cuerpo: cuerpo }); return modoPrueba ? correoPrueba + " (modo prueba)" : (correoCli || correoVend); };
        const nega = (m) => { bitacora(eNo, eNom, accion, "Rechazado", (fo + " " + m).slice(0, 190)); return finE({ ok: false, error: "op", mensaje: m }); };
        if (accion !== "datos") {
            const permisos = [["liberar", "cobranza"], ["cancelar", "cobranza"], ["surtir", "almac"], ["packing", "almac"], ["factura", "cobranza"], ["facturada", "cobranza"], ["descarga", "almac|cobranza|log"], ["impresos", "almac"], ["programar", "log"], ["embarcar", "log"], ["producido", "producc"], ["ocprog", "venta|cobranza"], ["reporte", "almac|cobranza|log|producc|venta"]];
            let ok = false;
            let existe = false;
            permisos.forEach(x => { if (x[0] === accion) {
                existe = true;
                x[1].split("|").forEach(a => { if (puede(a)) {
                    ok = true;
                } });
            } });
            if (!existe) {
                return finE({ ok: false, error: "peticion" });
            }
            if (!ok) {
                return nega("Su área no tiene permiso para esta acción.");
            }
        }
        if (accion === "reporte") {
            const dI = Date.parse(String(p.desde || "") + "T00:00:00Z");
            const hI = Date.parse(String(p.hasta || "") + "T00:00:00Z");
            if (isNaN(dI) || isNaN(hI) || hI < dI) {
                return nega("Elija un rango de fechas válido.");
            }
            if (hI - dI > 400 * 86400000) {
                return nega("El rango máximo es de 13 meses.");
            }
            const campo = { solicitud: "fechasolicitud", requerida: "fecharequerida", embarque: "fechaembarque" }[String(p.campo || "embarque")] || "fechaembarque";
            const cols = ["folio", "fechasolicitud", "fecharequerida", "fechaembarque", "nocliente", "cliente", "occliente", "codigo", "descripcion", "cantidad", "unidad", "estatus", "factura", "guia", "vendedor", "ocprog"];
            const rep = [];
            for (let i = 1; i < pd.length && rep.length < 5000; i++) {
                if (sv(i, "folio") === "") {
                    continue;
                }
                const ms = aMs(pd[i][q(campo)]);
                if (!ms || ms < dI || ms > hI + 86399999) {
                    continue;
                }
                rep.push(cols.map(k => { if (q(k) < 0) {
                    return "";
                } const v = pd[i][q(k)]; if (k.startsWith("fecha")) {
                    const m2 = aMs(v);
                    return m2 ? new Date(m2).toISOString().slice(0, 10) : "";
                } if (k === "cantidad") {
                    return Number(v) || 0;
                } return String(v == null ? "" : v).trim(); }));
            }
            bitacora(eNo, eNom, accion, "OK", campo + " " + p.desde + " a " + p.hasta + " · " + rep.length);
            return finE({ ok: true, rep: rep });
        }
        if (accion === "descarga") {
            const fd = String((Array.isArray(p.facts) ? p.facts[0] : "") || "").trim().toUpperCase().replace(/\s+/g, "").slice(0, 20);
            const md = /^([A-Z]{0,5})-?(\d{1,10})$/.exec(fd);
            if (!md) {
                return nega("Escriba la factura como aparece en Bind, por ejemplo F19001.");
            }
            bind = "Serie eq '" + md[1] + "' and Number eq " + md[2];
            bitacora(eNo, eNom, accion, "OK", fd);
            return finE({ ok: true, f: fd });
        }
        const evE = wb.getWorksheet("Existencias").getUsedRange().getValues();
        const heE = evE[0].map(x => String(x).trim().toLowerCase());
        const ceE = (k) => { for (let j = 0; j < heE.length; j++) {
            if (heE[j].startsWith(k)) {
                return j;
            }
        } return -1; };
        const eCodE = ceE("código") >= 0 ? ceE("código") : ceE("codigo");
        const eNomE = ceE("nombre");
        const eUnE = ceE("unidad");
        const existI = new Map();
        for (let i = 1; i < evE.length; i++) {
            const c = String(evE[i][eCodE]).trim().toUpperCase();
            if (c !== "" && !existI.has(c)) {
                existI.set(c, i);
            }
        }
        const catalogoDe = (no) => { const out = []; const ya = new Set(); for (let i = 1; i < pv.length; i++) {
            if (String(pv[i][3]).trim() !== no || String(pv[i][5]).trim().toLowerCase().startsWith("s")) {
                continue;
            }
            const c = String(pv[i][0]).trim();
            if (c === "" || ya.has(c.toUpperCase())) {
                continue;
            }
            ya.add(c.toUpperCase());
            const k = existI.get(c.toUpperCase());
            const nom = k !== undefined ? String(evE[k][eNomE]).trim() || String(pv[i][1]) : String(pv[i][1]);
            const un = k !== undefined ? String(evE[k][eUnE]).trim().toLowerCase() || "pieza" : "pieza";
            out.push({ c: c, d: nom, u: un, f: factor(c, nom, un) });
        } return out; };
        const lisasCat = () => { const out = []; for (let i = 1; i < evE.length; i++) {
            const c = String(evE[i][eCodE]).trim();
            if (!/^LK/i.test(c)) {
                continue;
            }
            const nomL = String(evE[i][eNomE]).trim();
            if (!/super|gut+y|delivery|lunch/i.test(nomL) || /encerad/i.test(nomL) || !/bolsa/i.test(nomL) || /bobina|^\s*caja/i.test(nomL) || /^[^,]{3,40},\s*(bolsa|caja|papeleta)/i.test(nomL)) {
                continue;
            }
            out.push({ c: c, d: nomL, u: String(evE[i][eUnE]).trim().toLowerCase() || "caja", f: 0 });
        } out.sort((a, b) => a.d.localeCompare(b.d)); return out; };
        if (accion === "ocprog") {
            const no = String(p.no || "").trim();
            let fc = -1;
            for (let i = 1; i < cv.length; i++) {
                if (String(cv[i][hc.indexOf("nocliente")]).trim() === no) {
                    fc = i;
                }
            }
            if (fc < 0) {
                return nega("Elija el cliente.");
            }
            const gc = (k) => hc.indexOf(k) >= 0 ? String(cv[fc][hc.indexOf(k)]).trim() : "";
            const cliN = gc("cliente");
            const vendN = gc("vendedor") || eNom;
            const correoVend = gc("correovendedor") || eMail;
            const correoCli = gc("correocompras");
            const oc = String(p.oc || "").trim().slice(0, 40);
            if (oc === "") {
                return nega("Escriba el número de la orden de compra.");
            }
            const cat = catalogoDe(no).concat(lisasCat());
            const porC = new Map();
            cat.forEach(x => { if (!porC.has(x.c.toUpperCase())) {
                porC.set(x.c.toUpperCase(), x);
            } });
            const hoyIso = new Date(ahora - 6 * 3600000).toISOString().slice(0, 10);
            const ents = (Array.isArray(p.entregas) ? p.entregas : []).slice(0, 80).map(e => ({ fecha: String(e.fecha || "").trim(), items: (Array.isArray(e.items) ? e.items : []).map(it => ({ c: String(it.c || "").trim(), q: Math.floor(Number(it.q) || 0) })).filter(it => it.q > 0 && porC.has(it.c.toUpperCase())) })).filter(e => /^\d{4}-\d{2}-\d{2}$/.test(e.fecha) && e.fecha >= hoyIso && e.items.length > 0);
            if (ents.length === 0) {
                return nega("Agregue al menos una entrega con fecha (de hoy en adelante) y productos.");
            }
            ents.sort((a, b) => a.fecha.localeCompare(b.fecha));
            let maxOp = 0;
            let maxF = 0;
            const vacias = [];
            for (let i = 1; i < pd.length; i++) {
                const nop = Number(sv(i, "ocprog").replace(/\D/g, "")) || 0;
                if (nop > maxOp) {
                    maxOp = nop;
                }
                const f = sv(i, "folio");
                if (f === "") {
                    vacias.push(i);
                    continue;
                }
                const nf = Number((f.match(/\d+/) || ["0"])[0]) || 0;
                if (nf > maxF) {
                    maxF = nf;
                }
            }
            const op = "OP" + String(maxOp + 1).padStart(4, "0");
            const ext = (String(p.archivo || "").match(/\.(pdf|png|jpg|jpeg|xlsx|xls|docx)$/i) || [""])[0].toLowerCase();
            if (String(p.archivo || "") !== "") {
                archivo = op + " - " + no + " - " + (oc.replace(/[^A-Za-z0-9 _-]/g, "").trim() || "OC") + (ext || ".pdf");
            }
            const fmt = (iso) => iso.slice(8, 10) + "/" + iso.slice(5, 7) + "/" + iso.slice(0, 4);
            const mesesC = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
            const dias = ["dom", "lun", "mar", "mié", "jue", "vie", "sáb"];
            const larga = (iso) => { const d = new Date(iso + "T12:00:00Z"); return dias[d.getUTCDay()] + " " + d.getUTCDate() + " " + mesesC[d.getUTCMonth()] + " " + d.getUTCFullYear(); };
            const folios = [];
            let usadas = 0;
            let primera = -1;
            ents.forEach((e, k) => {
                const folio = "P" + String(maxF + 1 + k).padStart(4, "0");
                folios.push(folio);
                e.items.forEach(it => {
                    const pr = porC.get(it.c.toUpperCase());
                    const fila = pd[0].map(() => "");
                    const pn = (col, v) => { const j = q(col); if (j >= 0) {
                        fila[j] = v;
                    } };
                    pn("folio", folio);
                    pn("fechasolicitud", fechaTxt);
                    pn("nocliente", no);
                    pn("cliente", cliN);
                    pn("codigo", pr.c);
                    pn("descripcion", pr.d);
                    pn("cantidad", it.q);
                    pn("unidad", pr.u.charAt(0).toUpperCase() + pr.u.slice(1));
                    pn("fecharequerida", fmt(e.fecha));
                    pn("occliente", oc);
                    pn("comentarios", String(p.com || "").trim().slice(0, 300));
                    pn("correocliente", correoCli);
                    pn("vendedor", vendN);
                    pn("correovendedor", correoVend);
                    pn("estatus", "Recibido");
                    pn("notasinternas", "OC programada " + op + " · entrega " + (k + 1) + " de " + ents.length + " · capturó " + eNom);
                    pn("fechaentrega", fmt(e.fecha));
                    pn("ocprog", op);
                    if (usadas < vacias.length) {
                        rgP.getRow(vacias[usadas]).setValues([fila]);
                        pd[vacias[usadas]] = fila;
                        if (primera < 0) {
                            primera = vacias[usadas];
                        }
                        usadas++;
                    }
                    else {
                        tP.addRow(-1, fila);
                        pd.push(fila);
                        if (primera < 0) {
                            primera = pd.length - 1;
                        }
                    }
                });
            });
            const td = "padding:9px 12px;border-bottom:1px solid #EEF1F5;font-size:13.5px;color:#111827;vertical-align:top";
            const th = "padding:8px 12px;color:#7A8597;font-size:11px;font-weight:700;letter-spacing:1px;background:#F7F9FC;text-align:left";
            const tabla = "<table width=\"100%\" cellpadding=\"0\" cellspacing=\"0\" style=\"border:1px solid #EEF1F5;border-radius:10px\"><tr><td style=\"" + th + "\">ENTREGA</td><td style=\"" + th + "\">FOLIO</td><td style=\"" + th + "\">PRODUCTOS</td></tr>" + ents.map((e, k) => "<tr><td style=\"" + td + ";white-space:nowrap;font-weight:600\">" + larga(e.fecha) + "</td><td style=\"" + td + "\">" + folios[k] + "</td><td style=\"" + td + "\">" + e.items.map(it => { const pr = porC.get(it.c.toUpperCase()); return esc(pr.c) + " · " + num(it.q) + " " + esc(pr.u) + (it.q === 1 ? "" : "s"); }).join("<br>") + "</td></tr>").join("") + "</table>";
            const cuerpoHtml = "<tr><td style=\"padding:0 28px;color:#374151;font-size:14px;line-height:1.55\"><p style=\"margin:0 0 12px\">Estimado equipo de <b style=\"color:#111827\">" + esc(cliN) + "</b>: recibimos su orden de compra <b>" + esc(oc) + "</b> y programamos estas entregas:</p>" + tabla + "<p style=\"margin:16px 0 0\">Si necesita mover alguna fecha o cantidad, responda este correo.</p></td></tr>";
            const a = mandar(primera, "Calendario de entregas de su OC " + oc + " - " + cliN, cajaMail("Calendario de entregas confirmado", "ORDEN DE COMPRA " + esc(oc) + " · " + ents.length + " ENTREGAS", cuerpoHtml, vendN));
            bitacora(eNo, eNom, accion, "OK", op + " · " + no + " · OC " + oc + " · " + ents.length + " entregas");
            return finE({ ok: true, mensaje: op + ": " + ents.length + " entregas creadas (" + folios[0] + (folios.length > 1 ? "–" + folios[folios.length - 1] : "") + "). Calendario enviado a " + a + "." });
        }
        if (accion !== "datos") {
            const fs = filasDe(fo).filter(i => sv(i, "estatus").toLowerCase() !== "cancelado");
            if (fs.length === 0) {
                return nega("No encontré el pedido " + fo + ". Recargue el panel.");
            }
            const i0 = fs[0];
            const cliN = sv(i0, "cliente");
            const ocN = sv(i0, "occliente");
            const vendN = sv(i0, "vendedor") || "Ventas";
            if (accion === "liberar") {
                fs.forEach(i => { pon(i, "liberadopor", firma); });
                bitacora(eNo, eNom, accion, "OK", fo);
                return finE({ ok: true, mensaje: fo + " liberado por cobranza." });
            }
            if (accion === "cancelar") {
                let n = 0;
                fs.forEach(i => { if (activo(sv(i, "estatus")) && sv(i, "estatus").toLowerCase() !== "programado") {
                    pon(i, "estatus", "Cancelado");
                    pon(i, "notasinternas", (sv(i, "notasinternas") + " · Cancelado por " + firma).replace(/^ · /, ""));
                    n++;
                } });
                if (n === 0) {
                    return nega("Ese pedido ya no se puede cancelar (ya está programado o embarcado).");
                }
                bitacora(eNo, eNom, accion, "OK", fo);
                return finE({ ok: true, mensaje: fo + " cancelado." });
            }
            if (accion === "producido") {
                let n = 0;
                const rr = Math.floor(Number(p.r) || 0);
                fs.forEach(i => { if ((rr === 0 || rr === i) && sv(i, "estatus").toLowerCase() === "por producir") {
                    pon(i, "estatus", "Producido");
                    pon(i, "notasinternas", (sv(i, "notasinternas") + " · Producido " + firma).replace(/^ · /, ""));
                    n++;
                } });
                if (n === 0) {
                    return nega("No hay renglones por producir en " + fo + ".");
                }
                bitacora(eNo, eNom, accion, "OK", fo + " · " + n);
                return finE({ ok: true, mensaje: fo + ": " + n + " renglón(es) listos para surtir." });
            }
            if (accion === "surtir") {
                const no = sv(i0, "nocliente");
                if (venc.get(no) && fs.some(i => sv(i, "liberadopor") === "")) {
                    return nega("El cliente tiene saldo vencido: cobranza debe liberar el pedido antes de surtirlo.");
                }
                const items = Array.isArray(p.items) ? p.items : [];
                let n = 0;
                let parc = 0;
                const nuevas = [];
                items.slice(0, 60).forEach(it => {
                    const i = Math.floor(Number(it.r) || 0);
                    if (fs.indexOf(i) < 0 || sv(i, "codigo").toUpperCase() !== String(it.c || "").trim().toUpperCase() || !antes(sv(i, "estatus"))) {
                        return;
                    }
                    const cant = Number(pd[i][q("cantidad")]) || 0;
                    const qs = Math.min(cant, Math.max(0, Math.floor(Number(it.q) || 0)));
                    if (qs <= 0) {
                        return;
                    }
                    if (qs < cant) {
                        const copia = pd[i].slice();
                        copia[q("cantidad")] = cant - qs;
                        copia[q("estatus")] = "Recibido";
                        ["cantidadsurtida", "fechasurtido", "surtidopor", "fechaentrega", "avisoentrega", "packinglist", "factura", "docsimpresos", "idbd"].forEach(k => { if (q(k) >= 0) {
                            copia[q(k)] = "";
                        } });
                        copia[q("notasinternas")] = (sv(i, "notasinternas") + " · Resto de surtido parcial (" + num(cant - qs) + " de " + num(cant) + ")").replace(/^ · /, "");
                        nuevas.push(copia);
                        pon(i, "cantidad", qs);
                        pon(i, "notasinternas", (sv(i, "notasinternas") + " · Surtido parcial " + num(qs) + " de " + num(cant)).replace(/^ · /, ""));
                        parc++;
                    }
                    pon(i, "cantidadsurtida", qs);
                    pon(i, "estatus", "Surtido");
                    pon(i, "fechasurtido", fechaTxt);
                    pon(i, "surtidopor", eNom);
                    n++;
                });
                if (n === 0) {
                    return nega("No se surtió nada: revise las cantidades.");
                }
                const base = fo.split(".")[0];
                let sufM = 1;
                for (let k = 1; k < pd.length; k++) {
                    const f0 = String(pd[k][q("folio")]).trim();
                    if (f0.split(".")[0] === base) {
                        const sx = Number(f0.split(".")[1] || "1") || 1;
                        if (sx > sufM) {
                            sufM = sx;
                        }
                    }
                }
                const sub = base + "." + (sufM + 1);
                const quedan = fs.filter(i => { const x = sv(i, "estatus").toLowerCase(); return antes(x) || x === "por producir"; });
                const hayResto = nuevas.length > 0 || quedan.length > 0;
                if (hayResto) {
                    nuevas.forEach(f => { f[q("folio")] = sub; });
                    quedan.forEach(i => { pon(i, "folio", sub); pon(i, "notasinternas", (sv(i, "notasinternas") + " · Pasa a " + sub + " (pendiente de " + fo + ")").replace(/^ · /, "")); });
                }
                nuevas.forEach(f => { const g = f.slice(); while (g.length < pd[0].length) {
                    g.push("");
                } tP.addRow(-1, g.slice(0, pd[0].length)); });
                bitacora(eNo, eNom, accion, "OK", fo + " · " + n + " renglón(es)" + (hayResto ? " · pendiente en " + sub : ""));
                return finE({ ok: true, mensaje: fo + ": " + n + " renglón(es) surtidos." + (hayResto ? " Lo pendiente quedó como " + sub + " (otra factura y otro packing list cuando salga)." : "") + " Imprima packing list y factura de " + fo + "." });
            }
            const surt = fs.filter(i => { const x = sv(i, "estatus").toLowerCase(); return x === "surtido" || x === "programado"; });
            if (accion === "factura") {
                const fd = String(p.f || "").trim().toUpperCase().replace(/\s+/g, "").slice(0, 20);
                if (!/^[A-Z]{0,5}-?\d{1,10}$/.test(fd)) {
                    return nega("Escriba la factura como aparece en Bind, por ejemplo F19001.");
                }
                const fsx = surt.length ? surt : fs.filter(i => sv(i, "estatus").toLowerCase() === "embarcado");
                if (fsx.length === 0) {
                    return nega("Primero surta el pedido.");
                }
                fsx.forEach(i => { pon(i, "factura", fd); });
                bitacora(eNo, eNom, accion, "OK", fo + " · " + fd);
                return finE({ ok: true, mensaje: "Factura " + fd + " ligada a " + fo + "." });
            }
            if (accion === "facturada") {
                if (surt.length === 0) {
                    return nega("No hay renglones surtidos en " + fo + ".");
                }
                const qq = (t) => "'" + t.split("'").join("''") + "'";
                const ocB = String(p.f || "").trim().slice(0, 40) || ocN;
                const dig = ocB.replace(/\D/g, "");
                bind = dig.length >= 3 ? "substringof(" + qq(dig) + ",PurchaseOrder)" : (ocB !== "" ? "PurchaseOrder eq " + qq(ocB) : "ClientName eq " + qq(cliN));
                bitacora(eNo, eNom, accion, "OK", fo + " · busca en Bind: " + bind.slice(0, 120));
                return finE({ ok: true, f: "", mensaje: ocB !== "" ? "OC " + ocB : "cliente " + cliN });
            }
            if (accion === "impresos") {
                if (surt.length === 0) {
                    return nega("No hay renglones surtidos en " + fo + ".");
                }
                if (surt.some(i => sv(i, "factura") === "")) {
                    return nega("Falta la factura: Ana debe confirmarla en el panel.");
                }
                surt.forEach(i => { pon(i, "docsimpresos", firma); });
                bitacora(eNo, eNom, accion, "OK", fo);
                return finE({ ok: true, mensaje: "Documentos de " + fo + " marcados como impresos." });
            }
            if (accion === "packing") {
                if (surt.length === 0) {
                    return nega("No hay renglones surtidos en " + fo + ".");
                }
                const td = "padding:8px 10px;border-bottom:1px solid #D9DEE7;font-size:11pt";
                let tot = 0;
                const filasH = surt.map((i, k) => { const cant = Number(pd[i][q("cantidadsurtida")]) || Number(pd[i][q("cantidad")]) || 0; const f = factor(sv(i, "codigo"), sv(i, "descripcion"), sv(i, "unidad")); const cj = f > 0 ? Math.ceil(cant / f) : 0; tot += cj; return "<tr><td style=\"" + td + "\">" + (k + 1) + "</td><td style=\"" + td + ";font-weight:bold\">" + esc(sv(i, "codigo")) + "</td><td style=\"" + td + "\">" + esc(sv(i, "descripcion")) + "</td><td style=\"" + td + ";text-align:right\">" + num(cant) + "</td><td style=\"" + td + "\">" + esc(sv(i, "unidad")) + "</td><td style=\"" + td + ";text-align:right\">" + (cj > 0 ? num(cj) : "") + "</td><td style=\"" + td + "\">&#9744;</td></tr>"; }).join("");
                const fac = sv(surt[0], "factura");
                const fe = sv(surt[0], "fechaentrega");
                const html = "<div style=\"font-family:Arial,Helvetica,sans-serif;color:#18202E\"><table width=\"100%\" cellspacing=\"0\" cellpadding=\"0\" style=\"border-bottom:2px solid #000000\"><tr><td style=\"padding:4px 0 12px\"><img src=\"" + LOGO + "\" width=\"230\" alt=\"MARBEL\"></td><td style=\"padding:4px 0 12px;text-align:right;color:#000000\"><div style=\"font-size:16pt;font-weight:bold;letter-spacing:1px\">PACKING LIST</div><div style=\"font-size:13pt\">" + esc(fo) + "</div></td></tr></table>"
                    + "<div style=\"font-size:9.5pt;color:#5B6B82;margin:6px 0 14px\">Empaques Marbel SAPI de CV · Monterrey, N.L.</div>"
                    + "<table width=\"100%\" cellspacing=\"0\" cellpadding=\"4\" style=\"font-size:11pt;margin-bottom:12px\"><tr><td width=\"50%\"><b>Cliente:</b> " + esc(cliN) + " (No. " + esc(sv(i0, "nocliente")) + ")</td><td><b>Fecha:</b> " + hoyC + "</td></tr><tr><td><b>Orden de compra:</b> " + esc(ocN || "—") + "</td><td><b>Entrega programada:</b> " + esc(fe ? fTxt(pd[surt[0]][q("fechaentrega")]) : "—") + "</td></tr><tr><td><b>Vendedor:</b> " + esc(vendN) + "</td><td><b>Preparó:</b> " + esc(eNom) + "</td></tr>" + (sv(i0, "comentarios") ? "<tr><td colspan=\"2\"><b>Comentarios del cliente:</b> " + esc(sv(i0, "comentarios")) + "</td></tr>" : "") + "</table>"
                    + "<table width=\"100%\" cellspacing=\"0\" cellpadding=\"0\" style=\"border-collapse:collapse\"><tr style=\"border-bottom:1.5px solid #000000\"><th style=\"" + td + ";text-align:left\">#</th><th style=\"" + td + ";text-align:left\">Código</th><th style=\"" + td + ";text-align:left\">Descripción</th><th style=\"" + td + ";text-align:right\">Cantidad</th><th style=\"" + td + ";text-align:left\">Unidad</th><th style=\"" + td + ";text-align:right\">Cajas</th><th style=\"" + td + ";text-align:left\">Revisó</th></tr>" + filasH
                    + "<tr><td colspan=\"5\" style=\"" + td + ";text-align:right;font-weight:bold\">Total de cajas</td><td style=\"" + td + ";text-align:right;font-weight:bold\">" + (tot > 0 ? num(tot) : "") + "</td><td style=\"" + td + "\"></td></tr></table>"
                    + "<p style=\"font-size:11pt;margin:18px 0 6px\"><b>Tarimas:</b> ________ &nbsp;&nbsp; <b>Factura:</b> " + esc(fac || "________") + " &nbsp;&nbsp; <b>Transportista / guía:</b> ______________________</p>"
                    + "<p style=\"font-size:11pt;margin:6px 0 40px\"><b>Observaciones:</b> ______________________________________________________________</p>"
                    + "<table width=\"100%\" cellspacing=\"0\" cellpadding=\"0\" style=\"font-size:10pt;text-align:center\"><tr><td width=\"33%\">_________________________<br>Entregó (almacén Marbel)</td><td width=\"33%\">_________________________<br>Transportista</td><td width=\"33%\">_________________________<br>Recibió (nombre, firma y fecha)</td></tr></table></div>";
                surt.forEach(i => { pon(i, "packinglist", firma); });
                bitacora(eNo, eNom, accion, "OK", fo);
                return finE({ ok: true, html: html, nombre: "Packing list " + fo });
            }
            if (accion === "programar") {
                if (surt.length === 0) {
                    return nega("Primero almacén debe surtir el pedido.");
                }
                const m = String(p.fecha || "").trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
                if (!m) {
                    return nega("Elija la fecha de entrega.");
                }
                const fdm = m[3] + "/" + m[2] + "/" + m[1];
                const ft = Number(m[3]) + " de " + ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"][Number(m[2]) - 1] + " de " + m[1];
                surt.forEach(i => { pon(i, "fechaentrega", fdm); pon(i, "estatus", "Programado"); pon(i, "avisoentrega", firma); });
                const pend = fs.filter(i => antes(sv(i, "estatus")) || sv(i, "estatus").toLowerCase() === "por producir");
                const cuerpoHtml = "<tr><td style=\"padding:0 28px;color:#374151;font-size:14px;line-height:1.55\"><p style=\"margin:0 0 10px\">Estimado equipo de <b style=\"color:#111827\">" + esc(cliN) + "</b>:</p><p style=\"margin:0 0 16px\">Su pedido <b>" + esc(fo) + "</b>" + (ocN ? " (OC " + esc(ocN) + ")" : "") + " está programado para entregarse el:</p><div style=\"background:#EAF1FA;border-left:4px solid #002856;padding:14px 18px;font-size:20px;font-weight:700;color:#002856;margin:0 0 18px\">" + esc(ft) + "</div>" + tablaMail(surt) + (pend.length ? "<p style=\"margin:14px 0 0;font-size:13px;color:#92400E\">Queda pendiente de este pedido: " + pend.map(i => esc(sv(i, "codigo")) + " " + num(Number(pd[i][q("cantidad")]) || 0) + " " + esc(sv(i, "unidad").toLowerCase())).join(", ") + ". Le avisaremos su fecha.</p>" : "") + "<p style=\"margin:18px 0 0\">Si necesita cambiar la fecha o la dirección de entrega, responda este correo y con gusto lo ajustamos.</p></td></tr>";
                if (p.avisar === false) {
                    bitacora(eNo, eNom, accion, "OK", fo + " · " + fdm + " · sin aviso");
                    return finE({ ok: true, mensaje: fo + " programado para el " + ft + " (sin aviso al cliente)." });
                }
                const a = mandar(i0, "Entrega programada de su pedido " + fo + " - " + ft, cajaMail("Su entrega está programada", "ENTREGA PROGRAMADA · " + esc(fo), cuerpoHtml, vendN));
                bitacora(eNo, eNom, accion, "OK", fo + " · " + fdm);
                return finE({ ok: true, mensaje: fo + " programado para el " + ft + ". Aviso enviado a " + a + "." });
            }
            if (accion === "embarcar") {
                if (surt.length === 0) {
                    return nega("No hay renglones surtidos para embarcar en " + fo + ".");
                }
                const guia = String(p.guia || "").trim().slice(0, 120);
                const com = String(p.com || "").trim().slice(0, 300);
                if (guia.length < 2) {
                    return nega("Escriba el transportista y la guía.");
                }
                if (surt.some(i => sv(i, "factura") === "")) {
                    return nega("Este pedido no tiene factura ligada: Ana debe confirmarla en el panel antes de embarcar.");
                }
                surt.forEach(i => { pon(i, "estatus", "Embarcado"); pon(i, "fechaembarque", hoyC); pon(i, "guia", guia); });
                const pend = fs.filter(i => activo(sv(i, "estatus")));
                const cuerpoHtml = "<tr><td style=\"padding:0 28px;color:#374151;font-size:14px;line-height:1.55\"><p style=\"margin:0 0 12px\">Estimado equipo de <b style=\"color:#111827\">" + esc(cliN) + "</b>: su pedido <b>" + esc(fo) + "</b>" + (ocN ? " (OC " + esc(ocN) + ")" : "") + " salió hoy " + hoyC + " de nuestro almacén y va <b>en tránsito</b>.</p><div style=\"background:#E3F2EC;border-radius:10px;padding:14px 18px;font-size:14px;color:#111827;margin:0 0 16px\"><b>Transportista y guía:</b> " + esc(guia) + (com ? "<br><span style=\"color:#374151\">" + esc(com) + "</span>" : "") + "</div>" + tablaMail(surt) + (pend.length ? "<p style=\"margin:14px 0 0;font-size:13px;color:#92400E\">Queda pendiente de este pedido: " + pend.map(i => esc(sv(i, "codigo")) + " " + num(Number(pd[i][q("cantidad")]) || 0) + " " + esc(sv(i, "unidad").toLowerCase())).join(", ") + ".</p>" : "") + "</td></tr>";
                const a = mandar(i0, "Su pedido va en camino - " + cliN + (ocN ? " (OC " + ocN + ")" : " (folio " + fo + ")"), cajaMail("Su pedido va en camino", "PEDIDO EN TRÁNSITO · " + esc(fo), cuerpoHtml, vendN));
                bitacora(eNo, eNom, accion, "OK", fo + " · " + guia);
                return finE({ ok: true, mensaje: fo + " embarcado. Aviso enviado a " + a + "." });
            }
            return finE({ ok: false, error: "peticion" });
        }
        const ev = wb.getWorksheet("Existencias").getUsedRange().getValues();
        const he = ev[0].map(x => String(x).trim().toLowerCase());
        const ce = (k) => { for (let j = 0; j < he.length; j++) {
            if (he[j].startsWith(k)) {
                return j;
            }
        } return -1; };
        const eCod = ce("código") >= 0 ? ce("código") : ce("codigo");
        const eInv = ce("inventario");
        const eBal = ce("balance");
        const exist = new Map();
        for (let i = 1; i < ev.length; i++) {
            const c = String(ev[i][eCod]).trim().toUpperCase();
            if (c !== "" && !exist.has(c)) {
                const v = eBal >= 0 ? Number(ev[i][eBal]) : Number(ev[i][eInv]);
                exist.set(c, v > 0 ? Math.floor(v) : 0);
            }
        }
        const grupos = new Map();
        const orden = [];
        const limite = ahora - 4 * 86400000;
        for (let i = pd.length - 1; i >= 1; i--) {
            const f = sv(i, "folio").toUpperCase();
            if (f === "") {
                continue;
            }
            const est = sv(i, "estatus") || "Recibido";
            const x = est.toLowerCase();
            if (x === "cancelado" || x === "entregado") {
                continue;
            }
            if (x === "embarcado") {
                continue;
            }
            let g = grupos.get(f);
            if (!g) {
                if (orden.length >= 250) {
                    continue;
                }
                const no = sv(i, "nocliente");
                const feR = pd[i][q("fechaentrega")];
                const feM = typeof feR === "number" ? aMs(feR) : aMs(String(feR || ""));
                g = { op: sv(i, "ocprog"), t: aMs(pd[i][q("fecharequerida")]), feIso: feM ? new Date(feM).toISOString().slice(0, 10) : "", folio: f, no: no, cli: sv(i, "cliente"), oc: sv(i, "occliente"), vend: sv(i, "vendedor"), fs: fTxt(pd[i][q("fechasolicitud")]), fr: fTxt(pd[i][q("fecharequerida")]), com: sv(i, "comentarios"), venc: venc.get(no) === true, lib: sv(i, "liberadopor"), fe: sv(i, "fechaentrega") ? fTxt(pd[i][q("fechaentrega")]) : "", fac: "", pl: "", imp: "", guia: "", lin: [] };
                grupos.set(f, g);
                orden.push(f);
            }
            const cant = Number(pd[i][q("cantidad")]) || 0;
            const fct = factor(sv(i, "codigo"), sv(i, "descripcion"), sv(i, "unidad"));
            g.lin.unshift({ r: i, c: sv(i, "codigo"), d: sv(i, "descripcion").slice(0, 90), q: cant, u: sv(i, "unidad").toLowerCase(), est: est, cj: fct > 0 ? Math.ceil(cant / fct) : 0, f: fct, disp: exist.get(sv(i, "codigo").toUpperCase()) || 0 });
            if (sv(i, "liberadopor") !== "") {
                g.lib = sv(i, "liberadopor");
            }
            if (sv(i, "comentarios") !== "" && g.com === "") {
                g.com = sv(i, "comentarios");
            }
            if (sv(i, "factura") !== "" && g.fac === "") {
                g.fac = sv(i, "factura");
            }
            if (sv(i, "packinglist") !== "" && g.pl === "") {
                g.pl = sv(i, "packinglist");
            }
            if (sv(i, "docsimpresos") !== "" && g.imp === "") {
                g.imp = sv(i, "docsimpresos");
            }
            if (sv(i, "guia") !== "" && g.guia === "") {
                g.guia = sv(i, "guia");
            }
            if (sv(i, "fechaentrega") !== "" && g.fe === "") {
                g.fe = fTxt(pd[i][q("fechaentrega")]);
            }
        }
        const peds = orden.map(f => grupos.get(f));
        const prodR = [];
        const tq = wb.getTable("TablaProduccion");
        let actu = "";
        if (tq) {
            const qv = tq.getRange().getValues();
            const hq = qv[0].map(x => String(x).trim().toLowerCase());
            const cq = (k) => hq.indexOf(k);
            for (let i = 1; i < qv.length; i++) {
                const r = qv[i];
                if (actu === "" && cq("actualizado") >= 0) {
                    actu = String(r[cq("actualizado")]);
                }
                if (String(r[cq("estado")]).trim() !== "Producir") {
                    continue;
                }
                prodR.push({ c: String(r[cq("codigo")]), cli: String(r[cq("cliente")]), med: String(r[cq("medida")]), disp: Number(r[cq("disponibletarimas")]) || 0, min: Number(r[cq("mintarimas")]) || 0, max: Number(r[cq("maxtarimas")]) || 0, tar: Number(r[cq("producirtarimas")]) || 0, cajas: Number(r[cq("producircajas")]) || 0, bolsas: Number(r[cq("producirbolsas")]) || 0 });
            }
        }
        const resE = { ok: true, eq: true, nombre: eNom, area: String(eqv[ei][2]).trim(), modoPrueba: modoPrueba, pedidos: peds, prod: prodR, actu: actu, hoy: hoyC };
        if (puede("venta") || puede("cobranza")) {
            const cls = [];
            for (let i = 1; i < cv.length; i++) {
                const no = String(cv[i][hc.indexOf("nocliente")]).trim();
                if (no === "") {
                    continue;
                }
                cls.push({ no: no, cli: String(cv[i][hc.indexOf("cliente")]).trim(), vend: hc.indexOf("vendedor") >= 0 ? String(cv[i][hc.indexOf("vendedor")]).trim() : "", prods: catalogoDe(no) });
            }
            cls.sort((a, b) => a.cli.localeCompare(b.cli));
            resE.clientes = cls;
            resE.lisas = lisasCat();
            const ops = new Map();
            const proxT = new Map();
            for (let i = 1; i < pd.length; i++) {
                const op = sv(i, "ocprog");
                if (op === "") {
                    continue;
                }
                let o = ops.get(op);
                if (!o) {
                    o = { op: op, no: sv(i, "nocliente"), cli: sv(i, "cliente"), oc: sv(i, "occliente"), total: 0, hechas: 0, prox: "", folios: [] };
                    ops.set(op, o);
                }
                const f = sv(i, "folio");
                if (o.folios.indexOf(f) >= 0) {
                    continue;
                }
                o.folios.push(f);
                const x = sv(i, "estatus").toLowerCase();
                if (x === "cancelado") {
                    continue;
                }
                o.total++;
                if (x === "embarcado" || x === "entregado") {
                    o.hechas++;
                }
                else {
                    const t = aMs(pd[i][q("fecharequerida")]);
                    if (t && t < (proxT.get(op) || 9e15)) {
                        proxT.set(op, t);
                        o.prox = fTxt(pd[i][q("fecharequerida")]);
                    }
                }
            }
            const lo = [];
            ops.forEach(v => { lo.push(v); });
            lo.sort((a, b) => b.op.localeCompare(a.op));
            resE.ops = lo.slice(0, 100);
        }
        bitacora(eNo, eNom, accion, "OK", "");
        return finE(resE);
    }
    const tc = wb.getTable("TablaContactosInv");
    const cv = tc.getRange().getValues();
    const hc = cv[0].map(x => String(x).trim().toLowerCase());
    const cc = (k) => hc.indexOf(k);
    let fila = -1;
    if (cc("token") >= 0 && tk.length >= 24 && /^[A-Za-z0-9]+$/.test(tk)) {
        for (let i = 1; i < cv.length; i++) {
            if (String(cv[i][cc("token")]).trim() === tk) {
                fila = i;
            }
        }
    }
    if (fila < 0) {
        let n = 0;
        acc.forEach(r => { if (String(r[1]) === "?" && Number(r[6]) > ahora - 3600000) {
            n++;
        } });
        bitacora("?", "", accion, "Fallido", "Liga desconocida: " + tk.slice(0, 6) + "…");
        if (n + 1 === 20) {
            correos.push({ para: alertas, cc: "", responder: alertas, asunto: "ALERTA portal de clientes: 20 intentos con ligas falsas en la última hora", cuerpo: "<p>Alguien está probando ligas inválidas en el portal de clientes (20 en la última hora). Revise la hoja <b>Accesos</b> del archivo Inventario_Clientes. Las ligas reales no están comprometidas.</p>" });
        }
        return fin({ ok: false, error: "liga" });
    }
    const g = (k) => cc(k) >= 0 ? String(cv[fila][cc(k)]).trim() : "";
    const no = g("nocliente");
    const cli = g("cliente");
    const vend = g("vendedor") || "Ventas";
    const correoVend = g("correovendedor") || "ventas@marbel.mx";
    const correoCli = g("correocompras");
    const vencida = g("cobranzavencida").toLowerCase().startsWith("s");
    let wa = (g("whatsappvendedor") || cfg("WhatsApp " + vend) || cfg("WhatsApp " + correoVend)).replace(/\D/g, "");
    if (wa.length === 10) {
        wa = "52" + wa;
    }
    if (wa.length < 11 || wa.length > 15) {
        wa = "";
    }
    if (g("portalbloqueado").toLowerCase().startsWith("s")) {
        bitacora(no, cli, accion, "Fallido", "Acceso bloqueado");
        return fin({ ok: false, error: "bloqueado", mensaje: "El acceso a su portal está suspendido. Contacte a " + vend + " (" + correoVend + ")." });
    }
    const falla = (det) => {
        bitacora(no, cli, accion, "Fallido", det);
        let n = 0;
        acc.forEach(r => { if (String(r[1]) === no && String(r[4]) === "Fallido" && Number(r[6]) > ahora - 86400000) {
            n++;
        } });
        if (n >= 10) {
            if (cc("portalbloqueado") >= 0) {
                tc.getRange().getCell(fila, cc("portalbloqueado")).setValue("Sí");
            }
            bitacora(no, cli, "bloqueo", "Bloqueado", "10 intentos fallidos en 24 h");
            correos.push({ para: alertas, cc: correoVend === alertas ? "" : correoVend, responder: alertas, asunto: "ALERTA portal: acceso bloqueado - " + cli, cuerpo: "<p>El portal de <b>" + esc(cli) + "</b> (No. " + esc(no) + ") se bloqueó por 10 intentos fallidos en 24 horas.</p><p>Revise la hoja <b>Accesos</b>. Para reactivarlo, borre el \"Sí\" de la columna <b>PortalBloqueado</b> en Contactos. Si sospecha que la liga se filtró, borre también su <b>Token</b>: el lunes se generará uno nuevo (o genere uno manual de 32 letras y números).</p>" });
        }
    };
    const mask = (m) => { const a = m.split("@"); if (a.length !== 2) {
        return "";
    } return a[0].slice(0, 2) + "*****@" + a[1]; };
    const sesionValida = () => { const s = String(p.s || ""); if (s.length < 40) {
        return false;
    } for (let i = 1; i < seg.length; i++) {
        if (String(seg[i][0]) === "Sesion" && String(seg[i][1]) === no && String(seg[i][2]) === s && String(seg[i][5]) === "Activa" && Number(seg[i][3]) > ahora) {
            return true;
        }
    } return false; };
    if (accion === "codigo") {
        if (correoCli === "") {
            bitacora(no, cli, accion, "Fallido", "Sin correo registrado");
            return fin({ ok: false, error: "sincorreo", mensaje: "No tenemos un correo registrado para su cuenta. Contacte a " + vend + " (" + correoVend + ")." });
        }
        let n = 0;
        for (let i = 1; i < seg.length; i++) {
            if (String(seg[i][0]) === "Codigo" && String(seg[i][1]) === no && Number(seg[i][6]) > ahora - 3600000) {
                n++;
            }
        }
        if (n >= 5) {
            falla("Demasiadas solicitudes de código");
            return fin({ ok: false, error: "limite", mensaje: "Se solicitaron demasiados códigos. Intente de nuevo en una hora." });
        }
        for (let i = 1; i < seg.length; i++) {
            if (String(seg[i][0]) === "Codigo" && String(seg[i][1]) === no && String(seg[i][5]) === "Pendiente") {
                celdaSeg(i, 5, "Reemplazado");
            }
        }
        const codigo = String(parseInt(hex.slice(0, 8), 16) % 1000000).padStart(6, "0");
        guardarSeg(["Codigo", no, codigo, ahora + 600000, 0, "Pendiente", ahora]);
        bitacora(no, cli, accion, "OK", "Código enviado a " + mask(correoCli));
        const cuerpo = "<table width=\"100%\" cellpadding=\"0\" cellspacing=\"0\" style=\"background:#F3F5F8;padding:24px 0;font-family:Montserrat,Segoe UI,Arial,sans-serif\"><tr><td align=\"center\"><table width=\"520\" cellpadding=\"0\" cellspacing=\"0\" style=\"max-width:520px;background:#FFFFFF;border-radius:14px\"><tr><td style=\"background:#002856;padding:20px 28px;border-radius:14px 14px 0 0;color:#FFFFFF;font-size:15px;font-weight:700;letter-spacing:4px\">MARBEL</td></tr><tr><td style=\"padding:26px 28px;color:#374151;font-size:14px;line-height:1.5\">Su código para entrar al portal de clientes de <b>" + esc(cli) + "</b> es:<div style=\"margin:16px 0;font-size:34px;font-weight:700;letter-spacing:10px;color:#002856\">" + codigo + "</div>Vence en 10 minutos. Si usted no lo solicitó, ignore este correo y avise a " + esc(vend) + " (" + esc(correoVend) + ").</td></tr></table></td></tr></table>";
        const asunto = "Su código de acceso: " + codigo + " - Portal Empaques Marbel";
        correos.push(modoPrueba ? { para: correoPrueba, cc: "", responder: correoVend, asunto: "[PRUEBA - iría a: " + correoCli + "] " + asunto, cuerpo: cuerpo } : { para: correoCli, cc: "", responder: correoVend, asunto: asunto, cuerpo: cuerpo });
        return fin({ ok: true, enviadoA: mask(correoCli) });
    }
    if (accion === "verificar") {
        const cod = String(p.codigo || "").replace(/\D/g, "");
        let k = -1;
        for (let i = 1; i < seg.length; i++) {
            if (String(seg[i][0]) === "Codigo" && String(seg[i][1]) === no && String(seg[i][5]) === "Pendiente") {
                k = i;
            }
        }
        if (k < 0 || Number(seg[k][3]) < ahora) {
            falla("Código vencido o inexistente");
            return fin({ ok: false, error: "vencido", mensaje: "El código venció. Solicite uno nuevo." });
        }
        if (String(seg[k][2]).padStart(6, "0") !== cod) {
            const it = Number(seg[k][4]) + 1;
            celdaSeg(k, 4, it);
            if (it >= 5) {
                celdaSeg(k, 5, "Agotado");
            }
            falla("Código incorrecto (intento " + it + ")");
            return fin({ ok: false, error: it >= 5 ? "vencido" : "codigo", mensaje: it >= 5 ? "Demasiados intentos. Solicite un código nuevo." : "Código incorrecto. Le quedan " + (5 - it) + " intento(s)." });
        }
        celdaSeg(k, 5, "Usado");
        const dias = p.recordar ? 30 : 1;
        const s = hex.slice(8, 64);
        guardarSeg(["Sesion", no, s, ahora + dias * 86400000, 0, "Activa", ahora]);
        bitacora(no, cli, accion, "OK", "Sesión de " + dias + " día(s)");
        return fin({ ok: true, s: s, dias: dias });
    }
    if (accion !== "datos" && accion !== "pedido" && accion !== "salir" && accion !== "retro" && accion !== "factura" && accion !== "descarga") {
        return fin({ ok: false, error: "peticion" });
    }
    if (!sesionValida()) {
        bitacora(no, cli, accion, "Sesión", "Sesión vencida o inválida");
        return fin({ ok: false, error: "sesion" });
    }
    if (accion === "salir") {
        for (let i = 1; i < seg.length; i++) {
            if (String(seg[i][0]) === "Sesion" && String(seg[i][2]) === String(p.s)) {
                celdaSeg(i, 5, "Cerrada");
            }
        }
        bitacora(no, cli, accion, "OK", "");
        return fin({ ok: true });
    }
    if (accion === "descarga") {
        const fd = String((Array.isArray(p.facts) ? p.facts[0] : "") || "").trim().toUpperCase().replace(/\s+/g, "").slice(0, 20);
        const md = /^([A-Z]{0,5})-?(\d{1,10})$/.exec(fd);
        if (!md) {
            return fin({ ok: false, error: "descarga", mensaje: "Factura no válida." });
        }
        let suya = modoPrueba && no === "9999";
        const tD = wb.getTable("TablaEdoCuenta");
        if (tD) {
            const dv = tD.getRange().getValues();
            for (let i = 1; i < dv.length; i++) {
                if (String(dv[i][0]).trim() === no && String(dv[i][1]).trim().toUpperCase().replace(/\s+/g, "") === fd) {
                    suya = true;
                    break;
                }
            }
        }
        if (!suya) {
            bitacora(no, cli, accion, "Rechazado", "Factura ajena o no encontrada: " + fd);
            return fin({ ok: false, error: "descarga", mensaje: "No encontramos la factura " + fd + " en su estado de cuenta." });
        }
        let nd = 0;
        acc.forEach(r => { if (String(r[1]) === no && String(r[3]) === "descarga" && Number(r[6]) > ahora - 86400000) {
            nd++;
        } });
        if (nd >= 40) {
            return fin({ ok: false, error: "descarga", mensaje: "Alcanzó el límite de descargas de hoy. Intente mañana o escriba a cobranza." });
        }
        bind = "Serie eq '" + md[1] + "' and Number eq " + md[2];
        bitacora(no, cli, accion, "OK", fd);
        return fin({ ok: true, f: fd });
    }
    if (accion === "factura") {
        const fs = [];
        (Array.isArray(p.facts) ? p.facts : []).slice(0, 30).forEach(x => { const t = String(x || "").trim().slice(0, 30); if (t !== "" && fs.indexOf(t) < 0) {
            fs.push(t);
        } });
        if (fs.length === 0) {
            return fin({ ok: false, error: "factura", mensaje: "Seleccione al menos una factura." });
        }
        let nf = 0;
        acc.forEach(r => { if (String(r[1]) === no && String(r[3]) === "factura" && Number(r[6]) > ahora - 86400000) {
            nf++;
        } });
        if (nf >= 5) {
            return fin({ ok: false, error: "factura", mensaje: "Ya recibimos varias solicitudes suyas hoy; cobranza se las enviará pronto." });
        }
        const cobr = cob || "facturas@marbel.mx";
        bitacora(no, cli, accion, "OK", fs.join(", ").slice(0, 190));
        const cuerpoF = "<table width=\"100%\" cellpadding=\"0\" cellspacing=\"0\" style=\"background:#F3F5F8;padding:24px 0;font-family:Montserrat,Segoe UI,Arial,sans-serif\"><tr><td align=\"center\"><table width=\"600\" cellpadding=\"0\" cellspacing=\"0\" style=\"max-width:600px;background:#FFFFFF;border-radius:14px\"><tr><td style=\"background:#002856;padding:18px 28px;border-radius:14px 14px 0 0;color:#FFFFFF;font-size:13px;font-weight:700;letter-spacing:2px\">PORTAL DE CLIENTES · SOLICITUD DE FACTURAS</td></tr><tr><td style=\"padding:24px 28px;color:#374151;font-size:14px;line-height:1.55\"><p style=\"margin:0 0 6px\"><b style=\"color:#111827\">" + esc(cli) + "</b> · No. " + esc(no) + "</p><p style=\"margin:0 0 14px;color:#6B7280\">Solicita el PDF y XML de las siguientes facturas:</p><div style=\"background:#F7F9FC;border-left:4px solid #002856;padding:12px 16px;color:#111827;font-size:15px;font-weight:600\">" + fs.map(x => esc(x)).join("<br>") + "</div><p style=\"margin:16px 0 0\">Descárguelas de Bind y responda este correo con los archivos: la respuesta le llega al cliente (" + esc(correoCli || "sin correo registrado") + ").</p></td></tr></table></td></tr></table>";
        const asuntoF = "Portal · Solicitud de facturas - " + cli + " (No. " + no + ")";
        correos.push(modoPrueba ? { para: correoPrueba, cc: "", responder: correoCli || correoVend, asunto: "[PRUEBA - iría a: " + cobr + "] " + asuntoF, cuerpo: cuerpoF } : { para: cobr, cc: correoVend !== cobr ? correoVend : "", responder: correoCli || correoVend, asunto: asuntoF, cuerpo: cuerpoF });
        return fin({ ok: true, mensaje: "Listo. Cobranza le enviará " + (fs.length === 1 ? "la factura" : "las " + fs.length + " facturas") + " (PDF y XML) a " + (correoCli ? mask(correoCli) : "su correo") + "." });
    }
    if (accion === "retro") {
        const msg = String(p.msg || "").trim().slice(0, 2000);
        const tipo = String(p.tipo || "Comentario").trim().slice(0, 30);
        if (msg.length < 3) {
            return fin({ ok: false, error: "retro", mensaje: "Escriba su mensaje." });
        }
        let nr = 0;
        acc.forEach(r => { if (String(r[1]) === no && String(r[3]) === "retro" && Number(r[6]) > ahora - 86400000) {
            nr++;
        } });
        if (nr >= 5) {
            return fin({ ok: false, error: "retro", mensaje: "Ya recibimos varios mensajes suyos hoy; le daremos seguimiento pronto." });
        }
        const dir = cfg("CorreoDireccion") || "enrique@marbel.mx";
        bitacora(no, cli, accion, "OK", tipo + ": " + msg.slice(0, 150));
        const cuerpoR = "<table width=\"100%\" cellpadding=\"0\" cellspacing=\"0\" style=\"background:#F3F5F8;padding:24px 0;font-family:Montserrat,Segoe UI,Arial,sans-serif\"><tr><td align=\"center\"><table width=\"600\" cellpadding=\"0\" cellspacing=\"0\" style=\"max-width:600px;background:#FFFFFF;border-radius:14px\"><tr><td style=\"background:#002856;padding:18px 28px;border-radius:14px 14px 0 0;color:#FFFFFF;font-size:13px;font-weight:700;letter-spacing:2px\">PORTAL DE CLIENTES · MENSAJE A LA DIRECCIÓN</td></tr><tr><td style=\"padding:24px 28px;color:#374151;font-size:14px;line-height:1.55\"><span style=\"display:inline-block;background:#FDF3E7;color:#92400E;font-size:11px;font-weight:700;letter-spacing:1px;padding:4px 10px;border-radius:20px\">" + esc(tipo.toUpperCase()) + "</span><p style=\"margin:14px 0 4px\"><b style=\"color:#111827\">" + esc(cli) + "</b> · No. " + esc(no) + "</p><p style=\"margin:0 0 14px;color:#6B7280\">Contacto: " + esc(correoCli || "sin correo registrado") + " · Ejecutivo: " + esc(vend) + " (" + esc(correoVend) + ")</p><div style=\"background:#F7F9FC;border-left:4px solid #002856;padding:14px 16px;color:#111827;font-size:15px\">" + esc(msg).split("\n").join("<br>") + "</div><p style=\"margin:16px 0 0;color:#6B7280;font-size:12px\">Si responde este correo, la respuesta le llega al cliente.</p></td></tr></table></td></tr></table>";
        correos.push({ para: dir, cc: correoVend !== dir ? correoVend : "", responder: correoCli || correoVend, asunto: "Portal · " + tipo + " de " + cli + " (No. " + no + ")", cuerpo: cuerpoR });
        return fin({ ok: true });
    }
    const ev = wb.getWorksheet("Existencias").getUsedRange().getValues();
    const he = ev[0].map(x => String(x).trim().toLowerCase());
    const ce = (k) => { for (let j = 0; j < he.length; j++) {
        if (he[j].startsWith(k)) {
            return j;
        }
    } return -1; };
    const eCod = ce("código") >= 0 ? ce("código") : ce("codigo");
    const eNom = ce("nombre");
    const eInv = ce("inventario");
    const eBal = ce("balance");
    const eUn = ce("unidad");
    const exist = new Map();
    for (let i = 1; i < ev.length; i++) {
        const c = String(ev[i][eCod]).trim().toUpperCase();
        if (c !== "" && !exist.has(c)) {
            exist.set(c, i);
        }
    }
    const tPr = wb.getTable("TablaProductos");
    if (tPr.getHeaderRowRange().getValues()[0].map(x => String(x).trim().toLowerCase()).indexOf("factorempaque") < 0) {
        tPr.addColumn(-1, undefined, "FactorEmpaque");
    }
    const pv = tPr.getRange().getValues();
    const iFac = pv[0].map(x => String(x).trim().toLowerCase()).indexOf("factorempaque");
    const prods = [];
    for (let i = 1; i < pv.length; i++) {
        if (String(pv[i][3]).trim() !== no || String(pv[i][5]).trim().toLowerCase().startsWith("s")) {
            continue;
        }
        const cod = String(pv[i][0]).trim();
        if (cod === "") {
            continue;
        }
        const k = exist.get(cod.toUpperCase());
        let d = 0;
        let nom = String(pv[i][1]).trim();
        let un = "pieza";
        if (k !== undefined) {
            const v = eBal >= 0 ? Number(ev[k][eBal]) : Number(ev[k][eInv]);
            d = v > 0 ? Math.floor(v) : 0;
            nom = String(ev[k][eNom]).trim() || nom;
            un = String(ev[k][eUn]).trim().toLowerCase() || un;
        }
        let fac = iFac >= 0 ? Math.floor(Number(pv[i][iFac]) || 0) : 0;
        const mC = nom.match(/C\s*\/\s*(\d{2,5})/i);
        const enCaja = un.startsWith("caja");
        if (fac <= 1 && enCaja && mC) {
            fac = Number(mC[1]);
        }
        const pr0 = { c: cod, d: nom, disp: d, u: un };
        if (fac > 1) {
            pr0.f = fac;
            if (enCaja) {
                pr0.cj = true;
                pr0.disp = d * fac;
                pr0.u = nom.toLowerCase().indexOf("bolsa") >= 0 ? "bolsa" : "pieza";
            }
        }
        prods.push(pr0);
    }
    {
        const asig = new Set(prods.map(x => x.c.toUpperCase()));
        const lisas = [];
        for (let i = 1; i < ev.length; i++) {
            const c = String(ev[i][eCod]).trim();
            const cu = c.toUpperCase();
            if (!/^LK/.test(cu) || asig.has(cu)) {
                continue;
            }
            const nomL = String(ev[i][eNom]).trim();
            if (!/super|gut+y|delivery|lunch/i.test(nomL) || /encerad/i.test(nomL) || !/bolsa/i.test(nomL) || /bobina|^\s*caja/i.test(nomL) || /^[^,]{3,40},\s*(bolsa|caja|papeleta)/i.test(nomL)) {
                continue;
            }
            const v = eBal >= 0 ? Number(ev[i][eBal]) : Number(ev[i][eInv]);
            if (!(v >= 1)) {
                continue;
            }
            asig.add(cu);
            lisas.push({ c: c, d: nomL, disp: Math.floor(v), u: String(ev[i][eUn]).trim().toLowerCase() || "paquete", lisa: true });
        }
        lisas.sort((a, b) => a.d.localeCompare(b.d));
        lisas.forEach(x => { prods.push(x); });
    }
    const tP = wb.getTable("TablaPedidos");
    {
        const hh = tP.getHeaderRowRange().getValues()[0].map(x => String(x).trim().toLowerCase());
        ["CantidadSurtida", "FechaSurtido", "SurtidoPor", "FechaEntrega", "AvisoEntrega", "LiberadoPor", "PackingList", "Factura", "DocsImpresos", "OCProg"].forEach(c => { if (hh.indexOf(c.toLowerCase()) < 0) {
            tP.addColumn(-1, undefined, c);
        } });
    }
    const pd = tP.getRange().getValues();
    const hp = pd[0].map(x => String(x).trim().toLowerCase());
    const q = (k) => hp.indexOf(k);
    if (accion === "datos") {
        const hist = [];
        for (let i = 1; i < pd.length; i++) {
            const r = pd[i];
            if (String(r[q("nocliente")]).trim() !== no || String(r[q("folio")]).trim() === "" || String(r[q("estatus")]).trim().toLowerCase() === "cancelado") {
                continue;
            }
            hist.push({ folio: String(r[q("folio")]).trim(), codigo: String(r[q("codigo")]).trim().toUpperCase(), q: Number(r[q("cantidad")]) || 0, t: aMs(r[q("fechasolicitud")]) });
        }
        prods.forEach(pr => {
            const hs = hist.filter(h => h.codigo === pr.c.toUpperCase());
            if (hs.length === 0) {
                return;
            }
            const porFolio = new Map();
            hs.forEach(h => { const a = porFolio.get(h.folio); if (a) {
                a.q += h.q;
            }
            else {
                porFolio.set(h.folio, { folio: h.folio, codigo: h.codigo, q: h.q, t: h.t });
            } });
            const lista = [];
            porFolio.forEach(v => { lista.push(v); });
            lista.sort((a, b) => (a.t - b.t) || a.folio.localeCompare(b.folio));
            const u = lista[lista.length - 1];
            pr.ult = { folio: u.folio, q: u.q, fecha: fCorta(u.t) };
            const fechas = [];
            lista.forEach(h => { if (h.t > 0 && fechas.indexOf(h.t) < 0) {
                fechas.push(h.t);
            } });
            if (fechas.length >= 2) {
                const ult = fechas.slice(-6);
                pr.cada = Math.max(1, Math.round((ult[ult.length - 1] - ult[0]) / (ult.length - 1) / 86400000));
            }
        });
        let ultimo = undefined;
        if (hist.length > 0) {
            let best = hist[0];
            hist.forEach(h => { if (h.t > best.t || (h.t === best.t && h.folio > best.folio)) {
                best = h;
            } });
            let piezas = 0;
            let nprod = 0;
            hist.forEach(h => { if (h.folio === best.folio) {
                piezas += h.q;
                nprod++;
            } });
            ultimo = { folio: best.folio, fecha: fCorta(best.t), piezas: piezas, productos: nprod };
        }
        const peds = [];
        for (let i = pd.length - 1; i >= 1 && peds.length < 300; i--) {
            const r = pd[i];
            if (String(r[q("nocliente")]).trim() !== no || String(r[q("folio")]).trim() === "") {
                continue;
            }
            const e = String(r[q("estatus")]).trim();
            const el = e.toLowerCase();
            const emb = el === "embarcado";
            const esProd = el.indexOf("produc") >= 0 || String(r[q("notasinternas")]).toLowerCase().indexOf("producción") >= 0;
            const fr = r[q("fecharequerida")];
            const frt = typeof fr === "number" ? fCorta(aMs(fr)) : String(fr);
            const fe = r[q("fechaembarque")];
            const fet = typeof fe === "number" ? fCorta(aMs(fe)) : String(fe);
            peds.push({ folio: String(r[q("folio")]), oc: String(r[q("occliente")]), codigo: String(r[q("codigo")]), d: String(r[q("descripcion")]).slice(0, 80), cant: Number(r[q("cantidad")]) || 0, u: String(r[q("unidad")]).toLowerCase(), est: e === "" ? "Recibido" : ((el === "surtido" || el === "programado") && q("factura") >= 0 && String(r[q("factura")]).trim() === "" ? (esProd ? "Producido" : "Recibido") : e), prod: esProd, fecha: fCorta(aMs(r[q("fechasolicitud")])), extra: emb ? (String(r[q("guia")]) + (fet !== "" ? " · " + fet : "")) : (el === "programado" && q("fechaentrega") >= 0 && String(r[q("fechaentrega")]) !== "" ? "Entrega programada " + (typeof r[q("fechaentrega")] === "number" ? fCorta(aMs(r[q("fechaentrega")])) : String(r[q("fechaentrega")])) : (frt !== "" ? "Requerido " + frt : "")) });
        }
        bitacora(no, cli, accion, "OK", "");
        const resp = { ok: true, cliente: cli, no: no, vendedor: vend, correoVendedor: correoVend, vencida: vencida, productos: prods.map(x => { if (!x.lisa || x.disp <= 300) {
                return x;
            } const y = { c: x.c, d: x.d, disp: 300, u: x.u, lisa: true, mas: true }; if (x.ult) {
                y.ult = x.ult;
            } if (x.cada) {
                y.cada = x.cada;
            } return y; }), pedidos: peds };
        if (ultimo) {
            resp.ultimo = ultimo;
        }
        if (wa !== "") {
            resp.wa = wa;
        }
        const tE = wb.getTable("TablaEdoCuenta");
        if (tE) {
            const evv = tE.getRange().getValues();
            const edo = [];
            for (let i = 1; i < evv.length; i++) {
                const r = evv[i];
                if (String(r[0]).trim() !== no || !(Number(r[5]) > 0)) {
                    continue;
                }
                edo.push({ f: String(r[1]).trim(), em: Number(r[2]) > 0 ? fCorta(Number(r[2])) : "", ve: Number(r[3]) || 0, tot: Number(r[4]) || 0, pen: Number(r[5]) || 0 });
            }
            edo.sort((a, b) => a.ve - b.ve);
            resp.edo = edo;
            resp.corte = cfg("CorteEdoCuenta");
        }
        return fin(resp);
    }
    if (vencida) {
        bitacora(no, cli, accion, "Rechazado", "Saldo vencido");
        return fin({ ok: false, error: "vencida", mensaje: "Su producto está listo para surtirse en cuanto regularice su saldo. Escriba a cobranza (" + (cob || "facturas@marbel.mx") + ")." });
    }
    const lineas = [];
    const notas = [];
    const items = Array.isArray(p.items) ? p.items : [];
    items.slice(0, 60).forEach(it => {
        const cod = String(it.c || "").trim();
        const qq = Math.min(10000000, Math.floor(Number(it.q) || 0));
        if (cod === "" || qq <= 0) {
            return;
        }
        let k = -1;
        for (let j = 0; j < prods.length; j++) {
            if (prods[j].c.toUpperCase() === cod.toUpperCase()) {
                k = j;
            }
        }
        if (k < 0) {
            notas.push(cod.slice(0, 40) + ": no está asignado a su cuenta, no se incluyó.");
            return;
        }
        const pr = prods[k];
        let qq2 = qq;
        if (pr.f && qq2 % pr.f !== 0) {
            qq2 = Math.ceil(qq2 / pr.f) * pr.f;
            notas.push(pr.c + ": se ajustó a " + num(qq2) + " piezas (cajas completas de " + num(pr.f) + ").");
        }
        const deInv = Math.min(qq2, pr.f ? Math.floor(pr.disp / pr.f) * pr.f : pr.disp);
        const aProd = qq2 - deInv;
        if (deInv > 0) {
            lineas.push({ c: pr.c, d: pr.d, q: deInv, u: pr.u, tipo: "Inventario", cj: pr.cj && pr.f ? deInv / pr.f : undefined });
        }
        if (aProd > 0) {
            lineas.push({ c: pr.c, d: pr.d, q: aProd, u: pr.u, tipo: "Producción", cj: pr.cj && pr.f ? aProd / pr.f : undefined });
            notas.push(pr.c + ": " + num(aProd) + " " + pr.u + "(s) sin inventario pasan a producción" + (deInv > 0 ? " (" + num(deInv) + " salen de inventario)." : "."));
        }
    });
    if (lineas.length === 0) {
        bitacora(no, cli, accion, "Rechazado", "Sin productos válidos");
        return fin({ ok: false, error: "vacio", mensaje: "No encontramos productos válidos en su pedido.", notas: notas });
    }
    const hayProd = lineas.some(l => l.tipo === "Producción");
    let maxN = 0;
    const vacias = [];
    for (let i = 1; i < pd.length; i++) {
        const f = String(pd[i][0]).trim();
        if (f === "") {
            vacias.push(i);
            continue;
        }
        const n = Number((f.match(/\d+/) || ["0"])[0]);
        if (n > maxN) {
            maxN = n;
        }
    }
    const folio = "P" + String(maxN + 1).padStart(4, "0");
    let fr = String(p.fecha || "").trim().slice(0, 10);
    const m = fr.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    fr = m ? m[3] + "/" + m[2] + "/" + m[1] : "";
    const oc = String(p.oc || "").trim().slice(0, 40);
    const com = String(p.com || "").trim().slice(0, 300);
    const ext = (String(p.archivo || "").match(/\.(pdf|png|jpg|jpeg|xlsx|xls|docx)$/i) || [""])[0].toLowerCase();
    if (String(p.archivo || "") !== "") {
        archivo = folio + " - " + no + " - " + (oc.replace(/[^A-Za-z0-9 _-]/g, "").trim() || "OC") + (ext || ".pdf");
    }
    lineas.forEach((l, k) => { const esP = l.tipo === "Producción"; const f = [folio, fechaTxt, no, cli, l.c, l.d, l.q, l.u, fr, oc, com, correoCli, vend, correoVend, esP ? "Por producir" : "Recibido", "", "", (esP ? "Portal · Producción (sin inventario)" : "Portal · Inventario") + (l.cj ? " · " + num(l.cj) + " cajas" : "") + (archivo ? " · OC adjunta: " + archivo : "")]; while (f.length < pd[0].length) {
        f.push("");
    } if (k < vacias.length) {
        tP.getRange().getRow(vacias[k]).setValues([f]);
    }
    else {
        tP.addRow(-1, f);
    } });
    bitacora(no, cli, accion, "OK", folio + " · " + lineas.length + " línea(s)" + (hayProd ? " · incluye producción" : ""));
    const td = "padding:10px 12px;border-bottom:1px solid #EEF1F5;font-size:14px;color:#111827";
    const th = "padding:8px 12px;color:#7A8597;font-size:11px;font-weight:700;letter-spacing:1px;background:#F7F9FC;text-align:left";
    const tabla = "<table width=\"100%\" cellpadding=\"0\" cellspacing=\"0\" style=\"border:1px solid #EEF1F5;border-radius:10px\"><tr><td style=\"" + th + "\">CÓDIGO</td><td style=\"" + th + "\">DESCRIPCIÓN</td><td style=\"" + th + "\">ORIGEN</td><td style=\"" + th + ";text-align:right\">CANTIDAD</td></tr>" + lineas.map(l => "<tr><td style=\"" + td + ";font-weight:600;white-space:nowrap\">" + esc(l.c) + "</td><td style=\"" + td + ";color:#4B5563\">" + esc(l.d) + "</td><td style=\"" + td + "\"><span style=\"font-size:11px;font-weight:700;padding:3px 9px;border-radius:20px;" + (l.tipo === "Producción" ? "background:#FEF3C7;color:#92400E" : "background:#E3F2EC;color:#006649") + "\">" + l.tipo + "</span></td><td style=\"" + td + ";text-align:right;white-space:nowrap\">" + num(l.q) + " " + esc(l.u) + (l.q === 1 ? "" : "s") + (l.cj ? " (" + num(l.cj) + " cajas)" : "") + "</td></tr>").join("") + "</table>";
    const datos = "<p style=\"margin:14px 0 0;font-size:14px;color:#374151\"><b>Fecha requerida:</b> " + esc(fr) + (oc ? " &nbsp;·&nbsp; <b>Su OC:</b> " + esc(oc) : "") + (archivo ? "<br><b>Orden de compra adjunta</b> (va en este correo)" : "") + (com ? "<br><b>Comentarios:</b> " + esc(com) : "") + "</p>";
    const avisos = (hayProd ? "<div style=\"margin-top:14px;background:#FEF7E6;border-radius:10px;padding:12px 14px;font-size:13px;color:#92400E\"><b>Parte de su pedido se fabricará.</b> Lo que no tenemos en inventario pasa a producción; " + esc(vend) + " le confirmará la fecha de entrega.</div>" : "") + (notas.length ? "<div style=\"margin-top:10px;font-size:12px;color:#6B7280\">" + notas.map(x => esc(x)).join("<br>") + "</div>" : "");
    const cuerpo = "<table width=\"100%\" cellpadding=\"0\" cellspacing=\"0\" style=\"background:#F3F5F8;padding:24px 0;font-family:Montserrat,Segoe UI,Arial,sans-serif\"><tr><td align=\"center\"><table width=\"640\" cellpadding=\"0\" cellspacing=\"0\" style=\"max-width:640px;background:#FFFFFF;border-radius:14px\">"
        + "<tr><td style=\"background:#002856;padding:22px 28px;border-radius:14px 14px 0 0;color:#FFFFFF;font-size:16px;font-weight:700;letter-spacing:4px\">MARBEL</td></tr>"
        + "<tr><td style=\"padding:26px 28px 0\"><span style=\"display:inline-block;background:#EAF1FA;color:#002856;font-size:11px;font-weight:700;letter-spacing:1.5px;padding:5px 11px;border-radius:20px\">PEDIDO RECIBIDO · FOLIO " + folio + "</span><h1 style=\"margin:14px 0 6px;font-size:22px;color:#111827\">Recibimos su pedido</h1><p style=\"margin:0 0 16px;color:#6B7280;font-size:14px\">Estimado equipo de <b style=\"color:#111827\">" + esc(cli) + "</b> · desde el portal de clientes</p>" + tabla + datos + avisos + "</td></tr>"
        + "<tr><td style=\"padding:18px 28px 0;color:#374151;font-size:14px;line-height:1.5\">" + esc(vend) + " lo revisará y le confirmará la fecha de entrega. Le avisaremos cuando su pedido sea embarcado. Para cualquier cambio, responda este correo mencionando el folio <b>" + folio + "</b>.</td></tr>"
        + "<tr><td style=\"padding:22px 28px 26px;color:#111827;font-size:14px;font-weight:600;line-height:1.5\">Saludos,<br>" + esc(vend) + "<br><span style=\"color:#6B7280;font-weight:400\">Ventas · Empaques Marbel</span></td></tr></table></td></tr></table>";
    const ccs = [];
    [correoVend, cob, logi, hayProd ? prodMail : ""].forEach(x => { if (x !== "" && ccs.indexOf(x) < 0 && x !== correoCli) {
        ccs.push(x);
    } });
    const asunto = "Pedido recibido " + folio + " - " + cli + (oc ? " (OC " + oc + ")" : "") + (hayProd ? " · INCLUYE PRODUCCIÓN" : "");
    correos.push(modoPrueba ? { para: correoPrueba, cc: "", responder: correoVend, asunto: "[PRUEBA - iría a: " + (correoCli || "SIN CORREO") + " | CC: " + ccs.join(", ") + "] " + asunto, cuerpo: cuerpo } : { para: correoCli !== "" ? correoCli : correoVend, cc: ccs.join(";"), responder: correoVend, asunto: asunto, cuerpo: cuerpo });
    return fin({ ok: true, oca: archivo !== "", folio: folio, lineas: lineas, notas: notas, fecha: fr, oc: oc, com: com, vendedor: vend, produccion: hayProd });
}

export { main };
