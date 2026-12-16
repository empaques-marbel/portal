// Libro de Excel en memoria: imita la parte de ExcelScript que usa el script "Portal API".
// estado = { tablas: { NombreTabla: { hoja, datos: [[encabezado...], [fila...], ...] } }, hojas: { NombreHoja: [[...]] } }

const copia = (m) => m.map((r) => r.slice());

export function crearLibro(estado, alCambiar) {
  const sucia = (nombre, celda) => alCambiar && alCambiar(nombre, celda);

  function rango(nombreTabla, obtener, filaIni = 0) {
    return {
      getValues: () => copia(obtener()).slice(filaIni),
      getRow: (i) => ({ setValues: (v) => { const d = obtener(); d[filaIni + i] = v[0].slice(); while (d[filaIni + i].length < d[0].length) d[filaIni + i].push(""); sucia(nombreTabla); } }),
      getCell: (i, j) => ({ setValue: (v) => { const d = obtener(); d[filaIni + i][j] = v; sucia(nombreTabla, { fila: filaIni + i, col: j, valor: v }); } }),
      getAddress: () => nombreTabla,
    };
  }

  function tabla(nombre) {
    const T = estado.tablas[nombre];
    if (!T) return undefined;
    const d = () => T.datos;
    const ancho = () => T.datos[0].length;
    const ajusta = (f) => { const g = f.slice(0, ancho()); while (g.length < ancho()) g.push(""); return g; };
    return {
      getRange: () => rango(nombre, d),
      getHeaderRowRange: () => ({ getValues: () => [T.datos[0].slice()] }),
      addColumn: (_i, _v, n) => { T.datos.forEach((r, k) => r.push(k === 0 ? n : "")); sucia(nombre); },
      addRow: (_i, v) => { T.datos.push(ajusta(v)); sucia(nombre); },
      addRows: (_i, v) => { v.forEach((f) => T.datos.push(ajusta(f))); sucia(nombre); },
      deleteRowsAt: (i, n = 1) => { T.datos.splice(1 + i, n); sucia(nombre); },
      getRowCount: () => T.datos.length - 1,
      setName: (n) => { if (n !== nombre) { estado.tablas[n] = T; delete estado.tablas[nombre]; sucia(n); } },
    };
  }

  function hoja(nombre) {
    if (!(nombre in estado.hojas)) return undefined;
    let pendiente = null;
    return {
      getUsedRange: () => ({ getValues: () => copia(estado.hojas[nombre] || [[]]) }),
      getRangeByIndexes: (_r, _c, _h, _w) => ({
        setValues: (v) => { pendiente = v.map((x) => x.slice()); },
        getAddress: () => "__pendiente__",
      }),
      addTable: (_dir, _enc) => {
        const enc = (pendiente && pendiente[0]) || [];
        const nombreTmp = "__tabla_" + nombre;
        estado.tablas[nombreTmp] = { hoja: nombre, datos: [enc.slice(), enc.map(() => "")] };
        const t = tabla(nombreTmp);
        return t;
      },
      setVisibility: () => {},
    };
  }

  return {
    getTable: (n) => tabla(n),
    getWorksheet: (n) => hoja(n),
    addWorksheet: (n) => { estado.hojas[n] = [[]]; return hoja(n); },
  };
}
