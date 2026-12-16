# API del Portal Marbel

- `src/index.js`: Worker + Durable Object (SQLite). Atiende el portal de clientes y el panel de operación en milisegundos.
- `src/portal_api.js`: la misma lógica del Office Script "Portal API" (generado desde `portal_api.ts`).
- `src/excel.js`: libro de Excel en memoria para correr el script sin Excel.
- Sincronización con `Inventario_Clientes.xlsx` cada 30 min (6:00–21:30) por el flujo "Portal de clientes - API":
  - Excel → base: Config, Existencias, Contactos, Productos, EdoCuenta, Equipo, Produccion y pedidos creados fuera del portal.
  - Base → Excel: tabla de pedidos completa (columna IdBD), bitácora de accesos y bloqueos.
- Correos: el Worker los manda al flujo (acción "correo"), que los envía desde ventas@.
- Facturas: el Worker consulta Bind directo con el secreto BIND_KEY.
- Secretos en GitHub (Settings → Secrets → Actions): CLOUDFLARE_API_TOKEN, CLOUDFLARE_ACCOUNT_ID, BIND_KEY, SYNC_KEY. SYNC_KEY también va en la hoja Config del Excel, renglón "SyncKey".
- Forzar sincronización: POST /sincronizar con {"key": SYNC_KEY}. Estado: GET /salud.
