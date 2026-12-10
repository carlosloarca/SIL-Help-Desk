# SILHD.Api — API del portal de soporte

API en C# (.NET 8) que usa el portal de Wix. Corre como servicio de Windows en la PC del SQL,
escucha solo en `127.0.0.1:5080` y se publica con Cloudflare Tunnel en `https://api.silsoporte.com`.

Requiere el script `sql/012_SILHD_PORTAL_API_*.sql` (y 001-004) en la base.

## Seguridad
- Toda llamada (salvo `GET /salud`) lleva el encabezado `X-SIL-Key` con la llave de `appsettings.Local.json`.
  Wix la guarda en su Secrets Manager y la manda solo desde código de servidor (Velo).
- El login de SQL `silhd_api` solo es miembro del rol `SIL_HD_PortalApi` (EXECUTE sobre `SIL_HD_spPortal_*`). Nunca `sa`.
- `appsettings.Local.json` (cadena con contraseña y llave) vive solo en la PC; está en `.gitignore`.
- El cliente se identifica por el correo del miembro de Wix; la clave de cliente nunca viene del navegador.

## Rutas (JSON, POST salvo /salud)
| Ruta | Cuerpo | Respuesta |
|---|---|---|
| `GET /salud` | — | `{ ok }` (prueba la base) |
| `/portal/estado` | `{ correo }` | acceso, motivo, saldo de la póliza |
| `/portal/tickets/crear` | `{ correo, titulo, descripcion, idCategoria?, idPrioridad? }` | `{ idTicket, folio }` |
| `/portal/tickets` | `{ correo }` | tickets del cliente con horas usadas |
| `/portal/tickets/detalle` | `{ correo, folio }` | ticket + seguimiento visible |
| `/portal/tickets/mensaje` | `{ correo, folio, texto }` | mensaje del cliente |
| `/portal/tickets/resuelto` | `{ correo, folio }` | descuenta `MinutosMinimoIA` y cierra |

| `POST /telegram/webhook` | actualización de Telegram | solo con `X-Telegram-Bot-Api-Secret-Token` válido |

Bot **SILvia** (@SILviaSoporteBot): avisa a Carlos de tickets nuevos y mensajes del cliente con botones
*Tomar* y *Cerrar*; si Carlos responde a un aviso, su texto llega al cliente como nota visible; `/pendientes`
lista los abiertos. Solo acepta acciones del chat `Telegram:ChatIdCarlos`. Requiere `sql/013`.

Errores: 400 dato inválido · 401 sin llave · 403 sin acceso o sin póliza vigente · 404 ticket · 409 sin horas · 429 límite.

## Instalación en la PC
1. `sql\012...` aplicado en la base (primero SILHD_DEV).
2. Login de la API (en SSMS o sqlcmd, contraseña generada en la PC):
   ```sql
   CREATE LOGIN silhd_api WITH PASSWORD = '<contraseña>', CHECK_POLICY = ON;
   USE SILHD_DEV; CREATE USER silhd_api FOR LOGIN silhd_api; ALTER ROLE SIL_HD_PortalApi ADD MEMBER silhd_api;
   ```
   SQL Server debe aceptar autenticación mixta.
3. Copiar `appsettings.Local.ejemplo.json` como `appsettings.Local.json` junto al .exe publicado y llenar contraseña y llave.
4. `powershell -ExecutionPolicy Bypass -File api\instalar-servicio.ps1` (como administrador): publica en
   `C:\SIL\SILHD.Api` y crea/reinicia el servicio `SILHD.Api`.
5. Probar: `curl http://127.0.0.1:5080/salud`.
6. Túnel: `cloudflared` como servicio con `api.silsoporte.com -> http://127.0.0.1:5080`
   ([guía](https://developers.cloudflare.com/tunnel/advanced/local-management/as-a-service/windows/)).
