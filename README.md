# SIL Help Desk

Módulo interno de Help Desk de **Soluciones Integrales Loarca (SIL)** para dar seguimiento a los casos de soporte de clientes de MyBusiness POS V24.
VB.NET WinForms · .NET Framework 4.8 · x64 · SQL Server (`.\MYBUSINESSPOSV24`).

## Contenido

| Ruta | Qué es |
|---|---|
| `sql/001_SILHD_TICKETS_v1.0_20261209.sql` | Modelo de datos del núcleo de tickets (idempotente) |
| `sql/002_SILHD_HORAS_COBRO_v1.0_20261209.sql` | Horas reales (MinutosReales) y de cobro (MinutosCobro) por ticket; solo para bases que ya tenían el 001 anterior |
| `src/HelpDesk/HDDb.vb` | Conexión y helpers de consultas parametrizadas |
| `src/HelpDesk/HDTickets.vb` | Capa de datos de tickets, catálogos y seguimiento |
| `src/HelpDesk/HDTema.vb` | Tema oscuro y controles con la paleta SIL |
| `src/HelpDesk/HDRecursos.vb` | Ícono en Base64 |
| `src/HelpDesk/FrmHDTickets.vb` | Pantalla principal: lista con filtros, colores por prioridad y días de antigüedad |
| `src/HelpDesk/FrmHDTicket.vb` | Alta / edición / cierre y seguimiento (notas internas o visibles al cliente) |
| `src/SILHelpDesk.vbproj`, `Programa.vb`, `App.config` | Proyecto de prueba independiente |

## Modelo de datos (script 001)

| Objeto | Para qué |
|---|---|
| `SIL_HD_Canales`, `SIL_HD_Categorias` | Catálogos editables (WhatsApp, Teléfono, Correo, Presencial, Remoto, Telegram / categorías MyBusiness) |
| `SIL_HD_Prioridades` | Baja, Media, Alta, Crítica, con color y horas objetivo |
| `SIL_HD_Estatus` | Abierto, En proceso, Pendiente cliente, Cerrado (`EsCerrado`) |
| `SIL_HD_Folios` | Consecutivo por año → `HD-AAAA-0001` |
| `SIL_HD_Tickets` | Ticket: cliente (`dbo.clients.CLIENTE`, sin FK a la tabla nativa), contacto, canal, categoría, prioridad, estatus, técnico, título, descripción, fechas de alta / primera respuesta / cierre |
| `SIL_HD_Seguimiento` | Historial: `ALTA`, `NOTA`, `ESTATUS`, `ASIGNACION`; cada registro con `VisibleCliente` |
| `SIL_Soportes.IdTicket` | Columna nueva (NULL) + FK + índice filtrado: liga el tiempo de pólizas al ticket |
| `TR_SIL_HD_Tickets_Alta` / `TR_SIL_HD_Tickets_Cambios` | Registran solos el alta, los cambios de estatus y reasignaciones; ponen fecha de primera respuesta y de cierre |
| `SIL_HD_spTicket_Insertar` | Alta con folio automático (bloqueo para que no se repita) |
| `SIL_HD_spSeguimiento_Agregar` | Agrega nota; la primera nota visible al cliente marca la primera respuesta |
| `SIL_HD_vTecnicos`, `SIL_HD_vHorasTicket`, `SIL_HD_vTickets` | Vistas; las dos primeras se generan leyendo las columnas reales de `SIL_Tecnicos` y `SIL_Soportes` |

Reglas: no se modifica ninguna tabla nativa de MyBusiness; `dbo.clients` solo se lee.

## Instalación y prueba

1. **Base de datos**: abrir `sql/001_SILHD_TICKETS_v1.0_20261209.sql` en SSMS conectado a `.\MYBUSINESSPOSV24`, base **SILHD_DEV**, y ejecutar (F5). Revisar en *Mensajes* las líneas `SIL_HD_vTecnicos:` y `SIL_HD_vHorasTicket:` para confirmar qué columnas detectó. Se puede volver a ejecutar sin problema.
2. **Probar solo**: abrir `src/SILHelpDesk.vbproj` en Visual Studio 2019/2022, compilar en x64 y ejecutar. La conexión está en `App.config` (`SILHD`, autenticación de Windows). Si se usa usuario `sa`, cambiar la cadena solo en la copia local; no subir contraseñas.
3. **Integrar a la app de pólizas**: agregar los archivos de `src/HelpDesk/` al proyecto existente, agregar la referencia `System.Configuration` y la cadena `SILHD` (o asignar `HDDb.CadenaConexion = <cadena de Datos.vb>` al arrancar). Abrir con `New FrmHDTickets().Show()`. Si se conoce el técnico logueado: `HDSesion.IdTecnicoActual = <IdTecnico>`.
4. **Ligar horas**: en la captura de soportes de pólizas, usar `HDTickets.TicketsActivosCliente(cliente)` para un combo y guardar `SIL_Soportes.IdTicket`. Las horas aparecen en la lista y en el ticket.

### Prueba rápida
- Crear un ticket (Ctrl+N) → debe asignar `HD-2026-0001`.
- Cambiar estatus a *En proceso* y guardar → aparece en el seguimiento y se llena *Primera respuesta*.
- Agregar una nota interna y otra visible (las internas salen en ámbar).
- *Cerrar ticket* → queda la fecha de cierre; *Reabrir* la limpia.

## Pendiente (siguientes entregables)
- Correo al cliente al abrir/cerrar (CorreoSMTP / MailKit, CC de respaldo, solo notas visibles).
- Reporte PDF del ticket (QuestPDF, mismo estilo que pólizas).
- Bot de Telegram con IA.
