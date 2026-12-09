# CLAUDE.md — SIL Help Desk

- VB.NET WinForms, .NET Framework 4.8, x64. Se integra a la app de pólizas de SIL (MyBusiness POS V24).
- Pantallas 100% por código (sin .Designer.vb), tema oscuro, paleta SIL #133B5F / #226D89 / #88BFC9 (ver `HDTema.vb`).
- Imágenes solo en Base64 (`HDRecursos.vb` o el `Recursos.vb` de pólizas).
- Consultas siempre parametrizadas (`HDDb.P`). Nunca concatenar valores del usuario.
- Tablas propias con prefijo `SIL_HD_`. No modificar tablas nativas de MyBusiness (`dbo.clients` solo lectura).
- Scripts SQL idempotentes, nombre `NNN_SILHD_<DESCRIPCION>_vX.Y_AAAAMMDD.sql` en `sql/`.
- Nunca subir credenciales; la cadena se lee de `App.config` (`SILHD`).
- Respuestas y comentarios en español.
- Todo `src/HelpDesk` va dentro de `Namespace HelpDesk` (la app de pólizas vincula esos .vb y su `Datos.vb` también tiene `P`, `Clientes`, etc.).
- Producción: scripts 001-003 aplicados en MyBusiness2024 el 2026-12-09 (pruebas en SILHD_DEV).
- Pólizas (`F:\SIL\APLICACIONES LOARCA\SILPolizas_VB`, vincula `F:\SIL\APLICACIONES LOARCA\SIL-Help-Desk\src\HelpDesk`) asigna al arrancar `HDDb.CadenaConexion`, `HDCorreo.Enviador` (CorreoSMTP.EnviarHtml) y `HDReportePDF.Logo`. El proyecto independiente no envía correo.
- Correo y PDF del ticket: solo seguimiento `VisibleCliente = 1`; nunca notas internas, precios ni horas de cobro.
- Excepciones autorizadas a "no tocar tablas nativas" (solo INSERT/UPDATE de filas, nunca esquema, con respaldo `SIL_HD_Resp_<tabla>_AAAAMMDD` antes):
  - 004: línea `POLIZAS` en `dbo.lineas` y artículos `POL10H`/`POL20H` en `dbo.prods` (la póliza es un artículo de MyBusiness).
  - 005: botón "Póliza SIL" en la forma `CLIENTES` de `dbo.formasdelta` (una copia por base; no afecta otras bases).
- Póliza: horas contratadas = `dbo.SIL_Recargas` (pólizas); `SIL_HD_PolizaCliente` guarda vigencia y artículo. `SILPolizas.exe --cliente=<CLAVE> [--base=<BD>]` abre solo "Póliza y portal del cliente".
- 004 y 005: aplicados solo en SILHD_DEV (2026-12-09); producción pendiente de aprobación de Carlos.
