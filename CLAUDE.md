# CLAUDE.md — SIL Help Desk

- VB.NET WinForms, .NET Framework 4.8, x64. Se integra a la app de pólizas de SIL (MyBusiness POS V24).
- Pantallas 100% por código (sin .Designer.vb), tema oscuro, paleta SIL #133B5F / #226D89 / #88BFC9 (ver `HDTema.vb`).
- Imágenes solo en Base64 (`HDRecursos.vb` o el `Recursos.vb` de pólizas).
- Consultas siempre parametrizadas (`HDDb.P`). Nunca concatenar valores del usuario.
- Tablas propias con prefijo `SIL_HD_`. No modificar tablas nativas de MyBusiness (`dbo.clients` solo lectura).
- Scripts SQL idempotentes, nombre `NNN_SILHD_<DESCRIPCION>_vX.Y_AAAAMMDD.sql` en `sql/`.
- Nunca subir credenciales; la cadena se lee de `App.config` (`SILHD`).
- Respuestas y comentarios en español.
