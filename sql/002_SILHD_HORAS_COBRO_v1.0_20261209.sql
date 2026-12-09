/* =====================================================================
   SIL Help Desk  -  Script 002  -  Horas reales y horas de cobro por ticket
   Archivo : 002_SILHD_HORAS_COBRO_v1.0_20261209.sql
   Base    : SILHD_DEV (después MyBusiness2024)

   Requiere el script 001. Rehace las vistas SIL_HD_vHorasTicket y
   SIL_HD_vTickets para exponer Horas (MinutosReales) y HorasCobro
   (MinutosCobro). Idempotente. No toca datos.
   ===================================================================== */
SET NOCOUNT ON;
GO
IF OBJECT_ID('dbo.SIL_HD_Tickets', 'U') IS NULL
    RAISERROR('Falta ejecutar el script 001 antes que el 002.', 16, 1);
GO

/* ---------------------------------------------------------------------
   9. Vista de horas por ticket (desde SIL_Soportes, se adapta a columnas)
      Horas = tiempo real; HorasCobro = minutos de cobro (si existe la columna)
      Prioridad de detección: *Minutos* -> *Horas* -> *Segundos* -> Inicio/Fin
   --------------------------------------------------------------------- */
DECLARE @expr NVARCHAR(400), @exprCobro NVARCHAR(400), @colCobro SYSNAME, @col SYSNAME, @ini SYSNAME, @fin SYSNAME, @sqlH NVARCHAR(MAX);
DECLARE @num TABLE (name SYSNAME, column_id INT);
INSERT INTO @num
SELECT c.name, c.column_id FROM sys.columns c JOIN sys.types ty ON ty.user_type_id = c.user_type_id
 WHERE c.object_id = OBJECT_ID('dbo.SIL_Soportes') AND ty.name IN ('int','bigint','smallint','decimal','numeric','float','real','money');

SELECT TOP (1) @col = name FROM @num WHERE name LIKE '%Minuto%' ORDER BY CASE WHEN name LIKE '%Cobr%' THEN 1 ELSE 0 END, column_id;
IF @col IS NOT NULL SET @expr = N'SUM(CAST(' + QUOTENAME(@col) + N' AS DECIMAL(18,4))) / 60.0';
IF @expr IS NULL
BEGIN
    SELECT TOP (1) @col = name FROM @num WHERE name LIKE '%Hora%' ORDER BY column_id;
    IF @col IS NOT NULL SET @expr = N'SUM(CAST(' + QUOTENAME(@col) + N' AS DECIMAL(18,4)))';
END
IF @expr IS NULL
BEGIN
    SELECT TOP (1) @col = name FROM @num WHERE name LIKE '%Segundo%' ORDER BY column_id;
    IF @col IS NOT NULL SET @expr = N'SUM(CAST(' + QUOTENAME(@col) + N' AS DECIMAL(18,4))) / 3600.0';
END
IF @expr IS NULL
BEGIN
    SELECT TOP (1) @ini = c.name FROM sys.columns c JOIN sys.types ty ON ty.user_type_id = c.user_type_id
     WHERE c.object_id = OBJECT_ID('dbo.SIL_Soportes') AND ty.name IN ('datetime','datetime2','smalldatetime','datetimeoffset') AND c.name LIKE '%Inicio%' ORDER BY c.column_id;
    SELECT TOP (1) @fin = c.name FROM sys.columns c JOIN sys.types ty ON ty.user_type_id = c.user_type_id
     WHERE c.object_id = OBJECT_ID('dbo.SIL_Soportes') AND ty.name IN ('datetime','datetime2','smalldatetime','datetimeoffset') AND c.name LIKE '%Fin%' ORDER BY c.column_id;
    IF @ini IS NOT NULL AND @fin IS NOT NULL
        SET @expr = N'SUM(CAST(DATEDIFF(SECOND, ' + QUOTENAME(@ini) + N', ' + QUOTENAME(@fin) + N') AS DECIMAL(18,4))) / 3600.0';
END

-- Minutos de cobro (p.ej. MinutosCobro); si no hay, se usan las horas reales
SELECT TOP (1) @colCobro = name FROM @num WHERE name LIKE '%Minuto%Cobr%' OR name LIKE '%Cobr%Minuto%' ORDER BY column_id;
SET @exprCobro = CASE WHEN @colCobro IS NOT NULL THEN N'SUM(CAST(' + QUOTENAME(@colCobro) + N' AS DECIMAL(18,4))) / 60.0' ELSE @expr END;

IF @expr IS NOT NULL AND COL_LENGTH('dbo.SIL_Soportes', 'IdTicket') IS NOT NULL
    SET @sqlH = N'CREATE OR ALTER VIEW dbo.SIL_HD_vHorasTicket AS
SELECT IdTicket, CAST(' + @expr + N' AS DECIMAL(18,2)) AS Horas, CAST(' + @exprCobro + N' AS DECIMAL(18,2)) AS HorasCobro, COUNT(*) AS Registros
  FROM dbo.SIL_Soportes
 WHERE IdTicket IS NOT NULL
 GROUP BY IdTicket;';
ELSE
BEGIN
    PRINT 'AVISO: no se detectó columna de tiempo en SIL_Soportes; SIL_HD_vHorasTicket devuelve 0. Ajustar a mano.';
    SET @sqlH = N'CREATE OR ALTER VIEW dbo.SIL_HD_vHorasTicket AS
SELECT CAST(NULL AS INT) AS IdTicket, CAST(0 AS DECIMAL(18,2)) AS Horas, CAST(0 AS DECIMAL(18,2)) AS HorasCobro, 0 AS Registros WHERE 1 = 0;';
END
EXEC sys.sp_executesql @sqlH;
PRINT 'SIL_HD_vHorasTicket: Horas=' + ISNULL(@expr, '(sin columna de tiempo)') + '  HorasCobro=' + ISNULL(@exprCobro, '-');
GO

/* ---------------------------------------------------------------------
   10. Vista principal de la lista de tickets
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW dbo.SIL_HD_vTickets
AS
SELECT t.IdTicket, t.Folio, t.Cliente,
       CAST(c.NOMBRE AS NVARCHAR(200)) AS ClienteNombre,
       CAST(c.CORREO AS NVARCHAR(200)) AS ClienteCorreo,
       t.Contacto, t.ContactoCorreo, t.ContactoTelefono,
       t.IdCanal, ca.Nombre AS Canal,
       t.IdCategoria, cg.Nombre AS Categoria,
       t.IdPrioridad, p.Nombre AS Prioridad, p.ColorHex,
       t.IdEstatus, e.Nombre AS Estatus, e.EsCerrado,
       t.IdTecnico, tec.Nombre AS Tecnico,
       t.Titulo, t.FechaAlta, t.FechaPrimeraRespuesta, t.FechaCierre, t.FechaModificacion,
       DATEDIFF(DAY, t.FechaAlta, ISNULL(t.FechaCierre, SYSDATETIME())) AS DiasAntiguedad,
       ISNULL(h.Horas, 0) AS Horas,
       ISNULL(h.HorasCobro, 0) AS HorasCobro
  FROM dbo.SIL_HD_Tickets t
  JOIN dbo.SIL_HD_Canales     ca ON ca.IdCanal     = t.IdCanal
  JOIN dbo.SIL_HD_Categorias  cg ON cg.IdCategoria = t.IdCategoria
  JOIN dbo.SIL_HD_Prioridades p  ON p.IdPrioridad  = t.IdPrioridad
  JOIN dbo.SIL_HD_Estatus     e  ON e.IdEstatus    = t.IdEstatus
  LEFT JOIN dbo.clients            c   ON c.CLIENTE    = t.Cliente
  LEFT JOIN dbo.SIL_HD_vTecnicos   tec ON tec.IdTecnico = t.IdTecnico
  LEFT JOIN dbo.SIL_HD_vHorasTicket h  ON h.IdTicket   = t.IdTicket;
GO

PRINT '=== Script 002 SIL Help Desk aplicado correctamente ===';
GO
