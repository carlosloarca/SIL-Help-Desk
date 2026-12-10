/* =====================================================================
   SIL Help Desk  -  Script 014  -  Precio de la póliza de 10 horas
   Archivo : 014_SILHD_PRECIO_POL10H_v1.0_20261210.sql
   Base    : SILHD_DEV y MyBusiness2024 (requiere los artículos del 004)

   Pone en la ficha del artículo de MyBusiness el precio de la póliza de
   10 horas (decidido por Carlos el 2026-12-09; corregido a 8,000 el 2026-12-10):
     POL10H  ->  PRECIO1 = 8,000.00 MXN SIN IVA  (con IVA 16% = 9,280.00)
   Igual que el 009 (POL20H): PRECIO1 sin impuesto, IMPUESTO 'IVA'.

   Qué hace (idempotente; solo datos, sin cambiar esquema):
     - Respaldo previo (una vez): dbo.SIL_HD_Resp_prods_POL10H_20261210
     - UPDATE de PRECIO1 e IMPUESTO de POL10H solo si son distintos.

   REVERTIR:
     UPDATE p SET p.PRECIO1 = r.PRECIO1, p.IMPUESTO = r.IMPUESTO
       FROM dbo.prods p
       JOIN dbo.SIL_HD_Resp_prods_POL10H_20261210 r ON r.ARTICULO = p.ARTICULO
      WHERE p.ARTICULO = 'POL10H';
   ===================================================================== */
SET NOCOUNT ON;
SET XACT_ABORT ON;
GO

IF NOT EXISTS (SELECT 1 FROM dbo.prods WHERE ARTICULO = 'POL10H')
    RAISERROR('Falta el artículo POL10H: ejecutar antes el script 004.', 16, 1);
IF NOT EXISTS (SELECT 1 FROM dbo.impuestos WHERE Impuesto = 'IVA' AND Valor = 16)
    RAISERROR('No existe el impuesto IVA al 16%% en dbo.impuestos.', 16, 1);
GO

IF OBJECT_ID('dbo.SIL_HD_Resp_prods_POL10H_20261210', 'U') IS NULL
BEGIN
    SELECT *, GETDATE() AS FechaRespaldo
      INTO dbo.SIL_HD_Resp_prods_POL10H_20261210
      FROM dbo.prods WHERE ARTICULO = 'POL10H';
    PRINT 'Respaldo SIL_HD_Resp_prods_POL10H_20261210';
END
GO

BEGIN TRANSACTION;

UPDATE dbo.prods
   SET PRECIO1 = 8000.0,
       IMPUESTO = N'IVA'
 WHERE ARTICULO = 'POL10H'
   AND (ISNULL(PRECIO1, 0) <> 8000.0 OR ISNULL(IMPUESTO, N'') <> N'IVA');

IF @@ROWCOUNT = 1
    PRINT 'POL10H: PRECIO1 = 8,000.00 sin IVA (9,280.00 con IVA)';
ELSE
    PRINT 'POL10H ya tenía el precio 8,000.00 e IVA (sin cambios).';

COMMIT TRANSACTION;
GO

SELECT p.ARTICULO, p.PRECIO1, p.IMPUESTO, i.Valor AS PorcIVA,
       CAST(ROUND(p.PRECIO1 * (1 + i.Valor / 100.0), 2) AS DECIMAL(12, 2)) AS PrecioConIVA
  FROM dbo.prods p
  LEFT JOIN dbo.impuestos i ON i.Impuesto = p.IMPUESTO
 WHERE p.ARTICULO IN ('POL10H', 'POL20H')
 ORDER BY p.ARTICULO;

PRINT '=== Script 014 SIL Help Desk aplicado correctamente ===';
GO
