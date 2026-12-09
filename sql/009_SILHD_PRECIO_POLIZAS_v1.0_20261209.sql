/* =====================================================================
   SIL Help Desk  -  Script 009  -  Precio de venta de las pólizas
   Archivo : 009_SILHD_PRECIO_POLIZAS_v1.0_20261209.sql
   Base    : SILHD_DEV y MyBusiness2024 (requiere los artículos del 004)

   Pone en la ficha del artículo de MyBusiness el precio de la póliza de
   20 horas (aprobado por Carlos el 2026-12-09):
     POL20H  ->  PRECIO1 = 15,300.00 MXN SIN IVA  (con IVA 16% = 17,748.00)
   MyBusiness guarda PRECIO1 sin impuesto (estaciones.conimpuesto = 0) y
   suma el impuesto de prods.IMPUESTO al vender. POL20H ya tiene IMPUESTO
   'IVA' (16%), igual que el artículo normal de servicio 81111811; el
   script solo lo asegura.

   POL10H: precio PENDIENTE de que Carlos lo confirme (no se toca).

   Qué hace (idempotente; solo datos, sin cambiar esquema):
     - Respaldo previo (una vez): dbo.SIL_HD_Resp_prods_PRECIOS_20261209
       (filas POL10H y POL20H completas, tal como estaban).
     - UPDATE de PRECIO1 e IMPUESTO de POL20H solo si son distintos.

   REVERTIR:
     UPDATE p SET p.PRECIO1 = r.PRECIO1, p.IMPUESTO = r.IMPUESTO
       FROM dbo.prods p
       JOIN dbo.SIL_HD_Resp_prods_PRECIOS_20261209 r ON r.ARTICULO = p.ARTICULO
      WHERE p.ARTICULO IN ('POL10H', 'POL20H');
   ===================================================================== */
SET NOCOUNT ON;
SET XACT_ABORT ON;
GO

IF NOT EXISTS (SELECT 1 FROM dbo.prods WHERE ARTICULO = 'POL20H')
    RAISERROR('Falta el artículo POL20H: ejecutar antes el script 004.', 16, 1);
IF NOT EXISTS (SELECT 1 FROM dbo.impuestos WHERE Impuesto = 'IVA' AND Valor = 16)
    RAISERROR('No existe el impuesto IVA al 16%% en dbo.impuestos.', 16, 1);
GO

/* ---------------------------------------------------------------------
   1. Respaldo
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_Resp_prods_PRECIOS_20261209', 'U') IS NULL
BEGIN
    SELECT *, GETDATE() AS FechaRespaldo
      INTO dbo.SIL_HD_Resp_prods_PRECIOS_20261209
      FROM dbo.prods WHERE ARTICULO IN ('POL10H', 'POL20H');
    PRINT 'Respaldo SIL_HD_Resp_prods_PRECIOS_20261209';
END
GO

/* ---------------------------------------------------------------------
   2. Precio de POL20H (sin IVA) e impuesto IVA 16%
   --------------------------------------------------------------------- */
BEGIN TRANSACTION;

UPDATE dbo.prods
   SET PRECIO1 = 15300.0,
       IMPUESTO = N'IVA'
 WHERE ARTICULO = 'POL20H'
   AND (ISNULL(PRECIO1, 0) <> 15300.0 OR ISNULL(IMPUESTO, N'') <> N'IVA');

IF @@ROWCOUNT = 1
    PRINT 'POL20H: PRECIO1 = 15,300.00 sin IVA (17,748.00 con IVA)';
ELSE
    PRINT 'POL20H ya tenía el precio 15,300.00 e IVA (sin cambios).';

-- POL10H: precio pendiente de confirmar con Carlos.

COMMIT TRANSACTION;
GO

SELECT p.ARTICULO, p.PRECIO1, p.IMPUESTO, i.Valor AS PorcIVA,
       CAST(ROUND(p.PRECIO1 * (1 + i.Valor / 100.0), 2) AS DECIMAL(12, 2)) AS PrecioConIVA
  FROM dbo.prods p
  LEFT JOIN dbo.impuestos i ON i.Impuesto = p.IMPUESTO
 WHERE p.ARTICULO IN ('POL10H', 'POL20H')
 ORDER BY p.ARTICULO;

PRINT '=== Script 009 SIL Help Desk aplicado correctamente ===';
GO
