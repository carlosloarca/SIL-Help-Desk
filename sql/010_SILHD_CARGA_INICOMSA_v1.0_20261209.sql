/* =====================================================================
   SIL Help Desk  -  Script 010  -  Carga de la póliza real de INICOMSA
   Archivo : 010_SILHD_CARGA_INICOMSA_v1.0_20261209.sql
   Base    : SILHD_DEV (producción solo con el OK escrito de Carlos)
   Requiere: 004 (SIL_HD_PolizaCliente) y 007 (SIL_HD_PolizaDocumento)

   Datos que dio Carlos el 2026-12-09 (bitácora y corte de horas):
     Cliente 000002 INSTRUMENTOS INDUSTRIALES Y COMERCIALES (INICOMSA)
     Póliza 20 horas (POL20H), activada el 21/08/2026 con factura WEB355,
     sin caducidad. Póliza formal del 30/06/2026, At'n Cuauhtémoc,
     $15,300.00 + IVA. 11 intervenciones del 26/08 al 09/12/2026
     (11:04:57 en total). Técnico: Ing. Carlos Loarca.

   Qué hace (idempotente: si se corre dos veces no duplica nada):
     0. Respaldo (una vez) de lo que ya tenga el cliente 000002 en
        SIL_HD_PolizaCliente, SIL_Recargas y SIL_Soportes:
        dbo.SIL_HD_Resp_INICOMSA_PolizaCliente_20261209
        dbo.SIL_HD_Resp_INICOMSA_Recargas_20261209
        dbo.SIL_HD_Resp_INICOMSA_Soportes_20261209
        dbo.SIL_HD_Resp_INICOMSA_BitacoraCorreo_20261209 (intentos de correo de esos soportes)
     1. Si @QuitarPruebasPrevias = 1: borra la recarga 'SALDO-INICIAL'
        de 20 h y los soportes de prueba ("...PRUEBA...") del 000002,
        (y su registro en SIL_BitacoraCorreo), para que la póliza no
        quede en 40 h. Todo queda en los respaldos.
     2. Póliza del cliente (SIL_HD_PolizaCliente): POL20H, vigencia desde
        2026-08-21 sin fin, renovable, Notas 'Factura WEB355'.
     3. Recarga de 20 h, fecha 2026-08-21, folio 'WEB355'.
     4. Póliza formal (SIL_HD_PolizaDocumento) con folio POL-2026-NNNN
        ligada a esa recarga (no suma horas otra vez).
     5. Los 11 servicios en SIL_Soportes: HoraInicio 09:00 del día y
        HoraFin = inicio + duración exacta (segundos).
        OJO: MinutosReales y MinutosCobro son columnas calculadas de
        pólizas. MinutosCobro redondea cada servicio hacia arriba a
        bloques de 15 min, así que el sistema descuenta 12:30 h (saldo
        7:30) y no 11:04:57 (saldo 8:55:03) como la bitácora de Carlos.

   REVERTIR:
     DECLARE @c NVARCHAR(50) = N'000002';
     DELETE FROM dbo.SIL_HD_PolizaDocumento
      WHERE Cliente = @c AND IdRecarga IN (SELECT IdRecarga FROM dbo.SIL_Recargas WHERE Cliente = @c AND Folio = 'WEB355');
     DELETE FROM dbo.SIL_Soportes          -- los 11 servicios: 09:00:00 exacto de esos días
      WHERE Cliente = @c AND IdTecnico = 1 AND CAST(HoraInicio AS TIME) = '09:00:00'
        AND CAST(HoraInicio AS DATE) IN ('2026-08-26','2026-09-23','2026-10-05','2026-10-07','2026-10-23','2026-10-30',
                                         '2026-11-05','2026-11-23','2026-11-27','2026-12-07','2026-12-09');
     DELETE FROM dbo.SIL_Recargas WHERE Cliente = @c AND Folio = 'WEB355';
     DELETE FROM dbo.SIL_HD_PolizaCliente WHERE Cliente = @c;
     -- Lo que había antes (respaldos):
     SET IDENTITY_INSERT dbo.SIL_Recargas ON;
     INSERT INTO dbo.SIL_Recargas (IdRecarga, Cliente, Fecha, Horas, Folio, Observaciones, FechaAlta)
     SELECT IdRecarga, Cliente, Fecha, Horas, Folio, Observaciones, FechaAlta FROM dbo.SIL_HD_Resp_INICOMSA_Recargas_20261209 r
      WHERE NOT EXISTS (SELECT 1 FROM dbo.SIL_Recargas x WHERE x.IdRecarga = r.IdRecarga);
     SET IDENTITY_INSERT dbo.SIL_Recargas OFF;
     SET IDENTITY_INSERT dbo.SIL_Soportes ON;
     INSERT INTO dbo.SIL_Soportes (IdSoporte, Cliente, IdTecnico, IdEtiqueta, HoraInicio, HoraFin, Concepto, Descripcion,
                                   NoCobrable, Enviado, FechaEnvio, RutaPDF, FechaAlta, IdTicket)
     SELECT IdSoporte, Cliente, IdTecnico, IdEtiqueta, HoraInicio, HoraFin, Concepto, Descripcion,
            NoCobrable, Enviado, FechaEnvio, RutaPDF, FechaAlta, IdTicket FROM dbo.SIL_HD_Resp_INICOMSA_Soportes_20261209 r
      WHERE NOT EXISTS (SELECT 1 FROM dbo.SIL_Soportes x WHERE x.IdSoporte = r.IdSoporte);
     SET IDENTITY_INSERT dbo.SIL_Soportes OFF;
     SET IDENTITY_INSERT dbo.SIL_BitacoraCorreo ON;
     INSERT INTO dbo.SIL_BitacoraCorreo (IdBitacora, IdSoporte, Para, CC, Resultado, Mensaje, Fecha)
     SELECT IdBitacora, IdSoporte, Para, CC, Resultado, Mensaje, Fecha FROM dbo.SIL_HD_Resp_INICOMSA_BitacoraCorreo_20261209 r
      WHERE NOT EXISTS (SELECT 1 FROM dbo.SIL_BitacoraCorreo x WHERE x.IdBitacora = r.IdBitacora);
     SET IDENTITY_INSERT dbo.SIL_BitacoraCorreo OFF;
     INSERT INTO dbo.SIL_HD_PolizaCliente (Cliente, ConPoliza, VigenciaInicio, VigenciaFin, Renovable, Notas, FechaAlta, FechaModificacion, Articulo)
     SELECT Cliente, ConPoliza, VigenciaInicio, VigenciaFin, Renovable, Notas, FechaAlta, FechaModificacion, Articulo
       FROM dbo.SIL_HD_Resp_INICOMSA_PolizaCliente_20261209;
   ===================================================================== */
SET NOCOUNT ON;
SET XACT_ABORT ON;
SET QUOTED_IDENTIFIER ON;
SET ANSI_NULLS ON;
GO

IF OBJECT_ID('dbo.SIL_HD_PolizaCliente', 'U') IS NULL OR OBJECT_ID('dbo.SIL_HD_PolizaDocumento', 'U') IS NULL
    RAISERROR('Faltan tablas: ejecutar antes los scripts 004 y 007.', 16, 1);
IF NOT EXISTS (SELECT 1 FROM dbo.clients WHERE CLIENTE = N'000002')
    RAISERROR('No existe el cliente 000002 (INICOMSA) en dbo.clients.', 16, 1);
IF NOT EXISTS (SELECT 1 FROM dbo.SIL_Tecnicos WHERE IdTecnico = 1)
    RAISERROR('No existe el técnico 1 (Ing. Carlos Loarca) en SIL_Tecnicos.', 16, 1);
GO

/* ---------------------------------------------------------------------
   0. Respaldo de lo que ya tiene el cliente (una sola vez)
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_Resp_INICOMSA_PolizaCliente_20261209', 'U') IS NULL
BEGIN
    SELECT *, GETDATE() AS FechaRespaldo INTO dbo.SIL_HD_Resp_INICOMSA_PolizaCliente_20261209
      FROM dbo.SIL_HD_PolizaCliente WHERE Cliente = N'000002';
    SELECT *, GETDATE() AS FechaRespaldo INTO dbo.SIL_HD_Resp_INICOMSA_Recargas_20261209
      FROM dbo.SIL_Recargas WHERE Cliente = N'000002';
    SELECT IdSoporte, Cliente, IdTecnico, IdEtiqueta, HoraInicio, HoraFin, Concepto, Descripcion,
           NoCobrable, Enviado, FechaEnvio, RutaPDF, FechaAlta, IdTicket, GETDATE() AS FechaRespaldo
      INTO dbo.SIL_HD_Resp_INICOMSA_Soportes_20261209
      FROM dbo.SIL_Soportes WHERE Cliente = N'000002';
    PRINT 'Respaldo SIL_HD_Resp_INICOMSA_*_20261209';
END
IF OBJECT_ID('dbo.SIL_HD_Resp_INICOMSA_BitacoraCorreo_20261209', 'U') IS NULL
BEGIN
    SELECT b.*, GETDATE() AS FechaRespaldo INTO dbo.SIL_HD_Resp_INICOMSA_BitacoraCorreo_20261209
      FROM dbo.SIL_BitacoraCorreo b
     WHERE b.IdSoporte IN (SELECT IdSoporte FROM dbo.SIL_Soportes WHERE Cliente = N'000002');
    PRINT 'Respaldo SIL_HD_Resp_INICOMSA_BitacoraCorreo_20261209';
END
GO

BEGIN TRANSACTION;

DECLARE @c NVARCHAR(50) = N'000002';
DECLARE @QuitarPruebasPrevias BIT = 1;   -- 1 = quitar SALDO-INICIAL y soportes de prueba del 000002
DECLARE @n INT;

/* ---------------------------------------------------------------------
   1. Datos de prueba previos del cliente
   --------------------------------------------------------------------- */
IF @QuitarPruebasPrevias = 1
BEGIN
    -- intentos de correo registrados de esos soportes de prueba (quedan en el respaldo)
    DELETE FROM dbo.SIL_BitacoraCorreo
     WHERE IdSoporte IN (SELECT IdSoporte FROM dbo.SIL_Soportes WHERE Cliente = @c AND Concepto LIKE '%PRUEBA%');
    DELETE FROM dbo.SIL_Soportes
     WHERE Cliente = @c AND Concepto LIKE '%PRUEBA%';
    SET @n = @@ROWCOUNT;
    DELETE FROM dbo.SIL_Recargas WHERE Cliente = @c AND Folio = 'SALDO-INICIAL';
    PRINT CONCAT('Pruebas previas quitadas: ', @n, ' soportes, ', @@ROWCOUNT, ' recarga(s) SALDO-INICIAL');
END

/* ---------------------------------------------------------------------
   2. Póliza del cliente
   --------------------------------------------------------------------- */
MERGE dbo.SIL_HD_PolizaCliente AS t
USING (SELECT @c AS Cliente) AS s ON t.Cliente = s.Cliente
WHEN MATCHED THEN UPDATE SET ConPoliza = 1, VigenciaInicio = '2026-08-21', VigenciaFin = NULL, Renovable = 1,
                             Notas = N'Factura WEB355', Articulo = N'POL20H', FechaModificacion = SYSDATETIME()
WHEN NOT MATCHED THEN INSERT (Cliente, ConPoliza, VigenciaInicio, VigenciaFin, Renovable, Notas, Articulo)
                      VALUES (@c, 1, '2026-08-21', NULL, 1, N'Factura WEB355', N'POL20H');
PRINT 'Póliza del cliente: POL20H desde 21/08/2026, sin caducidad';

/* ---------------------------------------------------------------------
   3. Recarga de 20 horas (factura WEB355)
   --------------------------------------------------------------------- */
DECLARE @rec INT = (SELECT TOP 1 IdRecarga FROM dbo.SIL_Recargas WHERE Cliente = @c AND Folio = 'WEB355' ORDER BY IdRecarga);
IF @rec IS NULL
BEGIN
    INSERT INTO dbo.SIL_Recargas (Cliente, Fecha, Horas, Folio, Observaciones)
    VALUES (@c, '2026-08-21', 20, 'WEB355', 'Póliza 20 horas - factura WEB355');
    SET @rec = SCOPE_IDENTITY();
    PRINT CONCAT('Recarga WEB355 (20 h) IdRecarga=', @rec);
END
ELSE
    PRINT CONCAT('Recarga WEB355 ya existía (IdRecarga=', @rec, ')');

/* ---------------------------------------------------------------------
   4. Póliza formal (mismo folio que da la app: POL-AAAA-NNNN)
   --------------------------------------------------------------------- */
IF NOT EXISTS (SELECT 1 FROM dbo.SIL_HD_PolizaDocumento WHERE Cliente = @c AND IdRecarga = @rec)
BEGIN
    DECLARE @ult INT = (SELECT ISNULL(MAX(CAST(RIGHT(Folio, 4) AS INT)), 0) FROM dbo.SIL_HD_PolizaDocumento WITH (UPDLOCK, HOLDLOCK)
                         WHERE Folio LIKE 'POL-2026-%');
    DECLARE @folio NVARCHAR(20) = CONCAT('POL-2026-', RIGHT('0000' + CAST(@ult + 1 AS VARCHAR(10)), 4));
    INSERT INTO dbo.SIL_HD_PolizaDocumento (Folio, Cliente, Fecha, Lugar, Atencion, Servicio, Articulo, Horas, Precio, IvaPct, Vigencia, IdRecarga)
    VALUES (@folio, @c, '2026-06-30',
            ISNULL((SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = 'PolizaLugar'), N'Ciudad López Mateos, Estado de México'),
            N'Cuauhtémoc',
            ISNULL((SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = 'PolizaServicio'), N'MyBusiness POS'),
            N'POL20H', 20, 15300, 16,
            ISNULL((SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = 'PolizaVigencia'), N'Sin caducidad; las horas estarán vigentes a su favor hasta agotarlas.'),
            @rec);
    PRINT CONCAT('Póliza formal ', @folio, ' (30/06/2026, $15,300.00 + IVA)');
END
ELSE
    PRINT 'La póliza formal de WEB355 ya existía (sin cambios).';

/* ---------------------------------------------------------------------
   5. Bitácora: 11 servicios (duración exacta en segundos)
   --------------------------------------------------------------------- */
DECLARE @s TABLE (Dia DATE, Seg INT, Concepto NVARCHAR(200), Descripcion NVARCHAR(1000));
INSERT INTO @s VALUES
 ('2026-08-26',   251, N'Requisitos PDF/JavaScript VUCEM (DHL)',          N'Consulta requisitos PDF/JavaScript para Ventanilla Única VUCEM (DHL).'),
 ('2026-09-23',   607, N'Cambio de fecha en entrada de pedimento',        N'Consulta cambio de fecha en entrada de pedimento.'),
 ('2026-10-05',  3864, N'Delia: pedimento duplicado y formato',           N'Soporte Delia: eliminación de pedimento duplicado y corrección de formato/espacios en pedimento (26 80 3577 6128554).'),
 ('2026-10-07',  2443, N'Cuauhtémoc: error 339 en CONFIGETIQUETA',        N'Soporte Cuauhtémoc: resolución de error 339 (ImpresoraDeEtiquetas.PortOpen) en CONFIGETIQUETA.'),
 ('2026-10-23',    73, N'Bloqueo en lista de facturas (Dulce)',           N'Revisión bloqueo en lista de facturas en equipo de Dulce.'),
 ('2026-10-30',  5308, N'Impresora en computadora de Dulce',              N'Configuración y revisión de impresora en computadora de Dulce.'),
 ('2026-11-05',   581, N'Seguimiento de impresión (Dulce)',               N'Seguimiento de impresión en máquina de Dulce.'),
 ('2026-11-23',   716, N'Soporte técnico general',                        N'Soporte técnico general.'),
 ('2026-11-27',  5547, N'Impresión en equipos de Dulce y Fer',            N'Soporte de impresión en equipos de Dulce y Fer.'),
 ('2026-12-07',  5985, N'Delia: impresora de remisiones y Transportes',   N'Soporte Delia: impresora de remisiones, vista preliminar en servidor y validación división Transportes (000850 / zona TR).'),
 ('2026-12-09', 14522, N'Comparativa XML Bio Pappel y portal',            N'Revisión comparativa XML Bio Pappel (AA-7628 vs AA-7621) y ajuste de estructura para portal.');

INSERT INTO dbo.SIL_Soportes (Cliente, IdTecnico, HoraInicio, HoraFin, Concepto, Descripcion, NoCobrable, Enviado)
SELECT @c, 1, DATEADD(HOUR, 9, CAST(s.Dia AS DATETIME)), DATEADD(SECOND, s.Seg, DATEADD(HOUR, 9, CAST(s.Dia AS DATETIME))),
       s.Concepto, s.Descripcion, 0, 0
  FROM @s s
 WHERE NOT EXISTS (SELECT 1 FROM dbo.SIL_Soportes x
                    WHERE x.Cliente = @c AND x.HoraInicio = DATEADD(HOUR, 9, CAST(s.Dia AS DATETIME)) AND x.Concepto = s.Concepto);
PRINT CONCAT('Servicios agregados: ', @@ROWCOUNT, ' (de 11)');

COMMIT TRANSACTION;
GO

/* ---------------------------------------------------------------------
   Resumen
   --------------------------------------------------------------------- */
SELECT Cliente, VigenciaInicio, VigenciaFin, HorasContratadas, HorasUsadas, HorasRestantes
  FROM dbo.SIL_HD_vSaldoPoliza WHERE Cliente = N'000002';

SELECT COUNT(*) AS Servicios,
       CONVERT(CHAR(8), DATEADD(SECOND, SUM(DATEDIFF(SECOND, HoraInicio, HoraFin)), 0), 108) AS TiempoExacto,
       SUM(MinutosReales) AS MinutosReales, SUM(MinutosCobro) AS MinutosCobro
  FROM dbo.SIL_Soportes WHERE Cliente = N'000002' AND NoCobrable = 0;

PRINT '=== Script 010 SIL Help Desk aplicado correctamente ===';
GO
