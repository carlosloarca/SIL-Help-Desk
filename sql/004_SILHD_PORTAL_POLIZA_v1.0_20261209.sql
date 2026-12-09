/* =====================================================================
   SIL Help Desk  -  Script 004  -  Póliza del cliente y usuarios del portal
   Archivo : 004_SILHD_PORTAL_POLIZA_v1.0_20261209.sql
   Base    : SILHD_DEV (después MyBusiness2024, cuando Carlos lo apruebe)
   Requiere: 001-003 y el módulo de pólizas (SIL_Recargas, SIL_Soportes).

   Diseño (no duplica datos de póliza):
     - Las HORAS contratadas siguen en dbo.SIL_Recargas (módulo de pólizas):
       "poner póliza de X horas" = una recarga de X horas.
     - Lo que faltaba (con póliza sí/no, vigencia, renovable) va en
       dbo.SIL_HD_PolizaCliente, una fila por cliente. No se tocan las tablas
       de pólizas ni dbo.clients.
     - Sin vigencia (VigenciaInicio NULL) el saldo es igual al de
       vw_SIL_SaldoClientes (tiempo aire). Con vigencia, solo cuentan las
       recargas y los soportes con fecha dentro de [VigenciaInicio, VigenciaFin].

   Crea (idempotente):
     - SIL_HD_PolizaCliente
     - SIL_HD_PortalUsuarios      correos con acceso al portal de clientes
     - SIL_HD_vSaldoPoliza        contratadas / usadas / restantes (sin precios)
     - SIL_HD_spSaldoPoliza       saldo + horas usadas por ticket de un cliente
     - SIL_HD_Config MinutosMinimoIA = 15
     - SIL_HD_PolizaCliente.Articulo  artículo de póliza ligado al cliente
     - Línea POLIZAS y artículos POL10H / POL20H en las tablas NATIVAS
       dbo.lineas y dbo.prods (solo INSERT, sin cambiar su esquema).
       Respaldo previo en SIL_HD_Resp_lineas_20261209 / SIL_HD_Resp_prods_20261209.
       Revertir: ver la sección 6.
   ===================================================================== */
SET NOCOUNT ON;
SET XACT_ABORT ON;
SET QUOTED_IDENTIFIER ON;
SET ANSI_NULLS ON;
GO

IF OBJECT_ID('dbo.SIL_HD_Config', 'U') IS NULL
    RAISERROR('Falta ejecutar el script 003 antes que el 004.', 16, 1);
GO

/* ---------------------------------------------------------------------
   1. Póliza por cliente (lo que no existía en el módulo de pólizas)
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_PolizaCliente', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_PolizaCliente (
        Cliente           NVARCHAR(50)  NOT NULL CONSTRAINT PK_SIL_HD_PolizaCliente PRIMARY KEY,  -- dbo.clients.CLIENTE
        ConPoliza         BIT           NOT NULL CONSTRAINT DF_SIL_HD_PolizaCliente_Con DEFAULT (1),
        VigenciaInicio    DATE          NULL,      -- NULL = sin vigencia (tiempo aire vitalicio)
        VigenciaFin       DATE          NULL,      -- NULL = sin fecha de fin
        Renovable         BIT           NOT NULL CONSTRAINT DF_SIL_HD_PolizaCliente_Ren DEFAULT (0),
        Notas             NVARCHAR(300) NULL,      -- uso interno, nunca al cliente
        FechaAlta         DATETIME2(0)  NOT NULL CONSTRAINT DF_SIL_HD_PolizaCliente_Alta DEFAULT (SYSDATETIME()),
        FechaModificacion DATETIME2(0)  NULL,
        CONSTRAINT CK_SIL_HD_PolizaCliente_Vigencia CHECK (VigenciaFin IS NULL OR VigenciaInicio IS NULL OR VigenciaFin >= VigenciaInicio)
    );
    PRINT 'Creada SIL_HD_PolizaCliente';
END
GO

-- 1b. Artículo de póliza (dbo.prods.ARTICULO de la línea POLIZAS) ligado al cliente
IF COL_LENGTH('dbo.SIL_HD_PolizaCliente', 'Articulo') IS NULL
BEGIN
    ALTER TABLE dbo.SIL_HD_PolizaCliente ADD Articulo NVARCHAR(60) NULL;
    PRINT 'Agregada SIL_HD_PolizaCliente.Articulo';
END
GO

/* ---------------------------------------------------------------------
   2. Usuarios del portal (correos con acceso)
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_PortalUsuarios', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_PortalUsuarios (
        IdUsuario         INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_SIL_HD_PortalUsuarios PRIMARY KEY,
        Cliente           NVARCHAR(50)  NOT NULL,
        Correo            NVARCHAR(150) NOT NULL CONSTRAINT UQ_SIL_HD_PortalUsuarios_Correo UNIQUE,
        Nombre            NVARCHAR(100) NULL,
        Activo            BIT           NOT NULL CONSTRAINT DF_SIL_HD_PortalUsuarios_Activo DEFAULT (1),
        FechaInvitacion   DATETIME2(0)  NULL,
        FechaAlta         DATETIME2(0)  NOT NULL CONSTRAINT DF_SIL_HD_PortalUsuarios_Alta DEFAULT (SYSDATETIME()),
        FechaUltimoAcceso DATETIME2(0)  NULL
    );
    CREATE INDEX IX_SIL_HD_PortalUsuarios_Cliente ON dbo.SIL_HD_PortalUsuarios (Cliente);
    PRINT 'Creada SIL_HD_PortalUsuarios';
END
GO

/* ---------------------------------------------------------------------
   3. Saldo por cliente con póliza (sin precios)
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW dbo.SIL_HD_vSaldoPoliza
AS
SELECT p.Cliente,
       CAST(c.NOMBRE AS NVARCHAR(200))          AS ClienteNombre,
       p.ConPoliza, p.Articulo, CAST(a.DESCRIP AS NVARCHAR(200)) AS ArticuloDescripcion,
       p.VigenciaInicio, p.VigenciaFin, p.Renovable,
       CAST(CASE WHEN p.VigenciaInicio IS NULL OR
                      (CAST(GETDATE() AS DATE) >= p.VigenciaInicio AND (p.VigenciaFin IS NULL OR CAST(GETDATE() AS DATE) <= p.VigenciaFin))
                 THEN 1 ELSE 0 END AS BIT)      AS Vigente,
       CAST(ISNULL(r.Horas, 0) AS DECIMAL(10,2))             AS HorasContratadas,
       CAST(ISNULL(s.Minutos, 0) / 60.0 AS DECIMAL(10,2))    AS HorasUsadas,
       CAST(ISNULL(r.Horas, 0) - ISNULL(s.Minutos, 0) / 60.0 AS DECIMAL(10,2)) AS HorasRestantes
  FROM dbo.SIL_HD_PolizaCliente p
  LEFT JOIN dbo.clients c ON c.CLIENTE = p.Cliente
  LEFT JOIN dbo.prods a ON a.ARTICULO = p.Articulo
 OUTER APPLY (SELECT SUM(x.Horas) AS Horas
                FROM dbo.SIL_Recargas x
               WHERE x.Cliente = p.Cliente
                 AND (p.VigenciaInicio IS NULL OR x.Fecha >= p.VigenciaInicio)
                 AND (p.VigenciaFin IS NULL OR x.Fecha <= p.VigenciaFin)) r
 OUTER APPLY (SELECT SUM(CAST(y.MinutosCobro AS DECIMAL(18,2))) AS Minutos
                FROM dbo.SIL_Soportes y
               WHERE y.Cliente = p.Cliente AND y.HoraFin IS NOT NULL AND y.NoCobrable = 0
                 AND (p.VigenciaInicio IS NULL OR y.Fecha >= p.VigenciaInicio)
                 AND (p.VigenciaFin IS NULL OR y.Fecha <= p.VigenciaFin)) s;
GO

/* ---------------------------------------------------------------------
   4. SP: saldo de un cliente + horas usadas por ticket (dentro de la vigencia)
      Resultset 1: saldo (una fila; vacío si el cliente no tiene registro de póliza)
      Resultset 2: por ticket (IdTicket NULL = soportes sin ticket)
   --------------------------------------------------------------------- */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spSaldoPoliza
    @Cliente NVARCHAR(50)
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @ini DATE, @fin DATE;
    SELECT @ini = VigenciaInicio, @fin = VigenciaFin FROM dbo.SIL_HD_PolizaCliente WHERE Cliente = @Cliente;

    SELECT * FROM dbo.SIL_HD_vSaldoPoliza WHERE Cliente = @Cliente;

    SELECT s.IdTicket,
           ISNULL(t.Folio, N'(sin ticket)')         AS Folio,
           ISNULL(t.Titulo, N'Soportes sin ticket') AS Titulo,
           ISNULL(e.Nombre, N'')                    AS Estatus,
           COUNT(*)                                 AS Registros,
           CAST(SUM(CAST(s.MinutosReales AS DECIMAL(18,2))) / 60.0 AS DECIMAL(10,2)) AS HorasReales,
           CAST(SUM(CASE WHEN s.NoCobrable = 1 THEN 0 ELSE CAST(s.MinutosCobro AS DECIMAL(18,2)) END) / 60.0 AS DECIMAL(10,2)) AS HorasUsadas,
           MAX(s.HoraFin)                           AS UltimoSoporte
      FROM dbo.SIL_Soportes s
      LEFT JOIN dbo.SIL_HD_Tickets t ON t.IdTicket = s.IdTicket
      LEFT JOIN dbo.SIL_HD_Estatus e ON e.IdEstatus = t.IdEstatus
     WHERE s.Cliente = @Cliente AND s.HoraFin IS NOT NULL
       AND (@ini IS NULL OR s.Fecha >= @ini)
       AND (@fin IS NULL OR s.Fecha <= @fin)
     GROUP BY s.IdTicket, t.Folio, t.Titulo, e.Nombre
     ORDER BY CASE WHEN s.IdTicket IS NULL THEN 1 ELSE 0 END, MAX(s.HoraFin) DESC;
END
GO

/* ---------------------------------------------------------------------
   5. Configuración para el portal (uso futuro)
   --------------------------------------------------------------------- */
IF NOT EXISTS (SELECT 1 FROM dbo.SIL_HD_Config WHERE Clave = 'MinutosMinimoIA')
BEGIN
    INSERT INTO dbo.SIL_HD_Config (Clave, Valor, Descripcion)
    VALUES ('MinutosMinimoIA', N'15', N'Minutos que se descuentan por una atención resuelta por el asistente del portal (soporte nivel 1).');
    PRINT 'SIL_HD_Config MinutosMinimoIA = 15';
END
GO

/* ---------------------------------------------------------------------
   6. La póliza como artículo de MyBusiness POS: línea POLIZAS + artículos
      Tablas NATIVAS tocadas (solo INSERT, sin cambiar esquema):
        dbo.lineas  -> fila Linea = 'POLIZAS' (si no existe)
        dbo.prods   -> filas POL10H y POL20H (si no existen)
      Respaldo previo de las filas relevantes (una sola vez):
        dbo.SIL_HD_Resp_lineas_20261209, dbo.SIL_HD_Resp_prods_20261209
      Valores por omisión copiados del artículo de servicio 81111811
      (soporte técnico): unidad, impuesto, clave SAT, clave unidad, objeto imp.
      Sin inventario. Precio 0: Carlos lo captura en MyBusiness.
      REVERTIR (solo si no se han vendido):
        DELETE dbo.prods  WHERE ARTICULO IN ('POL10H','POL20H')
               AND ARTICULO NOT IN (SELECT ARTICULO FROM dbo.SIL_HD_Resp_prods_20261209);
        DELETE dbo.lineas WHERE Linea = 'POLIZAS'
               AND Linea NOT IN (SELECT Linea FROM dbo.SIL_HD_Resp_lineas_20261209);
        UPDATE dbo.SIL_HD_PolizaCliente SET Articulo = NULL;
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_Resp_lineas_20261209', 'U') IS NULL
BEGIN
    SELECT * INTO dbo.SIL_HD_Resp_lineas_20261209 FROM dbo.lineas WHERE Linea = 'POLIZAS';
    PRINT 'Respaldo SIL_HD_Resp_lineas_20261209';
END
IF OBJECT_ID('dbo.SIL_HD_Resp_prods_20261209', 'U') IS NULL
BEGIN
    SELECT ARTICULO, DESCRIP, LINEA, UNIDAD, IMPUESTO, PRECIO1, INVENT, PARAVENTA, claveprodserv, claveunidad, ObjetoImp
      INTO dbo.SIL_HD_Resp_prods_20261209
      FROM dbo.prods WHERE ARTICULO IN ('POL10H', 'POL20H') OR LINEA = 'POLIZAS';
    PRINT 'Respaldo SIL_HD_Resp_prods_20261209';
END
GO

IF NOT EXISTS (SELECT 1 FROM dbo.lineas WHERE Linea = 'POLIZAS')
BEGIN
    INSERT INTO dbo.lineas (Linea, Descrip, Usuario, usuFecha, usuHora)
    VALUES ('POLIZAS', N'Pólizas de soporte SIL', 'SIL', CAST(GETDATE() AS DATE), CONVERT(NVARCHAR(8), GETDATE(), 108));
    PRINT 'Creada línea POLIZAS';
END
GO

DECLARE @unidad NVARCHAR(60) = N'SERVICIO', @imp NVARCHAR(60) = N'IVA',
        @sat VARCHAR(50) = '81111811', @satU VARCHAR(50) = 'E48', @obj NVARCHAR(4) = N'02';
SELECT TOP 1 @unidad = ISNULL(NULLIF(UNIDAD, ''), @unidad), @imp = ISNULL(NULLIF(IMPUESTO, ''), @imp),
       @sat = ISNULL(NULLIF(claveprodserv, ''), @sat), @satU = ISNULL(NULLIF(claveunidad, ''), @satU),
       @obj = ISNULL(NULLIF(ObjetoImp, ''), @obj)
  FROM dbo.prods WHERE ARTICULO = '81111811';
IF NOT EXISTS (SELECT 1 FROM dbo.impuestos WHERE IMPUESTO = @imp)
    SELECT TOP 1 @imp = IMPUESTO FROM dbo.impuestos ORDER BY CASE WHEN IMPUESTO LIKE 'IVA%' THEN 0 ELSE 1 END;

INSERT INTO dbo.prods (ARTICULO, DESCRIP, LINEA, UNIDAD, IMPUESTO, INVENT, PARAVENTA, PRECIO1,
                       claveprodserv, claveunidad, ObjetoImp, OBSERV, USUARIO, USUFECHA, USUHORA)
SELECT v.Articulo, v.Descrip, 'POLIZAS', @unidad, @imp, 0, 1, 0,
       @sat, @satU, @obj, N'Póliza de soporte SIL. Las horas se cargan en SILPolizas (Póliza y portal del cliente).',
       'SIL', CAST(GETDATE() AS DATE), CONVERT(NVARCHAR(8), GETDATE(), 108)
  FROM (VALUES ('POL10H', N'POLIZA DE SOPORTE SIL 10 HORAS'),
               ('POL20H', N'POLIZA DE SOPORTE SIL 20 HORAS')) v(Articulo, Descrip)
 WHERE NOT EXISTS (SELECT 1 FROM dbo.prods x WHERE x.ARTICULO = v.Articulo);
IF @@ROWCOUNT > 0 PRINT 'Artículos de póliza dados de alta en la línea POLIZAS';
GO
PRINT '=== Script 004 SIL Help Desk aplicado correctamente ===';
GO
