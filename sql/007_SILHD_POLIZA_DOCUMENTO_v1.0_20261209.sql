/* =====================================================================
   SIL Help Desk - 007 Póliza formal (PDF), estado de cuenta y correo
   Versión 1.0 - 2026-12-09
   ---------------------------------------------------------------------
   Crea (solo tablas propias SIL_HD_, NO toca tablas nativas):
     - SIL_HD_PolizaDocumento   pólizas formales emitidas (PDF con precio,
                                horas y condiciones), folio POL-AAAA-0001.
     - SIL_HD_Config            valores por omisión del documento y datos
                                IMAP (lectura de la bandeja, uso futuro).
                                El correo SALIENTE (SMTP) sigue en dbo.SIL_ConfigSMTP
                                de pólizas, con la contraseña cifrada (DPAPI).
   Idempotente: se puede ejecutar varias veces.
   Revertir: DROP TABLE dbo.SIL_HD_PolizaDocumento;
             DELETE dbo.SIL_HD_Config WHERE Clave LIKE 'Poliza%' OR Clave LIKE 'Imap%';
   ===================================================================== */
SET NOCOUNT ON;
SET XACT_ABORT ON;
SET QUOTED_IDENTIFIER ON;
SET ANSI_NULLS ON;
GO

IF OBJECT_ID('dbo.SIL_HD_Config', 'U') IS NULL
    RAISERROR('Falta ejecutar el script 003 antes que el 007.', 16, 1);
GO

/* ---------------------------------------------------------------------
   1. Pólizas formales emitidas
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_PolizaDocumento', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_PolizaDocumento (
        IdDocumento    INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_SIL_HD_PolizaDocumento PRIMARY KEY,
        Folio          NVARCHAR(20)   NULL,          -- POL-AAAA-0001 (se asigna al guardar)
        Cliente        NVARCHAR(50)   NOT NULL,      -- dbo.clients.CLIENTE
        Fecha          DATE           NOT NULL,
        Lugar          NVARCHAR(150)  NULL,
        Atencion       NVARCHAR(150)  NULL,          -- At'n
        Servicio       NVARCHAR(150)  NULL,
        Articulo       NVARCHAR(60)   NULL,          -- dbo.prods.ARTICULO (línea POLIZAS)
        Horas          DECIMAL(10,2)  NOT NULL,
        Precio         DECIMAL(12,2)  NOT NULL CONSTRAINT DF_SIL_HD_PolizaDocumento_Precio DEFAULT (0),  -- sin IVA
        IvaPct         DECIMAL(5,2)   NOT NULL CONSTRAINT DF_SIL_HD_PolizaDocumento_Iva DEFAULT (16),
        Vigencia       NVARCHAR(300)  NULL,          -- texto de vigencia que va en el documento
        IdRecarga      INT            NULL,          -- dbo.SIL_Recargas.IdRecarga que registró las horas
        ArchivoPDF     NVARCHAR(400)  NULL,
        EnviadoA       NVARCHAR(400)  NULL,
        FechaEnvio     DATETIME2(0)   NULL,
        FechaAlta      DATETIME2(0)   NOT NULL CONSTRAINT DF_SIL_HD_PolizaDocumento_Alta DEFAULT (SYSDATETIME()),
        CONSTRAINT CK_SIL_HD_PolizaDocumento_Horas CHECK (Horas > 0),
        CONSTRAINT CK_SIL_HD_PolizaDocumento_Precio CHECK (Precio >= 0 AND IvaPct >= 0)
    );
    CREATE UNIQUE INDEX UX_SIL_HD_PolizaDocumento_Folio ON dbo.SIL_HD_PolizaDocumento (Folio) WHERE Folio IS NOT NULL;
    CREATE INDEX IX_SIL_HD_PolizaDocumento_Cliente ON dbo.SIL_HD_PolizaDocumento (Cliente, Fecha DESC);
    PRINT 'Creada SIL_HD_PolizaDocumento';
END
GO

/* ---------------------------------------------------------------------
   2. Configuración (solo agrega claves que no existan)
   --------------------------------------------------------------------- */
DECLARE @cfg TABLE (Clave VARCHAR(50), Valor NVARCHAR(500), Descripcion NVARCHAR(200));
INSERT INTO @cfg VALUES
 ('PolizaLugar',     N'Ciudad López Mateos, Estado de México', N'Lugar que aparece en la póliza formal'),
 ('PolizaServicio',  N'MyBusiness POS',                        N'Servicio por omisión de la póliza formal'),
 ('PolizaIvaPct',    N'16',                                    N'IVA (%) de la póliza formal'),
 ('PolizaFirma',     N'Ing. Sergio Carlos Loarca',             N'Nombre que firma la póliza'),
 ('PolizaPuesto',    N'Consultor Especialista MyBusiness POS', N'Puesto bajo la firma'),
 ('PolizaHorario',   N'lunes a viernes de 9:00 a.m. a 6:00 p.m.', N'Horario de soporte remoto'),
 ('PolizaRespuesta', N'36',                                    N'Tiempo máximo de respuesta (horas hábiles)'),
 ('PolizaVigencia',  N'Sin caducidad; las horas estarán vigentes a su favor hasta agotarlas.', N'Texto de vigencia por omisión'),
 ('PolizaCarpeta',   N'',                                      N'Carpeta de los PDF de pólizas (vacío = Documentos\SIL_Polizas)'),
 ('ImapServidor',    N'imap.secureserver.net',                 N'Servidor IMAP (lectura de la bandeja, uso futuro)'),
 ('ImapPuerto',      N'993',                                   N'Puerto IMAP'),
 ('ImapSSL',         N'1',                                     N'IMAP con SSL (1/0)');

INSERT INTO dbo.SIL_HD_Config (Clave, Valor, Descripcion)
SELECT c.Clave, c.Valor, c.Descripcion
  FROM @cfg c
 WHERE NOT EXISTS (SELECT 1 FROM dbo.SIL_HD_Config x WHERE x.Clave = c.Clave);
PRINT CONCAT('Claves de configuración agregadas: ', @@ROWCOUNT);
GO

PRINT '=== Script 007 SIL Help Desk aplicado correctamente ===';
GO
