/* =====================================================================
   SIL Help Desk  -  Script 003  -  Configuración y correo
   Archivo : 003_SILHD_CONFIG_CORREO_v1.0_20261209.sql
   Base    : SILHD_DEV (después MyBusiness2024)
   Requiere: 001 (y 002) aplicados.

   Crea / ajusta (idempotente, se puede ejecutar varias veces):
     - SIL_HD_Config (Clave / Valor)
         CorreoCC     copia de respaldo de los correos del Help Desk.
                      Valor inicial: CopiaRespaldo del perfil SMTP predeterminado
                      de pólizas (dbo.SIL_ConfigSMTP), si existe.
     - SIL_HD_Seguimiento: el tipo 'CORREO' (registro interno de envíos)
   ===================================================================== */
SET NOCOUNT ON;
SET XACT_ABORT ON;
GO

IF OBJECT_ID('dbo.SIL_HD_Config', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_Config (
        Clave             VARCHAR(50)    NOT NULL CONSTRAINT PK_SIL_HD_Config PRIMARY KEY,
        Valor             NVARCHAR(500)  NULL,
        Descripcion       NVARCHAR(200)  NULL,
        FechaModificacion DATETIME2(0)   NOT NULL CONSTRAINT DF_SIL_HD_Config_Fecha DEFAULT (SYSDATETIME())
    );
    PRINT 'Creada SIL_HD_Config';
END
GO

IF NOT EXISTS (SELECT 1 FROM dbo.SIL_HD_Config WHERE Clave = 'CorreoCC')
BEGIN
    DECLARE @cc NVARCHAR(500) = NULL;
    IF OBJECT_ID('dbo.SIL_ConfigSMTP', 'U') IS NOT NULL AND COL_LENGTH('dbo.SIL_ConfigSMTP', 'CopiaRespaldo') IS NOT NULL
        EXEC sys.sp_executesql
            N'SELECT TOP (1) @cc = CAST(CopiaRespaldo AS NVARCHAR(500)) FROM dbo.SIL_ConfigSMTP ORDER BY Predeterminado DESC, IdConfig DESC;',
            N'@cc NVARCHAR(500) OUTPUT', @cc = @cc OUTPUT;
    INSERT INTO dbo.SIL_HD_Config (Clave, Valor, Descripcion)
    VALUES ('CorreoCC', @cc, N'Copia (CC) de los correos de apertura y cierre de tickets. Vacío = sin copia.');
    PRINT 'CorreoCC inicial: ' + ISNULL(@cc, '(vacío)');
END
GO

/* Tipo CORREO en el seguimiento (entrada interna "Correo enviado a ...") */
IF EXISTS (SELECT 1 FROM sys.check_constraints
            WHERE name = 'CK_SIL_HD_Seguimiento_Tipo' AND definition NOT LIKE '%CORREO%')
BEGIN
    ALTER TABLE dbo.SIL_HD_Seguimiento DROP CONSTRAINT CK_SIL_HD_Seguimiento_Tipo;
    PRINT 'Quitado CK_SIL_HD_Seguimiento_Tipo anterior';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = 'CK_SIL_HD_Seguimiento_Tipo')
BEGIN
    ALTER TABLE dbo.SIL_HD_Seguimiento WITH CHECK ADD CONSTRAINT CK_SIL_HD_Seguimiento_Tipo
        CHECK (Tipo IN ('ALTA','NOTA','ESTATUS','ASIGNACION','CORREO'));
    PRINT 'CK_SIL_HD_Seguimiento_Tipo: incluye CORREO';
END
GO

DECLARE @v NVARCHAR(500) = (SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = 'CorreoCC');
PRINT 'SIL_HD_Config CorreoCC = ' + ISNULL(@v, '(vacío)');
PRINT '=== Script 003 SIL Help Desk aplicado correctamente ===';
GO
