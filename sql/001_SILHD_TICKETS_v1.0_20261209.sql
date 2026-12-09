/* =====================================================================
   SIL Help Desk  -  Script 001  -  Núcleo de tickets
   Archivo : 001_SILHD_TICKETS_v1.0_20261209.sql
   Base    : SILHD_DEV (después MyBusiness2024)
   Autor   : Soluciones Integrales Loarca (SIL)

   Crea (idempotente, se puede ejecutar varias veces):
     - Catálogos: SIL_HD_Canales, SIL_HD_Categorias, SIL_HD_Prioridades, SIL_HD_Estatus
     - SIL_HD_Folios           consecutivo por año  -> HD-AAAA-0001
     - SIL_HD_Tickets          encabezado del ticket
     - SIL_HD_Seguimiento      notas (interna / visible al cliente) + historial automático
     - Columna IdTicket en SIL_Soportes (módulo de pólizas) + FK + índice
     - Triggers: historial de alta, cambio de estatus y reasignación; fechas automáticas
     - SP SIL_HD_spTicket_Insertar        alta con folio automático
     - SP SIL_HD_spSeguimiento_Agregar    agrega nota y marca primera respuesta
     - Vistas SIL_HD_vTecnicos, SIL_HD_vHorasTicket, SIL_HD_vTickets

   NO modifica tablas nativas de MyBusiness (dbo.clients solo se lee).
   Requiere SQL Server 2016 SP1 o superior (CREATE OR ALTER).
   ===================================================================== */
SET NOCOUNT ON;
SET XACT_ABORT ON;
GO

/* ---------------------------------------------------------------------
   1. Catálogos
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_Canales', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_Canales (
        IdCanal   INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_SIL_HD_Canales PRIMARY KEY,
        Nombre    NVARCHAR(50)      NOT NULL CONSTRAINT UQ_SIL_HD_Canales_Nombre UNIQUE,
        Orden     INT               NOT NULL CONSTRAINT DF_SIL_HD_Canales_Orden DEFAULT (0),
        Activo    BIT               NOT NULL CONSTRAINT DF_SIL_HD_Canales_Activo DEFAULT (1)
    );
    PRINT 'Creada SIL_HD_Canales';
END
GO
MERGE dbo.SIL_HD_Canales AS t
USING (VALUES (N'WhatsApp',1),(N'Teléfono',2),(N'Correo',3),(N'Presencial',4),(N'Remoto',5),(N'Telegram',6)) AS s(Nombre,Orden)
   ON t.Nombre = s.Nombre
WHEN NOT MATCHED THEN INSERT (Nombre, Orden) VALUES (s.Nombre, s.Orden);
GO

IF OBJECT_ID('dbo.SIL_HD_Categorias', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_Categorias (
        IdCategoria INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_SIL_HD_Categorias PRIMARY KEY,
        Nombre      NVARCHAR(80)      NOT NULL CONSTRAINT UQ_SIL_HD_Categorias_Nombre UNIQUE,
        Orden       INT               NOT NULL CONSTRAINT DF_SIL_HD_Categorias_Orden DEFAULT (0),
        Activo      BIT               NOT NULL CONSTRAINT DF_SIL_HD_Categorias_Activo DEFAULT (1)
    );
    PRINT 'Creada SIL_HD_Categorias';
END
GO
MERGE dbo.SIL_HD_Categorias AS t
USING (VALUES (N'Instalación / Actualización',1),(N'Facturación CFDI',2),(N'Base de datos',3),
              (N'Inventarios',4),(N'Punto de venta',5),(N'Reportes',6),(N'Hardware / Periféricos',7),
              (N'Red / Conectividad',8),(N'Capacitación',9),(N'Desarrollo a la medida',10),(N'Otro',99)) AS s(Nombre,Orden)
   ON t.Nombre = s.Nombre
WHEN NOT MATCHED THEN INSERT (Nombre, Orden) VALUES (s.Nombre, s.Orden);
GO

IF OBJECT_ID('dbo.SIL_HD_Prioridades', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_Prioridades (
        IdPrioridad   TINYINT      NOT NULL CONSTRAINT PK_SIL_HD_Prioridades PRIMARY KEY,
        Nombre        NVARCHAR(20) NOT NULL CONSTRAINT UQ_SIL_HD_Prioridades_Nombre UNIQUE,
        ColorHex      CHAR(7)      NOT NULL,          -- color de la fila en la lista
        HorasObjetivo INT          NULL               -- meta de atención (referencia SLA)
    );
    PRINT 'Creada SIL_HD_Prioridades';
END
GO
MERGE dbo.SIL_HD_Prioridades AS t
USING (VALUES (1,N'Baja','#88BFC9',72),(2,N'Media','#226D89',24),(3,N'Alta','#E0A030',8),(4,N'Crítica','#D9534F',2)) AS s(IdPrioridad,Nombre,ColorHex,HorasObjetivo)
   ON t.IdPrioridad = s.IdPrioridad
WHEN NOT MATCHED THEN INSERT (IdPrioridad, Nombre, ColorHex, HorasObjetivo) VALUES (s.IdPrioridad, s.Nombre, s.ColorHex, s.HorasObjetivo);
GO

IF OBJECT_ID('dbo.SIL_HD_Estatus', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_Estatus (
        IdEstatus TINYINT      NOT NULL CONSTRAINT PK_SIL_HD_Estatus PRIMARY KEY,
        Nombre    NVARCHAR(30) NOT NULL CONSTRAINT UQ_SIL_HD_Estatus_Nombre UNIQUE,
        EsCerrado BIT          NOT NULL CONSTRAINT DF_SIL_HD_Estatus_EsCerrado DEFAULT (0),
        Orden     INT          NOT NULL CONSTRAINT DF_SIL_HD_Estatus_Orden DEFAULT (0)
    );
    PRINT 'Creada SIL_HD_Estatus';
END
GO
MERGE dbo.SIL_HD_Estatus AS t
USING (VALUES (1,N'Abierto',0,1),(2,N'En proceso',0,2),(3,N'Pendiente cliente',0,3),(4,N'Cerrado',1,4)) AS s(IdEstatus,Nombre,EsCerrado,Orden)
   ON t.IdEstatus = s.IdEstatus
WHEN NOT MATCHED THEN INSERT (IdEstatus, Nombre, EsCerrado, Orden) VALUES (s.IdEstatus, s.Nombre, s.EsCerrado, s.Orden);
GO

/* ---------------------------------------------------------------------
   2. Folios por año
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_Folios', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_Folios (
        Anio    SMALLINT NOT NULL CONSTRAINT PK_SIL_HD_Folios PRIMARY KEY,
        Ultimo  INT      NOT NULL CONSTRAINT DF_SIL_HD_Folios_Ultimo DEFAULT (0)
    );
    PRINT 'Creada SIL_HD_Folios';
END
GO

/* ---------------------------------------------------------------------
   3. Tickets
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_Tickets', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_Tickets (
        IdTicket              INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_SIL_HD_Tickets PRIMARY KEY,
        Folio                 VARCHAR(15)    NOT NULL CONSTRAINT UQ_SIL_HD_Tickets_Folio UNIQUE,
        Cliente               NVARCHAR(50)   NOT NULL,     -- dbo.clients.CLIENTE (sin FK: tabla nativa)
        Contacto              NVARCHAR(100)  NULL,
        ContactoCorreo        NVARCHAR(150)  NULL,
        ContactoTelefono      NVARCHAR(30)   NULL,
        IdCanal               INT            NOT NULL CONSTRAINT FK_SIL_HD_Tickets_Canal      REFERENCES dbo.SIL_HD_Canales(IdCanal),
        IdCategoria           INT            NOT NULL CONSTRAINT FK_SIL_HD_Tickets_Categoria  REFERENCES dbo.SIL_HD_Categorias(IdCategoria),
        IdPrioridad           TINYINT        NOT NULL CONSTRAINT FK_SIL_HD_Tickets_Prioridad  REFERENCES dbo.SIL_HD_Prioridades(IdPrioridad),
        IdEstatus             TINYINT        NOT NULL CONSTRAINT DF_SIL_HD_Tickets_Estatus DEFAULT (1)
                                                      CONSTRAINT FK_SIL_HD_Tickets_Estatus    REFERENCES dbo.SIL_HD_Estatus(IdEstatus),
        IdTecnico             INT            NULL,         -- SIL_Tecnicos (FK abajo si se detecta la PK)
        Titulo                NVARCHAR(150)  NOT NULL,
        Descripcion           NVARCHAR(MAX)  NULL,
        FechaAlta             DATETIME2(0)   NOT NULL CONSTRAINT DF_SIL_HD_Tickets_FechaAlta DEFAULT (SYSDATETIME()),
        FechaPrimeraRespuesta DATETIME2(0)   NULL,
        FechaCierre           DATETIME2(0)   NULL,
        FechaModificacion     DATETIME2(0)   NULL,
        IdTecnicoAlta         INT            NULL,         -- quién capturó
        IdTecnicoModifico     INT            NULL          -- quién hizo el último cambio (lo usa el trigger)
    );
    CREATE INDEX IX_SIL_HD_Tickets_Estatus   ON dbo.SIL_HD_Tickets (IdEstatus, IdPrioridad) INCLUDE (FechaAlta, Cliente, IdTecnico);
    CREATE INDEX IX_SIL_HD_Tickets_Cliente   ON dbo.SIL_HD_Tickets (Cliente, FechaAlta);
    CREATE INDEX IX_SIL_HD_Tickets_Tecnico   ON dbo.SIL_HD_Tickets (IdTecnico, IdEstatus);
    CREATE INDEX IX_SIL_HD_Tickets_FechaAlta ON dbo.SIL_HD_Tickets (FechaAlta);
    PRINT 'Creada SIL_HD_Tickets';
END
GO

/* ---------------------------------------------------------------------
   4. Seguimiento (notas + historial automático)
      Tipo: ALTA | NOTA | ESTATUS | ASIGNACION
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_Seguimiento', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_Seguimiento (
        IdSeguimiento     INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_SIL_HD_Seguimiento PRIMARY KEY,
        IdTicket          INT           NOT NULL CONSTRAINT FK_SIL_HD_Seguimiento_Ticket REFERENCES dbo.SIL_HD_Tickets(IdTicket) ON DELETE CASCADE,
        Fecha             DATETIME2(0)  NOT NULL CONSTRAINT DF_SIL_HD_Seguimiento_Fecha DEFAULT (SYSDATETIME()),
        IdTecnico         INT           NULL,
        Tipo              VARCHAR(12)   NOT NULL CONSTRAINT CK_SIL_HD_Seguimiento_Tipo CHECK (Tipo IN ('ALTA','NOTA','ESTATUS','ASIGNACION')),
        VisibleCliente    BIT           NOT NULL CONSTRAINT DF_SIL_HD_Seguimiento_Visible DEFAULT (0),
        Texto             NVARCHAR(MAX) NOT NULL,
        IdEstatusAnterior TINYINT       NULL,
        IdEstatusNuevo    TINYINT       NULL
    );
    CREATE INDEX IX_SIL_HD_Seguimiento_Ticket ON dbo.SIL_HD_Seguimiento (IdTicket, Fecha);
    PRINT 'Creada SIL_HD_Seguimiento';
END
GO

/* ---------------------------------------------------------------------
   5. FK a SIL_Tecnicos (solo si existe y su PK es una sola columna)
   --------------------------------------------------------------------- */
DECLARE @pkTec SYSNAME =
   (SELECT TOP (1) c.name
      FROM sys.indexes i
      JOIN sys.index_columns ic ON ic.object_id = i.object_id AND ic.index_id = i.index_id
      JOIN sys.columns c        ON c.object_id = ic.object_id AND c.column_id = ic.column_id
     WHERE i.object_id = OBJECT_ID('dbo.SIL_Tecnicos') AND i.is_primary_key = 1
       AND (SELECT COUNT(*) FROM sys.index_columns x WHERE x.object_id = i.object_id AND x.index_id = i.index_id) = 1);

IF @pkTec IS NOT NULL AND OBJECT_ID('dbo.FK_SIL_HD_Tickets_Tecnico', 'F') IS NULL
BEGIN
    DECLARE @sqlFk NVARCHAR(MAX) =
        N'ALTER TABLE dbo.SIL_HD_Tickets WITH CHECK ADD CONSTRAINT FK_SIL_HD_Tickets_Tecnico FOREIGN KEY (IdTecnico) REFERENCES dbo.SIL_Tecnicos(' + QUOTENAME(@pkTec) + N');';
    BEGIN TRY
        EXEC sys.sp_executesql @sqlFk;
        PRINT 'FK SIL_HD_Tickets -> SIL_Tecnicos(' + @pkTec + ') creada';
    END TRY
    BEGIN CATCH
        PRINT 'AVISO: no se pudo crear FK a SIL_Tecnicos: ' + ERROR_MESSAGE();
    END CATCH
END
GO

/* ---------------------------------------------------------------------
   6. SIL_Soportes.IdTicket  (liga el tiempo de pólizas al ticket)
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_Soportes', 'U') IS NOT NULL
BEGIN
    IF COL_LENGTH('dbo.SIL_Soportes', 'IdTicket') IS NULL
    BEGIN
        ALTER TABLE dbo.SIL_Soportes ADD IdTicket INT NULL;
        PRINT 'Agregada columna SIL_Soportes.IdTicket';
    END
END
ELSE
    PRINT 'AVISO: no existe dbo.SIL_Soportes; se omite la columna IdTicket.';
GO
IF OBJECT_ID('dbo.SIL_Soportes', 'U') IS NOT NULL
BEGIN
    IF OBJECT_ID('dbo.FK_SIL_Soportes_HD_Ticket', 'F') IS NULL
        EXEC (N'ALTER TABLE dbo.SIL_Soportes WITH CHECK ADD CONSTRAINT FK_SIL_Soportes_HD_Ticket FOREIGN KEY (IdTicket) REFERENCES dbo.SIL_HD_Tickets(IdTicket);');
    IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('dbo.SIL_Soportes') AND name = 'IX_SIL_Soportes_IdTicket')
        EXEC (N'CREATE INDEX IX_SIL_Soportes_IdTicket ON dbo.SIL_Soportes (IdTicket) WHERE IdTicket IS NOT NULL;');
END
GO

/* ---------------------------------------------------------------------
   7. Vista de técnicos (se adapta a las columnas reales de SIL_Tecnicos)
      (la usa el trigger de cambios para el historial de reasignación)
   --------------------------------------------------------------------- */
DECLARE @pk SYSNAME, @nom SYSNAME, @act SYSNAME, @sqlV NVARCHAR(MAX);

SELECT TOP (1) @pk = c.name
  FROM sys.indexes i
  JOIN sys.index_columns ic ON ic.object_id = i.object_id AND ic.index_id = i.index_id
  JOIN sys.columns c        ON c.object_id = ic.object_id AND c.column_id = ic.column_id
 WHERE i.object_id = OBJECT_ID('dbo.SIL_Tecnicos') AND i.is_primary_key = 1;

SELECT TOP (1) @nom = c.name
  FROM sys.columns c JOIN sys.types ty ON ty.user_type_id = c.user_type_id
 WHERE c.object_id = OBJECT_ID('dbo.SIL_Tecnicos') AND ty.name IN ('nvarchar','varchar','nchar','char')
 ORDER BY CASE WHEN c.name LIKE '%Nombre%' THEN 0 ELSE 1 END, c.column_id;

SELECT TOP (1) @act = c.name
  FROM sys.columns c JOIN sys.types ty ON ty.user_type_id = c.user_type_id
 WHERE c.object_id = OBJECT_ID('dbo.SIL_Tecnicos') AND ty.name = 'bit' AND c.name LIKE '%Activ%';

IF @pk IS NOT NULL AND @nom IS NOT NULL
    SET @sqlV = N'CREATE OR ALTER VIEW dbo.SIL_HD_vTecnicos AS
SELECT CAST(' + QUOTENAME(@pk) + N' AS INT) AS IdTecnico,
       CAST(' + QUOTENAME(@nom) + N' AS NVARCHAR(100)) AS Nombre,
       ' + CASE WHEN @act IS NULL THEN N'CAST(1 AS BIT)' ELSE N'CAST(' + QUOTENAME(@act) + N' AS BIT)' END + N' AS Activo
  FROM dbo.SIL_Tecnicos;';
ELSE
BEGIN
    PRINT 'AVISO: no se detectó dbo.SIL_Tecnicos; SIL_HD_vTecnicos queda vacía.';
    SET @sqlV = N'CREATE OR ALTER VIEW dbo.SIL_HD_vTecnicos AS
SELECT CAST(NULL AS INT) AS IdTecnico, CAST(NULL AS NVARCHAR(100)) AS Nombre, CAST(1 AS BIT) AS Activo WHERE 1 = 0;';
END
EXEC sys.sp_executesql @sqlV;
PRINT 'SIL_HD_vTecnicos: PK=' + ISNULL(@pk,'-') + ' Nombre=' + ISNULL(@nom,'-') + ' Activo=' + ISNULL(@act,'(fijo 1)');
GO

/* ---------------------------------------------------------------------
   8. Triggers de historial
   --------------------------------------------------------------------- */
CREATE OR ALTER TRIGGER dbo.TR_SIL_HD_Tickets_Alta
ON dbo.SIL_HD_Tickets
AFTER INSERT
AS
BEGIN
    SET NOCOUNT ON;
    INSERT INTO dbo.SIL_HD_Seguimiento (IdTicket, Fecha, IdTecnico, Tipo, VisibleCliente, Texto, IdEstatusNuevo)
    SELECT i.IdTicket, i.FechaAlta, i.IdTecnicoAlta, 'ALTA', 1,
           N'Ticket ' + i.Folio + N' abierto: ' + i.Titulo, i.IdEstatus
      FROM inserted i;
END
GO

CREATE OR ALTER TRIGGER dbo.TR_SIL_HD_Tickets_Cambios
ON dbo.SIL_HD_Tickets
AFTER UPDATE
AS
BEGIN
    SET NOCOUNT ON;
    IF TRIGGER_NESTLEVEL(@@PROCID) > 1 RETURN;   -- evita recursión por el UPDATE de abajo

    /* Historial de cambio de estatus (visible al cliente) */
    INSERT INTO dbo.SIL_HD_Seguimiento (IdTicket, IdTecnico, Tipo, VisibleCliente, Texto, IdEstatusAnterior, IdEstatusNuevo)
    SELECT i.IdTicket, i.IdTecnicoModifico, 'ESTATUS', 1,
           N'Estatus: ' + ea.Nombre + N' -> ' + en.Nombre,
           d.IdEstatus, i.IdEstatus
      FROM inserted i
      JOIN deleted  d  ON d.IdTicket = i.IdTicket
      JOIN dbo.SIL_HD_Estatus ea ON ea.IdEstatus = d.IdEstatus
      JOIN dbo.SIL_HD_Estatus en ON en.IdEstatus = i.IdEstatus
     WHERE d.IdEstatus <> i.IdEstatus;

    /* Historial de reasignación (interno) */
    INSERT INTO dbo.SIL_HD_Seguimiento (IdTicket, IdTecnico, Tipo, VisibleCliente, Texto)
    SELECT i.IdTicket, i.IdTecnicoModifico, 'ASIGNACION', 0,
           N'Técnico: ' + ISNULL(ta.Nombre, N'(sin asignar)') + N' -> ' + ISNULL(tn.Nombre, N'(sin asignar)')
      FROM inserted i
      JOIN deleted  d ON d.IdTicket = i.IdTicket
      LEFT JOIN dbo.SIL_HD_vTecnicos ta ON ta.IdTecnico = d.IdTecnico
      LEFT JOIN dbo.SIL_HD_vTecnicos tn ON tn.IdTecnico = i.IdTecnico
     WHERE ISNULL(d.IdTecnico, -1) <> ISNULL(i.IdTecnico, -1);

    /* Fechas automáticas */
    UPDATE t SET
        FechaModificacion     = SYSDATETIME(),
        FechaPrimeraRespuesta = CASE WHEN t.FechaPrimeraRespuesta IS NULL AND i.IdEstatus <> 1 THEN SYSDATETIME() ELSE t.FechaPrimeraRespuesta END,
        FechaCierre           = CASE WHEN en.EsCerrado = 1 AND ea.EsCerrado = 0 THEN SYSDATETIME()
                                     WHEN en.EsCerrado = 0 THEN NULL
                                     ELSE t.FechaCierre END
      FROM dbo.SIL_HD_Tickets t
      JOIN inserted i ON i.IdTicket = t.IdTicket
      JOIN deleted  d ON d.IdTicket = t.IdTicket
      JOIN dbo.SIL_HD_Estatus ea ON ea.IdEstatus = d.IdEstatus
      JOIN dbo.SIL_HD_Estatus en ON en.IdEstatus = i.IdEstatus;
END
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

/* ---------------------------------------------------------------------
   11. SP: alta de ticket con folio HD-AAAA-0001
   --------------------------------------------------------------------- */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spTicket_Insertar
    @Cliente          NVARCHAR(50),
    @Contacto         NVARCHAR(100) = NULL,
    @ContactoCorreo   NVARCHAR(150) = NULL,
    @ContactoTelefono NVARCHAR(30)  = NULL,
    @IdCanal          INT,
    @IdCategoria      INT,
    @IdPrioridad      TINYINT,
    @IdTecnico        INT           = NULL,
    @Titulo           NVARCHAR(150),
    @Descripcion      NVARCHAR(MAX) = NULL,
    @IdTecnicoAlta    INT           = NULL,
    @IdTicket         INT           OUTPUT,
    @Folio            VARCHAR(15)   OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    DECLARE @anio SMALLINT = YEAR(SYSDATETIME()), @n INT;
    DECLARE @ids TABLE (IdTicket INT);

    BEGIN TRAN;
        UPDATE dbo.SIL_HD_Folios WITH (UPDLOCK, HOLDLOCK)
           SET @n = Ultimo = Ultimo + 1
         WHERE Anio = @anio;

        IF @@ROWCOUNT = 0
        BEGIN
            SET @n = 1;
            INSERT INTO dbo.SIL_HD_Folios (Anio, Ultimo) VALUES (@anio, 1);
        END

        SET @Folio = 'HD-' + CAST(@anio AS VARCHAR(4)) + '-' + RIGHT('0000' + CAST(@n AS VARCHAR(10)), CASE WHEN @n > 9999 THEN LEN(@n) ELSE 4 END);

        INSERT INTO dbo.SIL_HD_Tickets
               (Folio, Cliente, Contacto, ContactoCorreo, ContactoTelefono, IdCanal, IdCategoria, IdPrioridad,
                IdEstatus, IdTecnico, Titulo, Descripcion, IdTecnicoAlta, IdTecnicoModifico)
        OUTPUT inserted.IdTicket INTO @ids
        VALUES (@Folio, @Cliente, @Contacto, @ContactoCorreo, @ContactoTelefono, @IdCanal, @IdCategoria, @IdPrioridad,
                1, @IdTecnico, @Titulo, @Descripcion, @IdTecnicoAlta, @IdTecnicoAlta);

        SELECT @IdTicket = IdTicket FROM @ids;
    COMMIT;
END
GO

/* ---------------------------------------------------------------------
   12. SP: agregar nota de seguimiento
   --------------------------------------------------------------------- */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spSeguimiento_Agregar
    @IdTicket       INT,
    @IdTecnico      INT = NULL,
    @Texto          NVARCHAR(MAX),
    @VisibleCliente BIT = 0
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRAN;
        INSERT INTO dbo.SIL_HD_Seguimiento (IdTicket, IdTecnico, Tipo, VisibleCliente, Texto)
        VALUES (@IdTicket, @IdTecnico, 'NOTA', @VisibleCliente, @Texto);

        -- La primera nota visible al cliente cuenta como primera respuesta
        IF @VisibleCliente = 1
            UPDATE dbo.SIL_HD_Tickets
               SET FechaPrimeraRespuesta = SYSDATETIME()
             WHERE IdTicket = @IdTicket AND FechaPrimeraRespuesta IS NULL;
    COMMIT;
END
GO

PRINT '=== Script 001 SIL Help Desk aplicado correctamente ===';
GO
