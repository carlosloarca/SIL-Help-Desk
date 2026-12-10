/* =====================================================================
   012_SILHD_PORTAL_API_v1.0_20261210.sql
   SIL Help Desk - Objetos que usa la API del portal de soporte (Wix)

   Requiere: 001-004 (tickets, horas, config, póliza y usuarios del portal).
   Crea / actualiza (idempotente, se puede volver a ejecutar):
     - Canal "Portal web"
     - SIL_HD_Seguimiento.Autor  (NULL = técnico, 'CLIENTE', 'IA')
     - SIL_HD_PortalBitacora     (cada llamada de la API)
     - SIL_HD_BaseConocimiento   (respuestas de nivel 1 que usa la IA)
     - Técnico inactivo "Asistente SIL (IA)" en SIL_Tecnicos (para el
       descuento de MinutosMinimoIA de los tickets que resuelve la IA)
     - Claves de SIL_HD_Config Portal*
     - SP SIL_HD_spPortal_*  (todo por correo del miembro; nunca recibe
       la clave de cliente desde el navegador)
     - Rol SIL_HD_PortalApi con EXECUTE solo sobre esos SP

   El login de la API (usuario de SQL con contraseña) NO va aquí: se crea
   en la PC con sqlcmd y la contraseña solo vive en la configuración local
   de la API. Ver el final del script.

   NO modifica tablas nativas de MyBusiness (dbo.clients solo se lee).
   Al cliente nunca se le devuelven notas internas, precios ni minutos
   reales contra minutos de cobro.
   ===================================================================== */
SET NOCOUNT ON;
SET XACT_ABORT ON;
-- Obligatorio: SIL_Soportes tiene índices filtrados y sobre columna calculada.
-- sqlcmd usa QUOTED_IDENTIFIER OFF por omisión; sin esto el INSERT de los SP falla (error 1934).
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

IF OBJECT_ID('dbo.SIL_HD_PolizaCliente', 'U') IS NULL OR OBJECT_ID('dbo.SIL_HD_PortalUsuarios', 'U') IS NULL
    THROW 50000, 'Falta el script 004 (SIL_HD_PolizaCliente / SIL_HD_PortalUsuarios).', 1;
GO

/* ---------------------------------------------------------------------
   1. Canal "Portal web"
   --------------------------------------------------------------------- */
IF NOT EXISTS (SELECT 1 FROM dbo.SIL_HD_Canales WHERE Nombre = N'Portal web')
BEGIN
    INSERT INTO dbo.SIL_HD_Canales (Nombre, Orden) VALUES (N'Portal web', 7);
    PRINT 'Canal Portal web agregado';
END
GO

/* ---------------------------------------------------------------------
   2. Autor del seguimiento (NULL = técnico, como hasta hoy)
   --------------------------------------------------------------------- */
IF COL_LENGTH('dbo.SIL_HD_Seguimiento', 'Autor') IS NULL
BEGIN
    ALTER TABLE dbo.SIL_HD_Seguimiento ADD Autor VARCHAR(10) NULL
        CONSTRAINT CK_SIL_HD_Seguimiento_Autor CHECK (Autor IS NULL OR Autor IN ('CLIENTE','IA'));
    PRINT 'Agregada SIL_HD_Seguimiento.Autor';
END
GO

/* ---------------------------------------------------------------------
   3. Bitácora de la API
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_PortalBitacora', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_PortalBitacora (
        IdBitacora BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_SIL_HD_PortalBitacora PRIMARY KEY,
        Fecha      DATETIME2(0)  NOT NULL CONSTRAINT DF_SIL_HD_PortalBitacora_Fecha DEFAULT (SYSDATETIME()),
        Correo     NVARCHAR(150) NULL,
        Accion     VARCHAR(40)   NOT NULL,
        Resultado  VARCHAR(20)   NOT NULL,      -- OK, DENEGADO, ERROR
        Detalle    NVARCHAR(500) NULL,
        IdTicket   INT           NULL
    );
    CREATE INDEX IX_SIL_HD_PortalBitacora_Fecha ON dbo.SIL_HD_PortalBitacora (Fecha);
    PRINT 'Creada SIL_HD_PortalBitacora';
END
GO

/* ---------------------------------------------------------------------
   4. Base de conocimiento (nivel 1)
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_BaseConocimiento', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.SIL_HD_BaseConocimiento (
        IdArticulo        INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_SIL_HD_BaseConocimiento PRIMARY KEY,
        Titulo            NVARCHAR(150) NOT NULL,
        Sintomas          NVARCHAR(MAX) NULL,
        Solucion          NVARCHAR(MAX) NOT NULL,   -- pasos que la IA puede dar al cliente
        Nivel             TINYINT       NOT NULL CONSTRAINT DF_SIL_HD_BaseConocimiento_Nivel DEFAULT (1)
                                        CONSTRAINT CK_SIL_HD_BaseConocimiento_Nivel CHECK (Nivel IN (1,2,3)),
        IdCategoria       INT           NULL CONSTRAINT FK_SIL_HD_BaseConocimiento_Categoria REFERENCES dbo.SIL_HD_Categorias(IdCategoria),
        IdTicketOrigen    INT           NULL,       -- ticket cerrado del que salió
        Activo            BIT           NOT NULL CONSTRAINT DF_SIL_HD_BaseConocimiento_Activo DEFAULT (1),
        FechaAlta         DATETIME2(0)  NOT NULL CONSTRAINT DF_SIL_HD_BaseConocimiento_Alta DEFAULT (SYSDATETIME()),
        FechaModificacion DATETIME2(0)  NULL
    );
    PRINT 'Creada SIL_HD_BaseConocimiento';
END
GO

/* ---------------------------------------------------------------------
   5. Técnico "Asistente SIL (IA)" (inactivo: no sale en los combos)
   --------------------------------------------------------------------- */
IF NOT EXISTS (SELECT 1 FROM dbo.SIL_Tecnicos WHERE Nombre = N'Asistente SIL (IA)')
BEGIN
    BEGIN TRY
        INSERT INTO dbo.SIL_Tecnicos (Nombre, Iniciales, Activo) VALUES (N'Asistente SIL (IA)', N'IA', 0);
        PRINT 'Técnico Asistente SIL (IA) agregado (inactivo)';
    END TRY
    BEGIN CATCH
        PRINT 'AVISO: no se pudo agregar el técnico de la IA: ' + ERROR_MESSAGE();
    END CATCH
END
GO

/* ---------------------------------------------------------------------
   6. Configuración del portal
   --------------------------------------------------------------------- */
DECLARE @idIA INT = (SELECT TOP (1) IdTecnico FROM dbo.SIL_Tecnicos WHERE Nombre = N'Asistente SIL (IA)');
DECLARE @idCarlos INT = (SELECT TOP (1) IdTecnico FROM dbo.SIL_Tecnicos WHERE Nombre LIKE N'%Carlos%' ORDER BY IdTecnico);

MERGE dbo.SIL_HD_Config AS t
USING (VALUES
    ('PortalIdTecnicoIA',            CAST(ISNULL(@idIA, ISNULL(@idCarlos, 1)) AS NVARCHAR(20)), N'IdTecnico al que se cargan los minutos de los tickets que resuelve la IA del portal.'),
    ('PortalIdTecnicoEscalamiento',  CAST(ISNULL(@idCarlos, 1) AS NVARCHAR(20)),                 N'IdTecnico al que se asignan los tickets que la IA escala (nivel 2 y 3).'),
    ('PortalMaxTicketsHora',         N'5',                                                       N'Máximo de tickets nuevos por cliente por hora desde el portal.'),
    ('PortalPermitirSinSaldo',       N'1',                                                       N'1 = el cliente con saldo agotado puede abrir tickets (se avisa para renovar); 0 = no.')
) AS s(Clave, Valor, Descripcion)
   ON t.Clave = s.Clave
WHEN NOT MATCHED THEN INSERT (Clave, Valor, Descripcion) VALUES (s.Clave, s.Valor, s.Descripcion);
PRINT CONCAT('Claves Portal* de SIL_HD_Config agregadas: ', @@ROWCOUNT);
GO

/* =====================================================================
   7. Procedimientos del portal
      Todos reciben @Correo (el del miembro de Wix, validado por la API)
      y resuelven el cliente con SIL_HD_PortalUsuarios.
   ===================================================================== */

/* 7.1 Estado del acceso y saldo. Una fila; Acceso = 0 con Motivo si no entra. */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_Estado
    @Correo NVARCHAR(150)
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @cli NVARCHAR(50), @nom NVARCHAR(100), @act BIT;
    SELECT @cli = Cliente, @nom = Nombre, @act = Activo FROM dbo.SIL_HD_PortalUsuarios WHERE Correo = @Correo;

    IF @cli IS NOT NULL AND @act = 1
        UPDATE dbo.SIL_HD_PortalUsuarios SET FechaUltimoAcceso = SYSDATETIME() WHERE Correo = @Correo;

    SELECT CAST(CASE WHEN @cli IS NOT NULL AND @act = 1 AND p.ConPoliza = 1 AND s.Vigente = 1 THEN 1 ELSE 0 END AS BIT) AS Acceso,
           CASE WHEN @cli IS NULL              THEN 'SIN_REGISTRO'
                WHEN @act = 0                  THEN 'USUARIO_INACTIVO'
                WHEN p.Cliente IS NULL OR p.ConPoliza = 0 THEN 'SIN_POLIZA'
                WHEN s.Vigente = 0             THEN 'POLIZA_VENCIDA'
                ELSE 'OK' END                  AS Motivo,
           @cli AS Cliente, s.ClienteNombre, @nom AS UsuarioNombre,
           s.VigenciaInicio, s.VigenciaFin, s.Renovable,
           s.HorasContratadas, s.HorasUsadas, s.HorasRestantes
      FROM (SELECT 1 AS x) d
      LEFT JOIN dbo.SIL_HD_PolizaCliente p ON p.Cliente = @cli
      LEFT JOIN dbo.SIL_HD_vSaldoPoliza  s ON s.Cliente = @cli;
END
GO

/* Uso interno: cliente del correo si tiene acceso; si no, error 50010. */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_ClienteDeCorreo
    @Correo  NVARCHAR(150),
    @Cliente NVARCHAR(50)  OUTPUT,
    @Nombre  NVARCHAR(100) OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SELECT @Cliente = u.Cliente, @Nombre = u.Nombre
      FROM dbo.SIL_HD_PortalUsuarios u
      JOIN dbo.SIL_HD_PolizaCliente  p ON p.Cliente = u.Cliente AND p.ConPoliza = 1
      JOIN dbo.SIL_HD_vSaldoPoliza   s ON s.Cliente = u.Cliente AND s.Vigente = 1
     WHERE u.Correo = @Correo AND u.Activo = 1;
    IF @Cliente IS NULL
        THROW 50010, 'Sin acceso al portal: usuario inactivo o sin póliza vigente.', 1;
END
GO

/* 7.2 Alta de ticket desde el portal. */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_TicketCrear
    @Correo      NVARCHAR(150),
    @Titulo      NVARCHAR(150),
    @Descripcion NVARCHAR(MAX),
    @IdCategoria INT     = NULL,      -- la propone la IA; NULL = Otro
    @IdPrioridad TINYINT = NULL,      -- la propone la IA; NULL = Media
    @IdTicket    INT          OUTPUT,
    @Folio       VARCHAR(15)  OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @cli NVARCHAR(50), @nom NVARCHAR(100);
    EXEC dbo.SIL_HD_spPortal_ClienteDeCorreo @Correo, @cli OUTPUT, @nom OUTPUT;

    DECLARE @canal INT = (SELECT IdCanal FROM dbo.SIL_HD_Canales WHERE Nombre = N'Portal web');
    DECLARE @max INT = TRY_CAST((SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = 'PortalMaxTicketsHora') AS INT);
    DECLARE @sinSaldo BIT = ISNULL(TRY_CAST((SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = 'PortalPermitirSinSaldo') AS BIT), 1);

    IF ISNULL(@max, 5) <= (SELECT COUNT(*) FROM dbo.SIL_HD_Tickets
                            WHERE Cliente = @cli AND IdCanal = @canal AND FechaAlta >= DATEADD(HOUR, -1, SYSDATETIME()))
        THROW 50011, 'Límite de solicitudes por hora alcanzado.', 1;

    IF @sinSaldo = 0 AND (SELECT HorasRestantes FROM dbo.SIL_HD_vSaldoPoliza WHERE Cliente = @cli) <= 0
        THROW 50012, 'La póliza no tiene horas disponibles.', 1;

    IF @IdCategoria IS NULL OR NOT EXISTS (SELECT 1 FROM dbo.SIL_HD_Categorias WHERE IdCategoria = @IdCategoria AND Activo = 1)
        SET @IdCategoria = (SELECT IdCategoria FROM dbo.SIL_HD_Categorias WHERE Nombre = N'Otro');
    IF @IdPrioridad IS NULL OR NOT EXISTS (SELECT 1 FROM dbo.SIL_HD_Prioridades WHERE IdPrioridad = @IdPrioridad)
        SET @IdPrioridad = 2;

    EXEC dbo.SIL_HD_spTicket_Insertar
         @Cliente = @cli, @Contacto = @nom, @ContactoCorreo = @Correo, @ContactoTelefono = NULL,
         @IdCanal = @canal, @IdCategoria = @IdCategoria, @IdPrioridad = @IdPrioridad, @IdTecnico = NULL,
         @Titulo = @Titulo, @Descripcion = @Descripcion, @IdTecnicoAlta = NULL,
         @IdTicket = @IdTicket OUTPUT, @Folio = @Folio OUTPUT;
END
GO

/* 7.3 Tickets del cliente, con horas usadas (de cobro) por ticket. */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_MisTickets
    @Correo NVARCHAR(150)
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @cli NVARCHAR(50), @nom NVARCHAR(100);
    EXEC dbo.SIL_HD_spPortal_ClienteDeCorreo @Correo, @cli OUTPUT, @nom OUTPUT;

    SELECT t.Folio, t.Titulo, e.Nombre AS Estatus, e.EsCerrado, p.Nombre AS Prioridad,
           t.FechaAlta, t.FechaPrimeraRespuesta, t.FechaCierre,
           CAST(ISNULL(h.Minutos, 0) / 60.0 AS DECIMAL(10,2)) AS HorasUsadas
      FROM dbo.SIL_HD_Tickets t
      JOIN dbo.SIL_HD_Estatus e     ON e.IdEstatus = t.IdEstatus
      JOIN dbo.SIL_HD_Prioridades p ON p.IdPrioridad = t.IdPrioridad
     OUTER APPLY (SELECT SUM(CASE WHEN s.NoCobrable = 1 THEN 0 ELSE CAST(s.MinutosCobro AS DECIMAL(18,2)) END) AS Minutos
                    FROM dbo.SIL_Soportes s
                   WHERE s.IdTicket = t.IdTicket AND s.HoraFin IS NOT NULL) h
     WHERE t.Cliente = @cli
     ORDER BY e.EsCerrado, t.FechaAlta DESC;
END
GO

/* 7.4 Detalle: encabezado + solo seguimiento visible al cliente. */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_TicketDetalle
    @Correo NVARCHAR(150),
    @Folio  VARCHAR(15)
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @cli NVARCHAR(50), @nom NVARCHAR(100);
    EXEC dbo.SIL_HD_spPortal_ClienteDeCorreo @Correo, @cli OUTPUT, @nom OUTPUT;

    DECLARE @id INT = (SELECT IdTicket FROM dbo.SIL_HD_Tickets WHERE Folio = @Folio AND Cliente = @cli);
    IF @id IS NULL THROW 50013, 'Ticket no encontrado.', 1;

    SELECT t.Folio, t.Titulo, t.Descripcion, e.Nombre AS Estatus, e.EsCerrado, p.Nombre AS Prioridad,
           c.Nombre AS Categoria, t.FechaAlta, t.FechaPrimeraRespuesta, t.FechaCierre
      FROM dbo.SIL_HD_Tickets t
      JOIN dbo.SIL_HD_Estatus e     ON e.IdEstatus = t.IdEstatus
      JOIN dbo.SIL_HD_Prioridades p ON p.IdPrioridad = t.IdPrioridad
      JOIN dbo.SIL_HD_Categorias c  ON c.IdCategoria = t.IdCategoria
     WHERE t.IdTicket = @id;

    SELECT s.Fecha, s.Tipo,
           CASE s.Autor WHEN 'CLIENTE' THEN N'Cliente' WHEN 'IA' THEN N'Asistente SIL' ELSE N'Soporte SIL' END AS Autor,
           s.Texto
      FROM dbo.SIL_HD_Seguimiento s
     WHERE s.IdTicket = @id AND s.VisibleCliente = 1
     ORDER BY s.Fecha, s.IdSeguimiento;
END
GO

/* 7.5 Mensaje visible del cliente o de la IA. */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_Mensaje
    @Correo NVARCHAR(150),
    @Folio  VARCHAR(15),
    @Autor  VARCHAR(10),            -- 'CLIENTE' o 'IA'
    @Texto  NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    IF @Autor NOT IN ('CLIENTE','IA') THROW 50014, 'Autor no válido.', 1;
    DECLARE @cli NVARCHAR(50), @nom NVARCHAR(100);
    EXEC dbo.SIL_HD_spPortal_ClienteDeCorreo @Correo, @cli OUTPUT, @nom OUTPUT;

    DECLARE @id INT = (SELECT IdTicket FROM dbo.SIL_HD_Tickets WHERE Folio = @Folio AND Cliente = @cli);
    IF @id IS NULL THROW 50013, 'Ticket no encontrado.', 1;

    INSERT INTO dbo.SIL_HD_Seguimiento (IdTicket, IdTecnico, Tipo, VisibleCliente, Texto, Autor)
    VALUES (@id, NULL, 'NOTA', 1, @Texto, @Autor);

    /* Si el cliente contesta un ticket "Pendiente cliente", vuelve a "En proceso". */
    IF @Autor = 'CLIENTE'
        UPDATE dbo.SIL_HD_Tickets SET IdEstatus = 2, IdTecnicoModifico = NULL
         WHERE IdTicket = @id AND IdEstatus = 3;
END
GO

/* 7.6 Nota interna de la IA (clasificación, razonamiento). Nunca visible. */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_NotaInterna
    @Folio VARCHAR(15),
    @Texto NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @id INT = (SELECT IdTicket FROM dbo.SIL_HD_Tickets WHERE Folio = @Folio);
    IF @id IS NULL THROW 50013, 'Ticket no encontrado.', 1;
    INSERT INTO dbo.SIL_HD_Seguimiento (IdTicket, IdTecnico, Tipo, VisibleCliente, Texto, Autor)
    VALUES (@id, NULL, 'NOTA', 0, @Texto, 'IA');
END
GO

/* 7.7 La IA escala (nivel 2 o 3): asigna, sube prioridad y deja nota interna. */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_Escalar
    @Folio   VARCHAR(15),
    @Nivel   TINYINT,                -- 2 remoto, 3 código o base
    @Resumen NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @id INT = (SELECT IdTicket FROM dbo.SIL_HD_Tickets WHERE Folio = @Folio);
    IF @id IS NULL THROW 50013, 'Ticket no encontrado.', 1;
    DECLARE @tec INT = TRY_CAST((SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = 'PortalIdTecnicoEscalamiento') AS INT);

    BEGIN TRAN;
        UPDATE dbo.SIL_HD_Tickets
           SET IdTecnico = ISNULL(IdTecnico, @tec),
               IdPrioridad = CASE WHEN IdPrioridad < 3 THEN 3 ELSE IdPrioridad END,
               IdTecnicoModifico = NULL
         WHERE IdTicket = @id;
        INSERT INTO dbo.SIL_HD_Seguimiento (IdTicket, IdTecnico, Tipo, VisibleCliente, Texto, Autor)
        VALUES (@id, NULL, 'NOTA', 0, CONCAT(N'Escalado por la IA (nivel ', @Nivel, N'): ', @Resumen), 'IA');
    COMMIT;
END
GO

/* 7.8 La IA resolvió y el cliente confirmó: carga MinutosMinimoIA y cierra.
       Idempotente: si ya hay soporte de la IA en el ticket, solo cierra. */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_ResueltoIA
    @Correo NVARCHAR(150),
    @Folio  VARCHAR(15)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @cli NVARCHAR(50), @nom NVARCHAR(100);
    EXEC dbo.SIL_HD_spPortal_ClienteDeCorreo @Correo, @cli OUTPUT, @nom OUTPUT;

    DECLARE @id INT, @tit NVARCHAR(150);
    SELECT @id = IdTicket, @tit = Titulo FROM dbo.SIL_HD_Tickets WHERE Folio = @Folio AND Cliente = @cli;
    IF @id IS NULL THROW 50013, 'Ticket no encontrado.', 1;

    DECLARE @min INT = ISNULL(TRY_CAST((SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = 'MinutosMinimoIA') AS INT), 15);
    DECLARE @tec INT = TRY_CAST((SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = 'PortalIdTecnicoIA') AS INT);
    DECLARE @fin DATETIME = DATEADD(SECOND, -DATEPART(SECOND, GETDATE()), GETDATE());

    BEGIN TRAN;
        IF NOT EXISTS (SELECT 1 FROM dbo.SIL_Soportes WHERE IdTicket = @id AND IdTecnico = @tec)
            INSERT INTO dbo.SIL_Soportes (Cliente, IdTecnico, HoraInicio, HoraFin, Concepto, Descripcion, NoCobrable, Enviado, IdTicket)
            VALUES (@cli, @tec, DATEADD(MINUTE, -@min, @fin), @fin,
                    LEFT(CONCAT(N'Asistente del portal: ', @tit), 150),
                    CONCAT(N'Resuelto por el asistente del portal (nivel 1), ticket ', @Folio, N'.'),
                    0, 0, @id);

        UPDATE dbo.SIL_HD_Tickets SET IdEstatus = 4, IdTecnicoModifico = NULL
         WHERE IdTicket = @id AND IdEstatus <> 4;
    COMMIT;
END
GO

/* 7.9 Bitácora de la API. */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_Bitacora
    @Correo    NVARCHAR(150) = NULL,
    @Accion    VARCHAR(40),
    @Resultado VARCHAR(20),
    @Detalle   NVARCHAR(500) = NULL,
    @Folio     VARCHAR(15)   = NULL
AS
BEGIN
    SET NOCOUNT ON;
    INSERT INTO dbo.SIL_HD_PortalBitacora (Correo, Accion, Resultado, Detalle, IdTicket)
    VALUES (@Correo, @Accion, @Resultado, @Detalle,
            (SELECT IdTicket FROM dbo.SIL_HD_Tickets WHERE Folio = @Folio));
END
GO

/* 7.10 Base de conocimiento activa (la lee la API para la IA). */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_BaseConocimiento
AS
BEGIN
    SET NOCOUNT ON;
    SELECT b.IdArticulo, b.Titulo, b.Sintomas, b.Solucion, b.Nivel, c.Nombre AS Categoria
      FROM dbo.SIL_HD_BaseConocimiento b
      LEFT JOIN dbo.SIL_HD_Categorias c ON c.IdCategoria = b.IdCategoria
     WHERE b.Activo = 1
     ORDER BY b.Nivel, b.IdArticulo;
END
GO

/* 7.11 Catálogos para la IA (categorías y prioridades). */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_Catalogos
AS
BEGIN
    SET NOCOUNT ON;
    SELECT IdCategoria, Nombre FROM dbo.SIL_HD_Categorias WHERE Activo = 1 ORDER BY Orden;
    SELECT IdPrioridad, Nombre FROM dbo.SIL_HD_Prioridades ORDER BY IdPrioridad;
END
GO

/* ---------------------------------------------------------------------
   8. Rol de la API: solo EXECUTE sobre los SP del portal
   --------------------------------------------------------------------- */
IF DATABASE_PRINCIPAL_ID('SIL_HD_PortalApi') IS NULL
BEGIN
    CREATE ROLE SIL_HD_PortalApi;
    PRINT 'Creado rol SIL_HD_PortalApi';
END
GO
GRANT EXECUTE ON dbo.SIL_HD_spPortal_Estado           TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_TicketCrear      TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_MisTickets       TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_TicketDetalle    TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_Mensaje          TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_NotaInterna      TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_Escalar          TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_ResueltoIA       TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_Bitacora         TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_BaseConocimiento TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_Catalogos        TO SIL_HD_PortalApi;
PRINT 'Permisos del rol SIL_HD_PortalApi aplicados';
GO

/* ---------------------------------------------------------------------
   Login de la API (NO se ejecuta aquí). En la PC, con sqlcmd:
     CREATE LOGIN silhd_api WITH PASSWORD = '<generada en la PC>', CHECK_POLICY = ON;
     USE <base>; CREATE USER silhd_api FOR LOGIN silhd_api;
     ALTER ROLE SIL_HD_PortalApi ADD MEMBER silhd_api;
   La contraseña se guarda solo en la configuración local de la API.
   --------------------------------------------------------------------- */
PRINT '=== Script 012 SIL Help Desk aplicado correctamente ===';
GO
