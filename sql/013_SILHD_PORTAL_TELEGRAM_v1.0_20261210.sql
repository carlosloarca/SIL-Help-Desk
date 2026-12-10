/* =====================================================================
   013_SILHD_PORTAL_TELEGRAM_v1.0_20261210.sql
   SIL Help Desk - Avisos y acciones desde Telegram (bot SILvia)

   Requiere: 012. Idempotente.
     - Etiqueta "SILvia" para los mensajes de la IA en el detalle del portal
     - SP SIL_HD_spPortal_Aviso       datos de un ticket para el aviso a Telegram
     - SP SIL_HD_spTelegram_Tomar     asigna al técnico y pasa a En proceso
     - SP SIL_HD_spTelegram_Responder nota visible al cliente (como técnico)
     - SP SIL_HD_spTelegram_Cerrar    cierra el ticket
     - SP SIL_HD_spTelegram_Pendientes tickets abiertos
     - SP SIL_HD_spPortal_Conversacion / _Clasificar  (para la IA SILvia)
   Las acciones de Telegram solo las acepta la API si vienen del chat de
   Carlos (ChatIdCarlos en su configuración local); el técnico es
   PortalIdTecnicoEscalamiento.
   ===================================================================== */
SET NOCOUNT ON;
SET XACT_ABORT ON;
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

IF OBJECT_ID('dbo.SIL_HD_spPortal_Estado', 'P') IS NULL
    THROW 50000, 'Falta el script 012.', 1;
GO

/* 1. Detalle del portal: la IA se llama SILvia */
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
           CASE s.Autor WHEN 'CLIENTE' THEN N'Cliente' WHEN 'IA' THEN N'SILvia' ELSE N'Soporte SIL' END AS Autor,
           s.Texto
      FROM dbo.SIL_HD_Seguimiento s
     WHERE s.IdTicket = @id AND s.VisibleCliente = 1
     ORDER BY s.Fecha, s.IdSeguimiento;
END
GO

/* 2. Datos para el aviso (uso interno: sale solo hacia el Telegram de Carlos) */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_Aviso
    @Folio VARCHAR(15)
AS
BEGIN
    SET NOCOUNT ON;
    SELECT TOP (1) v.Folio, v.Cliente, v.ClienteNombre, v.Contacto, v.ContactoCorreo,
           v.Canal, v.Categoria, v.Prioridad, v.Estatus, v.Tecnico, v.Titulo,
           LEFT(t.Descripcion, 800) AS Descripcion, v.FechaAlta,
           s.HorasRestantes, s.VigenciaFin
      FROM dbo.SIL_HD_vTickets v
      JOIN dbo.SIL_HD_Tickets t ON t.IdTicket = v.IdTicket
      LEFT JOIN dbo.SIL_HD_vSaldoPoliza s ON s.Cliente = v.Cliente
     WHERE v.Folio = @Folio;
END
GO

/* 3. Tomar */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spTelegram_Tomar
    @Folio VARCHAR(15)
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @tec INT = TRY_CAST((SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = 'PortalIdTecnicoEscalamiento') AS INT);
    UPDATE dbo.SIL_HD_Tickets
       SET IdTecnico = @tec,
           IdEstatus = CASE WHEN IdEstatus = 1 THEN 2 ELSE IdEstatus END,
           IdTecnicoModifico = @tec
     WHERE Folio = @Folio;
    IF @@ROWCOUNT = 0 THROW 50013, 'Ticket no encontrado.', 1;
END
GO

/* 4. Responder al cliente (nota visible, como técnico) */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spTelegram_Responder
    @Folio VARCHAR(15),
    @Texto NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @tec INT = TRY_CAST((SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = 'PortalIdTecnicoEscalamiento') AS INT);
    DECLARE @id INT = (SELECT IdTicket FROM dbo.SIL_HD_Tickets WHERE Folio = @Folio);
    IF @id IS NULL THROW 50013, 'Ticket no encontrado.', 1;
    EXEC dbo.SIL_HD_spSeguimiento_Agregar @IdTicket = @id, @IdTecnico = @tec, @Texto = @Texto, @VisibleCliente = 1;
END
GO

/* 5. Cerrar */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spTelegram_Cerrar
    @Folio VARCHAR(15)
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @tec INT = TRY_CAST((SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = 'PortalIdTecnicoEscalamiento') AS INT);
    UPDATE dbo.SIL_HD_Tickets SET IdEstatus = 4, IdTecnicoModifico = @tec WHERE Folio = @Folio AND IdEstatus <> 4;
    IF @@ROWCOUNT = 0 AND NOT EXISTS (SELECT 1 FROM dbo.SIL_HD_Tickets WHERE Folio = @Folio)
        THROW 50013, 'Ticket no encontrado.', 1;
END
GO

/* 6. Pendientes (abiertos, más urgentes primero) */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spTelegram_Pendientes
AS
BEGIN
    SET NOCOUNT ON;
    SELECT TOP (20) v.Folio, v.ClienteNombre, v.Titulo, v.Prioridad, v.Estatus, v.Tecnico, v.DiasAntiguedad
      FROM dbo.SIL_HD_vTickets v
     WHERE v.EsCerrado = 0
     ORDER BY v.IdPrioridad DESC, v.FechaAlta;
END
GO

/* 6b. Conversación para la IA (SILvia): ticket, saldo y seguimiento visible + notas internas de la IA.
       IaActiva = 1 mientras el ticket no esté cerrado ni tenga técnico (escalado o tomado = lo atiende una persona). */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_Conversacion
    @Correo NVARCHAR(150),
    @Folio  VARCHAR(15)
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @cli NVARCHAR(50), @nom NVARCHAR(100);
    EXEC dbo.SIL_HD_spPortal_ClienteDeCorreo @Correo, @cli OUTPUT, @nom OUTPUT;

    DECLARE @id INT = (SELECT IdTicket FROM dbo.SIL_HD_Tickets WHERE Folio = @Folio AND Cliente = @cli);
    IF @id IS NULL THROW 50013, 'Ticket no encontrado.', 1;

    SELECT t.Folio, t.Titulo, t.Descripcion, c.Nombre AS Categoria, p.Nombre AS Prioridad, e.Nombre AS Estatus,
           CAST(CASE WHEN e.EsCerrado = 0 AND t.IdTecnico IS NULL THEN 1 ELSE 0 END AS BIT) AS IaActiva,
           @nom AS UsuarioNombre, s.ClienteNombre, s.HorasRestantes, s.VigenciaFin
      FROM dbo.SIL_HD_Tickets t
      JOIN dbo.SIL_HD_Estatus e     ON e.IdEstatus = t.IdEstatus
      JOIN dbo.SIL_HD_Prioridades p ON p.IdPrioridad = t.IdPrioridad
      JOIN dbo.SIL_HD_Categorias c  ON c.IdCategoria = t.IdCategoria
      LEFT JOIN dbo.SIL_HD_vSaldoPoliza s ON s.Cliente = t.Cliente
     WHERE t.IdTicket = @id;

    SELECT s.Fecha,
           CASE WHEN s.Autor = 'CLIENTE' THEN 'CLIENTE' WHEN s.Autor = 'IA' THEN 'SILVIA' ELSE 'SOPORTE' END AS Autor,
           s.VisibleCliente, s.Texto
      FROM dbo.SIL_HD_Seguimiento s
     WHERE s.IdTicket = @id AND s.Tipo = 'NOTA' AND (s.VisibleCliente = 1 OR s.Autor = 'IA')
     ORDER BY s.Fecha, s.IdSeguimiento;
END
GO

/* 6c. La IA propone categoría y prioridad (solo mientras nadie lo atiende) */
CREATE OR ALTER PROCEDURE dbo.SIL_HD_spPortal_Clasificar
    @Folio       VARCHAR(15),
    @IdCategoria INT,
    @IdPrioridad TINYINT
AS
BEGIN
    SET NOCOUNT ON;
    UPDATE t SET
        IdCategoria = CASE WHEN EXISTS (SELECT 1 FROM dbo.SIL_HD_Categorias c WHERE c.IdCategoria = @IdCategoria AND c.Activo = 1) THEN @IdCategoria ELSE t.IdCategoria END,
        IdPrioridad = CASE WHEN EXISTS (SELECT 1 FROM dbo.SIL_HD_Prioridades p WHERE p.IdPrioridad = @IdPrioridad) THEN @IdPrioridad ELSE t.IdPrioridad END,
        IdTecnicoModifico = NULL
      FROM dbo.SIL_HD_Tickets t
     WHERE t.Folio = @Folio AND t.IdTecnico IS NULL;
END
GO

/* 7. Permisos */
GRANT EXECUTE ON dbo.SIL_HD_spPortal_TicketDetalle  TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_Aviso          TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spTelegram_Tomar        TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spTelegram_Responder    TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spTelegram_Cerrar       TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spTelegram_Pendientes   TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_Conversacion   TO SIL_HD_PortalApi;
GRANT EXECUTE ON dbo.SIL_HD_spPortal_Clasificar     TO SIL_HD_PortalApi;
PRINT 'Permisos del rol SIL_HD_PortalApi aplicados (013)';
GO
PRINT '=== Script 013 SIL Help Desk aplicado correctamente ===';
GO
