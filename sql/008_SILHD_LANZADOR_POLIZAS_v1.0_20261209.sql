/* =====================================================================
   SIL Help Desk  -  Script 008  -  Lanzador de Pólizas sin ventana intermedia
   Archivo : 008_SILHD_LANZADOR_POLIZAS_v1.0_20261209.sql
   Base    : SILHD_DEV y MyBusiness2024 (requiere el script 006)

   Las formas POLIZASSIL y POLIZASSILCLIENTE (íconos del mosaico
   "Pólizas SIL") se quedaban abiertas con el letrero "Pólizas SIL se abrió
   en otra ventana" y los botones "Abrir de nuevo" / "Cerrar", y eso
   confundía. Con este script abren SILPolizas.exe y se cierran solas
   (DescargaForma en Form_Load, igual que las formas nativas). Si algo
   falla, solo avisan con MyMessage y se cierran.

   Qué hace (idempotente; solo datos, sin cambiar esquema):
     - Respaldo previo (una vez): dbo.SIL_HD_Resp_formasdelta_LANZADOR_20261209
       (filas POLIZASSIL y POLIZASSILCLIENTE tal como las dejó el 006).
     - UPDATE del código de POLIZASSIL y POLIZASSILCLIENTE. El diseño (frm)
       no cambia; los controles ya no se ven porque la forma se cierra al
       cargar.

   REVERTIR:
     UPDATE f SET f.codigo = r.codigo FROM dbo.formasdelta f
       JOIN dbo.SIL_HD_Resp_formasdelta_LANZADOR_20261209 r ON r.forma = f.forma
      WHERE f.forma IN ('POLIZASSIL', 'POLIZASSILCLIENTE');
   ===================================================================== */
SET NOCOUNT ON;
SET XACT_ABORT ON;
GO

IF NOT EXISTS (SELECT 1 FROM dbo.formasdelta WHERE forma = 'POLIZASSIL')
   OR NOT EXISTS (SELECT 1 FROM dbo.formasdelta WHERE forma = 'POLIZASSILCLIENTE')
    RAISERROR('Faltan las formas POLIZASSIL / POLIZASSILCLIENTE: ejecutar antes el script 006.', 16, 1);
GO

/* ---------------------------------------------------------------------
   1. Respaldo
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_Resp_formasdelta_LANZADOR_20261209', 'U') IS NULL
BEGIN
    SELECT forma, descrip, proyecto, codigo, frm, usuario, usufecha, usuhora, GETDATE() AS FechaRespaldo
      INTO dbo.SIL_HD_Resp_formasdelta_LANZADOR_20261209
      FROM dbo.formasdelta WHERE forma IN ('POLIZASSIL', 'POLIZASSILCLIENTE');
    PRINT 'Respaldo SIL_HD_Resp_formasdelta_LANZADOR_20261209';
END
GO

/* ---------------------------------------------------------------------
   2. Código nuevo de las formas (abre SILPolizas y se cierra)
   --------------------------------------------------------------------- */
IF EXISTS (SELECT 1 FROM dbo.formasdelta WHERE forma = 'POLIZASSIL'
            AND CHARINDEX(N'SIL 008 - Lanzador', CAST(codigo AS NVARCHAR(MAX))) > 0)
   AND EXISTS (SELECT 1 FROM dbo.formasdelta WHERE forma = 'POLIZASSILCLIENTE'
            AND CHARINDEX(N'SIL 008 - Lanzador', CAST(codigo AS NVARCHAR(MAX))) > 0)
BEGIN
    PRINT 'POLIZASSIL / POLIZASSILCLIENTE ya tienen el lanzador 008 (sin cambios).';
    RETURN;
END

DECLARE @nl NVARCHAR(2) = NCHAR(13) + NCHAR(10);
DECLARE @fc NVARCHAR(MAX) = N'''********************************************************
''*** SIL 008 - Lanzador de Pólizas SIL (09/12/2026)     *
''*** Lo abren los íconos del mosaico "Pólizas SIL".     *
''*** Ejecuta SILPolizas.exe en la misma base de datos   *
''*** y se cierra sola (sin ventana intermedia).         *
''********************************************************
Const SIL_ARGS = ""

Sub Form_Load()
    Me.Caption = "Pólizas SIL"
    Call AbrirPolizasSIL()
    DescargaForma
    Exit Sub
End Sub

Sub Button_Click()
    DescargaForma
End Sub

Sub AbrirPolizasSIL()
    Dim exe, base, rst, sh
    exe = "F:\SIL\APLICACIONES LOARCA\SILPolizas_VB\bin\Release\net48\SILPolizas.exe"
    base = ""
    On Error Resume Next
    Set rst = CreaRecordSet("SELECT DB_NAME() AS base", Ambiente.Connection)
    If Not rst.EOF Then base = Trim(rst("base"))
    Err.Clear
    Set sh = CreateObject("WScript.Shell")
    If Err.Number <> 0 Then
        On Error GoTo 0
        MyMessage "No se pudo abrir Pólizas SIL (WScript.Shell)."
        Exit Sub
    End If
    If base <> "" Then
        sh.Run Chr(34) & exe & Chr(34) & " --base=" & base & SIL_ARGS, 1, False
    Else
        sh.Run Chr(34) & exe & Chr(34) & SIL_ARGS, 1, False
    End If
    If Err.Number <> 0 Then
        Dim msg
        msg = "No se pudo abrir Pólizas SIL: " & Err.Description & vbCrLf & exe
        On Error GoTo 0
        MyMessage msg
        Exit Sub
    End If
    On Error GoTo 0
End Sub';
SET @fc = REPLACE(REPLACE(@fc, NCHAR(13), N''), NCHAR(10), @nl);

UPDATE dbo.formasdelta
   SET codigo = @fc, usuario = 'SIL', usufecha = CAST(GETDATE() AS DATE), usuhora = CONVERT(NVARCHAR(8), GETDATE(), 108)
 WHERE forma = 'POLIZASSIL';

UPDATE dbo.formasdelta
   SET codigo = REPLACE(REPLACE(@fc, N'Const SIL_ARGS = ""', N'Const SIL_ARGS = " --cliente="'),
                        N'Me.Caption = "Pólizas SIL"', N'Me.Caption = "Póliza del cliente - SIL"'),
       usuario = 'SIL', usufecha = CAST(GETDATE() AS DATE), usuhora = CONVERT(NVARCHAR(8), GETDATE(), 108)
 WHERE forma = 'POLIZASSILCLIENTE';

PRINT 'POLIZASSIL / POLIZASSILCLIENTE: abren SILPolizas y se cierran solas';
GO

PRINT '=== Script 008 SIL Help Desk aplicado correctamente ===';
GO
