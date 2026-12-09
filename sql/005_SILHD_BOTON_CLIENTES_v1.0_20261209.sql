/* =====================================================================
   SIL Help Desk  -  Script 005  -  Botón "Póliza SIL" en la forma CLIENTES
   Archivo : 005_SILHD_BOTON_CLIENTES_v1.0_20261209.sql
   Base    : SILHD_DEV (después MyBusiness2024, cuando Carlos lo apruebe)
   Requiere: 004 (la pantalla avisa si la base no lo tiene).

   La forma "Alta y modificación de clientes" de MyBusiness POS V24 vive en
   la tabla NATIVA dbo.formasdelta (forma = 'CLIENTES'), UNA COPIA POR BASE:
   cambiarla en una base no afecta a las demás (VASTO25, FRAGOLA..., etc.).

   Qué hace (idempotente, solo UPDATE de esa fila, sin cambiar esquema):
     - Respaldo previo de la fila: dbo.SIL_HD_Resp_formasdelta_20261209
     - frm    : agrega el botón cmdPolizaSIL "Póliza SIL" junto a
                "Direcciones de embarque".
     - codigo : color del botón en Form_Load, Case "cmdPolizaSIL" en
                Button_Click y la Sub AbrirPolizaSIL, que ejecuta
                SILPolizas.exe --base=<base actual> --cliente=<clave>.

   REVERTIR:
     UPDATE f SET f.codigo = r.codigo, f.frm = r.frm
       FROM dbo.formasdelta f JOIN dbo.SIL_HD_Resp_formasdelta_20261209 r ON r.forma = f.forma
      WHERE f.forma = 'CLIENTES';
   ===================================================================== */
SET NOCOUNT ON;
SET XACT_ABORT ON;
GO

IF NOT EXISTS (SELECT 1 FROM dbo.formasdelta WHERE forma = 'CLIENTES')
    RAISERROR('No existe la forma CLIENTES en esta base.', 16, 1);
GO

IF OBJECT_ID('dbo.SIL_HD_Resp_formasdelta_20261209', 'U') IS NULL
BEGIN
    SELECT forma, descrip, proyecto, codigo, frm, usuario, usufecha, usuhora, GETDATE() AS FechaRespaldo
      INTO dbo.SIL_HD_Resp_formasdelta_20261209
      FROM dbo.formasdelta WHERE forma = 'CLIENTES';
    PRINT 'Respaldo SIL_HD_Resp_formasdelta_20261209';
END
GO

DECLARE @nl NVARCHAR(2) = NCHAR(13) + NCHAR(10);
DECLARE @codigo NVARCHAR(MAX), @frm NVARCHAR(MAX);
SELECT @codigo = codigo, @frm = frm FROM dbo.formasdelta WHERE forma = 'CLIENTES';

IF CHARINDEX(N'cmdPolizaSIL', @codigo) > 0 OR CHARINDEX(N'cmdPolizaSIL', @frm) > 0
BEGIN
    PRINT 'La forma CLIENTES ya tiene el botón Póliza SIL (sin cambios).';
    RETURN;
END

DECLARE @anclaLoad NVARCHAR(200) = N'    cmdSalir.BackColor = RGB(108, 122, 137)';
DECLARE @anclaCase NVARCHAR(200) = N'        Case "cmdContactos"';
IF CHARINDEX(@anclaLoad, @codigo) = 0 OR CHARINDEX(@anclaCase, @codigo) = 0
BEGIN
    RAISERROR('La forma CLIENTES de esta base es distinta a la esperada; no se modificó. Revisar a mano.', 16, 1);
    RETURN;
END

DECLARE @sub NVARCHAR(MAX) = N'
''********************************************************
''*** SIL - Botón "Póliza SIL" (09/12/2026)              *
''*** Abre SILPolizas en la pantalla "Póliza y portal     *
''*** del cliente" del cliente de esta ficha, en la      *
''*** misma base de datos que tiene abierta MyBusiness.  *
''********************************************************
Sub AbrirPolizaSIL()
    Dim exe, base, rst, sh
    exe = "F:\SIL\APLICACIONES LOARCA\SILPolizas_VB\bin\Release\net48\SILPolizas.exe"

    If clEmpty(Trim(txtClave.Text)) Then
        MyMessage "Primero captura y guarda la clave del cliente."
        Exit Sub
    End If

    Set rst = CreaRecordSet("SELECT CLIENTE FROM clients WHERE cliente = ''" & Replace(Trim(txtClave.Text), "''", "''''") & "''", Ambiente.Connection)
    If rst.EOF Then
        MyMessage "Guarda el cliente antes de abrir su póliza."
        Exit Sub
    End If

    base = ""
    On Error Resume Next
    Set rst = CreaRecordSet("SELECT DB_NAME() AS base", Ambiente.Connection)
    If Not rst.EOF Then base = Trim(rst("base"))
    Set sh = CreateObject("WScript.Shell")
    If Err.Number <> 0 Then
        On Error GoTo 0
        MyMessage "No se pudo preparar la apertura de SILPolizas."
        Exit Sub
    End If
    Err.Clear
    If base <> "" Then
        sh.Run Chr(34) & exe & Chr(34) & " --base=" & base & " --cliente=" & Trim(txtClave.Text), 1, False
    Else
        sh.Run Chr(34) & exe & Chr(34) & " --cliente=" & Trim(txtClave.Text), 1, False
    End If
    If Err.Number <> 0 Then
        MyMessage "No se pudo abrir SILPolizas: " & Err.Description & vbCrLf & exe
    End If
    On Error GoTo 0
End Sub
';
SET @sub = REPLACE(REPLACE(@sub, NCHAR(13), N''), NCHAR(10), @nl);

SET @codigo = STUFF(@codigo, CHARINDEX(@anclaLoad, @codigo), LEN(@anclaLoad),
                    @anclaLoad + @nl +
                    N'    cmdPolizaSIL.BackColor = RGB(136, 191, 201)   '' SIL: póliza de soporte' + @nl +
                    N'    cmdPolizaSIL.ToolTipText = "Póliza de soporte SIL: horas, vigencia y acceso al portal"');
SET @codigo = STUFF(@codigo, CHARINDEX(@anclaCase, @codigo), LEN(@anclaCase),
                    N'        Case "cmdPolizaSIL"' + @nl +
                    N'            '' SIL: póliza de soporte y portal del cliente (SILPolizas.exe)' + @nl +
                    N'            Call AbrirPolizaSIL()' + @nl + @nl +
                    @anclaCase);
-- Quita espacios/saltos finales antes de agregar la Sub
WHILE RIGHT(@codigo, 1) IN (NCHAR(13), NCHAR(10), N' ', NCHAR(9)) SET @codigo = LEFT(@codigo, LEN(@codigo + N'x') - 2);
SET @codigo = @codigo + @nl + @sub;

SET @frm = @frm + N'CommandButton==1450==500==5400==7125==cmdPolizaSIL==Póliza SIL==77$$-$$';

UPDATE dbo.formasdelta SET codigo = @codigo, frm = @frm WHERE forma = 'CLIENTES';
PRINT 'Botón Póliza SIL agregado a la forma CLIENTES';
GO

PRINT '=== Script 005 SIL Help Desk aplicado correctamente ===';
GO
