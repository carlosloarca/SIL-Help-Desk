/* =====================================================================
   SIL Help Desk  -  Script 006  -  Pantalla principal "Soporte SIL"
   Archivo : 006_SILHD_PANTALLA_PRINCIPAL_v1.0_20261209.sql
   Base    : SILHD_DEV (después MyBusiness2024, cuando Carlos lo apruebe)

   La pantalla principal de MyBusiness POS V24 (logo, título, mosaicos) la
   ARMA AL INICIAR SESIÓN el script PARAMETROSINICIO, guardado en la tabla
   NATIVA dbo.formatosdelta (UNA COPIA POR BASE). Escribe el resultado en
   <MyBusiness>\interface\interface<USUARIO>.html, que se regenera en cada
   inicio de sesión; por eso el cambio va en la base, no en archivos.
   Los mosaicos son filas de dbo.barras (por usuario) y sus íconos internos
   son filas de dbo.opcionesBarra.

   Qué hace (idempotente; solo datos, sin cambiar esquema):
     - Respaldos previos (una vez):
         dbo.SIL_HD_Resp_formatosdelta_20261209  (fila PARAMETROSINICIO)
         dbo.SIL_HD_Resp_barras_20261209         (filas barra PolizasSIL)
         dbo.SIL_HD_Resp_opcionesBarra_20261209  (filas del mosaico PolizasSIL)
         dbo.SIL_HD_Resp_formasdelta_POLIZASSIL_20261209 (formas POLIZASSIL*)
     - formatosdelta PARAMETROSINICIO (UPDATE del código):
         * Logo SIL en Base64 en lugar del caballo; título "Soporte SIL V24".
           El subtítulo, usuario/estación y Ayuda se quedan igual.
         * Colores de los mosaicos con el pantone SIL (#133B5F, #226D89,
           #88BFC9 y tonos derivados). Posición, tamaño, íconos, textos y
           acciones no cambian.
         * Botones Ayuda con el pantone SIL (CSS).
         * Mosaico, fondo lateral e íconos Base64 de "Pólizas SIL".
         * Orden fijo de mosaicos con orden repetido (orden, barra DESC):
           Venta en Linea y Configuración tienen orden 10 y SQL los podía
           devolver en cualquier orden; queda como se ve hoy.
     - barras: mosaico "Pólizas SIL" (orden 12, después de Programación) para
       cada usuario que ya tiene mosaicos.
     - opcionesBarra: íconos "Abrir Pólizas SIL" (Forma POLIZASSIL) y
       "Póliza y portal del cliente" (Forma POLIZASSILCLIENTE) en el mosaico.
     - formasdelta: formas POLIZASSIL y POLIZASSILCLIENTE que ejecutan
         SILPolizas.exe --base=<base actual> [--cliente=]
       (WScript.Shell, como el botón de Clientes).

   REVERTIR:
     UPDATE f SET f.codigo = r.codigo FROM dbo.formatosdelta f
       JOIN dbo.SIL_HD_Resp_formatosdelta_20261209 r ON r.formato = f.formato
      WHERE f.formato = 'PARAMETROSINICIO';
     DELETE dbo.opcionesBarra WHERE barra = 'PolizasSIL';
     DELETE dbo.barras        WHERE barra = 'PolizasSIL';
     DELETE dbo.formasdelta   WHERE forma IN ('POLIZASSIL', 'POLIZASSILCLIENTE');
     (La pantalla vuelve a la original en el siguiente inicio de sesión.)
   ===================================================================== */
SET NOCOUNT ON;
SET XACT_ABORT ON;
GO

IF NOT EXISTS (SELECT 1 FROM dbo.formatosdelta WHERE formato = 'PARAMETROSINICIO')
    RAISERROR('No existe PARAMETROSINICIO en formatosdelta de esta base.', 16, 1);
GO

/* ---------------------------------------------------------------------
   1. Respaldos
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.SIL_HD_Resp_formatosdelta_20261209', 'U') IS NULL
BEGIN
    SELECT formato, descrip, codigo, usuario, usufecha, usuhora, GETDATE() AS FechaRespaldo
      INTO dbo.SIL_HD_Resp_formatosdelta_20261209
      FROM dbo.formatosdelta WHERE formato = 'PARAMETROSINICIO';
    PRINT 'Respaldo SIL_HD_Resp_formatosdelta_20261209';
END
IF OBJECT_ID('dbo.SIL_HD_Resp_barras_20261209', 'U') IS NULL
BEGIN
    SELECT * INTO dbo.SIL_HD_Resp_barras_20261209 FROM dbo.barras WHERE barra = 'PolizasSIL';
    PRINT 'Respaldo SIL_HD_Resp_barras_20261209';
END
IF OBJECT_ID('dbo.SIL_HD_Resp_opcionesBarra_20261209', 'U') IS NULL
BEGIN
    SELECT * INTO dbo.SIL_HD_Resp_opcionesBarra_20261209 FROM dbo.opcionesBarra WHERE barra = 'PolizasSIL' OR opcion IN ('PolizasSIL', 'PolizaClienteSIL');
    PRINT 'Respaldo SIL_HD_Resp_opcionesBarra_20261209';
END
IF OBJECT_ID('dbo.SIL_HD_Resp_formasdelta_POLIZASSIL_20261209', 'U') IS NULL
BEGIN
    SELECT forma, descrip, proyecto, codigo, frm, usuario, usufecha, usuhora, GETDATE() AS FechaRespaldo
      INTO dbo.SIL_HD_Resp_formasdelta_POLIZASSIL_20261209
      FROM dbo.formasdelta WHERE forma IN ('POLIZASSIL', 'POLIZASSILCLIENTE');
    PRINT 'Respaldo SIL_HD_Resp_formasdelta_POLIZASSIL_20261209';
END
GO

/* ---------------------------------------------------------------------
   2. PARAMETROSINICIO: logo, título, colores y mosaico Pólizas SIL
   --------------------------------------------------------------------- */
DECLARE @nl NVARCHAR(2) = NCHAR(13) + NCHAR(10);
DECLARE @c NVARCHAR(MAX);
SELECT @c = CAST(codigo AS NVARCHAR(MAX)) FROM dbo.formatosdelta WHERE formato = 'PARAMETROSINICIO';

IF CHARINDEX(N'Function SILColorMosaico(n)', @c) > 0
BEGIN
    PRINT 'PARAMETROSINICIO ya tiene la personalización SIL (sin cambios).';
    RETURN;
END

DECLARE @a1 NVARCHAR(400) = N'    strMensaje = strMensaje & "<link href=""assets/css/theme.css"" rel=""stylesheet"">" & vbCrLf';
DECLARE @a2 NVARCHAR(400) = N'    strMensaje = strMensaje & "              <div class=""col-sm-10 col-xxl-7 z-index-1"">" & vbCrLf';
DECLARE @a3 NVARCHAR(400) = N'<img src=""" & imgLogo & """ height=""180px"" alt="""">';
DECLARE @a4 NVARCHAR(400) = N'style=""background-image:url(assets/img/navigation/" & n & ".jpg);""';
DECLARE @a5 NVARCHAR(400) = N'src=""assets/img/lineicons/" & n & ".png""';
DECLARE @a6 NVARCHAR(400) = N'src=""imagenes/" & Trim(rstOpciones("imagen")) & """';

IF CHARINDEX(@a1, @c) = 0 OR CHARINDEX(@a2, @c) = 0 OR CHARINDEX(@a3, @c) = 0
   OR CHARINDEX(@a4, @c) = 0 OR CHARINDEX(@a5, @c) = 0 OR CHARINDEX(@a6, @c) = 0
BEGIN
    RAISERROR('PARAMETROSINICIO de esta base es distinto al esperado; no se modificó. Revisar a mano.', 16, 1);
    RETURN;
END

SET @c = STUFF(@c, CHARINDEX(@a1, @c), LEN(@a1), @a1 + @nl +
         N'    strMensaje = strMensaje & "<style>.btn-primary{background-color:#226D89 !important;border-color:#226D89 !important;}.btn-primary:hover{background-color:#133B5F !important;border-color:#133B5F !important;}.btn-outline-light{border-color:#88BFC9 !important;color:#ffffff !important;}.btn-outline-light:hover{background-color:#88BFC9 !important;color:#133B5F !important;}.hr-ornate{border-color:#88BFC9 !important;}</style>" & vbCrLf   '' SIL: botones con pantone SIL');
SET @c = STUFF(@c, CHARINDEX(@a2, @c), LEN(@a2),
         N'    '' SIL: logo en Base64 y título Soporte SIL' + @nl +
         N'    imgLogo = SILLogo()' + @nl +
         N'    Titulo = "Soporte SIL V24"' + @nl + @a2);
SET @c = STUFF(@c, CHARINDEX(@a3, @c), LEN(@a3), N'<img src=""" & imgLogo & """ height=""180px"" style=""border-radius:18px;"" alt="""">');
SET @c = STUFF(@c, CHARINDEX(@a4, @c), LEN(@a4), N'style=""" & SILFondoMosaico(rstBarras("barra"), n) & """');
SET @c = STUFF(@c, CHARINDEX(@a5, @c), LEN(@a5), N'src=""" & SILIconoMosaico(rstBarras("barra"), n) & """');
SET @c = STUFF(@c, CHARINDEX(@a6, @c), LEN(@a6), N'src=""" & SILImagenOpcion(rstOpciones("imagen")) & """');
-- Orden fijo de los mosaicos con el mismo orden (Venta en Linea / Configuración = 10)
SET @c = REPLACE(@c, N'AND activa = 1 ORDER BY orden"', N'AND activa = 1 ORDER BY orden, barra DESC"');
-- Fondo lateral del módulo Pólizas SIL con el pantone (los demás módulos igual)
SET @c = REPLACE(@c, N'url(assets/img/sidebars/" & n & ".jpg)', N'" & SILFondoLateral(rstBarras("barra"), n) & "');

DECLARE @f NVARCHAR(MAX) = N'
''********************************************************
''*** SIL - Pantalla principal "Soporte SIL" (09/12/2026) *
''*** Logo, colores de mosaicos (pantone SIL) y mosaico   *
''*** "Pólizas SIL". Imágenes en Base64 dentro del código.*
''********************************************************
Function SILColorMosaico(n)
    Dim c
    c = Array("#133B5F", "#226D89", "#1A5274", "#2E86A6", "#0E2C47", "#3B7FA0", "#174A6E", "#4E93A8", "#1F607E", "#2B7896", "#133B5F", "#226D89")
    SILColorMosaico = c((n - 1) Mod 12)
End Function

Function SILFondoMosaico(barra, n)
    If UCase(Trim(cNull(barra))) = "POLIZASSIL" Then
       SILFondoMosaico = "background-image:linear-gradient(135deg,#133B5F 0%,#226D89 60%,#88BFC9 100%);"
    Else
       SILFondoMosaico = "background-image:none;background-color:" & SILColorMosaico(n) & ";"
    End If
End Function

Function SILIconoMosaico(barra, n)
    If UCase(Trim(cNull(barra))) = "POLIZASSIL" Then
       SILIconoMosaico = SILIcoPolizas()
    Else
       SILIconoMosaico = "assets/img/lineicons/" & n & ".png"
    End If
End Function

Function SILFondoLateral(barra, n)
    If UCase(Trim(cNull(barra))) = "POLIZASSIL" Then
       SILFondoLateral = "none;background-color:#133B5F"
    Else
       SILFondoLateral = "url(assets/img/sidebars/" & n & ".jpg)"
    End If
End Function

Function SILImagenOpcion(imagen)
    If LCase(Trim(cNull(imagen))) = "sil:polizas" Or LCase(Trim(cNull(imagen))) = "sil:polizacliente" Then
       SILImagenOpcion = SILIcoPolizasOpcion() & """ width=""80"
    Else
       SILImagenOpcion = "imagenes/" & Trim(cNull(imagen))
    End If
End Function
Function SILLogo()
    Dim s
    s = "data:image/jpeg;base64,"
    s = s & "/9j/4AAQSkZJRgABAQEAYABgAAD/2wBDAAQDAwQDAwQEAwQFBAQFBgoHBgYGBg0JCggKDw0QEA8NDw4RExgUERIXEg4PFRwVFxkZGxsbEBQdHx0aHxgaGxr/2wBDAQQFBQYFBgwHBwwaEQ8RGhoaGhoaGhoaGhoaGhoaGhoaGhoaGhoaGhoaGhoaGhoaGhoaGhoaGhoaGhoaGhoaGhr/wAARCAC0ALQDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD0P9iu6mk+FWsmWRpGHia9GXO442xdzX0b5z+3/fIr5s/Yo/5JTrX/AGM97/6DFX0fQBJ5"
    s = s & "z+3/AHyKPOf2/wC+RUdFAEnnP7f98ijzn9v++RUdFAEnnP7f98ijzn9v++RUdFAEnnP7f98ijzn9v++RUdGM0ASec/t/3yKPOf2/75FR0UASec/t/wB8ijzn9v8AvkVHRQBJ5z+3/fIo85/b/vkVHRQBJ5z+3/fIo85/b/vkVEzKiszkKqjJJ7CvJNb+NX2e9ki0Wxjnt42K+bMxBkx3AHQVtSo1KztBXOLFY3D4KKlWlZM9e85/Uf8AfIp3nP7f98iuX8G+L7bxjprXNvGYJom2zQsc7W9j3BroweazlFwbT3OmlVhWgqkHdMl85/b/AL5FHnP7f98io6Kk0JxM+B0/75FFRjoKKAPm39ij/klOtf8AYz3v/oMVfR9fOH7FH/JKda/7Ge9/9Bir6PoAKKKKACiiigAooooAK+cf2gfHHiDwn410QaBqc9pGlp5xhVv3btvx8y9+Bivo6vk/9qRl/wCE20cBgWGm8jPI/eHGa7cFFTrJSR52YzlTw0pRdme/fDb4hWXxC0GO8hKQ38QC3ltnmNvUf7J7Vxvib436h4I8RXGneKvCk0NiXP2S8gnysydjyMZ9q+ZfBPjDUvBeuW+qaTKQyHEsZPyyJ3VvrXvM/wC0PoWu2ps/EHhOW6tHGHRnSQfkRXTUwbp1NI3iebRzSFWjac+WS+46JP2k/CjJn7JqO/uvlj+ea7bwx45j8R6TLrM+nzaNo6LlLm+kVN49QOw9z1rybwj4G+GfjnVvtPh2LUbFrTFxc2Mv+qK56ZOePoa8a+OXxan8ca5LpOjSm38M6c5it4YztWZl43kdxxwPSiGFjXnyQTXe/Q2hiq9ODq1ZKS6W6n0J4h/ad8D6JO8Fm93rEiHBa1j+TP8AvNjNVtG/ao8EalII76PU"
    s = s & "NLycbpYd6j8VNfIvhTwZr3jfUDZeF9Om1CZADIV4SMerMeBXolx+zH8Q7e285bGxuGxkxRXi7/1AH611zweDp+7KeoRxWMqe9GGh9jWWvaP430W6/wCEc1W2vY54WTfDICUJGBkdRXzVqWg6lpF/La6pbywSxEj7pIf3B75qh+z94V1/wh8W4bbxBpt7pzSWU6kSIQjYAPUfKa9d0f4yql89r4ptI5IlmZVuI0BMYDEDK/4VhSUsLUkqXvI87NaVDHU6f1mXs3dpG18HNBu9N0+9vr2J4FuyqxI4wSo/ixXpY61Fb3UV3BFcWkizW8yhkdTkEVKOteVVqOrNyZ9HhMPDC0I0oO6Q6imvIsSF5WVEHVmOAPxrjNd+Kfh3RC0S3Jv7kf8ALO2G4fi3QVMYSnpFXNatelQV6kkvU7gdBRUFhci9sba5VSizRrIFPUAjNFRsap31R86fsUf8kp1r/sZ73/0GKvo+vnD9ij/klOtf9jPe/wDoMVfR9AwooooAKKKKACiikd1jRnkYIiglmY4AA6kmgDE8XeKbDwX4evta1eQJbWqZ255kb+FB7k18A+JfF1/4y8RXutaq5aa6kJC9o0/hQewFdr8fPjAvj/X/AOytGlLaBpshWIqfluJRwZPp2FYXgv4Q+MPGekS6poOmrJYxkhXllEfmkdQgPWvfwlKOHj7So7NnzOY1J4qXsqSukYcTZPy17B4W+Ftp4w0ZJ/C3iO2utVWMNPp9wnlOh7geo968bQNDI8UylJI2KOpHKkdQa2dL1K5025iu9OuJLa5hIaOVGwwP1r0KkZyV4OzPmYOlCTVaN1+KPffAOk6j4N8JfEganaTWep2unsV3Dgr5bYKnvzXx4CSAx7gGv0D+G3jKP4qeDL611RFW+WJr"
    s = s & "S9A4DhlIDj618K+KPDd54T17UNH1KJop7KZozu7rn5SPYjBrny+bdWop/EfSVqcYYam6TvE+lvCHi2f4W/Azwnq3hfTLW6k1SdzqM0mcCTLY3Ed+ABmpbX9pjXWx9o0fTiO4DuK8s+Efxcs/B9hdeGfGNj/avhW/bc8eNzQOerKO4749eRXpI+D3h/xkn2z4XeLLS4hk+YWl0cvHn+Hjn8xXPOlTpTarx3e4Vp4urFSwk9ltoel/D341f8Jvr0ejz6QLSZ4XkWVJdyjaOmCK8LnlDX10eo86T/0I16h8K/hP4m8G+N4dQ1qO2azS3lQywzbuSOOOteP3EoF5dAdRPJ/6Ea0wqpKtL2e1keFnLxM8FTeI+K7Ppf4K3b3PhKSN2LLb3LIg9BgHFZnjH4u32kXc2n6ZpL206Er5t4MfiqjqKk+AZ3+Fb4/9Pp/9BFXfi/rOk2ejfYr23iutUuF/0YEfNEP7+e39a860Xi3FxvdnvqdWOURnCpytR3PHNX8V6z4gJOq6hLMuf9WG2oP+AisiGMSypGo+8wXH1NRYwDWt4ag+2a9pkH/PS5jGP+BD/CvflGNODsrH5pCpWxOIiqkm22j6vsovIsreIceXEq/kMUVOBgUV8hZM/cVaKsfNn7FH/JKda/7Ge9/9Bir6Pr5w/Yo/5JTrX/Yz3v8A6DFX0fUgFFFFABRRRQAV8zftT/GFtDsG8E+G7gpqV6gOpTRnmGE/8s89mbv7fWvV/jL8UbT4VeDp9Uk2zalPmHTrfvJKR1P+yvU1+cN9q97rWpXWo6vcPdX13K008rnJZyea9PA4b2sueWyODGV/ZQ5VuyzAwyig7BwuccL7/hX19Z/tGeEfBfg/T9D8F215qlzY2iQxySxeTFvA5c55POTxXx5E"
    s = s & "wOK0LeTbivbrYeNe3N0PAhip4dPk3Z0kt9NfXk91ctumnlaSQ9iWOT/OrkUuB1rBhmyavpKQM1ukkjwqsXJ6n0R+zRdSDxXqUEZ/cyWW6Qe4YYNeg/GX4Y+HviLdW1tLfRaR4p8km0mcfLOgP3G9cH8RWL+zR4OutN0u+8RajEYft6iK0VhgmIHJb6E9PpVL9oi9Vdf0WKN9s0Vsz5B5GW4/lXgO9XGe47H08JPBZYpVFfy8mz5o8afDLxR4Cu2h8RaXLHCD8l1EN8Lj1DDp9DXM2k9xYzLPZTzW0y9Hicow/EV9TeEfizrNoken6uY9a09yEMV2oZsem7v+NX9e8K/CTxjcNFdwSeF9Sfky2/yJk+o5X+Vep9ZqQ92tG/mv8jzqVbDYnWhU5X2en4njvhX9ofx14YaNZNSGsWqYHk3678j0DjkV6XoXiT4e/F+YwzRt4L8USngFwYLhz6Hpk+hwa47xh+zVruj2UmqeEL2DxVpgBb/RyPOC/wC6OG/A14o0bIzJKjRyIcFWBVlI7EdjVRo4fELmoO0vL9UdNWdWC5MRHmj5/oz7p8OO3wb8GaofExRpBdt9lEZz9pJX5cf19K8I1fxHe+INVuNS1OUtPO2SM8KOyj0AFdZ8HPFP/C0/C1/4F8XTG51G0hM2l3MhzJtXjGe5Xj8DWb8OPh9ceLfEs1pfK8en6fIftrj1Bx5YPqcflXJS5cPKcqvxL+tDhzGhVxUaNCgv3b/PzO6+E3w/XX0/tnXYS2nqSIIm/wCWx9T/ALI/WttvhtN4f8eaRd6bG02kPc7/AFMBAJ2n29DXrtrbQ2VtFb2sawwRKERFGAqjoKlzXlTxdScm76M96jk2FpUoQtrF3v1uSDkUUL0FFcZ7bR82/sUf8kp1r/sZ"
    s = s & "73/0GKvo+vnD9ij/AJJTrX/Yz3v/AKDFX0fQMKKKKACiiigD4h/bGTUh4+01rx3bTWsB9jX+FWz+8/HOK+b+hr9Dv2i/hhcfEnwP/wASSFZdc0yTz7VO8q4+eMH1I6e4r8+b2xu9Nu5LXUrWazuo22vFNGUZT9DX0mAqxlS5eqPn8bSmqvNumEUmDzXovw/+FPiv4ip5/hnTTJZq21rudvLhz6Bj1/CpPgv8IL74n+KbSO4t7iLw/bN5l/c7Sqsg/wCWat3ZunHbNfohpmm2mj2FvY6Xbx2lnbII4YY1CqijoAKnFY32T5YblYbAqouapsfIdj+yT4yZla71jRbcfxBWkc/yFep+Cf2YtD0G4iu/E99Jr08eCsBTy4A3qR1b8TXu1BOOv1ryJ4utNWbPRjgsPB3USvNLb6dZvLMY7e1toyzHhVRFH6DFfFPjzxcfGXi7UNVUFYHYJApPSNeF/Pr+Ndr8d/jZBrMk3hXwpceZYxPtv7tD8szD/lmp7qD1Pc14tYGS8ljhgQyTOcKq9zXpYGg4fvJHzuc4n2tqMNludp4Uha81WM9Y4Rvb+gqTUbwXWrXAT5tz+WuO/b+dTvPF4O0fyw4k1C57j19foKq+AdIfxJ4v0mxiBkElyry47Ip3MT+VepKaSc30PkqWGdSrGMVuzm/DnjnxH4C1ST+x72eykikIltpMlGIPKshr0/xhoGk/GzwXc+MvDFmlh4s0tM6rZxDi4UDJOO5xyD7EGl/af8DQ6Pq9p4p02IRQag3k3YUYAmA4b8QP0rmP2d/EraV8SLOz3brbVY2tpk7HjK8fUfrXnuSnTWIp6SR9lTUsPV+q1XeLOc+A91Na/FvwyIGIaSZkb/dKHNfdumaRZaOk6abbpbrPM08u0ffkY8sa"
    s = s & "+f8A4P8AwpbSvi34r1uaEpp2lXUtvp+RgM78kj/dU4/Gvo6uDH1o1qicex7WAoyo0rS7sKKKK809AeOgooHQUUAfNv7FH/JKda/7Ge9/9Bir6Pr5w/Yo/wCSU61/2M97/wCgxV9H0AFFFFABRRRQAVn6hoOlaqwbVNMsr1h0ae3Vz+ZFaFFNOwEVvbQWcKw2cMdvCvRIkCqPwFSEUtFIBGYKCWIAHJJr5Q+PH7QK3rXXhXwRdYtwTHf38TcyesaH09W71Y/ae+ObaUZ/BHhO5K3bpjVbqM8xKf8Alkp/vHv6DivlbR7SS8kGDthB+Z/6CvXwWF5rVJo8fH4v2cXCBuaZaTX8qw2kfPdugUe5rvrW7sPB1sGz9o1CRfxP+ArlG8QwaTB9l0uNTIOCeyn1J7msV7qS4kaSVzJIx5YnOa9y1z5GUXNnSXerS6jO9zeSbpG6Y6KPQegr6a+C3heHwB4O1Hxt4nj8iaa3LxI3DRwD+rGvOv2f/g/N4uuovEniSApoVu/+jQuMG7kHf/cB/M1sftC/FKPWLs+EfD8gaztJALuSI8SSjgRjHZf515WIqe2l7GG3U9rC4aODp/WKi16I9H+LV3beOvgJqGsx27QxyWqXsSOQWjKt6/nXzf8As9aXLrXxU0XyUYx2bNcyt6Ko4/UivfPis83hX9n2y0G3iefVNQt7bT4beJdzyO2CwA78ZrT/AGe/hNL8OvD0l9riKuv6mqmZOv2eMdI8+vc1xwqxpUJx7vQ9epQlWr05votT2QKFztAGTk4paKK809UKKKKAHjoKKB0FFAHzb+xR/wAkp1r/ALGe9/8AQYq+j6+cP2KP+SU61/2M97/6DFX0fQAUUUUAFFFFABRRRQAV598ZviPF8MPA17rA2tqMv+j6"
    s = s & "fEf4pmHB+i9T9K9Br4T/AGu/GL678RINCgk3WehwBSgPHnyDLk+4G0V04al7aoomFep7Km5HhEk9xq9/Nd6jM09xPI0s0rnJdickk1otqLRReTbHaBwSvpWMkm1eD1NCS4P86+sSS0Plprnd2aCOc816X8GvAM3xK8Y2+mNuTToP39/IP4Yh2Hux4ry2ObdX23+yF4ai0/wJfa/KpNzq12y7j2ii4A/PJrkxlV0aTa3Z0YOgqtVX2RofHn4oQ/DPw5beF/Cey11S5twkYj4Fnb9Nw/2j0H4mvnD4NeGZvG/xE0qwIZ7aGT7VeP1xGpycn3OB+Nc98U/FUnij4ieIdSnkLKbx4o89AiHaoH4Cvp/9knwrDY+D7/xE6hrrU7gxI2OViTt+JNcDisNhubqzra+t4lJ/Cj6De1gllikkhjeSHPlMygmPPHB7cVLRRXiHuhRRRQAUUUUAPHQUUDoKKAPm39ij/klOtf8AYz3v/oMVfR9fOH7FH/JKda/7Ge9/9Bir6PoAKKKKACiiigAoopsjrHG0kh2oilmPoAMmgB69RX5cfE3UX1b4jeKb2RtzTanOc+wbA/QV9caj+2V4Psb6a3ttH1a8jjdkWZQiq+DjIBOcV8Wa1fR6prOoXsKtHHc3MkyqRyAzE4P517WApShJykrHk42pGcVGLKQ4Bz3oxzgZoB55zigEnp2r2tDx+UevGcZ5FfoN+y9cx3fwX0iOBhuiluInHo24/wCNfntv5A55r6c/ZF+KNroGo3ng3WphBDqUwn0+VzhRPjDRk9twAI968/MIOVPToehgXy1Hc+e/FAe08Taxby5EkV9MrZ65Dmvuj9lLU4r/AOEVnDEw8yzu5opR3BJ3D9DXhP7UvwhufDvia48YaPbPLouqPvuz"
    s = s & "GuRbXHfd6K3UH1zXn/wd+M+p/CTVpprWEahpN5gXdmz7d2OjKezD9axqR+s4dcm6NYf7NXalsz9JKK+cdF/bH8KanfW1te6LqmnrNIqGVijqhJxkgc4ya+jFfcoYEEEZBHpXiTpyp6SR60ZxnrFjqKKKgsKKKKAHjoKKB0FFAHzb+xR/ySnWv+xnvf8A0GKvo+vnD9ij/klOtf8AYz3v/oMVdX8dvjrF8JILOz0+yTUdcvkMkUcjYjiQcbmxyeegq4QlUlyx3JlJRV2eyUV8B3H7XXxKMrNHcaRCh6J9iBx+JNR/8NdfErveaR/4Ar/jXX9Sq+Rz/Wafc/QCivgAftdfErn/AEzSD/24r/jX178KvGmp+L/hPpvibWPJbUp7SWV/KTahZS2OO3SsamHnSs5GkK0Kjsj0KkYBlKtyCMEeor4X0f8Aau+Il74j0+zuJNLa1nv44JF+xgEo0gUjOfQ9a+h/2kfiVrvwv8H6fqXhT7Mt3c6itu7XEXmBU2seB68CiWHqRkovdhGtCUXJPYsXf7NHwxvbqa5l8ObZJnLsI7mRVyTk4APFQf8ADLvwv/6F9/8AwMk/xrkf2a/jV4q+KOta5Y+LJLOSOztY5omgtxEQSxBBwea+j6JurSlytjiqdRcyR4//AMMwfC8f8y/J/wCBkn+NL/wzB8L/APoX3/8AAyT/ABr17moL13isrqSMkOkEjKfQhSRU+1qfzMrkh2PKP+GYPhf/ANC+/H/T3J/jT4/2ZPhlE4ePQJFcHcGW8kBB9RzXZfD/AFK+1j4f6DqF7L9o1G5sFkd5ON0hzyce+K8aj+IfijwR4f8AGVz4wu9WPjO0057uDTb6KM2JQSbRNbsgyUG4ZBOaFOpL7TDliuh9CjTrb7AthLELi0EQ"
    s = s & "iKTfvN6AYw2ev415jqf7Nfwx1W6kuJvDSQNIdzLbTvEuf90HArjNV8R+Lvh/qugWk3iy58Tp4n0S8uX8+KMNaTRwbxNDtAxHkgYOa6e78Ya3bfCv4d6tJqLrqOpXumxX1wVAMqyn5wewzSXPHZjaT3NDSv2c/hro99Be2nhxGmgcOnnTvIu4cglScHBr1PGOK+efiP8AFPxL4V8VeOLDS7tFih/sm0sHmjDRWMlyzK8p9cAA4PtXQ+J4PEnw7tvCir4x1TXJNW8S2Vrcy3qR/wCqYNvRAqjCsQD7US5nbmY0ktj2aivni/8AGXih/BOqfEqLxJLZpZao8MWheShtmhSfyvKfI3GRuuc9SOK5zXvjJ4r0TUfiB9s1CSHTJHktdGm8sZsLtI0kEWcc7lY4z3WhU2xXPqqivAdP1/xNrfxdv7D+0/E39k2H9nMItOihNookhDv55YbgCefl7VoeCvEHiCD4izaZ8RNS1vT9Wu5rr+z7Lyo/7Lu4AcoYXA3b1TBIJyTmp5Wij3EdBRTVPyiioA+b/wBij/klOtf9jPe/+gxV5J+2RHNF8TrCSTJik0uPy/oGbNet/sUf8kp1r/sZ73/0GKvRPi98FtF+LtjarqU0un6lZZFreQgEqp6qwPVc10YeoqVRSZhXpurBxR89fALXPg7pfggDx8uljxA1w/ntqEBkJTPy7eCAMV6kfGP7O7dT4X/8Av8A7GvNLj9ijVvMItvFVk0fYvbMD/Ool/Ym1odfFVh/4Dv/AI12T9hKTftGc0fbwio8iPXNN1v9n/U7hYLH/hFWlY4UPbqgJ+rDFetPY2OmeF7m10aCC1sI7OTyY7dQIwpUn5QOMc1+dPxb+EuofCTWrXTdWvLfUI72AzQTQggEA4YEHoQa+p/2"
    s = s & "XfEN5rnwZ1Oz1GZ7j+y5J7aFnOSIzHuVc+2cVnVoKMFUjK6NKVZyk4SVmfF3hznxfpP/AGFYf/Rwr7J/bR5+HOj/APYXX/0W1fHHh4FfF+k+2qw/+jhX2N+2jx8OdGP/AFF0/wDRbV2V/wCPTOShrQqHn/7FH/I1+Kv+wdD/AOhmvtCvi39iqRR4v8UoWG9tOiIXuQJDk19pV5+M/js7sL/CQVXv/wDkH3n/AF7yf+gmrFV77/jwvP8ArhJ/6Ca4zpOU+GQT/hWHhzzR8i6aC3rjnNcJ4X1b4Vw6no0Nkt1cXfjKylhsm1NpJ/MgDENDmQnYCQfl713fw0Rn+GHh9F+82mbR9SGAryfRPgjrlxo/hmx1qKGzm07w9Nbi5jlDNa34ufNhdcdcYGSPcVpG3UBYtf8AhJ4GhOoWmka5dw3sU2lrcfZZ7pIUDmNrZCSfLyQQFHXipra++F+lBvCkPh/xJcrqNnbSSWRtLmcW0Tt+6JBJ8kgjqMEYos/hj4y/4VLpeh31tbrrqeLF1W7jjuBs8n7T5jMD9OcVb8beAPEV18aZPFNjoeoappslpZxJJY66LAq8bksZF/5aLg/dNVoItXWo/DDwz/bHg1dK1DWxeSous+TZT3/7w4CiabkhgMY5+WqcGsfC3w/rSeGJ4dbk/s/WbcC5vBcT21tfAfuU85iQvDcDpzWXr3w++I2jad4s0PwdbSSLq+stq1hrFnqi2skDOQXjmQ8so5AxUs/wc8TSeJtS124E10G8TWd8umteD7Ld26xoskjp08xWBK59KNO4zqrux+GVz8WV8NXVnK3iaTGpG0zILN5gMh2TPlmXHzYxnvVxNN+Hfi/w544abTvtWlx6pLJrglRgWuoACzr34AGCK42/+FnjiXxW/jOC"
    s = s & "4tf7SXxSt+mnbU3NageV/ruozFk7elXfD3hzxtokHj/w8fCyS2PiHUdQurfVBqMYVVlTCAx/ezkAfjQ7dGIfbax8MtVlvvHP2LXtNFrHazSXUsNzbpc4wkIRMgSnoAMHNdZ8P/DPhLU72TxVpGlaxb38c0scf9secrwM3LmOOQ4UHPUVwvhD4e6tpvw+v9D8Q+CdS1JntLaOS2ufEqzLM6EZaDP+pK/eH0Fd98G9A8S+G/Dt7a+Lprny2vXfTba8vBdz21tgbUeYfeOcn2qXazsM9IHSikB4FFZgfN/7FH/JKda/7Ge9/wDQYqwP2lvjZ4u+Hnjmz0fwtqkdhaS2CTMGhVyWLHJyfpW/+xR/ySnWv+xnvf8A0GKve9T8NaLrUyzaxpFjqEqjar3FusjAegJFaU5RhK8lcicXKNk7HwAP2o/iZnI8SIf+3WP/AApX/am+JjDH/CQwr7i1j/wr7yHgTwqOnhvSP/AKP/Cl/wCEF8L/APQt6R/4BR/4V2fWaX/Ps5vYVP52fmf4p8a+IviNq8V94l1CbWNQCCGEBQSq5+6qKPU19u/s8+CNQ8D/AAfu112BrW/1Hzrx4HGGjQphQR2OBnFeuWfhbQtOlEun6Lp1rKOQ8VqikfQgVrH5s7uc9c1NbFe0ioRVkVSocknJu7Pym0C4T/hL9JJdf+QrD/6OFfod8efh5cfEr4d3ul6aFOp27rd2YY4DSL/Dn3BI+tdfD4N8OQXC3EGgaXHcK28SLaIGDeucda3M1FXEOpKMkrWHSoKnFx7n5W2eseJfhj4hM9nJf+HNat8xtvQxtjupBGCPzFdcP2l/iY5/5G6RfpFH/hX6K6houm6sR/aunWl9joZ4FkI/Eis7/hBfC/8A0Lek/wDgFH/hXR9chLWU"
    s = s & "Lsy+rSjpGbR+fh/aT+JhGB4vlyf+mcf+Ffbvwh8Rah4r+D+j6xrlz9s1G6sJTPMQAXYbhnjjtXTDwP4XXp4d0kf9uSf4Vr29ha2lmLOzt4re0VSiwxIEQKeoAHTrXNWrQqJcsbG9KnKD1lc5b4bEp8MNBZThl0zIPocNivMv+Fg6/Yfs8aJrg1LGt6hLDay6hKAxtxLcFDKR0+UdM8V7jp+lWmlabb6dp8P2exgj8qOIEkBPTn61yumfCDwTpEd5FZaBAsN7C0FxC7vJG8bHJXYSQOeeBXOmlubnnWo+NdR+FXi/WNIudeu/EmkReFpNY8y+ZXlt51O1RvUD5XJGAfXiuc0b4ka0fhn8RLd9fvbrWdN0631G0vZVKSosyKXVdwHCvuA49K9mtvg54Hs9NvtOh0CE2l95YuQ8ru0ioQyqWJJ2ggfLnFa2seA/Duvz3U2r6VFdS3diNPnYkjzLcMGEZwemQDWnNHsB87z/ABR8UeH9H8VNp+oanBaxXGl2MTa+itdWElxjzbjgYMWD8ue9em+Obyf4VfDjUry28SarrOo6hJBbWt1eSiZ0kkIXfGqjoAS2AD0rvLrwL4cvZtRlvNHtrhtSs47K78xdwmhT7iMPbsetZmjfCbwfoIthpmjhRa3S3cAluJJRHMqlVZdzHGASAOlS5J9AMf4IeL5fFPhi/t77UJtUvtG1GWzkuZ0KSzR53Ru6kAglSO3avTM1mWPh3TNN1fVNWsLNINQ1Uo17MpOZigwpI6ZA4zWoOtS3d6AJmjqBmnUVIDlyV6UUo6CigD5v/YmGfhPrOf8AoZr3/wBBir6QwPSiigAwPSjA9KKKADA9KMD0oooAQAZ6UhAzRRQA7aPSjA9KKKADA9KMD0oooAMD0owPSiigAwPS"
    s = s & "jA9KKKADaPSjaPSiigAwPSjA9KKKADA9KMD0oooAeAMDiiiigD//2Q=="
    SILLogo = s
End Function

Function SILIcoPolizas()
    Dim s
    s = "data:image/png;base64,"
    s = s & "iVBORw0KGgoAAAANSUhEUgAAAJ4AAACeCAYAAADDhbN7AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAA3lSURBVHhe7Z0hrNw6FoYLCwsLC8u2sLCwaFVYWPKkwsLCsmrRg4WFhdVqQbWosPDBwgWrVclK1WpBpZVuu98/OXPv+NpOJonjJOPzSdbM+Dj28ckZx3Yc547jOI7jOI7jOI7jOI7jOI7jOI7jOI7jOI7jOI7jOM5cfv78+ZjwnvCZ8PHXr1/PTOQ4ZcG57uJkLwlf+R5B/D/4eE24b4c4znRwpIc41TvCdznYOZD2A+GxZeE454PjPCd8MV+aBMd/Jbzk6z3L1nFicJAHOMpbwreD5xSC/H4Q3vH1oRXlOIfW7SlBg4SzIf0XwivCJ4s6Cx3HxwvCXSveaQlO/H3CaxxBg4KzIK1arvd8fWTZHOD36JZSaXUMXx9YNs4lw8k+ToX86FxgGNKe3VcjzQvSjuobkl6tpk/JXBqc1N6pkByk1+j0qWUzCg6fMhr2KZlLgBM45eTrclns5JPPPfKc6vQ+JbMnOGGjp0JI/0nHWRaLIEciqI94NqT3KZktw4mZ0sH/Tvidr1U7+JQ3dWDjUzJbgZMxaSqEj01MaZj+PiWzBzB4samQrYBePiWzVTDyolMhWwFdfUpmbTBm9amQrUA1fEqmNhhu9amQrUB9fEpmaTDUJqdCtoIcieBTMiXAILuZCtkK1NunZKaCAdR/G/vv9amEW2CTKVMyn/loswWk8mqxBiHdpqdCtgL2GXXlIN1nO7QtqHhvZ1lygvdNJoDNzpqSseRtgWGS/RPidz8VshUwZ+/sgCVri4zj+fzTAmDXe515Q0zcFinH"
    s = s & "M5GzAGbiABO1hTteXczEASZqC3e8upiJA0zUFu54dTETB5ioLdzx6mImDjBRW7jj1cVMHGCitnDHq4uZOMBEbeGOVxczcYCJ2sIdry5m4gATtYU7Xl3MxAEmagt3vLqYiQNM1BbueHUxEweYqC3c8epiJg4wUVu449XFTBxgorZwx6uLmTjARG3hjlcXM3GAidrCHa8uZuIAE7WFO15dzMQBJmoLd7y6mIkDTNQW7nh1MRMHmKgt3PHSYIbjRkV66PoNodS2uBEmagt3vBhMIKcLdgXg9wcTz8KyCzBRW7jjhVD9yOkEcdoPcPaWHV1uISZqC3e8EOyR3EeG+C+WZBaWXYCJ2sId74ac0wlkRXZVsOwCTNQW7ngdVFsDiBwvLNlsLL8AE7WFO16/02GfV5asCJZtgInaonXHo7ra5y/HG0tWDMs3wERt0bLjUdWs02GX3y1ZUSz7ABO1RauOR721g2fylQnEv7dkxbEiAkzUFi063oDTfbRki2DFBJioLVpzPKr3iDonN0gkXhPHi+7r3JUUYqK2aMnxqFqf02nL2MU3E+9KCzFRW7TieFRLm2JHdRXE/8FHlT2euxJDTNQWLTgeVepzOsVX21i8KzXERG2ROSEXswcyddGroNSiRVjda78nN8JEbYHxU68bKHYyyEsbTmvbfXXcq77jTGX3OJ36etXfSNSVHmKituAEaKHjbYq9RIX8X1meB/hdpZWhjOTyJmFOt8qLYjoNbkCXHyZqCyqecrwnJp5NKn/iFnU+8u5zOr2haJW3KVK83n0WIFuYuC2o+AezwTXEFXuxCnklX1klg/OxiPORd25NnZxutZfGoMKDTpMbZAcTt0XmJJVcBqQRZW7urLjzZepzZNW3Z1N+yvGKLDDdHVRcr7AM"
    s = s & "IK70UqC+idtizkc+VdbUTYW6PjZdriGu2ZfoBZ1/Qdw7ExeDbBd1Po6vtqZuKuihlxEGLGHrXUDdn3UmuAFjfDJxUch6EefjuKpr6qZCHd+aTqe8NnFbUPGHXf1vkBOYuDhkX9T5SF99Td1U0OejqXYNcU28Tj+J2eA2i90wJ+8izkfaVdbUTQWdUpP17b54eg2DKH/Knex8pFltTd0UUEtziyl9230BNQZJPcC8eIecYiY5H/F9xy2+pm4K6PTkoOAJqqOJ2wQDpEa2VVoNihrlfPzuS19lTd0U0CsadaPv5roDVcEGjzpT3KCTa+LFobiznE+f9juC+Gpr6qaAfqlbk6vPLa5O5sQXu2c7BGUNOd8T+4yw+M06nXRDx1T/7viH0j1cTWupVXxD2g+EzydBo+Gj7Dmfvf3fXWGVu03VOTDKyzpfDtJft4hbBf2iudKrq6t/ovsrgroHo+E4DQjljPseFcsIhxqdoJNq4mpQ7NnOZ+k2/+9Hz2ghRkl0nvjY52UbxaMb2IJKVV9CRLGDzmfyzf/b0TF3mS0O5fxBWG31zWRQOrV2bpV7iRTd1+dbbU3dWNDzN1O7GpSpKaX9zA+ibHT7yU7+KlMUlBs5H79XXVM3BtRVa/efTvN+SPeNoJVCGkA85VPzfqdB8W8Jqcn+CNLp8ruP/h+K5mbXV1vHRtlyvoOx+VRHvNpIew6m97+kdw45B0ELZUc5COkfcpwGJsnnSY4g17lcdQ3i2aBstJBSFTSxcwbYS7fzsn1UZGrdXlryWZDdM/IaagW3vwIGJaPJZGMf/5yVwU5q6bKDCWR/46N410WOTPjWlZJk+6NeKpBavuOt3gCY6T52Sk5yi6urq3/zseSqH5Wfe5xz+wMy9PRWbyTYRv3j3slg"
    s = s & "5DUWXkiP5Lwh8WoRt/2wPkqmWj0pvsmb8GuDbfoeMhplO9JpNPyOoNtlcqLRzmLHRRC/7YeL0DHZ6qH4W0viGJgld4W4Brud3dqRNnBifo9+IIjD1PLlLrtFBjaLgYKpdXrqOD+0JA5gk9R97muQj7pSkD4aEZtoFBym1TzRgGOsPtVBOSkejdCIW+RhoD2COaIFAAlG9Y3tmAATjYZzpcnoCOI38eRdFnTURjspNvP01ppwAocmcUf/Se3QABNNAh3211+XcjnjEr+/G9IFwQTRE3qnYJ9J3ZLu6BATTYLDc33Qbc/toWD0vIDAsOqLXM6ixJFQ9+xD5Makq4IdG2CiyXCuUq3e5h6KikDP5CUX5dUaNjnFYnVPgmxyP9iyCDDRZNAn6usRpxZ5++cORZOjN+Kbe2iFaifXLwrsMWspfpdLiIkmQxbJBSDEbf+BcvSU8skb0sRve5RUGOr7F6t6gJ3cWdNNXU4hJpoFuqW2pNvH3i3omtx2TAYn7GJx5lyoru6J/rereQjxs1sQyyrARLOQbpbdNcRtv593BGVzc0NyyH0/fDIA9evbV/nvlmwWll2AiWZBNtHoFp33tT8fOucGGxfrfNRLrX127RuyP1vSWVh2ASaaBdlcxo6kKJ0bbHwnXNRll2plHyY/ocgfzvIKMNFsLLsAE+0HdO6bXN7NsxFDUB0t7hxyOlFkTtPyCqB87a03e+qDfKJ7tybaF+jd1+fZvfNRjeiBox6KLJ6gvJ+WXwDRcppZayK7nEJMtD/Qfcj5drn5IHo/JiSdjvj/2ddTijyIRN5Rq3QKcq0amnIrTi+7CVBZJt4n1EHOl9qY5siunnSnLn3776kP+1f7eUqROpL3nwgpx75GuhFGXX5Jm9r9df+PNFAP9fmi"
    s = s & "NXxHkOlRvs3fokFPPTqYczr19fR4YbSfsY6zLGZDdrKlnqNN6nEE+dmXX9KmbptdxhI36jLkfHouYZPr/tFLumf3OUEmpzsMIPie2mum+KsDyFZOnrXnEUvT+6cmTfSyG+Iu53Yn9dEJzD6DgEz9pk09mI0+OsF9N/0lux618jt6Z4WxyNYR5KvnZ4f6fr23v5BHI3Pitr0MfgpUqvcBGNjEg8booZOaHbkiUysdORTxKUdYrC9L3oOXX0sagSi3Ju9iXhEbgJGy/SWBTJPQq20wQ9m9a+rQT/uZJC9hJgsgbvE+E8UkL7/EZe9CII7qSfrLfp0VFdS0RPYyIYMpjSWvAsVqFN7XF9Wfpbf1Ik3ynjVUuWVIOWqpD5dPPtUVSE6xEK9FDak//+W/3IVKqvJ90y0yXpHZ+SEoR1MlvX8EPgadhzS69EWXaOI29X4y9Em+QRPaWT3eY4QDyL8SFmn9yF7O3ztCRD7q0k/6aHRrbGLXBfTIPSm4n+VQpaDevZ15gbxo60deej19b5kw+hkJjlGrF7WexGkVy2p9V0H50i212aYcsc1nZai4Osi922tJTpjV+pHNOa2cHGfy9A7HJt+npnItySpQfvLqonhL0ibY4DA90Jkjj6UZ3fpxzGArh1xTPrNbJvLJ3ateZcsPis79GWSPy5xCGQvG0Kh3qPXTyPeslS4k14qSoZ2btDlisZUzZJl8JEAQX7WFobznhOQUVsk6XwTY5NzWT5fNZP+EeE2R9A5eBGmKtHK3Ic/k88fC9F68zzdQ/zbfjXsOGE6t31BrFa3M4PfQjpg6rmgrl4L8c6Ncla9WfZE5PvLtna5C1t4odgrY6jXGSl4ujiA/7CVM6HVUQZpFWrkUlBXd0TjFdCnSzyIftfK9t9GQ"
    s = s & "qf+5+PzoxYCxNPLtnXQeguPP7huWhKKHbsWp1ZaDTmoBOU5r6/TnHBo8rXpLctdgPHWWey+jtyG9WgCd/NX+6ZQ9OF8pVDeCdgDVLbhc/1Uv2tOLBM9+1wX4jl5zwYiDl5QjpNG/fBNTBuihVjtajnQOHDfYhUjBcXJ236+6JBg0uTJDEK+WYHMvYEGnuwS9mWew9ZsLZWhU6/N0S4FxdRk7XHL41GV481MF6HiY7iEMttpjIU+18kWecnMuFBxEUx+T31V7hOP1x1M/1h3OGQdOIyfUlNAngl4vkLv1ptG55EqnucI2b/I7juM4juM4juM4juM4juM4juM4juM4juM4juM4juM4U7hz5/9RXEx+RmokKgAAAABJRU5ErkJggg=="
    SILIcoPolizas = s
End Function

Function SILIcoPolizasOpcion()
    Dim s
    s = "data:image/png;base64,"
    s = s & "iVBORw0KGgoAAAANSUhEUgAAAMgAAADICAYAAACtWK6eAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAABrLSURBVHhe7Z1trB3Fecf5mG8EG6e8uXYiVYIPlfhQCTi2sBWShkZWXlEKlXWOIQFMYhChiWsKyDcCagcFOag0jkpkqyRA4wSsGlEXSuQ40F4iB1yCgMTBuXKA3Di4NRYQOzhoO/+5s+3h+L9n531n98xf+slG+Ow5uzPPzvM888zMSVlZWVlZWVlZWVlZWVlZWVlZWVlZ1Tp52eC985cMltexYNngNPWRrKxuaN6SwfnzLxh8QnTwqXlL+g/M7/Wnxd8Lb4jrietuF3+fOvWCwaXiz+Xqq7Oy0pEwgrPn9war5/X6GwS75i/pz7yrI0dG/IZZ+Tt6/U3CSK9f0Bucq35qVlZ4nXzeYPG83mCVMISt6IyskyZHr394bhQbrIZBq1vJynIX/H+4MKKDbW56dPDFnGHDwAerYPDqVrOy9LRo2eA9cpTo9XeyDtY5EB+J0QVJA/UIsrJO1ClLBxcr1+ko7UgTAFwxjJjqkWRNuuaCbBHQtiWeiIWIW/CyEH/P2bFJFBpeZntY58iM0J+By6keXVaXhbkJ4Ubs5R0hM55sKJ1VNgyfzBkKkhnq8Wa1VTIb1ZH0bGogbsNkZDaUFko04HIxYrw42qgZ/8gEhxih1aPPSlmY2FPZF9qYmYD0+jvzxGPCwnA/l54kjZciS1cVf/SRa2o59cIr+OcTRM0hTWW3KyGhcjbFAByd+7QV1xZnXPKlYmH/5mLR5euLD1z7VWcWXTFVLBzcIq97+seuk98DY2O/oTn6M5h4VU2U1YTm1lOk4U6hk6LD"
    s = s & "wgje//m/ox07OGs2yu8/8zNri9P+4gtpGI1wu/J6lgYk11s0mJ1a8KGrizM++UX5JkfHpB02AWAwMNz3/flqeh9REG5vHk0iSq2/iF4vhbfyWX/1t82NEK4IQ4arB7evidFFtNkG1YRZIQSXCsV07OGHYsFFVxZn/uXfFO+/5nbe6VoKjPysy9bFH1l6/enscgUQVsbFmtc4ddlnpfu0+MpbaefqGouvuk26YQs++Dn6PLyTXS6/iuVSoYPAhWKdaFKAC4b4ij0f32SXy4NiZKnQISbdMEaBoURxvzC5mBdqmUuu6pvbtYM/WA/AMNARWAfJzIEsmJxnIc/PF5jDykZiIBmMB1yrgcA7G4YZMJSwI0p/JpepaAgZjmCz4ktXyWA05XmL1EHmK1Tpi3gpzuZtisYIb5BQk3+Yw0C2hjV6xgykiFHiwp6zMznDxYU3Bx4OfWgOIGWb3akwoCYsRMYLGcu8ccSQQhnH6R+/PrtTEUDtF3v+rmQjEZJulWfjgI+8cOVNtDEzYcBogtGatYctGEkm2t1Si5u8xhwY8idlBjw1EJvIKmLSLrbASCYycFd1VV6zVdmlSgPvLpfwMCYqBTy3tae/eY4uuFTXbd1R3PfE3uKpfQeKh59+obj5u48W5679Ov23bcC/y9WfmZgiR58z5KifWvy5r9BGSp0L13+z2PzYdPHbI28WTMfePi6N5sO3fYt+PnWQVveZ5ZqIGXeftVWYEW/j3Maqb2wrHnt2nzIDPT0z82rx5e88Upxzw530mqmCuMTnDDw8j86ud5ebKpCbtgEPvU0Ll8676e7ijh27i5f/+3XV5e2E0QajDkYf9j1JIuLC0z66hrajFb3+JtWluiO5sYKnknVkStoSjH/6zm8X33/qOeku+dbu"
    s = s & "F35ZXH3PQ/R7U8Tr7HuX9uGC3+grnYuHzB5+SsANgjv00m8Oqa4cVhiVMDphlGK/JyVQC8fa1ZguZbZ8BeWpGweCaQTVR353THXd+EIGDKMW+32p4NFIplsfj/iKO6RbRR52CiBFi/RsSsLolXKqGEuaWTsb0+Z4xFfcgYA8tZijLkWbijCapZoq9haTtDEe8RV3IJWbUrYKKVq4MSF07Pgfip/Ovla8fjSMi1amitl9NQKyWz5KU9oYj4i4w3l7HjkJmMA8B9wUHynaKr165I3ikRf3F1/bvafYuOvHkn95/qVif6DvSypVLIzEy2SiiEdU10tf4gcvP+EGDEH5SNMz5CFTtMffeUeOFvc+/fz/GQVj8/R/FdMHfi1HlxBCqhijIrv/WMBDgKfA+oEJrTj9Sm224FyE2NQipzJF+/wrB1UX8iu4T4//4kCx6YmfUIOoAqMLRhmMNiHUdKoYFdiuuz2KeHc2+XotH1krZDjYQwxJ6BTtCwcPFdue/Rnt/Kbc8+Nn5eiDUSiEMGo2kSrG1kusP5ggXs6bVVdMT3LDBcesVeyMFVK0cDNC6M3fvy3do7//j2doR3cFo9CjP58pDr11VH2jX5Wp4pj1X3LfYNIvTED2VHXJtOQamMu4I0JQDjciZIoWwTWCbNapQ3H/3hflKBVCMVPFMh5x3AIVLr7qkukISyPZjzUhdNwROkX7zKsHpfvDOnAsMFr9cP+v5OgVQkgVY9Rlz9cXWEviHI8IV191zealAnOnjaVDxR1I0d764A+CpWgPvvHWCSnaVIiRKg4V1GNHfdZPdIGrn0zA7hqYY0gNEXfAJQhRMKibok0FpIr3vDwbJFUM9ytUQO+8jiSFMhS1fHaW/kBNQrhWKzZu9Z6RQooW7otpijYV"
    s = s & "QqWKMU8UYi4F82AurlYSowjqYNiP0wULadjDccVnrOEzRZsKW/Y85zVVjNiEtYMrZ3zqBtpvtGl6FHGaFBRvh1AnN7nGHGWKFu4J62BdwWeqmLWDM8L1dtn8odFRxHX0wPYw9KF4wNZADhw+Ej1FmwoYJV1SxawdfAAXnPUfXRrLaLmMHihQCzkhaGIgqaRoUwGp4idnXjFOFbN28IXLmnbEyNEXVrmOHqHnPHQMBG5FqinaVDBJFbN28AVccaeAPfYo4jx6kIfgEx0DYR0iw9ERawefuKxCjDqKoNaF/QhdYlTqZgPxi45YO/hEjiKkP+kSbbd4MXpsZj9AhxijB8gG4hcdsXbwjdP+Wr3+TtWFw8l1YjDG6AGygfhFR6wdfCMnD0m/0iFKytclOI81eoBsIH7REWuHEDhltEIH68K9si5pjzV6gGwgftERa4cQuIwiQdeuq+OZrRZEyYJEcrOhyAbiFx2xdgiF09ntFwzOVl3ar+b3BqvpF2ogj18mNxqKbCB+0RFrh1C4LM8VL/kNqkv7lbiw9aE3sY9FywbiFx2xdggFVh7aTxz2Z1SX9qe5M8zZl9Uj15mTmwxJNhC/6Ii1Q0gc168vV13bj7DnEPkSLc66bB29wZBkA/GLjlg7hGTh4Bba3zSZUl3bj6xPhgpY0j6ObCB+0RFrh6A4lMIjXFBd24/mW55lHmpBVB3ZQPyiI9YOoXGpz/J23iHOqWZfoEPMuY9hsoH4RUesHUIjd0Ah/U4LX7vCW2/KINyrmJvADZMNxC86Yu0QA+t9tHwtx523xO6EKEzmsBuKQTYQv+iItUMMbM8ZwZIN1cXdZBt/xJ4cHCYbyByX3H5PsezaDcW5K28sllxzq/zv2//9P+m/HYeOWDvEwGXS0DkO"
    s = s & "cYk/Fl2+nt5QDCbdQG55eFfxp5eupe3yJ5+4vrjh/kfo56rQEWuHGGC7WnafWrjGIW2MP8AkGwiM4wMrxle84v9P7fwR/TxDR6wdYtFYHGI7/9FUerdkUg0Enf6cS/6atskoH/ziHfQaDB2xdoiFbbrXeT4E5cHswnVgb1V2I7GYRANBbKFrHACjCLsOQ0esHWKB6QR2j3UIA5lVXd1OtgF608enTZqBwDj+bJV56QW7FkNHrB1iIYsXyf3pYB2oY3kiu6AOTcYfYNIM5PwrzSfM/vgj19BrMXTE2iEm1mUntgfu2O5egh/KbiAmk2QgSOOydqgDIw67HkNHrB1iYrsbvPVuJ7YLpHD2NbuBmEyKgXz0xrtoG9TxvmVXGKV6dcTaISanf/x6eq91WC+gQgqMXbAO/FB2AzGZBAP52C130+evwye/spleswodsXaICfZ6ZvdaBypFVJc3k22JSdMZLNB1A1l55z/RZ6+DSXq3REesHWJincmyLTkRH7Q6Vg0LWdgNxKTLBuJiHIhX2DXr0BFrh5jIs9bJPdchXKyjqsubiV1Mh9jrzxldNZCr//F7Mn5gz70OBOU2dVhAR6wdorJmI71vHbCkXHV7fbEL6UB/fGS6aCBf2LK9EeMAOmLtEBvbkhNjA8HkCbtQHTjrnP3w2IQ2kMu+usVLlawuyDidedFV9JnXgdl1k7orho5YO8QGu3eyZ1AHinJV19eT7S4msTeIq0LHQHBQDOsM47jxocfHVsled+8O+jkX8J22xoHf5GocQEesHWLjsKGc2S4n2H2OXKSWNhmIzfmDVcZRAhcIcQL7rA0wjrrK3CrwOXyeXdcUHbF2iI2tgZyydHCx6vp6Eh9aPnoRHZpcRTgMTl2tk+mRa3Cr2D2P4stI"
    s = s & "8ObHCMC+ow6MOL6MA+iItUNsrFcX9garVNfXk/hQqw3kqX0HVLNV6/69L9LOUIVJvZOrkZiUrY8C4zBdEFVHnX575E3aDrGJZiCoT2EXqgO73bEfHpsQBmL6Nrc1EgT7CP7ZNevAdyLbxa5rC1zROsGlZe0QG4dz1deprq8n250UYcHsh8fm4adfUE1XLdPjnm3KyU2NxLZsHfhy7UZplYFc8iX6bDQw22nRtlAxhTos8P2nnlNNV60f7v8V7RBVuBQG6nZc28pcsOqu++g1Xbn36efVE6sWYj7WDrGJZiBtH0Hu2LFbNV21fjr7Gu0QVWCtN9ZQsPuuQ8dIUCPFPqsDyk/YNX3w+C/q3VW8kFg7xCYbiCZX3/OQarpqvXrkDdohxvHZf/hnet86jDMSl8pcfJZd0xfPvHpQPbFq4YXE2iE28VyslmexPnzbt1TTVevN379NO0QdLsWCzEgwC8/+rQ5w+4avFQK8SOp03dYdtB1ik9O8Bhx7+7hqvmrZTBYCX0bSRGWuKceO/0E9rWqt2LiVtkFsohmI7YZxCy66kv7wJnj+lXrX4JEX99NOoYOrkdgG/QBzMuw3+WbLnvpkB3Tu2q/TNogNVrOy51WL6QZyba/FAjqZLNNAfRQXI7HFtTLXBJ0AHS8i9vybwLbURGBWi2W7o0kKGzaUfPk7j6gmrNbrR4/RjmFCTCNBLVgs4wD7Xvsf9aSqtWXXHvr8m8B24warnU3YhXRgP7wJLlz/TdWE42Vak8WIYSQ+ytZN0Yk/kDFkz78Joq0HgdiFdGjiyLUqdKp6pw/8mnYOU0IaCSpzMQ/DvjcU2579mXpC45VK/AFsT761MhBsy8guVkeTu7qPohOH2KZ7GSGMxGfZugmIz+qUUvzhssv7omWD"
    s = s & "96hur6/5vf5OdrE6mjjVtgqdOATC25J1Eht8GkmIylwdvrZ7T3H8nXfU06nWXf/6JH3uTWB76i02J1Fd3kzig5vZBevATtvsBprgnBvuLI787phqzmq5ZrNG8WEkSAU3YRwA6W8dIc5jz70JsN0Ue461iIFAdXkz2Z4N0vTRB6Pc98Re1ZzVwtvSZgnuOFyMhM24x+TgG2+pJ1OtVAoUS6xPvLU9IwTLEOkFa0hpshB8+s5vqyYdrz0vz9LO4oKtkTRpHA8+t089kfG6+buP0ufdFNaThL3BatXlzWQ7WQjYDTTJS785pJq1WhhFNj3xE9ppXDA1Evx7dp1Y6Iwe0Hk33U2fdVPYpngFZpOEw8Kuc+SCtaSwedwwtz74A9Ws42W6RkQXXSNB4SL7fCx0R4/Hnt1Hn3NjOGwah0lx1d3NhX1L2UXrwMmj9EYaAsE61k3XKUQsUgIjQWzBnhdo2jiQuTr01lH1JMYrleLEEkwtsGdaS69/WHV1OwkDeYBeuIZU1oUMg5IIHaG8gnUgH6zd9m+y0LDc5woGg/XnIfbTMuXJmVfUExiv5EYPgfU6kF5/WnV1O4mLTJ1wUQ1SKlosgc+sUwIPwdVgnairoNxGZ94DSm30APZFiv2tqqvbSVzEal0IaPqcQobuKILZ9VCuVmrAtdJZFAWlOHq4nE9ovA5kVJiCtw3UUzgnZBSMIjqxCHTg8BHZeVin6hJIb+sqxdHD9lwQYFWDNSphILvYxetIbcKwRLf8BAoxN5ISujPmUEpl7cNYTxAu6c+oLu4mcTGrOCSVnd4ZOhvLlTLdP6stYLWgbtyBUReZQPYsm8Z2R3fn+KOUuJh1HLLoiil6U02DTR10A3Z0Ih9rRlICE6JYLKarVDZlGAVLK1i/08E5"
    s = s & "/ijlEoekspEcA5WoukJnCjHL3hT7NdbJlMIulez5pYDtwZ3AS/xRyrb0XS7BXbOR3lwK7H7hl6ob1Cvk/EhMdOc7IJTopOpaAVv3yrrEvUq2lb0AWQZ2cymA1XA6qw5L+S6Lj41JUI5lAnBF2XNLAUwjsP6mhW0Fb5VstwECqWazSpC61I1HILgnbUz/6uxQMqyU1poz7LNXAtNtfnSEYYl+WR1LV8nJHHaTqWCS+oXaZiQmbhWUakp3GLjvtL/V0esftlpiWydxcat0L0hpGW4VurPspdpiJKbGgRQ4ez4pYbu8dg5P6d1RuawPwX5F7EZTAsGoztFtw8LaiZSzWyaz5BDmO1Jb58HAQU2sn2liv/6jTqh+JF+oRYq1WaNgjbVuKUopGEmKdVs6u5IMC3EYVl+y55IScu7Dcnsf7NSjunIY2R6sA1IP1ksQtOts9DAsFDfioBnWUWODEc1kngOCcaz6xjb6PFLDJTgXBrJBdeUwOnnZ4L22k4agDaMIQHrTJP1bCpki1mljASOFsZoIL4M2jBzAZfSQXDA4W3XlcJq3pL+dfrkGbRlFANwtGyPBhGITcQmWC5sKxpFihW4VTqPHkv5e1YXDyvYE3JK2jCIARqJzjMKosHQVxYCjnTgEMEadTaZH1TbjkOvOXUYP05NsbaVqs6y2JQVtGkUAZtttjARFjqErgeFSmRQdlkIiolXGIbDeGE6AsMBpcwZTuZSegDaNIgBGYpoCLoVskm+XC/Mv2HTbRnAbU9oRUQsxelhPDALfpSV1mrRRBGCexKS4cVgInH3t/4tRQ3f3kVFhJGydcQjO+NQNtB/pEH30KOU6iqRcxDgOkzL5UbmMJi6jBoSy9ZQrc6vAHmtusUegmfM6uY4icueThEvhx4E5"
    s = s & "A9O5klI2o4nLqIE5Dmycx+6jDTgcqyZBoa3qsvElfsC60R9kAoZO9lDaAFwV27gE0hlNXEcNBONtmeNgYANC1m90wZSE6qrNCL4dfDz247QQQ2dq25SaAJdFZ/f4KuGIs0d/PkONA3tzmU76DQtFh22oq6oCFeBOgbmg0dGjFDIE7Mfpgl252QNqE1izbbKmZFTYl6osVcH6d9NSkVG1oVy9DizXZv1Fl8ZHj1LyRNxe/zD7kbqktpevDShPcXG5IEz46e40wgSXqi01VePAZh+sn5iQxOhRyjWj1XZXa5g7dux2Gk1shfMYUzpQ0xa4Vg5HGUjE6LFZdc10hFoX9mN1kQfvtDSrNYqP0URXXRk1SjBHxvqHLsisoqhWdct05LJuvSTFXeFdCD2adGXUKHEpJynxtt9VCGFoYz/ahC7EI8OEGE26NmoAGXe4FSNi9NilumKaUmlf68lDSYfikWEwWWc7uVgKo9Hmx6ZbOSM+Di9xB0pKUgrMq+Sy6rAE8UjqO6HYgHkJuEU2Qh1YyvtUueAadwBhIGFXC/qUa8AOUGLQlaB9FMxu65bQw51KfY8qFxB3svY3AV5LkK18QglLGzHksZsxoY1VvyaMc7u66k4NY3102omE26kklJBNIDdiTMobYPsAbhcMoTyqGiMG3LCuulMl2CuNtbcFU6rLtU8oNSY3ZAzeNOwhd402rtWwYeHKm2g7G9PrT7fKtRqVLIm33bJ0hK6lfycVuSuiYzpX0usf9nqEQVPyFY+AbCTtxptxgBAbUDclX/EISPFw0Ew90q3yZRyx15jHkK94BLR5odUk4jEgb3/cUSUVjzjPj5R0rW6rq3hM5XYn7qjS3A7x/Rl68xbIxVYdnUzsAj4mAUtaU0riKmkkjgushsGM"
    s = s & "O/ZsZQ2UaQaUCfkoHymBcZyydHCx6kLdF94EvjJbAGeyI0PCGisTF1TluhYejpJ0CXso4Y3g00iADN6zy9UYcj2Hr0yVAqtVVZeZPPlM/5bgNKvFV91GGzATBt8uVYl4gbanQjeUnNezE6TLtfIm2pgZv4RwqeZoaEfEFCUeiNMGdFXgrZYD+DBg1HDZM3c82ThOUAh3C2A0OfMza2kjZ+zA6Oy6qVsV2a0aoxCBewliE7gDrMEzemApNOae2PP1wUQH5LoSD+l8n/Mko+AYry4u5w3Kmo1zM+KeM1QleClOZCrXVqgA9jnjPgrcLjR4NpQahGEgdRvKnQIwjomaBPQlzLj7rN2iiDeiHFFyIP8uZAAuXiB4kdDn5gvhKUxE+UgoyWOnHU7V1UYYCuqGJn3+BC8KvDCCG4ZAvvxiHMs8CULwFip4H+W0Fde29vQrWxZdvn6usDBQjHECvf6mTpasNykZvAeMS0aB340NI9p24KguyEhhHiPMJF8FSL50aSVgaormco2Ajewwl9J2FwyxBRYvIeXN7jMovf50p9dypKSYLtcoCz50tfTTpRvWgsJIuE8YKRoxCoVoqw3ZpYosuFxiNPGyY4oL6HjI+KAjsg4aG0yGYrQLOaGnizCM2ZzCbVB4K4mGWNfUaMLACINFXDAauDMwHO/zLWLkwnWxywu+B8bQ5AjBwKiR5Dkdkyi1SnEna6iUgOGUoFOjc9eBgsvhz0XLNNkiYo08t5GokCHBsE4bLhMWZKh6g9WqKbJSlcx0ieGdNmImEP2t2Z1qmTBL20RKeJIQL6JdSJaoR57VRqmthrxtWpeRZSLbc5zRMalAflNKGa+2IQzjgWwYHZc6R3GDDCpJJ8gwRIyRZ8EnSwgqkXURb8WwJfWtRda9"
    s = s & "TWXDyCqPaNgQsxgyRcQzmBUvjM3ZjcqqlOgoy2VQPyEuGGIyxBa5yjbLSChjOfWCwaV4owoar/nyC0bK/lasA8/zF1leBF98bmsipIzb5Yop1+kBeYZ9XsWXFUPoaCrIFx2vP806ZlOI37RXsB3LAnI8kZWM5iYlEcMM1qk5l114ew93Xm+IGEleX7iA4r+nBMvz6JDVSqmyfBjO/yOCYvEnOvZYEAeJP9/12bz4KCsrKysrKysrKysrKysra4J00kn/C0VMM9cIpZnZAAAAAElFTkSuQmCC"
    SILIcoPolizasOpcion = s
End Function
';
SET @f = REPLACE(REPLACE(@f, NCHAR(13), N''), NCHAR(10), @nl);
WHILE RIGHT(@c, 1) IN (NCHAR(13), NCHAR(10), N' ', NCHAR(9)) SET @c = LEFT(@c, LEN(@c + N'x') - 2);
SET @c = @c + @nl + @f;

UPDATE dbo.formatosdelta SET codigo = @c WHERE formato = 'PARAMETROSINICIO';
PRINT 'PARAMETROSINICIO personalizado (Soporte SIL)';
GO

/* ---------------------------------------------------------------------
   3. Formas POLIZASSIL y POLIZASSILCLIENTE (las ejecutan los íconos)
   --------------------------------------------------------------------- */
IF NOT EXISTS (SELECT 1 FROM dbo.formasdelta WHERE forma = 'POLIZASSIL')
BEGIN
    DECLARE @nl NVARCHAR(2) = NCHAR(13) + NCHAR(10);
    DECLARE @fc NVARCHAR(MAX) = N'''********************************************************
''*** SIL - Formas POLIZASSIL / POLIZASSILCLIENTE         *
''*** Las abren los íconos del mosaico "Pólizas SIL" y    *
''*** ejecutan SILPolizas.exe en la misma base de datos.  *
''********************************************************
Const SIL_ARGS = ""

Sub Form_Load()
    Me.Caption = "Pólizas SIL"
    Me.BackColor = RGB(19, 59, 95)
    lblMensaje.BackColor = RGB(19, 59, 95)
    lblMensaje.ForeColor = RGB(255, 255, 255)
    cmdAbrir.BackColor = RGB(136, 191, 201)
    cmdCerrar.BackColor = RGB(34, 109, 137)
    Call AbrirPolizasSIL()
End Sub

Sub Button_Click()
    Select Case ControlEvento.Tag
        Case "cmdAbrir"
            Call AbrirPolizasSIL()
        Case "cmdCerrar"
            DescargaForma
    End Select
End Sub

Sub AbrirPolizasSIL()
    Dim exe, base, rst, sh
    exe = "F:\SIL\APLICACIONES LOARCA\SILPolizas_VB\bin\Release\net48\SILPolizas.exe"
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
        sh.Run Chr(34) & exe & Chr(34) & " --base=" & base & SIL_ARGS, 1, False
    Else
        sh.Run Chr(34) & exe & Chr(34) & SIL_ARGS, 1, False
    End If
    If Err.Number <> 0 Then
        MyMessage "No se pudo abrir SILPolizas: " & Err.Description & vbCrLf & exe
    Else
        lblMensaje.Caption = "Pólizas SIL se abrió en otra ventana. Puedes cerrar esta."
    End If
    On Error GoTo 0
End Sub';
    SET @fc = REPLACE(REPLACE(@fc, NCHAR(13), N''), NCHAR(10), @nl);
    INSERT INTO dbo.formasdelta (forma, descrip, proyecto, codigo, frm, usuario, usufecha, usuhora)
    VALUES ('POLIZASSIL', N'Pólizas SIL (abre SILPolizas)', '', @fc,
            N'Forma==6900==3000==0==0====$$-$$Label==6300==700==300==300==lblMensaje==Abriendo Pólizas SIL...==0$$-$$CommandButton==2600==600==300==1400==cmdAbrir==&Abrir de nuevo==1$$-$$CommandButton==2600==600==4000==1400==cmdCerrar==&Cerrar==2$$-$$',
            'SIL', CAST(GETDATE() AS DATE), CONVERT(NVARCHAR(8), GETDATE(), 108));
    PRINT 'Creada forma POLIZASSIL';
END
GO

IF NOT EXISTS (SELECT 1 FROM dbo.formasdelta WHERE forma = 'POLIZASSILCLIENTE')
   AND EXISTS (SELECT 1 FROM dbo.formasdelta WHERE forma = 'POLIZASSIL')
BEGIN
    INSERT INTO dbo.formasdelta (forma, descrip, proyecto, codigo, frm, usuario, usufecha, usuhora)
    SELECT 'POLIZASSILCLIENTE', N'Póliza y portal del cliente (abre SILPolizas --cliente)', '',
           REPLACE(REPLACE(CAST(codigo AS NVARCHAR(MAX)), N'Const SIL_ARGS = ""', N'Const SIL_ARGS = " --cliente="'),
                   N'Me.Caption = "Pólizas SIL"', N'Me.Caption = "Póliza del cliente - SIL"'),
           frm, 'SIL', CAST(GETDATE() AS DATE), CONVERT(NVARCHAR(8), GETDATE(), 108)
      FROM dbo.formasdelta WHERE forma = 'POLIZASSIL';
    PRINT 'Creada forma POLIZASSILCLIENTE';
END
GO

/* ---------------------------------------------------------------------
   4. Mosaico "Pólizas SIL" y sus íconos, para cada usuario con mosaicos
   --------------------------------------------------------------------- */
INSERT INTO dbo.barras (barra, descripcion, usuario, activa, orden, ordenTemporal, expand, abierta, usuUsuario, usuFecha, usuHora)
SELECT 'PolizasSIL', N'Pólizas SIL', u.usuario, 1, 12, 12, 0, 0, 'SIL', CAST(GETDATE() AS DATE), CONVERT(NVARCHAR(8), GETDATE(), 108)
  FROM (SELECT DISTINCT usuario FROM dbo.barras WHERE activa = 1) u
 WHERE NOT EXISTS (SELECT 1 FROM dbo.barras b WHERE b.usuario = u.usuario AND b.barra = 'PolizasSIL');
IF @@ROWCOUNT > 0 PRINT 'Mosaico Pólizas SIL agregado';

INSERT INTO dbo.opcionesBarra (opcion, descripcion, barra, barraTemporal, usuario, activa, imagen, orden, ordenTemporal,
                               tipoDeObjeto, objetoAEjecutar, modal, usuUsuario, usuFecha, usuHora)
SELECT v.opcion, v.descripcion, 'PolizasSIL', 'PolizasSIL', b.usuario, 1, v.imagen, v.orden, v.orden,
       'Forma', v.forma, 0, 'SIL', CAST(GETDATE() AS DATE), CONVERT(NVARCHAR(8), GETDATE(), 108)
  FROM dbo.barras b
 CROSS JOIN (VALUES ('PolizasSIL',       N'Abrir Pólizas SIL',           'sil:polizas',       1, 'POLIZASSIL'),
                    ('PolizaClienteSIL', N'Póliza y portal del cliente', 'sil:polizacliente', 2, 'POLIZASSILCLIENTE')
            ) v(opcion, descripcion, imagen, orden, forma)
 WHERE b.barra = 'PolizasSIL'
   AND NOT EXISTS (SELECT 1 FROM dbo.opcionesBarra o WHERE o.usuario = b.usuario AND o.opcion = v.opcion);
IF @@ROWCOUNT > 0 PRINT 'Íconos del mosaico Pólizas SIL agregados';
GO

PRINT '=== Script 006 SIL Help Desk aplicado correctamente ===';
GO