' ============================================
' SCRIPT DE AUTOMATIZACIÓN: CrearSCN_Auto (CORREGIDO)
' DESCRIPCIÓN: Crea automáticamente la estructura completa del SCN
' VERSIÓN: 1.0.1
' CREADO: Julio 2026
' ============================================
'
' INSTRUCCIONES DE USO:
' 1. Abre un nuevo archivo Excel (.xlsm)
' 2. Presiona Alt + F11 para abrir el Editor de VBA
' 3. Insertar > Módulo
' 4. Copia TODO el código de este archivo
' 5. Presiona F5 o ejecuta: CrearSCNCompleto()
' 6. ESPERA a que termine (2-5 minutos)
' 7. Guarda el archivo como: SCN_v1.0.xlsm
'
' ============================================

Option Explicit

Public Sub CrearSCNCompleto()
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Dim wbk As Workbook
    Set wbk = ThisWorkbook
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    
    MsgBox "Iniciando creación del Sistema de Control de Novedades..." & vbCrLf & vbCrLf & _
            "Este proceso tomará 2-5 minutos. Por favor, NO cierres Excel.", vbInformation, "SCN - Creación Automática"
    
    ' PASO 1: Limpiar hojas existentes
    LimpiarHojasExistentes wbk
    MsgBox "[1/8] Hojas limpias", vbInformation, "Progreso"
    
    ' PASO 2: Crear hojas
    CrearHojas wbk
    MsgBox "[2/8] Hojas creadas", vbInformation, "Progreso"
    
    ' PASO 3: Crear tabla tblSCN
    CrearTablaSCN wbk
    MsgBox "[3/8] Tabla tblSCN creada", vbInformation, "Progreso"
    
    ' PASO 4: Agregar catálogos
    AgregarCatalogos wbk
    MsgBox "[4/8] Catálogos agregados", vbInformation, "Progreso"
    
    ' PASO 5: Crear hojas de contenido
    CrearHojaInicio wbk
    MsgBox "[5/8] Hoja Inicio configurada", vbInformation, "Progreso"
    
    CrearHojaRegistro wbk
    MsgBox "[6/8] Hoja Registro configurada", vbInformation, "Progreso"
    
    CrearHojaConsulta wbk
    MsgBox "[7/8] Hoja Consulta configurada", vbInformation, "Progreso"
    
    ' PASO 6: Crear hojas de configuración
    CrearHojaConfiguracion wbk
    
    ' PASO 7: Crear hoja de ayuda
    CrearHojaAyuda wbk
    MsgBox "[8/8] Hojas de soporte creadas", vbInformation, "Progreso"
    
    ' PASO 8: Proteger hojas
    ProtegerHojas wbk
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic
    
    MsgBox "" & vbCrLf & _
            "¡¡COMPLETADO!!¡¡" & vbCrLf & vbCrLf & _
            "El Sistema de Control de Novedades ha sido creado exitosamente." & vbCrLf & vbCrLf & _
            "PRÓXIMOS PASOS:" & vbCrLf & _
            "1. Guarda el archivo como: SCN_v1.0.xlsm" & vbCrLf & _
            "2. Prueba la hoja 'Inicio'" & vbCrLf & _
            "3. Completa los módulos VBA" & vbCrLf & vbCrLf & _
            "Versión: 1.0.1" & vbCrLf & _
            "Fecha: 25/07/2026", vbInformation, "SCN - Creación Finalizada"
    
    Exit Sub
ErrorHandler:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "Error en la creación: " & Err.Description & vbCrLf & vbCrLf & _
            "Línea: " & Erl & vbCrLf & _
            "Número: " & Err.Number, vbCritical, "Error"
End Sub

' ============================================
' FUNCIÓN: LimpiarHojasExistentes
' ============================================
Private Sub LimpiarHojasExistentes(wbk As Workbook)
    On Error Resume Next
    Dim ws As Worksheet
    Dim hojaTemp As Worksheet
    
    ' Crear hoja temporal para no dejar el libro vacío
    Set hojaTemp = wbk.Sheets.Add
    hojaTemp.Name = "Temporal"
    
    ' Eliminar todas las hojas excepto la temporal
    For Each ws In wbk.Sheets
        If ws.Name <> "Temporal" Then
            Application.DisplayAlerts = False
            ws.Delete
            Application.DisplayAlerts = True
        End If
    Next ws
    
    ' Renombrar hoja temporal a Inicio
    hojaTemp.Name = "Inicio"
    hojaTemp.Cells.Clear
    On Error GoTo 0
End Sub

' ============================================
' FUNCIÓN: CrearHojas
' ============================================
Private Sub CrearHojas(wbk As Workbook)
    Dim arrHojas() As String
    Dim i As Long
    Dim numeroHojas As Long
    
    arrHojas = Split("Registro,Consulta,BaseDatos,Catalogo,Configuracion,Ayuda,Auditoria", ",")
    numeroHojas = UBound(arrHojas) - LBound(arrHojas) + 1
    
    For i = LBound(arrHojas) To UBound(arrHojas)
        On Error Resume Next
        wbk.Sheets.Add
        wbk.Sheets(wbk.Sheets.Count).Name = arrHojas(i)
        On Error GoTo 0
    Next i
End Sub

' ============================================
' FUNCIÓN: CrearTablaSCN
' ============================================
Private Sub CrearTablaSCN(wbk As Workbook)
    Dim ws As Worksheet
    Dim arrHeaders() As String
    Dim i As Long
    Dim ultimaCol As String
    
    On Error GoTo ErrorHandler
    Set ws = wbk.Sheets("BaseDatos")
    ws.Cells.Clear
    
    ' Encabezados
    arrHeaders = Split("ID,TipoHallazgo,FechaHallazgo,FechaRegistro,Zona,NumeroInterno,Supervisor," & _
                       "ProductoRegistrado,ProductoEsperado,ProductoEncontrado," & _
                       "UMBRegistrada,UMBEsperada,UMBEncontrada," & _
                       "CantidadRegistrada,CantidadEsperada,CantidadEncontrada," & _
                       "UnidadesRegistradas,UnidadesEsperadas,UnidadesEncontradas," & _
                       "Valor,Evidencia1,Evidencia2,Evidencia3,Observaciones," & _
                       "EstadoRegistro,UsuarioRegistro,FechaCreacion,FechaModificacion", ",")
    
    ' Agregar encabezados
    For i = LBound(arrHeaders) To UBound(arrHeaders)
        ws.Cells(1, i + 1).Value = arrHeaders(i)
        ws.Cells(1, i + 1).Font.Bold = True
        ws.Cells(1, i + 1).Interior.Color = RGB(0, 102, 204)
        ws.Cells(1, i + 1).Font.Color = RGB(255, 255, 255)
    Next i
    
    ' Calcular última columna
    ultimaCol = GetColumnLetter(UBound(arrHeaders) + 1)
    
    ' Crear tabla
    On Error Resume Next
    Dim tbl As ListObject
    Set tbl = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:" & ultimaCol & "1"), , xlYes)
    tbl.Name = "tblSCN"
    On Error GoTo 0
    
    ws.Columns("A:" & ultimaCol).AutoFit
    Exit Sub
ErrorHandler:
    MsgBox "Error en CrearTablaSCN: " & Err.Description
End Sub

' ============================================
' FUNCIÓN: GetColumnLetter
' Convierte número de columna a letra (1=A, 27=AA, etc.)
' ============================================
Private Function GetColumnLetter(colNum As Long) As String
    Dim temp As Long
    Dim letter As String
    
    letter = ""
    Do While colNum > 0
        temp = (colNum - 1) Mod 26
        letter = Chr(65 + temp) & letter
        colNum = (colNum - temp) \ 26
    Loop
    GetColumnLetter = letter
End Function

' ============================================
' FUNCIÓN: AgregarCatalogos
' ============================================
Private Sub AgregarCatalogos(wbk As Workbook)
    Dim ws As Worksheet
    Dim fila As Long
    Dim arrZonas() As String
    Dim arrProductos() As String
    Dim arrSupervisores() As String
    Dim arrUMB() As String
    Dim i As Long
    
    On Error GoTo ErrorHandler
    Set ws = wbk.Sheets("Catalogo")
    ws.Cells.Clear
    
    ' SECÓN 1: ZONAS
    ws.Range("A1:C1").Value = Array("Zona", "Descripcion", "Estado")
    ws.Range("A1:C1").Font.Bold = True
    ws.Range("A1:C1").Interior.Color = RGB(0, 176, 80)
    ws.Range("A1:C1").Font.Color = RGB(255, 255, 255)
    
    arrZonas = Split("PL1810,PL1814,PL1825,PL1801,PL1824,PL1705,PL1837,PL1808,PL1818,PL1703", ",")
    For i = LBound(arrZonas) To UBound(arrZonas)
        fila = i + 2
        ws.Cells(fila, 1).Value = arrZonas(i)
        ws.Cells(fila, 2).Value = "Zona - " & arrZonas(i)
        ws.Cells(fila, 3).Value = "Activo"
    Next i
    
    ' SECÓN 2: PRODUCTOS
    ws.Range("E1:G1").Value = Array("Codigo", "Producto", "Estado")
    ws.Range("E1:G1").Font.Bold = True
    ws.Range("E1:G1").Interior.Color = RGB(0, 176, 80)
    ws.Range("E1:G1").Font.Color = RGB(255, 255, 255)
    
    arrProductos = Split("Agua 6 Lt,Salsa de Tomate 150 gr,Salsa BBQ dulce Bary 170 gr," & _
                         "Heineken 330 x24,Vinagreta 110 gr,Cerveza Tecate Bot 750," & _
                         "Natu Malta pet 200,Pepsi 2.8 x8 P.E,Atún en Aceite 140 Gr,Mr Tea tetra x 24", ",")
    
    For i = LBound(arrProductos) To UBound(arrProductos)
        fila = i + 2
        ws.Cells(fila, 5).Value = 7000 + i
        ws.Cells(fila, 6).Value = arrProductos(i)
        ws.Cells(fila, 7).Value = "Activo"
    Next i
    
    ' SECÓN 3: SUPERVISORES
    ws.Range("I1:L1").Value = Array("Nombre", "Correo", "Telefono", "Estado")
    ws.Range("I1:L1").Font.Bold = True
    ws.Range("I1:L1").Interior.Color = RGB(0, 176, 80)
    ws.Range("I1:L1").Font.Color = RGB(255, 255, 255)
    
    arrSupervisores = Split("Jaime Gil,Erika Santos,Dario Otalora,David Rey,Jerry Ayala", ",")
    For i = LBound(arrSupervisores) To UBound(arrSupervisores)
        fila = i + 2
        ws.Cells(fila, 9).Value = arrSupervisores(i)
        ws.Cells(fila, 10).Value = LCase(Replace(arrSupervisores(i), " ", ".")) & "@empresa.com"
        ws.Cells(fila, 11).Value = "+57 300 123 45" & i
        ws.Cells(fila, 12).Value = "Activo"
    Next i
    
    ' SECÓN 4: UMB
    ws.Range("N1:P1").Value = Array("Codigo", "UMB", "Estado")
    ws.Range("N1:P1").Font.Bold = True
    ws.Range("N1:P1").Interior.Color = RGB(0, 176, 80)
    ws.Range("N1:P1").Font.Color = RGB(255, 255, 255)
    
    arrUMB = Split("Caja,Sixpack,Bandeja,Unidad,Ristra", ",")
    For i = LBound(arrUMB) To UBound(arrUMB)
        fila = i + 2
        ws.Cells(fila, 14).Value = "UMB_" & (i + 1)
        ws.Cells(fila, 15).Value = arrUMB(i)
        ws.Cells(fila, 16).Value = "Activo"
    Next i
    
    ' Auto-ajustar columnas
    ws.Columns("A:P").AutoFit
    Exit Sub
ErrorHandler:
    MsgBox "Error en AgregarCatalogos: " & Err.Description
End Sub

' ============================================
' FUNCIÓN: CrearHojaInicio
' ============================================
Private Sub CrearHojaInicio(wbk As Workbook)
    Dim ws As Worksheet
    On Error GoTo ErrorHandler
    Set ws = wbk.Sheets("Inicio")
    ws.Cells.Clear
    
    ' Título
    ws.Range("A1:D1").Merge
    ws.Range("A1").Value = "SISTEMA DE CONTROL DE NOVEDADES - SCN"
    ws.Range("A1").Font.Size = 18
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Color = RGB(0, 102, 204)
    ws.Range("A1").HorizontalAlignment = xlCenter
    
    ' Subheading
    ws.Range("A2:D2").Merge
    ws.Range("A2").Value = "Versión 1.0-beta | Julio 2026"
    ws.Range("A2").Font.Size = 12
    ws.Range("A2").HorizontalAlignment = xlCenter
    
    ' Menú
    ws.Range("A4").Value = "MENÚ PRINCIPAL:"
    ws.Range("A4").Font.Bold = True
    ws.Range("A4").Font.Size = 14
    
    ws.Range("A6").Value = "1. Registrar Novedad"
    ws.Range("B6").Value = "(Ir a hoja Registro)"
    
    ws.Range("A7").Value = "2. Consultar Registros"
    ws.Range("B7").Value = "(Ir a hoja Consulta)"
    
    ws.Range("A8").Value = "3. Administración"
    ws.Range("B8").Value = "(Ir a hoja Catalogo)"
    
    ws.Range("A9").Value = "4. Manual de Usuario"
    ws.Range("B9").Value = "(Ir a hoja Ayuda)"
    
    ws.Range("A10").Value = "5. Configuración"
    ws.Range("B10").Value = "(Ir a hoja Configuracion)"
    
    ' Información
    ws.Range("A12").Value = "INFORMACIÓN DEL SISTEMA:"
    ws.Range("A12").Font.Bold = True
    
    ws.Range("A13").Value = "Última Actualización:"
    ws.Range("B13").Value = Now()
    ws.Range("B13").NumberFormat = "dd/mm/yyyy hh:mm"
    
    ws.Range("A14").Value = "Usuario:"
    ws.Range("B14").Value = Application.UserName
    
    ws.Columns("A:B").AutoFit
    Exit Sub
ErrorHandler:
    MsgBox "Error en CrearHojaInicio: " & Err.Description
End Sub

' ============================================
' FUNCIÓN: CrearHojaRegistro
' ============================================
Private Sub CrearHojaRegistro(wbk As Workbook)
    Dim ws As Worksheet
    Dim fila As Long
    On Error GoTo ErrorHandler
    Set ws = wbk.Sheets("Registro")
    ws.Cells.Clear
    
    ws.Range("A1:D1").Merge
    ws.Range("A1").Value = "FORMULARIO DE REGISTRO DE NOVEDADES"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").HorizontalAlignment = xlCenter
    
    fila = 3
    ws.Cells(fila, 1).Value = "Tipo de Hallazgo:"
    ws.Cells(fila, 1).Font.Bold = True
    ws.Cells(fila, 2).Value = "[Seleccionar]"
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Fecha del Hallazgo:"
    ws.Cells(fila, 1).Font.Bold = True
    ws.Cells(fila, 2).Value = "[DD/MM/YYYY]"
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Zona:"
    ws.Cells(fila, 1).Font.Bold = True
    ws.Cells(fila, 2).Value = "[Seleccionar]"
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Supervisor:"
    ws.Cells(fila, 1).Font.Bold = True
    ws.Cells(fila, 2).Value = "[Seleccionar]"
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Producto:"
    ws.Cells(fila, 1).Font.Bold = True
    ws.Cells(fila, 2).Value = "[Seleccionar]"
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "UMB:"
    ws.Cells(fila, 1).Font.Bold = True
    ws.Cells(fila, 2).Value = "[Seleccionar]"
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Cantidad:"
    ws.Cells(fila, 1).Font.Bold = True
    ws.Cells(fila, 2).Value = "[Número]"
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Unidades:"
    ws.Cells(fila, 1).Font.Bold = True
    ws.Cells(fila, 2).Value = "[Número]"
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Valor:"
    ws.Cells(fila, 1).Font.Bold = True
    ws.Cells(fila, 2).Value = "[Moneda]"
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Evidencia 1 (obligatoria):"
    ws.Cells(fila, 1).Font.Bold = True
    ws.Cells(fila, 2).Value = "[Ruta archivo]"
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Observaciones:"
    ws.Cells(fila, 1).Font.Bold = True
    ws.Range(ws.Cells(fila, 2), ws.Cells(fila + 2, 2)).Merge
    fila = fila + 4
    
    ws.Cells(fila, 1).Value = "[GUARDAR]"
    ws.Cells(fila, 1).Interior.Color = RGB(0, 176, 80)
    ws.Cells(fila, 1).Font.Color = RGB(255, 255, 255)
    
    ws.Cells(fila, 2).Value = "[LIMPIAR]"
    ws.Cells(fila, 2).Interior.Color = RGB(255, 192, 0)
    
    ws.Cells(fila, 3).Value = "[CANCELAR]"
    ws.Cells(fila, 3).Interior.Color = RGB(255, 0, 0)
    ws.Cells(fila, 3).Font.Color = RGB(255, 255, 255)
    
    ws.Columns("A:C").AutoFit
    Exit Sub
ErrorHandler:
    MsgBox "Error en CrearHojaRegistro: " & Err.Description
End Sub

' ============================================
' FUNCIÓN: CrearHojaConsulta
' ============================================
Private Sub CrearHojaConsulta(wbk As Workbook)
    Dim ws As Worksheet
    On Error GoTo ErrorHandler
    Set ws = wbk.Sheets("Consulta")
    ws.Cells.Clear
    
    ws.Range("A1:E1").Merge
    ws.Range("A1").Value = "BÚSQUEDA DE REGISTROS"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").HorizontalAlignment = xlCenter
    
    ws.Range("A3").Value = "FILTROS DE BÚSQUEDA:"
    ws.Range("A3").Font.Bold = True
    
    ws.Range("A4").Value = "ID:"
    ws.Range("B4").Value = "[Ingresar ID]"
    
    ws.Range("A5").Value = "Zona:"
    ws.Range("B5").Value = "[Seleccionar]"
    
    ws.Range("A6").Value = "Tipo:"
    ws.Range("B6").Value = "[Seleccionar]"
    
    ws.Range("A7").Value = "Fecha Desde:"
    ws.Range("B7").Value = "[DD/MM/YYYY]"
    
    ws.Range("A8").Value = "Fecha Hasta:"
    ws.Range("B8").Value = "[DD/MM/YYYY]"
    
    ws.Range("A9").Value = "[BUSCAR]"
    ws.Range("A9").Interior.Color = RGB(0, 176, 80)
    ws.Range("A9").Font.Color = RGB(255, 255, 255)
    
    ws.Range("B9").Value = "[LIMPIAR]"
    ws.Range("B9").Interior.Color = RGB(255, 192, 0)
    
    ws.Range("C9").Value = "[EXPORTAR]"
    ws.Range("C9").Interior.Color = RGB(0, 102, 204)
    ws.Range("C9").Font.Color = RGB(255, 255, 255)
    
    ws.Range("A11:H11").Value = Array("ID", "Tipo", "Fecha", "Zona", "Producto", "Cantidad", "Valor", "Usuario")
    ws.Range("A11:H11").Font.Bold = True
    ws.Range("A11:H11").Interior.Color = RGB(200, 200, 200)
    
    ws.Columns("A:H").AutoFit
    Exit Sub
ErrorHandler:
    MsgBox "Error en CrearHojaConsulta: " & Err.Description
End Sub

' ============================================
' FUNCIÓN: CrearHojaConfiguracion
' ============================================
Private Sub CrearHojaConfiguracion(wbk As Workbook)
    Dim ws As Worksheet
    Dim fila As Long
    On Error GoTo ErrorHandler
    Set ws = wbk.Sheets("Configuracion")
    ws.Cells.Clear
    
    ws.Range("A1:B1").Merge
    ws.Range("A1").Value = "CONFIGURACIONES DEL SISTEMA"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 12
    
    ws.Range("A3").Value = "Parámetro"
    ws.Range("B3").Value = "Valor"
    ws.Range("A3:B3").Font.Bold = True
    ws.Range("A3:B3").Interior.Color = RGB(200, 200, 200)
    
    fila = 4
    ws.Cells(fila, 1).Value = "Versión del Sistema"
    ws.Cells(fila, 2).Value = "1.0.1"
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Fecha de Creación"
    ws.Cells(fila, 2).Value = Now()
    ws.Cells(fila, 2).NumberFormat = "dd/mm/yyyy"
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Máximo Evidencias"
    ws.Cells(fila, 2).Value = 3
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Mínimo Evidencias"
    ws.Cells(fila, 2).Value = 1
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Valor Máximo Permitido"
    ws.Cells(fila, 2).Value = 999999999.99
    fila = fila + 1
    
    ws.Cells(fila, 1).Value = "Valor Mínimo Permitido"
    ws.Cells(fila, 2).Value = 0
    
    ws.Columns("A:B").AutoFit
    Exit Sub
ErrorHandler:
    MsgBox "Error en CrearHojaConfiguracion: " & Err.Description
End Sub

' ============================================
' FUNCIÓN: CrearHojaAyuda
' ============================================
Private Sub CrearHojaAyuda(wbk As Workbook)
    Dim ws As Worksheet
    Dim fila As Long
    On Error GoTo ErrorHandler
    Set ws = wbk.Sheets("Ayuda")
    ws.Cells.Clear
    
    ws.Range("A1:D1").Merge
    ws.Range("A1").Value = "MANUAL DE USUARIO - SCN"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    
    fila = 3
    ws.Cells(fila, 1).Value = "1. ¿Qué es el SCN?"
    ws.Cells(fila, 1).Font.Bold = True
    fila = fila + 1
    ws.Cells(fila, 1).Value = "El Sistema de Control de Novedades permite registrar y gestionar novedades operativas."
    fila = fila + 2
    
    ws.Cells(fila, 1).Value = "2. Tipos de Novedades"
    ws.Cells(fila, 1).Font.Bold = True
    fila = fila + 1
    ws.Cells(fila, 1).Value = "- Sobrante: Productos encontrados por encima del inventario"
    fila = fila + 1
    ws.Cells(fila, 1).Value = "- Faltante: Productos por debajo del inventario"
    fila = fila + 1
    ws.Cells(fila, 1).Value = "- Trocado: Producto diferente al esperado"
    fila = fila + 2
    
    ws.Cells(fila, 1).Value = "Contacto: soporte@empresa.com"
    ws.Cells(fila, 1).Font.Italic = True
    
    ws.Columns("A:D").AutoFit
    Exit Sub
ErrorHandler:
    MsgBox "Error en CrearHojaAyuda: " & Err.Description
End Sub

' ============================================
' FUNCIÓN: ProtegerHojas
' ============================================
Private Sub ProtegerHojas(wbk As Workbook)
    On Error Resume Next
    wbk.Sheets("BaseDatos").Protect
    wbk.Sheets("Configuracion").Protect
    wbk.Sheets("Auditoria").Protect
    On Error GoTo 0
End Sub
