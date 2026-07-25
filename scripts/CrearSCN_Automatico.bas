' ============================================
' SCRIPT DE AUTOMATIZACIÓN: CrearSCN_Auto (v2.0 SIMPLIFICADO)
' DESCRIPCIÓN: Crea automáticamente la estructura completa del SCN
' VERSIÓN: 2.0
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
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    
    MsgBox "Iniciando creación del Sistema de Control de Novedades..." & vbCrLf & vbCrLf & _
            "Este proceso tomará 2-5 minutos. Por favor, NO cierres Excel.", vbInformation, "SCN - Creación Automática"
    
    ' PASO 1: Limpiar hojas existentes
    LimpiarHojasExistentes
    MsgBox "[1/8] Hojas limpias", vbInformation, "Progreso"
    
    ' PASO 2: Crear hojas
    CrearHojas
    MsgBox "[2/8] Hojas creadas", vbInformation, "Progreso"
    
    ' PASO 3: Crear tabla tblSCN
    CrearTablaSCN
    MsgBox "[3/8] Tabla tblSCN creada", vbInformation, "Progreso"
    
    ' PASO 4: Agregar catálogos
    AgregarCatalogos
    MsgBox "[4/8] Catálogos agregados", vbInformation, "Progreso"
    
    ' PASO 5: Crear hojas de contenido
    CrearHojaInicio
    MsgBox "[5/8] Hoja Inicio configurada", vbInformation, "Progreso"
    
    CrearHojaRegistro
    MsgBox "[6/8] Hoja Registro configurada", vbInformation, "Progreso"
    
    CrearHojaConsulta
    MsgBox "[7/8] Hoja Consulta configurada", vbInformation, "Progreso"
    
    ' PASO 6: Crear hojas de configuración
    CrearHojaConfiguracion
    CrearHojaAyuda
    MsgBox "[8/8] Hojas de soporte creadas", vbInformation, "Progreso"
    
    ' PASO 7: Proteger hojas
    ProtegerHojas
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic
    
    MsgBox "¡¡COMPLETADO!!" & vbCrLf & vbCrLf & _
            "El Sistema de Control de Novedades ha sido creado exitosamente." & vbCrLf & vbCrLf & _
            "PRÓXIMOS PASOS:" & vbCrLf & _
            "1. Guarda el archivo como: SCN_v1.0.xlsm" & vbCrLf & _
            "2. Prueba la hoja 'Inicio'" & vbCrLf & _
            "3. Completa los módulos VBA" & vbCrLf & vbCrLf & _
            "Versión: 2.0" & vbCrLf & _
            "Fecha: 25/07/2026", vbInformation, "SCN - Creación Finalizada"
    
    Exit Sub
ErrorHandler:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "Error: " & Err.Description & vbCrLf & "Línea: " & Erl, vbCritical, "Error"
End Sub

' ============================================
' FUNCIÓN: LimpiarHojasExistentes
' ============================================
Private Sub LimpiarHojasExistentes()
    Dim ws As Worksheet
    Dim i As Long
    
    On Error Resume Next
    For i = ThisWorkbook.Sheets.Count Down To 1
        If ThisWorkbook.Sheets(i).Name <> "Sheet1" Then
            Application.DisplayAlerts = False
            ThisWorkbook.Sheets(i).Delete
            Application.DisplayAlerts = True
        End If
    Next i
    
    ' Limpiar Sheet1
    ThisWorkbook.Sheets(1).Name = "Inicio"
    ThisWorkbook.Sheets(1).Cells.Clear
    On Error GoTo 0
End Sub

' ============================================
' FUNCIÓN: CrearHojas
' ============================================
Private Sub CrearHojas()
    Dim nombreHojas As String
    Dim hojas As Variant
    Dim i As Long
    
    nombreHojas = "Registro,Consulta,BaseDatos,Catalogo,Configuracion,Ayuda,Auditoria"
    hojas = Split(nombreHojas, ",")
    
    For i = LBound(hojas) To UBound(hojas)
        On Error Resume Next
        ThisWorkbook.Sheets.Add
        ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count).Name = hojas(i)
        On Error GoTo 0
    Next i
End Sub

' ============================================
' FUNCIÓN: CrearTablaSCN
' ============================================
Private Sub CrearTablaSCN()
    Dim ws As Worksheet
    Dim i As Long
    
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("BaseDatos")
    ws.Cells.Clear
    
    ' Agregar encabezados manualmente (evita problemas con arrays)
    ws.Cells(1, 1).Value = "ID"
    ws.Cells(1, 2).Value = "TipoHallazgo"
    ws.Cells(1, 3).Value = "FechaHallazgo"
    ws.Cells(1, 4).Value = "FechaRegistro"
    ws.Cells(1, 5).Value = "Zona"
    ws.Cells(1, 6).Value = "NumeroInterno"
    ws.Cells(1, 7).Value = "Supervisor"
    ws.Cells(1, 8).Value = "ProductoRegistrado"
    ws.Cells(1, 9).Value = "ProductoEsperado"
    ws.Cells(1, 10).Value = "ProductoEncontrado"
    ws.Cells(1, 11).Value = "UMBRegistrada"
    ws.Cells(1, 12).Value = "UMBEsperada"
    ws.Cells(1, 13).Value = "UMBEncontrada"
    ws.Cells(1, 14).Value = "CantidadRegistrada"
    ws.Cells(1, 15).Value = "CantidadEsperada"
    ws.Cells(1, 16).Value = "CantidadEncontrada"
    ws.Cells(1, 17).Value = "UnidadesRegistradas"
    ws.Cells(1, 18).Value = "UnidadesEsperadas"
    ws.Cells(1, 19).Value = "UnidadesEncontradas"
    ws.Cells(1, 20).Value = "Valor"
    ws.Cells(1, 21).Value = "Evidencia1"
    ws.Cells(1, 22).Value = "Evidencia2"
    ws.Cells(1, 23).Value = "Evidencia3"
    ws.Cells(1, 24).Value = "Observaciones"
    ws.Cells(1, 25).Value = "EstadoRegistro"
    ws.Cells(1, 26).Value = "UsuarioRegistro"
    ws.Cells(1, 27).Value = "FechaCreacion"
    ws.Cells(1, 28).Value = "FechaModificacion"
    
    ' Formatear encabezados
    With ws.Range("A1:AB1")
        .Font.Bold = True
        .Interior.Color = RGB(0, 102, 204)
        .Font.Color = RGB(255, 255, 255)
    End With
    
    ' Crear tabla
    On Error Resume Next
    Dim tbl As ListObject
    Set tbl = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:AB1"), , xlYes)
    If Not tbl Is Nothing Then
        tbl.Name = "tblSCN"
    End If
    On Error GoTo 0
    
    ws.Columns("A:AB").AutoFit
End Sub

' ============================================
' FUNCIÓN: AgregarCatalogos
' ============================================
Private Sub AgregarCatalogos()
    Dim ws As Worksheet
    
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Catalogo")
    ws.Cells.Clear
    
    ' ===== SECCIÓN ZONAS =====
    ws.Range("A1").Value = "Zona"
    ws.Range("B1").Value = "Descripcion"
    ws.Range("C1").Value = "Estado"
    ws.Range("A1:C1").Font.Bold = True
    ws.Range("A1:C1").Interior.Color = RGB(0, 176, 80)
    ws.Range("A1:C1").Font.Color = RGB(255, 255, 255)
    
    ws.Range("A2").Value = "PL1810"
    ws.Range("B2").Value = "Zona PL1810"
    ws.Range("C2").Value = "Activo"
    
    ws.Range("A3").Value = "PL1814"
    ws.Range("B3").Value = "Zona PL1814"
    ws.Range("C3").Value = "Activo"
    
    ws.Range("A4").Value = "PL1825"
    ws.Range("B4").Value = "Zona PL1825"
    ws.Range("C4").Value = "Activo"
    
    ws.Range("A5").Value = "PL1801"
    ws.Range("B5").Value = "Zona PL1801"
    ws.Range("C5").Value = "Activo"
    
    ws.Range("A6").Value = "PL1824"
    ws.Range("B6").Value = "Zona PL1824"
    ws.Range("C6").Value = "Activo"
    
    ws.Range("A7").Value = "PL1705"
    ws.Range("B7").Value = "Zona PL1705"
    ws.Range("C7").Value = "Activo"
    
    ws.Range("A8").Value = "PL1837"
    ws.Range("B8").Value = "Zona PL1837"
    ws.Range("C8").Value = "Activo"
    
    ws.Range("A9").Value = "PL1808"
    ws.Range("B9").Value = "Zona PL1808"
    ws.Range("C9").Value = "Activo"
    
    ws.Range("A10").Value = "PL1818"
    ws.Range("B10").Value = "Zona PL1818"
    ws.Range("C10").Value = "Activo"
    
    ws.Range("A11").Value = "PL1703"
    ws.Range("B11").Value = "Zona PL1703"
    ws.Range("C11").Value = "Activo"
    
    ' ===== SECCIÓN PRODUCTOS =====
    ws.Range("E1").Value = "Codigo"
    ws.Range("F1").Value = "Producto"
    ws.Range("G1").Value = "Estado"
    ws.Range("E1:G1").Font.Bold = True
    ws.Range("E1:G1").Interior.Color = RGB(0, 176, 80)
    ws.Range("E1:G1").Font.Color = RGB(255, 255, 255)
    
    ws.Range("E2").Value = "7001"
    ws.Range("F2").Value = "Agua 6 Lt"
    ws.Range("G2").Value = "Activo"
    
    ws.Range("E3").Value = "7002"
    ws.Range("F3").Value = "Salsa de Tomate 150 gr"
    ws.Range("G3").Value = "Activo"
    
    ws.Range("E4").Value = "7003"
    ws.Range("F4").Value = "Salsa BBQ dulce Bary 170 gr"
    ws.Range("G4").Value = "Activo"
    
    ws.Range("E5").Value = "7004"
    ws.Range("F5").Value = "Heineken 330 x24"
    ws.Range("G5").Value = "Activo"
    
    ws.Range("E6").Value = "7005"
    ws.Range("F6").Value = "Vinagreta 110 gr"
    ws.Range("G6").Value = "Activo"
    
    ws.Range("E7").Value = "7006"
    ws.Range("F7").Value = "Cerveza Tecate Bot 750"
    ws.Range("G7").Value = "Activo"
    
    ws.Range("E8").Value = "7007"
    ws.Range("F8").Value = "Natu Malta pet 200"
    ws.Range("G8").Value = "Activo"
    
    ws.Range("E9").Value = "7008"
    ws.Range("F9").Value = "Pepsi 2.8 x8 P.E"
    ws.Range("G9").Value = "Activo"
    
    ws.Range("E10").Value = "7009"
    ws.Range("F10").Value = "Atún en Aceite 140 Gr"
    ws.Range("G10").Value = "Activo"
    
    ws.Range("E11").Value = "7010"
    ws.Range("F11").Value = "Mr Tea tetra x 24"
    ws.Range("G11").Value = "Activo"
    
    ' ===== SECCIÓN SUPERVISORES =====
    ws.Range("I1").Value = "Nombre"
    ws.Range("J1").Value = "Correo"
    ws.Range("K1").Value = "Telefono"
    ws.Range("L1").Value = "Estado"
    ws.Range("I1:L1").Font.Bold = True
    ws.Range("I1:L1").Interior.Color = RGB(0, 176, 80)
    ws.Range("I1:L1").Font.Color = RGB(255, 255, 255)
    
    ws.Range("I2").Value = "Jaime Gil"
    ws.Range("J2").Value = "jaime.gil@empresa.com"
    ws.Range("K2").Value = "+57 300 123 450"
    ws.Range("L2").Value = "Activo"
    
    ws.Range("I3").Value = "Erika Santos"
    ws.Range("J3").Value = "erika.santos@empresa.com"
    ws.Range("K3").Value = "+57 300 123 451"
    ws.Range("L3").Value = "Activo"
    
    ws.Range("I4").Value = "Dario Otalora"
    ws.Range("J4").Value = "dario.otalora@empresa.com"
    ws.Range("K4").Value = "+57 300 123 452"
    ws.Range("L4").Value = "Activo"
    
    ws.Range("I5").Value = "David Rey"
    ws.Range("J5").Value = "david.rey@empresa.com"
    ws.Range("K5").Value = "+57 300 123 453"
    ws.Range("L5").Value = "Activo"
    
    ws.Range("I6").Value = "Jerry Ayala"
    ws.Range("J6").Value = "jerry.ayala@empresa.com"
    ws.Range("K6").Value = "+57 300 123 454"
    ws.Range("L6").Value = "Activo"
    
    ' ===== SECCIÓN UMB =====
    ws.Range("N1").Value = "Codigo"
    ws.Range("O1").Value = "UMB"
    ws.Range("P1").Value = "Estado"
    ws.Range("N1:P1").Font.Bold = True
    ws.Range("N1:P1").Interior.Color = RGB(0, 176, 80)
    ws.Range("N1:P1").Font.Color = RGB(255, 255, 255)
    
    ws.Range("N2").Value = "UMB_1"
    ws.Range("O2").Value = "Caja"
    ws.Range("P2").Value = "Activo"
    
    ws.Range("N3").Value = "UMB_2"
    ws.Range("O3").Value = "Sixpack"
    ws.Range("P3").Value = "Activo"
    
    ws.Range("N4").Value = "UMB_3"
    ws.Range("O4").Value = "Bandeja"
    ws.Range("P4").Value = "Activo"
    
    ws.Range("N5").Value = "UMB_4"
    ws.Range("O5").Value = "Unidad"
    ws.Range("P5").Value = "Activo"
    
    ws.Range("N6").Value = "UMB_5"
    ws.Range("O6").Value = "Ristra"
    ws.Range("P6").Value = "Activo"
    
    ' Auto-ajustar
    ws.Columns("A:P").AutoFit
    On Error GoTo 0
End Sub

' ============================================
' FUNCIÓN: CrearHojaInicio
' ============================================
Private Sub CrearHojaInicio()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Inicio")
    ws.Cells.Clear
    
    ws.Range("A1:D1").Merge
    ws.Range("A1").Value = "SISTEMA DE CONTROL DE NOVEDADES - SCN"
    ws.Range("A1").Font.Size = 18
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Color = RGB(0, 102, 204)
    ws.Range("A1").HorizontalAlignment = xlCenter
    
    ws.Range("A2:D2").Merge
    ws.Range("A2").Value = "Versión 1.0-beta | Julio 2026"
    ws.Range("A2").Font.Size = 12
    ws.Range("A2").HorizontalAlignment = xlCenter
    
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
    
    ws.Range("A12").Value = "INFORMACIÓN DEL SISTEMA:"
    ws.Range("A12").Font.Bold = True
    
    ws.Range("A13").Value = "Última Actualización:"
    ws.Range("B13").Value = Now()
    ws.Range("B13").NumberFormat = "dd/mm/yyyy hh:mm"
    
    ws.Range("A14").Value = "Usuario:"
    ws.Range("B14").Value = Application.UserName
    
    ws.Columns("A:B").AutoFit
    On Error GoTo 0
End Sub

' ============================================
' FUNCIÓN: CrearHojaRegistro
' ============================================
Private Sub CrearHojaRegistro()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Registro")
    ws.Cells.Clear
    
    ws.Range("A1:D1").Merge
    ws.Range("A1").Value = "FORMULARIO DE REGISTRO DE NOVEDADES"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").HorizontalAlignment = xlCenter
    
    ws.Range("A3").Value = "Tipo de Hallazgo:"
    ws.Range("A3").Font.Bold = True
    ws.Range("B3").Value = "[Seleccionar]"
    
    ws.Range("A4").Value = "Fecha del Hallazgo:"
    ws.Range("A4").Font.Bold = True
    ws.Range("B4").Value = "[DD/MM/YYYY]"
    
    ws.Range("A5").Value = "Zona:"
    ws.Range("A5").Font.Bold = True
    ws.Range("B5").Value = "[Seleccionar]"
    
    ws.Range("A6").Value = "Supervisor:"
    ws.Range("A6").Font.Bold = True
    ws.Range("B6").Value = "[Seleccionar]"
    
    ws.Range("A7").Value = "Producto:"
    ws.Range("A7").Font.Bold = True
    ws.Range("B7").Value = "[Seleccionar]"
    
    ws.Range("A8").Value = "UMB:"
    ws.Range("A8").Font.Bold = True
    ws.Range("B8").Value = "[Seleccionar]"
    
    ws.Range("A9").Value = "Cantidad:"
    ws.Range("A9").Font.Bold = True
    ws.Range("B9").Value = "[Número]"
    
    ws.Range("A10").Value = "Unidades:"
    ws.Range("A10").Font.Bold = True
    ws.Range("B10").Value = "[Número]"
    
    ws.Range("A11").Value = "Valor:"
    ws.Range("A11").Font.Bold = True
    ws.Range("B11").Value = "[Moneda]"
    
    ws.Range("A12").Value = "Evidencia 1 (obligatoria):"
    ws.Range("A12").Font.Bold = True
    ws.Range("B12").Value = "[Ruta archivo]"
    
    ws.Range("A13").Value = "Observaciones:"
    ws.Range("A13").Font.Bold = True
    ws.Range("B13:B15").Merge
    
    ws.Range("A16").Value = "[GUARDAR]"
    ws.Range("A16").Interior.Color = RGB(0, 176, 80)
    ws.Range("A16").Font.Color = RGB(255, 255, 255)
    
    ws.Range("B16").Value = "[LIMPIAR]"
    ws.Range("B16").Interior.Color = RGB(255, 192, 0)
    
    ws.Range("C16").Value = "[CANCELAR]"
    ws.Range("C16").Interior.Color = RGB(255, 0, 0)
    ws.Range("C16").Font.Color = RGB(255, 255, 255)
    
    ws.Columns("A:C").AutoFit
    On Error GoTo 0
End Sub

' ============================================
' FUNCIÓN: CrearHojaConsulta
' ============================================
Private Sub CrearHojaConsulta()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Consulta")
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
    
    ws.Range("A11").Value = "ID"
    ws.Range("B11").Value = "Tipo"
    ws.Range("C11").Value = "Fecha"
    ws.Range("D11").Value = "Zona"
    ws.Range("E11").Value = "Producto"
    ws.Range("F11").Value = "Cantidad"
    ws.Range("G11").Value = "Valor"
    ws.Range("H11").Value = "Usuario"
    ws.Range("A11:H11").Font.Bold = True
    ws.Range("A11:H11").Interior.Color = RGB(200, 200, 200)
    
    ws.Columns("A:H").AutoFit
    On Error GoTo 0
End Sub

' ============================================
' FUNCIÓN: CrearHojaConfiguracion
' ============================================
Private Sub CrearHojaConfiguracion()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Configuracion")
    ws.Cells.Clear
    
    ws.Range("A1:B1").Merge
    ws.Range("A1").Value = "CONFIGURACIONES DEL SISTEMA"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 12
    
    ws.Range("A3").Value = "Parámetro"
    ws.Range("B3").Value = "Valor"
    ws.Range("A3:B3").Font.Bold = True
    ws.Range("A3:B3").Interior.Color = RGB(200, 200, 200)
    
    ws.Range("A4").Value = "Versión del Sistema"
    ws.Range("B4").Value = "1.0-beta"
    
    ws.Range("A5").Value = "Fecha de Creación"
    ws.Range("B5").Value = Now()
    ws.Range("B5").NumberFormat = "dd/mm/yyyy"
    
    ws.Range("A6").Value = "Máximo Evidencias"
    ws.Range("B6").Value = 3
    
    ws.Range("A7").Value = "Mínimo Evidencias"
    ws.Range("B7").Value = 1
    
    ws.Range("A8").Value = "Valor Máximo Permitido"
    ws.Range("B8").Value = 999999999.99
    
    ws.Range("A9").Value = "Valor Mínimo Permitido"
    ws.Range("B9").Value = 0
    
    ws.Columns("A:B").AutoFit
    On Error GoTo 0
End Sub

' ============================================
' FUNCIÓN: CrearHojaAyuda
' ============================================
Private Sub CrearHojaAyuda()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Ayuda")
    ws.Cells.Clear
    
    ws.Range("A1:D1").Merge
    ws.Range("A1").Value = "MANUAL DE USUARIO - SCN"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    
    ws.Range("A3").Value = "1. ¿Qué es el SCN?"
    ws.Range("A3").Font.Bold = True
    
    ws.Range("A4").Value = "El Sistema de Control de Novedades permite registrar y gestionar novedades operativas."
    
    ws.Range("A6").Value = "2. Tipos de Novedades"
    ws.Range("A6").Font.Bold = True
    
    ws.Range("A7").Value = "- Sobrante: Productos encontrados por encima del inventario"
    ws.Range("A8").Value = "- Faltante: Productos por debajo del inventario"
    ws.Range("A9").Value = "- Trocado: Producto diferente al esperado"
    
    ws.Range("A11").Value = "3. ¿Cómo Usar el Sistema?"
    ws.Range("A11").Font.Bold = True
    
    ws.Range("A12").Value = "a) Ve a la hoja 'Registro' para registrar nuevas novedades"
    ws.Range("A13").Value = "b) Ve a la hoja 'Consulta' para buscar registros existentes"
    ws.Range("A14").Value = "c) Ve a la hoja 'Catalogo' para administrar datos"
    
    ws.Range("A16").Value = "Contacto de Soporte:"
    ws.Range("A16").Font.Bold = True
    ws.Range("A17").Value = "Email: soporte@empresa.com"
    
    ws.Columns("A:D").AutoFit
    On Error GoTo 0
End Sub

' ============================================
' FUNCIÓN: ProtegerHojas
' ============================================
Private Sub ProtegerHojas()
    On Error Resume Next
    ThisWorkbook.Sheets("BaseDatos").Protect
    ThisWorkbook.Sheets("Configuracion").Protect
    ThisWorkbook.Sheets("Auditoria").Protect
    On Error GoTo 0
End Sub
