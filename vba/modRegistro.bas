' ============================================
' MÓDULO: modRegistro
' DESCRIPCIÓN: Módulo de registro de novedades
' VERSIÓN: 1.0-beta
' CREADO: Julio 2026
' ============================================

Option Explicit

Public tipoHallazgoActual As String
Public registroEnEdicion As Boolean

' ============================================
' Función: MostrarFormularioRegistro
' Descripción: Muestra el formulario de registro
' ============================================
Sub MostrarFormularioRegistro()
    ' Esta función abrirá un UserForm o una hoja
    ' para registrar nuevas novedades
    ' Permitirá seleccionar:
    ' - Tipo de hallazgo (Sobrante, Faltante, Trocado)
    ' - Zona
    ' - Producto
    ' - Cantidad
    ' - Evidencias
    ' - Observaciones
End Sub

' ============================================
' Función: RegistrarSobrante
' Descripción: Registra una novedad tipo SOBRANTE
' ============================================
Sub RegistrarSobrante(zona As String, producto As String, _
                      umb As String, cantidad As Long, _
                      unidades As Long, valor As Double, _
                      evidencia1 As String, observaciones As String)
    '
    ' SOBRANTE: Producto encontrado por encima del inventario
    ' Campos necesarios:
    '  - Zona
    '  - ProductoEncontrado
    '  - UMBEncontrada
    '  - CantidadEncontrada
    '  - UnidadesEncontradas
    '  - Valor
    '  - Evidencias (mínimo 1)
    '  - Observaciones
    '
End Sub

' ============================================
' Función: RegistrarFaltante
' Descripción: Registra una novedad tipo FALTANTE
' ============================================
Sub RegistrarFaltante(zona As String, producto As String, _
                      umb As String, cantidad As Long, _
                      unidades As Long, valor As Double, _
                      evidencia1 As String, observaciones As String)
    '
    ' FALTANTE: Producto con cantidad por debajo de lo registrado
    ' Campos necesarios:
    '  - Zona
    '  - ProductoEsperado
    '  - UMBEsperada
    '  - CantidadEsperada
    '  - UnidadesEsperadas
    '  - Valor
    '  - Evidencias (mínimo 1)
    '  - Observaciones
    '
End Sub

' ============================================
' Función: RegistrarTrocado
' Descripción: Registra una novedad tipo TROCADO
' ============================================
Sub RegistrarTrocado(zona As String, _
                     productoEsperado As String, umbEsperada As String, cantidadEsperada As Long, unidadesEsperadas As Long, _
                     productoEncontrado As String, umbEncontrada As String, cantidadEncontrada As Long, unidadesEncontradas As Long, _
                     valor As Double, evidencia1 As String, observaciones As String)
    '
    ' TROCADO: Producto encontrado diferente al esperado
    ' Requiere AMBOS productos:
    '  - ProductoEsperado + UMBEsperada + CantidadEsperada + UnidadesEsperadas
    '  - ProductoEncontrado + UMBEncontrada + CantidadEncontrada + UnidadesEncontradas
    '  - Valor (valor total del hallazgo)
    '  - Evidencias (mínimo 1)
    '  - Observaciones
    '
End Sub

' ============================================
' Función: GuardarRegistro
' Descripción: Valida y guarda el registro en la BD
' ============================================
Function GuardarRegistro() As Boolean
    ' Validar campos obligatorios
    ' Validar productos en catálogo
    ' Validar zonas en catálogo
    ' Validar evidencias
    ' Generar ID
    ' Insertar en tblSCN
    ' Retornar True si se guardó correctamente
    
    GuardarRegistro = True
End Function

' ============================================
' Función: LimpiarFormulario
' Descripción: Limpia los campos del formulario
' ============================================
Sub LimpiarFormulario()
    ' Limpiar todos los campos del registro
End Sub

' ============================================
' Función: CancelarRegistro
' Descripción: Cancela el registro en proceso
' ============================================
Sub CancelarRegistro()
    If MsgBox("¿Descartar cambios?", vbYesNo + vbQuestion) = vbYes Then
        LimpiarFormulario
        ' Volver a pantalla anterior
    End If
End Sub
