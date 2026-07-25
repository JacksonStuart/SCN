' ============================================
' MÓDULO: modErrores
' DESCRIPCIÓN: Manejo de errores del sistema
' VERSIÓN: 1.0-beta
' CREADO: Julio 2026
' ============================================

Option Explicit

' ============================================
' Función: ManejarError
' Descripción: Maneja los errores de forma centralizada
' ============================================
Sub ManejarError(numeroError As Long, descripcionError As String, procedimiento As String)
    ' Esta función centraliza el manejo de errores
    ' Registra el error en un log
    ' Muestra un mensaje amigable al usuario
    ' NO muestra errores técnicos a operativos
    
    Select Case numeroError
        Case 11  ' Division por cero
            MsgBox "Validación: No se puede dividir por cero.", vbExclamation, "Error de cálculo"
        
        Case 13  ' Tipo de dato incorrecto
            MsgBox "Validación: El dato ingresado no es válido.", vbExclamation, "Dato inválido"
        
        Case 1004  ' Error de aplicación
            MsgBox "El sistema encontró un problema. Intenta de nuevo.", vbExclamation, "Error del sistema"
        
        Case Else
            MsgBox "Ocurrió un error. Por favor contacta al administrador.", vbExclamation, "Error"
    End Select
    
    ' Registrar en log
    RegistrarEnLog numeroError, descripcionError, procedimiento
End Sub

' ============================================
' Función: RegistrarEnLog
' Descripción: Registra errores en un archivo de log
' ============================================
Sub RegistrarEnLog(numeroError As Long, descripcionError As String, procedimiento As String)
    ' Crear o actualizar archivo de log con:
    ' - Fecha y hora del error
    ' - Número de error
    ' - Descripción del error
    ' - Procedimiento donde ocurrió
    ' - Usuario que lo causó
End Sub

' ============================================
' Función: MostrarMensajeExito
' Descripción: Muestra un mensaje de éxito al usuario
' ============================================
Sub MostrarMensajeExito(mensaje As String)
    MsgBox mensaje, vbInformation, "Éxito"
End Sub

' ============================================
' Función: MostrarMensajeAdvertencia
' Descripción: Muestra un mensaje de advertencia
' ============================================
Sub MostrarMensajeAdvertencia(mensaje As String)
    MsgBox mensaje, vbExclamation, "Advertencia"
End Sub

' ============================================
' Función: MostrarMensajeError
' Descripción: Muestra un mensaje de error amigable
' ============================================
Sub MostrarMensajeError(mensaje As String)
    MsgBox mensaje, vbCritical, "Error"
End Sub
