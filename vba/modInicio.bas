' ============================================
' MÓDULO: modInicio
' DESCRIPCIÓN: Pantalla principal del SCN
' VERSIÓN: 1.0-beta
' CREADO: Julio 2026
' ============================================

Option Explicit

Public Const APLICACION As String = "SCN - Sistema de Control de Novedades"
Public Const VERSIÓN As String = "1.0-beta"

' ============================================
' Rutina principal
' ============================================
Sub MostrarPantallaInicio()
    ' Esta función mostrará la pantalla de inicio
    ' Incluirá opciones para:
    ' - Registro de novedades
    ' - Consulta de registros
    ' - Administración
    ' - Manual de usuario
    ' - Salida
    
    MsgBox "Sistema de Control de Novedades" & vbCrLf & _
            "Versión: " & VERSIÓN & vbCrLf & _
            vbCrLf & _
            "En desarrollo...", vbInformation, APLICACION
End Sub

' ============================================
' Función: IrARegistro
' Descripción: Navega al módulo de registro
' ============================================
Sub IrARegistro()
    ' Navegará al formulario de registro
End Sub

' ============================================
' Función: IrAConsulta
' Descripción: Navega al módulo de consulta
' ============================================
Sub IrAConsulta()
    ' Navegará al formulario de consulta
End Sub

' ============================================
' Función: IrAAdministración
' Descripción: Navega al módulo de administración
' ============================================
Sub IrAAdministracion()
    ' Navegará al panel de administración
End Sub

' ============================================
' Función: MostrarManual
' Descripción: Abre la guía del usuario
' ============================================
Sub MostrarManual()
    ' Mostrará el manual de usuario
End Sub

' ============================================
' Función: Salir
' Descripción: Cierra la aplicación
' ============================================
Sub Salir()
    If MsgBox("¿Deseas cerrar el Sistema de Control de Novedades?", vbYesNo + vbQuestion, APLICACION) = vbYes Then
        Application.Quit
    End If
End Sub
