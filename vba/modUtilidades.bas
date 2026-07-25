' ============================================
' MÓDULO: modUtilidades
' DESCRIPCIÓN: Funciones auxiliares del sistema
' VERSIÓN: 1.0-beta
' CREADO: Julio 2026
' ============================================

Option Explicit

' ============================================
' Función: ObtenerFechaActual
' Descripción: Retorna la fecha actual del sistema
' ============================================
Function ObtenerFechaActual() As Date
    ObtenerFechaActual = Date
End Function

' ============================================
' Función: ObtenerHoraActual
' Descripción: Retorna la hora actual del sistema
' ============================================
Function ObtenerHoraActual() As String
    ObtenerHoraActual = Format(Time, "hh:mm:ss")
End Function

' ============================================
' Función: ObtenerUsuarioActual
' Descripción: Retorna el usuario actual del sistema
' ============================================
Function ObtenerUsuarioActual() As String
    ObtenerUsuarioActual = Application.UserName
End Function

' ============================================
' Función: FormatearValor
' Descripción: Formatea un valor numérico como moneda
' ============================================
Function FormatearValor(valor As Double) As String
    FormatearValor = Format(valor, "$#,##0.00")
End Function
