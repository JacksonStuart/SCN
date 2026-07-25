' ============================================
' MÓDULO: modConfiguracion
' DESCRIPCIÓN: Configuraciones internas del sistema
' VERSIÓN: 1.0-beta
' CREADO: Julio 2026
' ============================================

Option Explicit

' ============================================
' Constantes de configuración
' ============================================

' Nombre de la hoja donde se almacenan registros
Public Const HOJA_BASEDATOS As String = "BaseDatos"

' Nombre de la hoja de catálogos
Public Const HOJA_CATALOGO As String = "Catalogo"

' Nombre de la tabla principal
Public Const TABLA_PRINCIPAL As String = "tblSCN"

' Máximo de evidencias por registro
Public Const MAX_EVIDENCIAS As Integer = 3

' Mínimo de evidencias por registro
Public Const MIN_EVIDENCIAS As Integer = 1

' Valor máximo permitido por registro
Public Const VALOR_MAXIMO As Double = 999999999.99

' Valor mínimo permitido por registro
Public Const VALOR_MINIMO As Double = 0

' ============================================
' Función: CargarConfiguracion
' Descripción: Carga las configuraciones del sistema
' ============================================
Sub CargarConfiguracion()
    ' Cargar todas las configuraciones del sistema
    ' desde una hoja de configuración o desde constantes
End Sub

' ============================================
' Función: GuardarConfiguracion
' Descripción: Guarda las configuraciones del sistema
' ============================================
Sub GuardarConfiguracion()
    ' Guardar todas las configuraciones del sistema
End Sub

' ============================================
' Función: ObtenerConfiguracion
' Descripción: Obtiene el valor de una configuración
' ============================================
Function ObtenerConfiguracion(parametro As String) As Variant
    ' Retornar el valor de una configuración específica
End Function

' ============================================
' Función: EstablecerConfiguracion
' Descripción: Establece el valor de una configuración
' ============================================
Sub EstablecerConfiguracion(parametro As String, valor As Variant)
    ' Establecer el valor de una configuración específica
End Sub
