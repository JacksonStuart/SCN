# GUÍA RÁPIDA DE DESARROLLO

## Orden de Implementación (Recomendado)

### FASE 1: INFRAESTRUCTURA (Semana 1)

1. **Crear estructura Excel**
   ```
   Crear archivo SCN_v1.0.xlsm
   ├── Hoja: Inicio (pantalla principal)
   ├── Hoja: BaseDatos (tabla tblSCN - protegida)
   ├── Hoja: Catalogo (catálogos - editable admin)
   ├── Hoja: Configuracion (parámetros - protegida)
   └── Hoja: Ayuda (manual)
   ```

2. **Tabla tblSCN**
   ```vb
   Sub CrearTablaSCN()
       ' Crear tabla estructurada en hoja BaseDatos
       ' Agregar encabezados
       ' Formatear como tabla de Excel
       ' Aplicar validaciones
   End Sub
   ```

3. **Cargar Catálogos**
   ```vb
   Sub CargarCatalogosExcel()
       ' Importar datos CSV a tabla Catalogo
       ' Crear listas validadas para cada catálogo
       ' Aplicar formatos
   End Sub
   ```

---

### FASE 2: MÓDULO INICIO (Semana 1-2)

1. **Pantalla de Inicio**
   ```vb
   ' Crear UserForm o controles en hoja
   ' Botones:
   '  - Registrar (ejecuta modRegistro)
   '  - Consultar (abre hoja Consulta)
   '  - Admin (si es admin)
   '  - Ayuda (abre hoja Ayuda)
   '  - Salir
   ```

2. **Detección de Usuario**
   ```vb
   Function ObtenerUsuarioActual() As String
       ' Detectar usuario Windows
       ' Validar si es administrador
   End Function
   ```

---

### FASE 3: MÓDULO REGISTRO (Semana 2-3)

1. **Formulario de Registro** (Simple versión 1.0)
   ```vb
   ' Crear UserForm o controles en hoja Registro
   ' Campos dinámicos según TipoHallazgo
   '  - Si Sobrante: mostrar solo ProductoEncontrado
   '  - Si Faltante: mostrar solo ProductoEsperado
   '  - Si Trocado: mostrar ambos productos
   ```

2. **Validaciones**
   ```vb
   Function ValidarRegistro() As Boolean
       ' Campos obligatorios
       ' Productos en catálogo
       ' Zonas en catálogo
       ' Mínimo 1 evidencia
       ' Valores coherentes
   End Function
   ```

3. **Guardar Registro**
   ```vb
   Sub GuardarRegistroEnBaseDatos()
       ' Generar ID (SCN-XXXXXX)
       ' Validar todo
       ' Insertar en tblSCN
       ' Mostrar confirmación
   End Sub
   ```

---

### FASE 4: MÓDULO CONSULTA (Semana 3-4)

1. **Hoja Consulta**
   ```vb
   ' Campos de búsqueda:
   '  - ID (TextBox)
   '  - Zona (ComboBox)
   '  - Fecha desde/hasta (DatePicker)
   '  - Tipo (ComboBox)
   '  - Supervisor (ComboBox)
   ```

2. **Búsqueda**
   ```vb
   Function BuscarRegistros(filtros As Collection) As Range
       ' Filtrar tblSCN
       ' Mostrar resultados
       ' Permitir exportar
   End Function
   ```

---

### FASE 5: ADMIN (Semana 4-5)

1. **Panel Administración**
   ```vb
   ' Agregar/Editar/Desactivar en catálogos
   ' Ver auditoría
   ' Respaldos
   ```

---

## Estructura de Funciones Mínimas

```vb
' FASE 1 - INFRASTRUCTURE
✓ CrearTablaSCN()
✓ CargarCatalogos()

' FASE 2 - INICIO
✓ MostrarPantallaInicio()
✓ IrARegistro()
✓ IrAConsulta()
✓ ObtenerUsuarioActual()

' FASE 3 - REGISTRO
✓ MostrarFormularioRegistro()
✓ ValidarRegistro()
✓ GenerarID()
✓ GuardarRegistro()
✓ RegistrarSobrante()
✓ RegistrarFaltante()
✓ RegistrarTrocado()

' FASE 4 - CONSULTA
✓ BuscarRegistros()
✓ MostrarResultados()
✓ ExportarResultados()

' FASE 5 - ADMIN
✓ MostrarPanelAdministrador()
✓ AgregarAlCatalogo()
✓ EditarEnCatalogo()
✓ DesactivarDelCatalogo()
```

---

## Tecnologías Recomendadas (v1.0)

- **Interfaz:** UserForms de VBA (más profesional que controles en hoja)
- **Almacenamiento:** Tabla de Excel con ListObject
- **Validaciones:** VBA + Validación de datos nativa de Excel
- **Catálogos:** Rangos nombrados + Validación de datos
- **Evidencias:** Rutas almacenadas en texto + Carpeta aparte
- **Reportes:** Copiar a Excel nuevo (v1.0 - simple)

---

## PRÓXIMO PASO

📋 **Crear el archivo Excel base: `SCN_v1.0.xlsm`**

Con estructura de hojas y tabla tblSCN lista para poblar.
