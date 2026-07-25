# Plan de Creación del Archivo Excel

## Estructura de Hojas

### 1. **Hoja: Inicio**
- Pantalla de bienvenida
- Menú de navegación con botones:
  - Registrar Novedad
  - Consultar Registros
  - Administración
  - Manual
  - Salir
- Información del sistema (versión, última actualización)

---

### 2. **Hoja: Registro**
- Formulario de entrada de datos
- Campos dinámicos según tipo de hallazgo
- Validaciones en tiempo real
- Botones: Guardar, Limpiar, Cancelar

**Versión 1.0: Puede ser:**
- UserForm de VBA (más profesional)
- O controles en la hoja (más simple)

---

### 3. **Hoja: Consulta**
- Filtros de búsqueda:
  - ID (búsqueda exacta)
  - Zona (desplegable)
  - Fecha (desde/hasta)
  - Tipo (desplegable)
  - Supervisor (desplegable)
- Tabla de resultados
- Botones: Buscar, Limpiar, Exportar

---

### 4. **Hoja: BaseDatos** (Protegida)
- Tabla tblSCN con todos los registros
- NO visible para usuarios operativos
- Acceso solo para administradores
- Estructura:
  - Fila 1: Encabezados
  - Fila 2+: Registros

---

### 5. **Hoja: Catalogo** (Editable solo por admin)
- Sección 1: Productos
- Sección 2: Zonas
- Sección 3: Supervisores
- Sección 4: UMB (solo referencia)
- Cada sección con:
  - Lista de valores
  - Columna de estado (Activo/Inactivo)
  - Botones de agregar/editar/desactivar

---

### 6. **Hoja: Configuracion** (Protegida)
- Parámetros del sistema
- Valores por defecto
- Configuraciones de validación
- Rutas de almacenamiento

---

### 7. **Hoja: Ayuda**
- Manual de usuario
- Explicación de campos
- Pasos para registrar
- Pasos para consultar
- Preguntas frecuentes
- Contacto de soporte

---

### 8. **Hoja: Auditoria** (Protegida)
- Registro de cambios
- Quién hizo qué y cuándo
- Cambios en catálogos
- Cambios en registros

---

## Estructura de Celdas (Ejemplo Hoja Inicio)

```
┌─────────────────────────────────────┐
│  SISTEMA DE CONTROL DE NOVEDADES    │
│  Versión 1.0-beta                   │
│  ─────────────────────────────────  │
│                                     │
│  [📝 REGISTRAR NOVEDAD]             │
│  [🔍 CONSULTAR REGISTROS]           │
│  [⚙️  ADMINISTRACIÓN]                │
│  [📚 MANUAL DE USUARIO]             │
│  [🚪 SALIR]                          │
│                                     │
│  ─────────────────────────────────  │
│  Última actualización: DD/MM/YYYY   │
│  Usuario: [nombre usuario actual]   │
└─────────────────────────────────────┘
```

---

## Controles y Validaciones

### En Hoja Registro:
- ✅ ComboBox para tipo de hallazgo (Sobrante/Faltante/Trocado)
- ✅ ComboBox para zona (desde catalogo_zonas.csv)
- ✅ ComboBox para producto (desde catalogo_productos.csv)
- ✅ ComboBox para supervisor (desde catalogo_supervisores.csv)
- ✅ ComboBox para UMB (desde catalogo_umb.csv)
- ✅ TextBox con validación numérica para cantidades
- ✅ TextBox con formato moneda para valor
- ✅ File picker para evidencias
- ✅ TextBox para observaciones

### En Hoja Consulta:
- ✅ TextBox para ID
- ✅ ComboBox para zona
- ✅ DatePicker para fechas
- ✅ ComboBox para tipo
- ✅ ComboBox para supervisor
- ✅ Tabla dinámica para resultados

---

## Consideraciones de Rendimiento

1. **Tabla tblSCN**
   - Usar tabla de Excel (Insertar → Tabla)
   - Permite filtros y búsquedas rápidas
   - No usar fórmulas innecesarias
   - Máximo: 100,000 registros recomendado

2. **Catálogos**
   - Cargar en memoria al abrir el libro
   - Usar arrays en lugar de búsquedas repetidas
   - Actualizar caché si se modifica un catálogo

3. **Imágenes/Evidencias**
   - Almacenar rutas, no las imágenes mismas
   - Las imágenes en carpeta aparte del Excel
   - Si mostrar preview: cargar bajo demanda

4. **Fórmulas**
   - Evitar fórmulas complejas en cada fila
   - Usar VBA para cálculos pesados
   - Actualizar solo lo necesario

---

## Archivo Final

**Nombre:** `SCN_v1.0.xlsm`

**Propiedades:**
- Formato: Excel Macro-Enabled (.xlsm)
- Tamaño estimado: 500 KB - 2 MB
- Compresión: Habilitada
- Contraseña: (Opcional, para proteger módulos VBA)

---

**Próximos pasos:**
1. Crear el archivo Excel con estructura base
2. Implementar módulos VBA
3. Agregar validaciones
4. Pruebas funcionales
5. Documentación final
