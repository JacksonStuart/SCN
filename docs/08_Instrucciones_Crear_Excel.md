# Instrucciones para Crear SCN_v1.0.xlsm

## PASO 1: Crear el Archivo Base

1. Abre Microsoft Excel
2. Crea un nuevo libro en blanco
3. Guarda como: `SCN_v1.0.xlsm` (Macro-Enabled Workbook)
4. Guarda en: `GitHub\SCN\` o tu carpeta de trabajo

---

## PASO 2: Crear Hojas

Renombra y crea las siguientes hojas:

### Hoja 1: **Inicio**
```
Celda A1: Título
"SISTEMA DE CONTROL DE NOVEDADES - SCN"
Formateo: Fuente 20, Negrita, Color azul

Celda A3: Versión
"Versión 1.0-beta"

Celda A5: Botones (con hipervínculos o controles)
[1] Registrar Novedad
[2] Consultar Registros
[3] Administración
[4] Manual de Usuario
[5] Salir

Celda A15: Información del Sistema
Última actualización: 25/07/2026
Usuario: [=USERNAME()]
```

### Hoja 2: **Registro**
```
Campos a crear (dejarlos en blanco para que usuarios rellenen):
- Tipo de Hallazgo (ComboBox: Sobrante, Faltante, Trocado)
- Fecha del Hallazgo (DatePicker)
- Zona (ComboBox - validar con catálogo)
- Supervisor (ComboBox - validar con catálogo)
- Producto Encontrado/Esperado (ComboBox - dinámico)
- UMB (ComboBox)
- Cantidad (TextBox numérico)
- Unidades (TextBox numérico)
- Valor (TextBox moneda)
- Evidencia 1, 2, 3 (TextBox para rutas)
- Observaciones (TextBox multilínea)

Botones:
[Guardar] [Limpiar] [Cancelar] [Volver]
```

### Hoja 3: **Consulta**
```
Campos de Búsqueda (Fila 1-5):
- ID (TextBox)
- Zona (ComboBox)
- Tipo (ComboBox)
- Fecha Desde (DatePicker)
- Fecha Hasta (DatePicker)

Botones:
[Buscar] [Limpiar] [Exportar] [Volver]

Tabla de Resultados (A8 en adelante)
Columnas: ID, Tipo, Fecha, Zona, Producto, Cantidad, Valor, Usuario
```

### Hoja 4: **BaseDatos**
```
Proteger esta hoja después de crear la tabla.

Fila 1 (Encabezados):
A1: ID
B1: TipoHallazgo
C1: FechaHallazgo
D1: FechaRegistro
E1: Zona
F1: NumeroInterno
G1: Supervisor
H1: ProductoRegistrado
I1: ProductoEsperado
J1: ProductoEncontrado
K1: UMBRegistrada
L1: UMBEsperada
M1: UMBEncontrada
N1: CantidadRegistrada
O1: CantidadEsperada
P1: CantidadEncontrada
Q1: UnidadesRegistradas
R1: UnidadesEsperadas
S1: UnidadesEncontradas
T1: Valor
U1: Evidencia1
V1: Evidencia2
W1: Evidencia3
X1: Observaciones
Y1: EstadoRegistro
Z1: UsuarioRegistro
AA1: FechaCreacion
AB1: FechaModificacion

Luego:
- Seleccionar A1:AB1
- Insertar > Tabla
- Nombre: tblSCN
- OK
```

### Hoja 5: **Catalogo**
```
Sección 1: ZONAS (A1:C70)
A1: Zona | B1: Descripcion | C1: Estado
(Copiar datos de catalogo_zonas.csv)

Sección 2: PRODUCTOS (E1:G120)
E1: Codigo | F1: Producto | G1: Estado
(Copiar datos de catalogo_productos.csv)

Sección 3: SUPERVISORES (I1:L15)
I1: Nombre | J1: Correo | K1: Telefono | L1: Estado
(Copiar datos de catalogo_supervisores.csv)

Sección 4: UMB (N1:P10)
N1: Codigo | O1: UMB | P1: Estado
(Copiar datos de catalogo_umb.csv)
```

### Hoja 6: **Configuracion**
```
A1: CONFIGURACIONES DEL SISTEMA

A3: Parámetro | B3: Valor
A4: Versión | B4: 1.0-beta
A5: Fecha Creación | B5: 25/07/2026
A6: Última Actualización | B6: 25/07/2026
A7: Máximo Evidencias | B7: 3
A8: Mínimo Evidencias | B8: 1
A9: Valor Máximo | B9: 999999999.99
A10: Valor Mínimo | B10: 0
A11: Ruta Evidencias | B11: C:\SCN\Evidencias\
```

### Hoja 7: **Ayuda**
```
A1: MANUAL DE USUARIO - SISTEMA DE CONTROL DE NOVEDADES

A3: 1. INTRODUCCIÓN
- El SCN permite registrar novedades operativas
- Tipos: Sobrante, Faltante, Trocado

A6: 2. ¿CÓMO REGISTRAR UNA NOVEDAD?
- Ir a menú Inicio
- Hacer clic en "Registrar Novedad"
- Completar todos los campos
- Adjuntar al menos una fotografía
- Hacer clic en "Guardar"

A10: 3. ¿CÓMO BUSCAR UN REGISTRO?
- Ir a menú Inicio
- Hacer clic en "Consultar Registros"
- Usar filtros de búsqueda
- Hacer clic en "Buscar"

A14: 4. PREGUNTAS FRECUENTES
...

A20: Contacto de Soporte
Email: soporte@empresa.com
Teléfono: +57 (1) XXXX-XXXX
```

### Hoja 8: **Auditoria** (Opcional para v1.0)
```
A1: Fecha | B1: Usuario | C1: Acción | D1: Detalles
(Se llenará automáticamente con cada cambio)
```

---

## PASO 3: Crear Listas Validadas

### Para ComboBox en Hoja Registro:

**Tipo de Hallazgo:**
- Datos > Validación de Datos
- Lista: Sobrante, Faltante, Trocado

**Zona:**
- Datos > Validación de Datos
- Origen: =Catalogo!$A$2:$A$100

**Producto:**
- Datos > Validación de Datos
- Origen: =Catalogo!$F$2:$F$120

**Supervisor:**
- Datos > Validación de Datos
- Origen: =Catalogo!$I$2:$I$15

**UMB:**
- Datos > Validación de Datos
- Origen: Caja, Sixpack, Bandeja, Unidad, Ristra

---

## PASO 4: Crear Rangos Nombrados

Formulas > Definir Nombre

```
Nombre: Zonas
Referencia: Catalogo!$A$2:$A$100

Nombre: Productos
Referencia: Catalogo!$F$2:$F$120

Nombre: Supervisores
Referencia: Catalogo!$I$2:$I$15

Nombre: UMBs
Referencia: {"Caja";"Sixpack";"Bandeja";"Unidad";"Ristra"}
```

---

## PASO 5: Agregar Módulos VBA

1. Presiona `Alt + F11` para abrir el Editor de VBA
2. Haz clic derecho en VBAProject
3. Insertar > Módulo
4. Copiar código de cada archivo `.bas` en `vba/`
5. Guardar el proyecto

---

## PASO 6: Proteger Hojas

Hojas a proteger:
- **BaseDatos**: Proteger > Proteger Hoja (sin contraseña por ahora)
- **Configuracion**: Proteger > Proteger Hoja
- **Auditoria**: Proteger > Proteger Hoja

---

## PASO 7: Guardar y Subir a GitHub

1. Guardar el archivo: `SCN_v1.0.xlsm`
2. Colocar en carpeta: `GitHub/SCN/`
3. Hacer commit a GitHub:
   ```bash
   git add SCN_v1.0.xlsm
   git commit -m "Crear archivo Excel base SCN_v1.0.xlsm con estructura completa"
   git push origin main
   ```

---

## RESULTADO FINAL

✅ Archivo `SCN_v1.0.xlsm` con:
- 8 hojas estructuradas
- Tabla tblSCN creada
- Catálogos importados
- Validaciones de datos
- Rangos nombrados
- Módulos VBA básicos
- Hojas protegidas
- Listo para pruebas

---

**Nota:** Este es un template base. Los módulos VBA necesitan ser implementados completamente en la siguiente fase.

**Próximo Paso:** Implementar funcionalidades en VBA (Fase 2)
