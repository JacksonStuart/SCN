# Estructura de la Base de Datos

## Tabla tblSCN

Estructura completa de campos para almacenar registros de novedades.

### Campos Principales

| Campo | Tipo | Obligatorio | Descripción |
|-------|------|-------------|-------------|
| ID | Texto | Sí | Identificador único (SCN-000001) |
| TipoHallazgo | Texto | Sí | Sobrante / Faltante / Trocado |
| FechaHallazgo | Fecha | Sí | Fecha cuando ocurrió el evento |
| FechaRegistro | Fecha | Sí | Fecha cuando se registró |
| Zona | Texto | Sí | Código de zona (FK) |
| NumeroInterno | Texto | No | Referencia interna/documento |
| Supervisor | Texto | No | Nombre del supervisor (FK) |

### Campos de Producto(s)

| Campo | Tipo | Obligatorio | Notas |
|-------|------|-------------|-------|
| ProductoRegistrado | Texto | Opcional | Para sobrantes |
| ProductoEsperado | Texto | Opcional | Para faltantes/trocados |
| ProductoEncontrado | Texto | Opcional | Para sobrantes/trocados |
| UMBRegistrada | Texto | Opcional | Unidad medida |
| UMBEsperada | Texto | Opcional | Unidad medida |
| UMBEncontrada | Texto | Opcional | Unidad medida |
| CantidadRegistrada | Número | Opcional | Cantidad UMB |
| CantidadEsperada | Número | Opcional | Cantidad UMB |
| CantidadEncontrada | Número | Opcional | Cantidad UMB |
| UnidadesRegistradas | Número | Opcional | Unidades reales |
| UnidadesEsperadas | Número | Opcional | Unidades reales |
| UnidadesEncontradas | Número | Opcional | Unidades reales |

### Campos de Valor y Evidencia

| Campo | Tipo | Obligatorio | Descripción |
|-------|------|-------------|-------------|
| Valor | Moneda | Sí | Valor total del hallazgo |
| Evidencia1 | Texto | Sí | Ruta foto 1 |
| Evidencia2 | Texto | No | Ruta foto 2 |
| Evidencia3 | Texto | No | Ruta foto 3 |
| Observaciones | Memo | No | Notas del evento |

### Campos de Auditoría

| Campo | Tipo | Obligatorio | Descripción |
|-------|------|-------------|-------------|
| EstadoRegistro | Texto | Sí | Activo / Cancelado |
| UsuarioRegistro | Texto | Sí | Quién creó el registro |
| FechaCreacion | Fecha/Hora | Sí | Cuándo se creó |
| FechaModificacion | Fecha/Hora | No | Última edición |

---

## Validaciones por Tipo de Hallazgo

### SOBRANTE
Producto encontrado por encima del inventario registrado.

**Campos requeridos:**
- ProductoEncontrado
- UMBEncontrada
- CantidadEncontrada
- UnidadesEncontradas
- Valor
- Evidencia1 (mínimo)

**Campos no usados:**
- ProductoRegistrado
- ProductoEsperado
- UMBRegistrada
- UMBEsperada
- CantidadRegistrada
- CantidadEsperada
- UnidadesRegistradas
- UnidadesEsperadas

### FALTANTE
Producto con cantidad por debajo de lo registrado.

**Campos requeridos:**
- ProductoEsperado
- UMBEsperada
- CantidadEsperada
- UnidadesEsperadas
- Valor
- Evidencia1 (mínimo)

**Campos no usados:**
- ProductoRegistrado
- ProductoEncontrado
- UMBRegistrada
- UMBEncontrada
- CantidadRegistrada
- CantidadEncontrada
- UnidadesRegistradas
- UnidadesEncontradas

### TROCADO
Producto encontrado diferente al esperado.

**Campos requeridos:**
- ProductoEsperado + UMBEsperada + CantidadEsperada + UnidadesEsperadas
- ProductoEncontrado + UMBEncontrada + CantidadEncontrada + UnidadesEncontradas
- Valor
- Evidencia1 (mínimo)

---

## Índices Recomendados

1. ID (Índice Primario, Único)
2. TipoHallazgo (para filtros)
3. Zona (para filtros)
4. FechaHallazgo (para rangos)
5. Supervisor (para reportes)
6. FechaRegistro (para auditoría)
7. Combinado: (TipoHallazgo, Zona, FechaHallazgo)

---

## Relaciones con Catálogos

- **Zona** → catalogo_zonas.csv
- **Supervisor** → catalogo_supervisores.csv
- **ProductoEncontrado / ProductoEsperado / ProductoRegistrado** → catalogo_productos.csv
- **UMB** → catalogo_umb.csv

---

## Capacidad y Rendimiento

- **Registros recomendados:** Hasta 100,000
- **Tamaño estimado por registro:** 500 bytes (sin imágenes)
- **Capacidad Excel:** 1 millón de filas
- **Recomendación:** Hacer backups cada 10,000 registros

---

**Versión:** 1.0-beta
**Última actualización:** Julio 2026
