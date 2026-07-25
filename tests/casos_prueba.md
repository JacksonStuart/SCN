# Casos de Prueba - SCN

## Formato de Casos de Prueba

| ID Caso | Descripción | Entrada | Resultado Esperado | Estado |
|---------|-------------|---------|--------------------|---------|
| CT-001 | Cargar pantalla de inicio | Abrir SCN.xlsm | Mostrar menú principal | [ ] |
| CT-002 | Registrar sobrante válido | Datos completos | ID generado, registro guardado | [ ] |
| CT-003 | Rechazar registro sin evidencias | Faltan evidencias | Mensaje de error | [ ] |
| CT-004 | Validar zona en catálogo | Zona inexistente | Mensaje de error | [ ] |
| CT-005 | Buscar por ID | ID válido | Mostrar registro | [ ] |
| CT-006 | Buscar por rango de fechas | Fechas válidas | Mostrar registros en rango | [ ] |
| CT-007 | Generar reporte | Solicitar reporte | Exportar a Excel | [ ] |
| CT-008 | Agregar producto al catálogo | Producto nuevo | Producto disponible en registro | [ ] |
| CT-009 | Registrar trocado incompleto | Un producto únicamente | Rechazar registro | [ ] |
| CT-010 | Llenar cantidad correctamente | 1 caja = 24 unidades | Validar y guardar | [ ] |

---

## Escenarios Principales

### Escenario 1: Registrar un Sobrante
```
Datos:
- Zona: PL1825
- Fecha: 26/07/2026
- Supervisor: Jaime Gil
- Producto encontrado: Agua 6 Lt
- UMB encontrada: Caja
- Cantidad encontrada: 2
- Unidades encontradas: 48
- Valor: $5,000.00
- Evidencia: Foto adjunta

Resultado esperado:
- ID generado: SCN-000001
- Registro guardado
- Confirmación visual
```

### Escenario 2: Registrar un Trocado
```
Datos:
- Zona: PI1837
- Fecha: 26/07/2026
- Supervisor: Erika Santos
- Producto esperado: Heineken 330 x24
- UMB esperada: Sixpack
- Cantidad esperada: 3
- Unidades esperadas: 18
- Producto encontrado: Tecate 750
- UMB encontrada: Caja
- Cantidad encontrada: 1
- Unidades encontradas: 16
- Valor: $8,000.00
- Evidencia: Foto adjunta

Resultado esperado:
- ID generado: SCN-000002
- Registro guardado
- Ambos productos registrados
```

### Escenario 3: Búsqueda Avanzada
```
Filtros:
- Zona: PL1825
- Tipo: Sobrante
- Fecha desde: 01/06/2026
- Fecha hasta: 30/06/2026

Resultado esperado:
- Mostrar todos los sobrantes en zona PL1825 en junio
- Permitir exportar resultados
```

---

## Casos de Error

### Error 1: Campo obligatorio vacío
```
Acción: Intentar guardar registro sin supervisor
Resultado esperado: 
- Mensaje: "El Supervisor es obligatorio"
- Registro NO se guarda
- Foco en campo Supervisor
```

### Error 2: Evidencia faltante
```
Acción: Intentar guardar sin al menos una fotografía
Resultado esperado:
- Mensaje: "Debe adjuntar al menos una evidencia fotográfica"
- Registro NO se guarda
```

### Error 3: Producto inexistente
```
Acción: Ingresar producto no en catálogo
Resultado esperado:
- Mensaje: "El producto no existe en el catálogo"
- Sugerir agregar al catálogo o buscar similares
```

---

## Métricas de Aceptación

- ✅ 100% de casos de prueba pasados
- ✅ Tiempo de respuesta < 2 segundos por operación
- ✅ Sin errores técnicos mostrados a usuarios operativos
- ✅ Interfaz clara e intuitiva
- ✅ Todos los catálogos sincronizados
- ✅ Datos consistentes en base de datos

---

**Estado de pruebas:** En planificación
**Fecha de ejecución:** Por definir
