# Proyecto SCN — Sistema de Control de Novedades

## Documento Maestro de Contexto y Desarrollo

## 1. Descripción general

El SCN (Sistema de Control de Novedades) es una herramienta desarrollada sobre Microsoft Excel con VBA, diseñada para registrar, controlar, consultar y analizar novedades operativas relacionadas con productos.

El objetivo principal es transformar un proceso manual de reporte de novedades en un sistema organizado, rápido, intuitivo y confiable, manteniendo compatibilidad con Excel 2016 y equipos con recursos limitados.

El sistema debe priorizar:

1. Funcionamiento correcto.
2. Facilidad de uso.
3. Intuición para cualquier usuario.
4. Mejoras futuras.

La filosofía del proyecto es:

"Primero que funcione. Después mejorarlo."

---

## 2. Objetivo del SCN

El sistema debe permitir registrar y gestionar tres tipos principales de novedades:

* Sobrantes.
* Faltantes.
* Trocados.

Cada registro debe contar con información suficiente para identificar:

* Qué ocurrió.
* Dónde ocurrió.
* Cuándo ocurrió.
* Qué producto estuvo involucrado.
* Qué cantidad fue encontrada.
* Qué evidencia respalda el hallazgo.

---

## 3. Alcance versión 1.0

La primera versión debe enfocarse únicamente en lograr un sistema funcional y estable.

No se deben agregar funcionalidades adicionales que no sean necesarias para operar.

Las mejoras futuras deben registrarse como posibles evoluciones.

---

## 4. Estructura general del sistema

El SCN estará compuesto por:

### 01_Inicio

Pantalla principal del sistema.

Debe permitir acceso a:

* Registro.
* Consulta.
* Administración.
* Manual.
* Salida.

---

### 02_Registro

Módulo donde los usuarios ingresarán novedades.

Debe adaptarse según el tipo de hallazgo seleccionado.

---

### 03_Consulta

Permite buscar y revisar registros existentes.

Filtros principales:

* ID.
* Zona.
* Fecha.
* Tipo de hallazgo.

---

### 04_BaseDatos

Base central donde se almacenan todos los registros.

El usuario no debe modificarla directamente.

Debe funcionar mediante una tabla estructurada.

Nombre de tabla:

tblSCN

---

### 05_Catalogo

Fuente oficial de información del sistema.

Contiene:

* Productos.
* Zonas.
* UMB.
* Supervisores.
* Parámetros.

---

### 06_Configuracion

Configuraciones internas del sistema.

---

### 07_Administrador

Funciones exclusivas de mantenimiento.

---

### 08_Ayuda

Manual de usuario.

Debe llamarse "Manual", no utilizar nombres demasiado técnicos.

---

## 5. Base de datos SCN

La tabla principal debe contener:

* ID
* TipoHallazgo
* FechaHallazgo
* FechaRegistro
* Zona
* NumeroInterno
* Supervisor
* ProductoRegistrado
* ProductoEsperado
* ProductoEncontrado
* UMBRegistrada
* UMBEsperada
* UMBEncontrada
* CantidadRegistrada
* CantidadEsperada
* CantidadEncontrada
* UnidadesRegistradas
* UnidadesEsperadas
* UnidadesEncontradas
* Valor
* Evidencia1
* Evidencia2
* Evidencia3
* Observaciones
* EstadoRegistro
* UsuarioRegistro

---

## 6. Reglas de negocio

### ID

Cada novedad debe tener un identificador único.

Formato:

SCN-000001

---

### Valor

El campo Valor representa el valor total del hallazgo.

No representa precio unitario.

Ejemplo:

12 cajas encontradas = valor total de las 12 cajas.

---

### Evidencias

Las evidencias son obligatorias.

Cada novedad debe tener mínimo una fotografía.

Máximo recomendado:

3 evidencias.

---

## 7. Manejo de UMB

Las UMB disponibles serán:

* Caja.
* Sixpack.
* Bandeja.
* Unidad.

El sistema no debe asumir automáticamente cuántas unidades contiene una caja, sixpack o bandeja.

La cantidad depende del producto.

Debe existir separación entre:

* UMB.
* Cantidad de UMB.
* Unidades reales.

Ejemplo:

Caja → Cantidad: 1 → Unidades: 24

Unidad → Cantidad: N/A → Unidades: 1

---

## 8. Registro de trocados

Un trocado requiere conocer ambos productos.

No se permite registrar un trocado teniendo únicamente uno de los productos.

Debe existir:

Producto esperado.

Producto encontrado.

UMB esperada.

UMB encontrada.

Cantidad esperada.

Cantidad encontrada.

---

## 9. Validaciones

El sistema debe impedir registros incompletos.

Debe validar:

* Campos obligatorios.
* Existencia en catálogo.
* Evidencias.
* Datos coherentes.
* Reglas según tipo de hallazgo.

Los mensajes deben ser claros para usuarios operativos.

No deben mostrar errores técnicos.

---

## 10. Catálogo

El catálogo debe evitar errores de escritura.

Debe controlar:

### Zonas

Ejemplo:

PI1803
PI1805
PI1818
PI1824
PI1835

### Productos

Debe funcionar como diccionario oficial.

### UMB

Lista controlada.

### Supervisores

Lista administrable.

---

## 11. Rendimiento

El sistema debe estar optimizado para:

* Excel 2016.
* Computadores de bajos recursos.
* Uso operativo diario.

Evitar:

* Fórmulas excesivas.
* Procesos pesados.
* Automatizaciones innecesarias.

Las fotografías deben estar disponibles dentro del sistema, pero manejadas buscando equilibrio entre visibilidad y rendimiento.

---

## 12. Arquitectura VBA

El código debe estar organizado por módulos.

Ejemplo:

* modInicio
* modPrincipal
* modBaseDatos
* modValidaciones
* modConfiguracion
* modUtilidades
* modErrores

Debe evitarse código repetido.

Las funciones comunes deben reutilizarse.

---

## 13. Filosofía de desarrollo

Cada módulo debe cumplir:

¿Funciona?

¿Es fácil de usar?

¿Es rápido?

¿Puede mantenerse en el futuro?

Solo entonces se considera terminado.

---

## 14. Prioridad del desarrollo

Orden correcto:

1. Núcleo del sistema.
2. Base de datos.
3. Catálogos.
4. Configuración.
5. Registro de sobrantes.
6. Registro de faltantes.
7. Registro de trocados.
8. Consultas.
9. Administración.
10. Pruebas finales.

---

## 15. Visión del proyecto

El SCN no debe verse como un simple archivo Excel.

Debe funcionar como una pequeña aplicación empresarial desarrollada sobre Excel.

Debe ser:

* Simple para el usuario.
* Ordenado para el administrador.
* Estable para la operación.
* Escalable para futuras versiones.

El objetivo final es crear una herramienta que pueda ser utilizada por diferentes personas sin depender del conocimiento de quien la creó.