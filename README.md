# 📋 SCN - Sistema de Control de Novedades

**Sistema de gestión de novedades operativas desarrollado en Excel/VBA**

![Versión](https://img.shields.io/badge/versión-1.0-blue)
![Estado](https://img.shields.io/badge/estado-En%20desarrollo-yellow)
![Excel](https://img.shields.io/badge/Excel-2016%2B-green)

---

## 🎯 Descripción

El **SCN** es una herramienta empresarial para registrar, controlar, consultar y analizar novedades operativas relacionadas con productos en inventario.

Transforma un proceso manual en un sistema:
- ✅ **Organizado** — Estructura clara y datos centralizados
- ✅ **Rápido** — Registros ágiles y búsquedas eficientes
- ✅ **Intuitivo** — Interfaz amigable para usuarios operativos
- ✅ **Confiable** — Validaciones robustas y auditoría

---

## 📦 Tipos de Novedades

El sistema registra tres categorías principales:

| Tipo | Descripción |
|------|-------------|
| 📦 **Sobrantes** | Productos encontrados por encima del inventario registrado |
| 📉 **Faltantes** | Productos con cantidad por debajo de lo registrado |
| 🔄 **Trocados** | Productos encontrados diferentes a los esperados |

---

## 🏗️ Estructura del Proyecto

```
SCN/
├── 📄 README.md                    # Este archivo
├── 📚 docs/
│   ├── 01_Documento_Maestro.md     # Especificación completa del proyecto
│   ├── 02_Guia_Usuario.md          # Manual de uso del sistema
│   ├── 03_Arquitectura_VBA.md      # Diseño técnico
│   └── 04_Plan_Desarrollo.md       # Roadmap y sprints
│
├── 📊 data/
│   ├── catalogo_zonas.csv          # Zonas operativas
│   ├── catalogo_productos.csv      # Catálogo de productos
│   ├── catalogo_supervisores.csv   # Supervisores
│   └── catalogo_umb.csv            # Unidades de medida
│
├── 💻 vba/
│   ├── modInicio.bas               # Pantalla principal
│   ├── modRegistro.bas             # Módulo de registro
│   ├── modConsulta.bas             # Módulo de búsqueda
│   ├── modBaseDatos.bas            # Operaciones DB
│   ├── modValidaciones.bas         # Validaciones
│   ├── modConfiguracion.bas        # Configuración
│   ├── modAdministrador.bas        # Funciones admin
│   ├── modUtilidades.bas           # Funciones auxiliares
│   └── modErrores.bas              # Manejo de errores
│
└── 🧪 tests/
    └── casos_prueba.md             # Casos de prueba
```

---

## 🚀 Inicio Rápido

### Requisitos
- Microsoft Excel 2016 o superior
- VBA habilitado
- 50 MB libres en disco

### Instalación
1. Descarga el archivo `SCN_v1.0.xlsm`
2. Abre en Excel
3. Habilita contenido de macros
4. Accede desde la pantalla **Inicio**

---

## 📋 Fases de Desarrollo

### ✅ Fase 1: Núcleo (Actual)
- [ ] Base de datos estructurada
- [ ] Catálogos iniciales
- [ ] Interfaz principal

### 🔄 Fase 2: Registro
- [ ] Registro de sobrantes
- [ ] Registro de faltantes
- [ ] Registro de trocados

### 📊 Fase 3: Consulta
- [ ] Búsqueda por filtros
- [ ] Reportes básicos
- [ ] Exportación de datos

### ⚙️ Fase 4: Administración
- [ ] Gestión de catálogos
- [ ] Auditoría de cambios
- [ ] Usuarios y permisos

---

## 📚 Documentación

- **[Documento Maestro](docs/01_Documento_Maestro.md)** — Especificación técnica completa
- **[Guía del Usuario](docs/02_Guia_Usuario.md)** — Cómo usar el sistema
- **[Arquitectura VBA](docs/03_Arquitectura_VBA.md)** — Diseño técnico
- **[Plan de Desarrollo](docs/04_Plan_Desarrollo.md)** — Roadmap del proyecto

---

## 🎓 Filosofía del Proyecto

> **"Primero que funcione. Después mejorarlo."

El SCN sigue estos principios:

1. **Funcionamiento correcto** — Sin errores
2. **Facilidad de uso** — Intuitivo para operativos
3. **Intuición** — Claro para cualquier usuario
4. **Mejoras futuras** — Escalable y mantenible

---

## 📞 Soporte

Para preguntas o reportar issues:
- 📧 Email: soporte@empresa.com
- 🐛 Issues: [GitHub Issues](https://github.com/JacksonStuart/SCN/issues)

---

## 📄 Licencia

Privado - Uso interno exclusivamente

---

**Última actualización:** Julio 2026
**Versión:** 1.0-beta