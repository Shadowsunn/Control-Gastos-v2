# 💰 Control de Gastos v2.0

Aplicación de escritorio para registrar, visualizar y exportar gastos personales y de negocio. Construida en Python con interfaz gráfica **ttkbootstrap** (Tkinter moderno), arquitectura orientada a objetos y base de datos SQLite local.

> **v2.0** es una refactorización completa de la [v1.0](https://github.com/tu-usuario/control-gastos-andres). El núcleo funcional es el mismo; la arquitectura, el diseño y la calidad del código cambiaron por completo.

---

## ¿Qué cambió respecto a la v1?

| Aspecto | v1.0 | v2.0 |
|---|---|---|
| Arquitectura backend | Funciones sueltas con variables globales | POO — clases `ValidadorGastos` y `GastosDB` |
| Interfaz | Tkinter puro, colores manuales por widget | ttkbootstrap con temas intercambiables |
| Navegación | Tabs horizontales (ttk.Notebook) | Sidebar vertical con botones de navegación |
| Editar/Eliminar | Solo desde vista Hoy | Desde vista Hoy y vista Mensual |
| Refresco de vistas | Solo recargaba la vista activa | Recarga todas las vistas afectadas |
| Año en selectores | Hardcodeado desde 2024 | Dinámico — consulta el año mínimo real en la DB |
| Exportación CSV | Montos como `25000.0` | Montos como `25000` (enteros limpios) |
| Parser de montos | No distinguía `1,000` (miles) de `1,0` (decimal) | Detecta separador de miles por longitud de parte decimal |
| Validación de fechas | Aceptaba `'20250517'` en Python 3.11+ | Regex estricto — solo acepta `YYYY-MM-DD` |
| Query de categorías | Dos queries al mes para calcular el gráfico | Una sola query con `GROUP BY categoria, tipo` |

---

## Características

- **Registro rápido de gastos** con fecha automática (hoy)
- **Vista diaria** con total acumulado y conteo de registros
- **Vista mensual** con desglose Personal vs Negocio, edición y eliminación incluidas
- **Vista por categoría** con gráfico de barras proporcional Personal/Negocio
- **Edición y eliminación** disponibles en las vistas Hoy y Mensual
- **Tema oscuro/claro** intercambiable en caliente con un botón (darkly / flatly)
- **Exportación a Excel (.xlsx)** con encabezados estilizados
- **Exportación a CSV** con codificación UTF-8 BOM para compatibilidad con Excel en español
- **Categorías predefinidas** seleccionables con opción de escribir una nueva
- **Validación de montos** en formato COP (`1.200.000`) e inglés (`1200.50`)
- **Base de datos local** SQLite — sin dependencias de red

---

## Requisitos

| Dependencia | Versión mínima | Obligatoria |
|---|---|---|
| Python | 3.8+ | ✅ Sí |
| ttkbootstrap | 1.0+ | ✅ Sí |
| sqlite3 | Incluido con Python | ✅ Sí |
| openpyxl | 3.0+ | ⚠️ Solo para exportar a Excel |

---

## Instalación

### 1. Clonar el repositorio

```bash
git clone https://github.com/tu-usuario/control-gastos-andres-v2.git
cd control-gastos-andres-v2
```

### 2. Instalar dependencias

```bash
pip install ttkbootstrap
pip install openpyxl        # opcional, solo para exportar a Excel
```

En Arch Linux:

```bash
pip install ttkbootstrap --break-system-packages
pip install openpyxl --break-system-packages
```

### 3. Ejecutar

```bash
python main.py
```

La base de datos `gastos_andres.db` se crea automáticamente en la misma carpeta al primer arranque.

---

## Estructura del proyecto

```
control-gastos-andres-v2/
│
├── main.py              # Interfaz gráfica (ttkbootstrap) — Frontend
├── backend.py           # Lógica de negocio y acceso a datos — Backend
├── gastos_andres.db     # Base de datos SQLite (se crea automáticamente)
└── README.md
```

### Responsabilidades por archivo

**`backend.py`** — Todo lo que no se ve en pantalla, organizado en tres bloques:

```
Funciones auxiliares
├── _base_path()        → ruta raíz compatible con PyInstaller
└── _parsear_monto()    → convierte strings de monto a float

ValidadorGastos (clase)
├── validar_descripcion()
├── validar_tipo()
├── validar_monto()
├── validar_fecha()
└── validar_id()

GastosDB (clase)
├── inicializar_db()
├── agregar_gasto()
├── obtener_gastos_dia()
├── obtener_gastos_mes()
├── obtener_por_categoria()
├── obtener_año_minimo()
├── editar_gasto()
└── eliminar_gasto()
```

**`main.py`** — Todo lo que el usuario ve y toca:

```
Sidebar
├── Navegación entre secciones
└── Botón alternar tema (darkly ↔ flatly)

Sección Hoy
├── Formulario de registro
├── Tabla con gastos del día
└── Botones Editar / Eliminar

Sección Mensual
├── Selector mes/año
├── Tabla con gastos del mes
├── Resumen Personal / Negocio
├── Botones Editar / Eliminar
└── Botón Exportar (xlsx / csv)

Sección Categorías
├── Selector mes/año
├── Tabla con totales por categoría
├── Total general
└── Gráfico de barras Personal vs Negocio
```

---

## Arquitectura

```
┌─────────────────────────────────────────┐
│               main.py                   │
│          (Interfaz ttkbootstrap)        │
│                                         │
│  Sidebar │ Hoy │ Mensual │ Categorías  │
└──────────────────┬──────────────────────┘
                   │ llama métodos
                   ▼
┌─────────────────────────────────────────┐
│              backend.py                 │
│                                         │
│  ValidadorGastos                        │
│  ├── valida datos de entrada            │
│  └── no toca la base de datos           │
│                                         │
│  GastosDB                               │
│  ├── usa ValidadorGastos internamente   │
│  └── habla con SQLite                   │
└──────────────────┬──────────────────────┘
                   │ SQL parametrizado
                   ▼
┌─────────────────────────────────────────┐
│          gastos_andres.db               │
│             (SQLite)                    │
└─────────────────────────────────────────┘
```

### Contrato de retorno del backend

Todos los métodos retornan una tupla `(bool, payload)`:

```python
(True, "Gasto registrado correctamente.")   # éxito con mensaje
(True, {"data": [...], "count": N})         # éxito con datos
(False, "Mensaje descriptivo del error.")   # error
```

---

## Base de datos

```sql
CREATE TABLE IF NOT EXISTS gastos (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    fecha       TEXT    NOT NULL,        -- Formato YYYY-MM-DD
    descripcion TEXT    NOT NULL,
    categoria   TEXT    NOT NULL,
    monto       REAL    NOT NULL,
    tipo        TEXT    NOT NULL CHECK(tipo IN ('Personal', 'Negocio'))
);
```

---

## Validaciones

### Montos — formatos aceptados

| Entrada | Resultado | Interpretación |
|---|---|---|
| `"1.200.000"` | `1200000.0` | COP — miles con punto |
| `"1.200.000,50"` | `1200000.5` | COP — miles + decimal |
| `"1.200"` | `1200.0` | COP — miles (3 decimales) |
| `"1,200"` | `1200.0` | Miles estilo inglés |
| `"1200,50"` | `1200.5` | Decimal con coma |
| `"1200.50"` | `1200.5` | Decimal con punto |
| `"1200"` | `1200.0` | Entero simple |

### Fechas

Solo acepta el formato `YYYY-MM-DD` con validación en dos capas:
1. Regex `^\d{4}-\d{2}-\d{2}$` — rechaza formatos sin guiones como `20250517`
2. `date.fromisoformat()` — rechaza fechas imposibles como `2026-13-45`

### Otros campos

- Descripción y categoría: no vacíos, máximo 200 caracteres
- Tipo: solo `"Personal"` o `"Negocio"` (insensible a mayúsculas)
- IDs: enteros positivos — rechaza negativos, cero y booleanos

---

## Limitaciones conocidas

**Edición de montos con decimales:** al abrir la ventana de edición, el monto se convierte a entero. Si el monto original tenía decimales (`$129,50`), el campo mostrará `129`. Reescribir manualmente para corregir.

**Vista Hoy solo muestra la fecha actual:** si se edita un gasto y se cambia su fecha a otro día, desaparece de la vista Hoy. El gasto sigue existiendo en la vista Mensual.

**Sin soporte multiusuario:** la base de datos es un archivo local. No está diseñada para acceso concurrente.

---

## Roadmap

- [ ] Gráfico de torta con porcentaje por categoría
- [ ] Filtro por tipo (Personal / Negocio) en vistas Mensual y Categorías
- [ ] Búsqueda por descripción o categoría
- [ ] Exportar resumen mensual con totales por tipo
- [ ] Categorías con sugerencia automática al tipear
- [ ] Soporte para múltiples monedas

---

## Licencia

Uso personal. Proyecto de Erick Cortés — iniciado como ejercicio de tercer semestre de técnico en programación, refactorizado a POO en la v2.0.
