# Salarios Guatemala – Nómina

**Repositorio:** https://github.com/Solutionsandpayroll/Salarios-Guatemala-nomina

Aplicación web interna de Solutions & Payroll para poblar automáticamente el **Libro de Salarios Guatemala** (.xlsx) a partir del archivo de datos mensuales exportado del sistema de nómina.

---

## ¿Qué hace la aplicación?

Cada mes, el sistema de nómina exporta un Excel con los valores de todos los empleados (salarios, deducciones, etc.). La aplicación toma ese archivo y lo "vierte" en las celdas correctas del Libro de Salarios acumulado, sin romper fórmulas, estilos ni el resto del contenido del libro.

El flujo completo es:

1. El usuario selecciona la **empresa/cliente** (Brands Guatemala o Siemens).
2. El usuario selecciona el **mes a procesar**.
3. Sube el **Libro de datos mensual** (el Excel exportado del sistema, con una fila por empleado).
4. Sube el **Libro de Salarios** acumulado del mes anterior (el que se descargó la vez anterior, o la plantilla base si es enero).
5. Presiona **Generar archivo**.
6. Se descarga el Libro de Salarios con los datos del mes ya escritos. Ese archivo descargado es el que se usará como entrada en el mes siguiente.

---

## Clientes parametrizados

La configuración de cada cliente vive en `CLIENTES` dentro de `src/procesarNomina.js`. Cada entrada define:

- `label`: nombre mostrado en el selector.
- `nombreEmpleado(emp)`: cómo armar el nombre para casar contra el nombre de hoja.
- `celdas`: lista de destinos `{ col, headers }` (un header = escribe si hay valor; varios headers = escribe la suma) o `{ col, computed }` (valor calculado).
- `nombreArchivo(mes, anio)`: nombre del archivo descargado.

### Brands Guatemala
Export con columnas "Salario Nominal", "540 IGSS", etc. Nombre: columna `Nombre completo de la empleada  (Employee Full Name)`.

### Siemens
Export con columnas en inglés/español ("Base Salary (Salario Base)", "Net Pay", etc.). Nombre: `Legal Surname ` + `Employee Legal First Name` (apellidos primero). Mapeo:

| Columna | Fuente en el archivo de datos |
|---------|-------------------------------|
| D, H | Base Salary (Salario Base) |
| E | Days Worked |
| I | Extra Hours 50% + Extra Hours (Holiday) 200% |
| K | Vacations Day (Vacaciones)_Current |
| L | MAX(`Commissions (Comisiones)`, `Comisiones from June`) — son duplicadas, nunca se suman |
| N | Employee Contribution Social Security (Deducción IGSS) |
| O | Income Tax (Impuesto sobre la Renta) |
| P | Total Deduction − IGSS − ISR |
| R | Housing Allowance + Other Variable Payments + Transportation Allowances / Support |
| S | Bono 14 + Bono Aguinaldo (solo en los meses que el export los incluya; si las columnas no existen, la celda queda intacta) |
| T | Incentive Bonus |
| W | Net Pay |

Reglas de negocio aplicadas: horas extras (1.5/2/festivas) van al devengado extraordinario (I); comisiones tiene columna propia (L); el resto de devengos que no sean salario, bonificación incentivo/decreto, horas extras ni comisiones va a Otras Bonificaciones (R). Viáticos, salary Revision, Bono Especial, Otras bonificaciones afectas al ISR y Bonificación mensual upto May **no** forman parte del Total Earning (informativas) y no se escriben.

Para agregar un cliente nuevo: añadir una entrada a `CLIENTES` (el selector de la UI se llena solo desde ese objeto).

---

## Cómo funciona técnicamente

### Stack

- **React 18 + Vite 5** — interfaz de usuario
- **SheetJS (xlsx)** — lectura del archivo de datos mensual (solo lectura, nunca escribe)
- **JSZip** — manipulación quirúrgica del Libro de Salarios

### Por qué JSZip y no SheetJS para escribir

Un `.xlsx` es un ZIP que contiene archivos XML. SheetJS reconstruye el workbook desde cero al guardar, lo que destruye fórmulas, estilos y rangos nombrados. JSZip permite abrir el ZIP, modificar únicamente las celdas necesarias **directamente en el string XML**, y reempaquetar sin tocar nada más.

### Estructura del Libro de Salarios

- **Una hoja por empleado.** El nombre de la hoja sigue el patrón `"N. Apellido Nombre"`.
- **Filas 21–32 = meses enero–diciembre.** La fila del mes se calcula como `20 + número_de_mes` (enero=21, diciembre=32). No se busca por fecha, simplemente se escribe en la fila correcta.
- **Columnas escritas por la aplicación:**

  | Columna | Campo en el archivo de datos |
  |---------|------------------------------|
  | D | Salario Nominal |
  | E | Días a pagar |
  | H | 010 Salario (Basic Salary) |
  | K | 150 Vacaciones en Planilla |
  | L | 120 Comisiones |
  | N | 540 IGSS |
  | O | 550 ISR |
  | P | Suma de: Préstamo Interno SPB + Seguro Médico + Boleto de Ornato |
  | R | 070 Car Allowance |
  | T | 050 Bonificación Decreto |
  | W | Total Neto |

- **Columnas M y Q** se escriben como fórmulas: `M = SUM(H:L)`, `Q = SUM(N:P)`. El libro las calcula al abrirse en Excel.

### Cómo se escribe una celda (sin XMLSerializer)

El XML de una celda puede tener tres formas:
```xml
<c r="D21" s="5"/>                          <!-- sin valor -->
<c r="D21" s="5"><v>1500</v></c>            <!-- valor numérico -->
<c r="D21" s="5"><f>SUM(H21:L21)</f><v>0</v></c>  <!-- fórmula -->
```

La función `_buildCellRegex("D21")` genera un regex que coincide con cualquiera de esas tres formas. Se extrae el atributo de estilo `s=` y se reemplaza el elemento completo preservando solo ese estilo. **No se usa `DOMParser` ni `XMLSerializer`** porque el serializador del navegador añade declaraciones `xmlns=` en cada elemento nuevo, lo que produce XML inválido que Excel rechaza.

### Coincidencia de nombres (fuzzy)

Los nombres en el archivo de datos y los nombres de las hojas del libro no siempre coinciden exactamente (tildes, orden de palabras, abreviaturas). El algoritmo:

1. Normaliza ambos nombres: quita tildes, convierte a minúsculas.
2. Extrae las palabras de ≥3 caracteres del nombre de la hoja.
3. Cuenta cuántas de esas palabras aparecen (o son prefijo/sufijo) en el nombre completo.
4. Si el porcentaje de coincidencia es ≥ 60%, se considera una coincidencia válida.

---

## Archivos clave

```
src/
  procesarNomina.js   → Toda la lógica de procesamiento (JSZip + regex XML)
  App.jsx             → Interfaz: dos zonas de carga, selector de mes, resultados
  App.css             → Estilos corporativos S&P
public/
  Logo syp.png        → Logo del header
scripts/
  rewrite.py          → Script utilitario para regenerar procesarNomina.js
                        (usar si se necesita hacer cambios grandes al archivo,
                        ya que PowerShell consume los backslashes de los regex)
```

---

## Consideraciones importantes para hacer cambios

### 1. No editar `procesarNomina.js` directamente desde PowerShell
PowerShell interpreta los caracteres `[`, `]`, `\b`, `\s`, `\S` en strings, lo que rompe silenciosamente los regex del código. Si necesitas hacer cambios grandes, edita `scripts/rewrite.py` y ejecútalo:
```bash
python scripts/rewrite.py
```
Para cambios pequeños (como añadir una columna al `MAPEO`), editar el archivo directamente desde VS Code es seguro.

### 2. Añadir una nueva columna mapeada
Agrega una entrada al array `MAPEO` en `procesarNomina.js`:
```js
['Nombre exacto del header en el Excel de datos', 'X'],  // X = letra de columna en el libro
```
El header debe coincidir exactamente con el nombre de la columna en el archivo de datos mensual (incluyendo espacios y caracteres especiales).

### 3. El archivo de datos mensual debe tener la columna de nombre exacta
```
Nombre completo de la empleada  (Employee Full Name)
```
(Nótese el doble espacio antes del paréntesis.) Si el export del sistema cambia ese header, hay que actualizarlo en `procesarNomina.js` en la línea donde se lee `emp[...]`.

### 4. La estructura del Libro de Salarios no debe cambiar
- Las filas 21–32 deben ser los 12 meses en orden.
- Las columnas D, E, H, K, L, M, N, O, P, Q, R, T, W deben existir como celdas en esas filas.
- Si se agrega o elimina una columna en el libro, hay que actualizar `MAPEO` y/o la fórmula de M o Q.

### 5. No hay creación automática de hojas nuevas
Si un empleado aparece en el archivo de datos pero no tiene hoja en el Libro de Salarios, quedará en la lista de "No encontrados" en los resultados. Hay que crear su hoja manualmente en el libro antes de ejecutar el proceso.

---

## Instalación y desarrollo

```bash
npm install
npm run dev      # servidor de desarrollo en http://localhost:5173
npm run build    # build de producción en /dist
```

## ✨ Características Incluidas

- ✅ **Header corporativo** con logo y bienvenida
- ✅ **Diseño profesional** con colores y estilos de S&P
- ✅ **Sección de ayuda colapsable** (opcional)
- ✅ **Sistema de cards** con animaciones suaves
- ✅ **Footer** corporativo
- ✅ **100% responsive** para móviles y desktop
- ✅ **Animaciones** de entrada elegantes
- ✅ **Variables CSS** fáciles de personalizar

## 🚀 Cómo Usar Este Template

### Opción 1: Copiar para Nuevo Proyecto

```bash
# 1. Copiar la carpeta completa
cp -r syp-react-template mi-nuevo-proyecto

# 2. Entrar al nuevo proyecto
cd mi-nuevo-proyecto

# 3. Instalar dependencias
npm install

# 4. Iniciar desarrollo
npm run dev
```

### Opción 2: Clonar y Modificar

```bash
# 1. Copiar todo el contenido
Copy-Item -Path "syp-react-template" -Destination "nuevo-proyecto" -Recurse

# 2. Cambiar nombre en package.json
# Edita la línea: "name": "tu-nombre-proyecto"

# 3. Instalar y ejecutar
cd nuevo-proyecto
npm install
npm run dev
```

## 📝 Estructura del Template

```
syp-react-template/
├── public/
│   └── Logo syp.png          # Logo corporativo S&P
├── src/
│   ├── App.jsx               # Componente principal (limpio)
│   ├── App.css               # Estilos completos
│   ├── index.css             # Estilos globales
│   └── main.jsx              # Entry point
├── index.html                # HTML base con favicon
├── package.json              # Dependencias mínimas
└── vite.config.js            # Configuración Vite
```

## 🎯 Personalización Rápida

### 1. Cambiar Título de la App

Edita `src/App.jsx` línea ~20:
```jsx
<p className="subtitle">Tu Nuevo Título</p>
```

### 2. Modificar Mensaje de Bienvenida

Edita `src/App.jsx` línea ~30:
```jsx
<span>Bienvenido, Tu Usuario</span>
```

### 3. Personalizar Colores

Edita `src/App.css`, variables CSS al inicio:
```css
:root {
  --primary: #2563eb;        /* Azul principal */
  --primary-dark: #1e40af;   /* Azul oscuro */
  /* ... más colores */
}
```

### 4. Agregar tu Lógica

En `src/App.jsx`, dentro del `<div className="card-body">`:
- Agrega tus estados con `useState`
- Crea tus funciones
- Añade tus componentes de formulario

## 📦 Agregar Dependencias

Según lo que necesites para tu proyecto:

```bash
# Para procesar archivos Excel
npm install xlsx exceljs file-saver

# Para formularios
npm install react-hook-form

# Para hacer requests
npm install axios

# Para routing
npm install react-router-dom

# etc...
```

## 🎨 Componentes Disponibles

### Sección de Ayuda Colapsable

Si no la necesitas, puedes eliminar todo el bloque:
```jsx
<div className="help-section">
  {/* ... */}
</div>
```

### Form Groups

```jsx
<div className="form-group">
  <label className="label">
    {/* Icono SVG */}
    Tu Label
  </label>
  <input className="select-input" />
</div>
```

### Botones

```jsx
<button className="btn-primary">
  {/* Icono SVG */}
  Texto del Botón
</button>
```

## 🌈 Estilos Predefinidos

Clases disponibles en `App.css`:
- `.card` - Contenedor con sombra
- `.form-section` - Espaciado de formularios
- `.form-group` - Grupo de campo
- `.label` - Label con icono
- `.select-input` - Input/Select estilizado
- `.btn-primary` - Botón principal
- `.btn-remove` - Botón eliminar
- `.drop-zone` - Zona drag & drop
- `.modal-overlay` - Overlay de modal
- `.help-section` - Sección colapsable

## 💡 Tips

1. **Mantén limpio el App.jsx** - Crea componentes separados si crece mucho
2. **Usa las variables CSS** - No modifiques los colores directamente
3. **Los SVG están inline** - Puedes cambiarlos fácilmente o usar íconos de librerías
4. **Las animaciones ya están configuradas** - Se activarán automáticamente

## 📚 Recursos

- [Documentación React](https://react.dev/)
- [Documentación Vite](https://vitejs.dev/)
- [Iconos SVG](https://feathericons.com/)
- [Colores](https://tailwindcss.com/docs/customizing-colors)

## 🔒 No Subir a Git

Si inicias Git en tu nuevo proyecto, asegúrate de tener `.gitignore`:
```
node_modules
dist
.env
```

## 📄 Licencia

© 2026 Solutions & Payroll. Template de uso interno.

---

**¡Listo para crear tu próximo proyecto!** 🚀
