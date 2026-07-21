# Control Difuso Mamdani para un Sistema Masa–Resorte–Amortiguador (MRA)

## Descripción

Este proyecto implementa un **Control Difuso Mamdani** aplicado a un sistema dinámico **Masa–Resorte–Amortiguador (MRA)**. La aplicación fue desarrollada en **Python** con una interfaz gráfica en **Tkinter**, permitiendo simular el comportamiento del sistema y analizar el desempeño del controlador difuso.

El simulador calcula la fuerza de control a partir del error de posición y de la variación del error, utilizando un conjunto de reglas difusas y funciones de pertenencia triangulares.

---

## Objetivos

- Simular un sistema Masa–Resorte–Amortiguador.
- Implementar un controlador difuso tipo Mamdani.
- Visualizar la respuesta dinámica del sistema.
- Analizar parámetros como frecuencia natural y coeficiente de amortiguamiento.
- Exportar los resultados de la simulación a Excel.

---

## Características

- Interfaz gráfica desarrollada con Tkinter.
- Controlador difuso Mamdani.
- Funciones de pertenencia triangulares.
- Base de reglas difusas configurable.
- Simulación en tiempo real.
- Cálculo automático de parámetros dinámicos.
- Exportación de resultados a Microsoft Excel (.xlsx).

---

## Tecnologías utilizadas

- Python 3
- Tkinter
- OpenPyXL
- Matemáticas Numéricas

---

## Instalación

### 1. Clonar el repositorio

```bash
git clone https://github.com/USUARIO/Control-Difuso.git

cd Control-Difuso
```

### 2. Instalar dependencias

```bash
pip install openpyxl
```

*(Tkinter viene incluido en la mayoría de las instalaciones de Python.)*

---

## Ejecutar la aplicación

```bash
python simulador_mra_difuso.py
```

---

## Modelo del sistema

El sistema físico corresponde a un modelo **Masa–Resorte–Amortiguador** descrito por la ecuación:

\[
m\ddot{x}+b\dot{x}+kx=F
\]

donde:

- **m** → Masa
- **k** → Constante del resorte
- **b** → Coeficiente de amortiguamiento
- **F** → Fuerza aplicada por el controlador difuso

---

## Variables del controlador

### Entradas

- Error de posición (e)
- Variación del error (de)

### Salida

- Fuerza de control (F)

---

## Etiquetas lingüísticas

El controlador utiliza cinco conjuntos difusos:

- NB (Negativo Grande)
- N (Negativo)
- Z (Cero)
- P (Positivo)
- PB (Positivo Grande)

---

## Base de reglas

La inferencia se realiza mediante una matriz de reglas tipo Mamdani, combinando el error y la variación del error para determinar la fuerza de control aplicada al sistema.

---

## Parámetros calculados

Durante la simulación se obtienen automáticamente:

- Frecuencia natural (ωₙ)
- Coeficiente de amortiguamiento (ζ)
- Período natural
- Frecuencia
- Sobrepaso teórico
- Tipo de respuesta del sistema
- Historial de posición
- Historial de velocidad
- Historial del error
- Fuerza aplicada

---

## Exportación de resultados

La aplicación permite generar un archivo de Excel con:

- Parámetros del sistema.
- Datos completos de la simulación.
- Historial temporal.
- Gráficas de la respuesta del sistema.

---

## Estructura del proyecto

```
Control-Difuso/
│
├── simulador_mra_difuso.py
└── README.md
```

---

## Aplicaciones

Este proyecto puede utilizarse en cursos de:

- Sistemas Dinámicos
- Control Inteligente
- Control Difuso
- Inteligencia Artificial
- Ingeniería de Control
- Automatización

---

## Autor

Proyecto académico desarrollado para la asignatura de **Sistemas Dinámicos** de la **Corporación Universitaria del Caribe (CECAR)**.

---

## Licencia

Proyecto con fines educativos y académicos.
