# Manual operativo — CONSOLIDAR-BASES-SNIES

Guía operativa para usuarios finales y administradores de la herramienta de consolidación de bases del Sistema Nacional de Información de la Educación Superior (SNIES). Documenta la preparación del entorno y de los datos, el uso de la interfaz de línea de comandos y de consola, el comportamiento de cada módulo, los flujos de trabajo habituales, el diccionario de datos y los procedimientos de mantenimiento y solución de problemas.

Para una visión general del proyecto consulte el [README.md](README.md).

---

## Tabla de contenido

1. [Introducción](#1-introducción)
2. [Descripción general de la herramienta](#2-descripción-general-de-la-herramienta)
3. [Preparación del entorno](#3-preparación-del-entorno)
4. [Preparación de los datos de entrada](#4-preparación-de-los-datos-de-entrada)
5. [Interfaz de línea de comandos](#5-interfaz-de-línea-de-comandos)
6. [Interfaz de consola](#6-interfaz-de-consola)
7. [Módulos y funcionalidades](#7-módulos-y-funcionalidades)
8. [Flujos de uso](#8-flujos-de-uso)
9. [Diccionario de datos](#9-diccionario-de-datos)
10. [Reglas de tratamiento de datos](#10-reglas-de-tratamiento-de-datos)
11. [Administración y mantenimiento](#11-administración-y-mantenimiento)
12. [Limitaciones conocidas](#12-limitaciones-conocidas)
13. [Buenas prácticas](#13-buenas-prácticas)
14. [Solución de problemas](#14-solución-de-problemas)
15. [Glosario](#15-glosario)
16. [Anexos](#16-anexos)

---

## 1. Introducción

### 1.1 Objetivo

La herramienta transforma los archivos Excel anuales del SNIES en conjuntos de datos Parquet con esquema uniforme, verificados e idóneos para el análisis. Este manual describe cómo operarla y administrarla sin necesidad de consultar el código fuente.

### 1.2 Destinatarios

| Perfil | Secciones de mayor relevancia |
|---|---|
| Usuario final (ejecuta el proceso y consume los resultados) | 4, 5, 6, 8, 9, 14 |
| Administrador (instala, programa, mantiene y resuelve incidencias) | 3, 7, 10, 11, 12, 13, 14 |

### 1.3 Convenciones

| Convención | Significado |
|---|---|
| `texto en monoespaciado` | Comando, opción, nombre de archivo, carpeta o columna. |
| `<valor>` | Marcador que debe sustituirse por un valor real. |
| **FALLO** | Resultado de validación que cancela la publicación del archivo afectado. |
| **WARNING** | Resultado de validación que se informa sin detener el proceso. |
| Población | Cada uno de los cinco tipos de información: admitidos, inscritos, matriculados en primer curso, matriculados y graduados. |

---

## 2. Descripción general de la herramienta

### 2.1 Funcionalidades

- Lectura en paralelo de los archivos Excel anuales de cada población.
- Exclusión de filas con código SNIES de programa inválido, con trazabilidad por archivo.
- Normalización de encabezados y de valores de texto; mapeo de nombres históricos al esquema vigente.
- Conservación de los valores de la fuente (sin armonizar categorías ni anular valores inválidos).
- Asignación uniforme de tipos de datos en todos los archivos de salida.
- Diez validaciones de integridad por población y tres sobre el consolidado.
- Escritura atómica de un Parquet por población y de un `Consolidado.parquet`.
- Registro detallado de cada ejecución y resumen visual en consola.
- Control de ejecución única, cancelación segura y aislamiento de fallos por población.

### 2.2 Poblaciones procesadas

| Población | Carpeta de entrada | Archivo de salida | Columna de conteo | Valor de `POBLACION` |
|---|---|---|---|---|
| Admitidos | `Estudiantes admitidos` | `Estudiantes admitidos.parquet` | `ADMITIDOS` | `ADMITIDOS` |
| Inscritos | `Estudiantes inscritos` | `Estudiantes inscritos.parquet` | `INSCRITOS` | `INSCRITOS` |
| Matriculados en primer curso | `Estudiantes matriculados en primer curso` | `Estudiantes matriculados en primer curso.parquet` | `MATRICULADOS_PRIMER_CURSO` | `MATRICULADOS EN PRIMER CURSO` |
| Matriculados | `Estudiantes matriculados` | `Estudiantes matriculados.parquet` | `MATRICULADOS` | `MATRICULADOS` |
| Graduados | `Estudiantes graduados` | `Estudiantes graduados.parquet` | `GRADUADOS` | `GRADUADOS` |

### 2.3 Flujo resumido

1. Se carga el catálogo `Fuentes/Programas.xlsx` y se valida la estructura de las carpetas de entrada.
2. Para cada población: se leen y transforman sus archivos, se concatenan, se asignan tipos, se validan y se escribe el Parquet.
3. Se reconstruye `Consolidado.parquet` a partir de los cinco Parquets en disco.
4. Se muestra el resumen global y se devuelve un código de salida.

---

## 3. Preparación del entorno

### 3.1 Requisitos

| Elemento | Requisito |
|---|---|
| Python | 3.12 o superior (validado con 3.14). |
| Sistema operativo | Windows (plataforma de validación). |
| Memoria RAM | 8 GB o más recomendados (pico de referencia de 3.5 GB de memoria física). |
| Permisos | Lectura en las carpetas de entrada; escritura en `Salidas`, `Logs` y `Scripts`. |

### 3.2 Instalación de dependencias

Desde la raíz del proyecto:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

La creación del entorno virtual es recomendable pero opcional.

### 3.3 Dependencias

| Paquete | Versión | Función |
|---|---|---|
| `pandas` | `>=3.0.3,<3.1` | Lectura, transformación y escritura de datos. |
| `numpy` | `2.5.1` | Dependencia de pandas. |
| `pyarrow` | `25.0.1` | Escritura y concatenación de Parquet. |
| `python-calamine` | `0.8.2` | Motor principal de lectura de Excel. |
| `openpyxl` | `3.1.5` | Motor de lectura de respaldo. |
| `rich` | `15.0.0` | Interfaz de consola. |

Si `python-calamine` no está disponible, la herramienta utiliza `openpyxl` automáticamente: emite un aviso, procesa con un solo hilo y la lectura es aproximadamente cuatro veces más lenta. El resultado es idéntico.

### 3.4 Verificación de la instalación

```powershell
python -m pip check
python Scripts\etl_consolidacion.py --help
```

`pip check` debe responder `No broken requirements found`. El comando de ayuda debe listar las opciones descritas en la sección 5.

---

## 4. Preparación de los datos de entrada

### 4.1 Estructura de carpetas

```
<raíz>/
├── Estudiantes admitidos/
├── Estudiantes inscritos/
├── Estudiantes matriculados en primer curso/
├── Estudiantes matriculados/
├── Estudiantes graduados/
├── Fuentes/Programas.xlsx
├── Salidas/            (se crea automáticamente)
├── Logs/               (se crea automáticamente)
└── Scripts/etl_consolidacion.py
```

Los nombres de las cinco carpetas de población deben coincidir exactamente con los indicados. La raíz es, por defecto, la carpeta que contiene `Scripts`; puede modificarse con `--base-dir`.

### 4.2 Requisitos de los archivos Excel

**Origen y preparación.** Los archivos de las cinco poblaciones se descargan de las bases consolidadas del SNIES: <https://snies.mineducacion.gov.co/portal/ESTADISTICAS/Bases-consolidadas/>. Cada archivo descargado se prepara manualmente antes de ubicarlo en su carpeta:

1. Conserve únicamente la tabla de datos, con los encabezados en la fila 1.
2. Renombre la hoja según su tipo:

| Carpeta | Nombre de la hoja |
|---|---|
| `Estudiantes admitidos` | `Admitidos` |
| `Estudiantes inscritos` | `Inscritos` |
| `Estudiantes matriculados en primer curso` | `Primer curso` |
| `Estudiantes matriculados` | `Matriculados` |
| `Estudiantes graduados` | `Graduados` |

| Requisito | Detalle |
|---|---|
| Formato | `.xlsx`. Los archivos que inician con `~$` (temporales de Excel) se ignoran. |
| Nombre | Debe incluir el año con cuatro dígitos; se toma el primer número de cuatro dígitos del nombre. Convención recomendada: `<Población> <AAAA>.xlsx`, por ejemplo `Estudiantes graduados 2025.xlsx`. |
| Unicidad | Un solo archivo por año en cada carpeta. Dos archivos del mismo año (por ejemplo, `... 2025.xlsx` y `... 2025 (1).xlsx`) cancelan la ejecución. |
| Hoja | Se lee la primera hoja del libro. |
| Encabezados | Deben estar en la fila 1. |
| Columna SNIES | Debe existir una columna cuyo encabezado contenga `SNIES`. |
| Columna de año | La columna `AÑO` es recomendable. Si no existe o está completamente vacía, el año se toma del nombre del archivo. |
| Columna de conteo | Debe poder asociarse a la columna de conteo de la población (véase 7.5). |

Los archivos vigentes tienen 41 columnas: 40 de atributos y una de conteo.

### 4.3 Catálogo de programas

`Fuentes/Programas.xlsx` es el documento de salida generado por la herramienta ETL-PROGRAMAS-SNIES ([repositorio](https://github.com/dirplaneacionun/ETL-PROGRAMAS-SNIES)). Es obligatorio. Debe contener una columna cuyo encabezado incluya `SNIES` y `PROGRAMA` (en el catálogo vigente, `CODIGO_SNIES_DEL_PROGRAMA`). Solo se admite la extensión `.xlsx`; el nombre puede variar en mayúsculas (se emite un aviso si difiere de `Programas.xlsx`).

Función del catálogo: informar los códigos SNIES presentes en los datos que no figuran en el catálogo. Este control es **informativo**; no excluye filas.

### 4.4 Lista de verificación previa a la ejecución

- [ ] Las cinco carpetas de población existen y contienen los archivos `.xlsx` esperados.
- [ ] Cada archivo incluye el año en el nombre y no hay dos archivos del mismo año en una carpeta.
- [ ] `Fuentes/Programas.xlsx` está presente.
- [ ] Los Parquets de `Salidas` no están abiertos en Power BI, Excel ni otro programa.
- [ ] No hay otra ejecución de la herramienta en curso.
- [ ] Hay espacio libre suficiente en disco (aproximadamente 60 MB para las salidas vigentes).

---

## 5. Interfaz de línea de comandos

### 5.1 Sintaxis

```powershell
python Scripts\etl_consolidacion.py [--base-dir RUTA] [--group NOMBRE] [--dry-run]
                                    [--resume] [--workers N] [--log-level NIVEL] [-h]
```

Todas las opciones son opcionales. Sin opciones, se procesan las cinco poblaciones y se genera el consolidado.

### 5.2 Opciones

#### `--base-dir RUTA`

Define la raíz del proyecto. Las carpetas de entrada, `Fuentes`, `Salidas` y `Logs` se resuelven a partir de ella. La ruta debe existir y ser una carpeta; de lo contrario, la herramienta informa el error y finaliza con código 1 sin crear carpetas.

El archivo de bloqueo de ejecución única permanece en la carpeta `Scripts` de la instalación, de modo que el control de ejecuciones simultáneas es global aunque se utilicen raíces distintas.

#### `--group NOMBRE`

Procesa únicamente una población. La búsqueda se realiza en este orden:

1. Coincidencia exacta con el nombre.
2. Coincidencia exacta sin distinguir mayúsculas y minúsculas.
3. Coincidencia de fragmento sin distinguir mayúsculas y minúsculas.

Si el fragmento coincide con más de una población, la herramienta rechaza la opción y solicita el nombre completo.

| Valor indicado | Resultado |
|---|---|
| `"Estudiantes graduados"` | Población `Estudiantes graduados`. |
| `graduados` | Se resuelve a `Estudiantes graduados` (el mensaje `'graduados' → 'Estudiantes graduados'` lo confirma). |
| `"ESTUDIANTES INSCRITOS"` | Se resuelve a `Estudiantes inscritos`. |
| `"primer curso"` | Se resuelve a `Estudiantes matriculados en primer curso`. |
| `"Estudiantes matriculados"` | Población `Estudiantes matriculados` (coincidencia exacta). |
| `matriculados` | **Error por ambigüedad**: coincide con dos poblaciones. |
| `egresados` | **Error**: ninguna población coincide. |

Con `--group`, el consolidado se reconstruye igualmente a partir de los cinco Parquets en disco. Si falta alguno, la consolidación se omite con un aviso.

#### `--dry-run`

Ejecuta la lectura, la transformación y todas las validaciones, pero **no escribe ningún archivo** de salida y omite la consolidación. Permite comprobar que los datos son publicables sin modificar `Salidas`. Se sigue generando el archivo de registro.

#### `--resume`

Omite las poblaciones cuyo Parquet de salida ya existe (estado `SKIPPED` en el resumen). Las poblaciones omitidas **no se revalidan**. El consolidado se reconstruye al finalizar.

#### `--workers N`

Número de hilos para la lectura de archivos Excel en paralelo; entero mayor o igual a 1. Por defecto, 4 con `python-calamine`. Con `openpyxl` (no apto para hilos) se utiliza siempre 1 y se emite un aviso si se solicitó un valor mayor. Un valor inferior reduce la lectura simultánea de archivos, lo que puede disminuir el consumo de memoria a costa de mayor duración.

#### `--log-level NIVEL`

Nivel mínimo de mensajes: `DEBUG`, `INFO` (por defecto), `WARNING` o `ERROR`. Se aplica a la consola y al archivo de registro. Con `WARNING` o `ERROR` el archivo de registro no incluye los mensajes informativos (por ejemplo, el resultado de las validaciones exitosas). Las tablas y resúmenes de la consola se muestran en todos los casos.

#### `-h`, `--help`

Muestra la sintaxis, las opciones y ejemplos, y finaliza.

### 5.3 Ejemplos

```powershell
# Ejecución completa
python Scripts\etl_consolidacion.py

# Solo graduados
python Scripts\etl_consolidacion.py --group "Estudiantes graduados"

# Verificación sin escritura
python Scripts\etl_consolidacion.py --dry-run

# Completar poblaciones faltantes sin reprocesar las existentes
python Scripts\etl_consolidacion.py --resume

# Menor consumo de memoria
python Scripts\etl_consolidacion.py --workers 2

# Proyecto en otra ubicación
python Scripts\etl_consolidacion.py --base-dir "D:\Datos\SNIES"
```

### 5.4 Códigos de salida

| Código | Significado | Situaciones típicas |
|---|---|---|
| `0` | Proceso completado sin errores. | Todas las poblaciones y el consolidado se generaron (o se simularon). |
| `1` | Proceso con errores. | Población o consolidado fallidos; estructura de entrada inválida; `--base-dir` inexistente; `--group` inválido; ejecución simultánea; error de permisos. |
| `2` | Argumentos inválidos. | Valor de `--workers` menor que 1; opción no reconocida; valor de `--log-level` no permitido. |
| `130` | Cancelación del usuario. | Ctrl+C durante la ejecución. |

---

## 6. Interfaz de consola

La salida se organiza en bloques sucesivos. Los colores y símbolos facilitan la lectura; el significado de cada elemento se describe a continuación.

### 6.1 Ejemplo de salida (extracto)

```
───────────────────────────── ETL SNIES Colombia ─────────────────────────────
[HH:MM:SS] INFO     Motor Excel: calamine (4 hilo(s))
           INFO     Log de ejecucion: <raíz>\Logs\etl_AAAA-MM-DD_HH-MM-SS.log
[HH:MM:SS] INFO     Programas.xlsx cargado: 32,214 codigos SNIES validos (columna: 'CODIGO_SNIES_DEL_PROGRAMA')

───────────────────────── Estudiantes graduados  [5/5] ─────────────────────────

  Estudiantes graduados 2014.xlsx        36,421 leídas       0 filtradas    36,421 conservadas
  Estudiantes graduados 2015.xlsx        34,475 leídas       0 filtradas    34,475 conservadas
  ...
[HH:MM:SS] INFO     Columna 'ID_AREA': 10 valor(es) no numerico(s) de la fuente conservados tal cual. Muestra: {'Sin clasificar': 10}

Validaciones — Estudiantes graduados: ✓ 10/10 OK

  Archivos procesados     12
  Filas leídas (total)    508,232
  Registros filtrados     0
  Filas en Parquet        508,232
  Columnas en Parquet     42
  Años cubiertos          [2014, 2015, ..., 2025]
  Archivo de salida       Estudiantes graduados.parquet
  Tamaño                  5.89 MB
  Tiempo                  34.8s

  1 advertencia(s) (de 19 entradas en log):
    [WARNING] 117 codigo(s) SNIES no presentes en Programas.xlsx (6 archivo(s)). Muestra: [...]. Detalle por archivo en el log.
```

### 6.2 Elementos de la interfaz

| Elemento | Comportamiento esperado |
|---|---|
| Banner inicial | Regla horizontal con el título `ETL SNIES Colombia`. Marca el inicio de la ejecución. |
| Mensajes de registro | Formato `[HH:MM:SS] NIVEL mensaje`. Niveles: `INFO` (información), `WARNING` (aviso, no detiene el proceso) y `ERROR` (fallo). La hora se omite en líneas consecutivas del mismo segundo. |
| Motor y registro | Informa el motor de lectura en uso (`calamine` u `openpyxl`), el número de hilos y la ruta del archivo de registro. Con `--base-dir`, informa también el directorio base. |
| Encabezado de población | Regla azul con el nombre de la población y su posición, por ejemplo `[2/5]`. |
| Barra de progreso | Durante la lectura de archivos muestra un indicador animado, el archivo más reciente procesado, una barra de avance, el contador `procesados/total` y el tiempo transcurrido. Es transitoria: desaparece al terminar la lectura. |
| Línea por archivo | Una línea por archivo con el nombre, las filas leídas, las filas filtradas (rojo) y las filas conservadas (verde). |
| Mensajes de columna | Avisos informativos sobre conversiones de tipo: valores no numéricos conservados como texto, valores recuperados tras limpiar artefactos de codificación o columnas con decimales. |
| Indicadores de estado | Mensajes animados durante las fases largas: `Concatenando DataFrames...`, `Casteando tipos de datos...` y `Creando <archivo>...` o `Reemplazando <archivo>...` según el Parquet exista o no. |
| Línea de validaciones | Si todas son exitosas: `✓ N/N OK` en verde. Si existen observaciones: `N OK, M con observaciones` seguido de una tabla que lista solo las validaciones con observación. |
| Tabla de observaciones | Cada fila indica la validación y su resultado. `✗` en rojo identifica un FALLO; `⚠` en amarillo identifica un WARNING. |
| Resumen de la población | Tabla con archivos procesados, filas leídas, registros filtrados, filas y columnas del Parquet, años cubiertos, archivo de salida, tamaño y tiempo. En `--dry-run` se omiten el archivo de salida y el tamaño. |
| Advertencias de la población | Lista de los mensajes `WARNING` y `ERROR` generados durante el procesamiento de los archivos, con su total. |
| Bloque Consolidado | Regla con el título `Consolidado`, barra de lectura de los cinco Parquets, listado de columnas presentes solo en algunos grupos (si existen), validaciones `V-Filas`, `V-Tipos` y `V-Poblacion`, y resumen con grupos consolidados, filas, columnas, archivo, tamaño y tiempo. |
| Resumen Global | Tabla con una fila por población (archivos, leídas, filtradas, finales, tamaño, tiempo y estado) y una fila `TOTAL`. Solo se muestra cuando se procesa más de una población. |
| Estados del resumen | `✓ OK` (completada), `⊘ DRY-RUN` (simulada), `⏭ SKIPPED` (omitida por `--resume`), `✗ FALLO` (fallida). |
| Cierre | Regla verde `PROCESO COMPLETADO` o roja `PROCESO COMPLETADO CON ERRORES`, seguida de la línea `N/M grupo(s) OK en X s`. Si hubo fallos, se listan las poblaciones o el consolidado afectados. |

### 6.3 Salida redirigida

Cuando la salida se redirige a un archivo o la ejecuta una tarea programada, la herramienta utiliza codificación UTF-8 y un ancho fijo de 140 columnas. Así, las tablas (incluida la columna Estado del Resumen Global) y los símbolos `✓`, `⚠` y `✗` se conservan íntegros. En terminal interactiva se utiliza el ancho real de la ventana.

---

## 7. Módulos y funcionalidades

### 7.1 Verificación previa

Antes de procesar datos, la herramienta:

1. Carga `Fuentes/Programas.xlsx` y extrae los códigos SNIES numéricos. Si el archivo, la columna o los códigos no existen, finaliza con un error descriptivo.
2. Resuelve la población solicitada con `--group`, si se indicó.
3. Valida la estructura de entrada de las poblaciones a procesar: carpeta existente, al menos un archivo `.xlsx` y un único archivo por año. Todos los problemas detectados se informan en un solo mensaje.

Ante cualquier error en esta fase no se procesa ni se escribe ningún dato.

### 7.2 Lectura de archivos

- Los archivos de cada población se leen en paralelo con el número de hilos configurado.
- La lectura no convierte tipos automáticamente. Únicamente la celda vacía se considera nula; textos como `N/A`, `NA`, `NULL` o `None` se conservan como valores, porque son datos registrados en la fuente.
- Si un archivo no puede procesarse (dañado, sin columna SNIES, etc.), se informa su nombre y el motivo. La población afectada **no se publica**, aunque las validaciones restantes sean exitosas.

### 7.3 Filtrado de códigos SNIES

Se considera válido un código SNIES de programa que sea un **entero positivo**. Se excluyen las filas con:

| Motivo | Descripción |
|---|---|
| Texto | Valor no numérico (por ejemplo, `SIN PROGRAMA ESPECÍFICO`). |
| Vacío | Celda nula, en blanco o con solo caracteres invisibles. |
| Cero | Valor `0`. |
| Negativo | Valor menor que cero. |
| Decimal | Valor con parte fraccionaria. |

Registro asociado:

- Por cada archivo se registra una línea con el total de filas excluidas y su desglose por motivo.
- Si una fila excluida por código vacío contiene otros datos (es decir, corresponde a un programa), se emite un aviso con la fila de Excel, el programa y la institución (hasta cinco filas por archivo) para que el código se complete en la fuente. Las filas totalmente vacías no generan aviso.
- Los códigos válidos que no figuran en `Programas.xlsx` se registran por archivo (nivel informativo) y se resumen por población (aviso). **Estas filas se conservan.**

### 7.4 Normalización de encabezados

Cada encabezado se transforma así:

| Paso | Operación |
|---|---|
| 1 | Reemplaza saltos de línea y tabulaciones por espacio. |
| 2 | Elimina espacios en los extremos y colapsa espacios consecutivos. |
| 3 | Convierte a mayúsculas. |
| 4 | Elimina tildes y diacríticos (se conserva la `Ñ`). |
| 5 | Sustituye espacios por guion bajo. |
| 6 | Elimina todo carácter fuera de `A-Z`, `0-9`, `_` y `Ñ`. |

| Encabezado en Excel | Encabezado normalizado |
|---|---|
| `CÓDIGO DEL MUNICIPIO (PROGRAMA)` | `CODIGO_DEL_MUNICIPIO_PROGRAMA` |
| `INSTITUCIÓN DE EDUCACIÓN SUPERIOR (IES)` | `INSTITUCION_DE_EDUCACION_SUPERIOR_IES` |
| `MATRICULADOS PRIMER CURSO` | `MATRICULADOS_PRIMER_CURSO` |
| `AÑO` | `AÑO` |

Si tras la normalización un archivo contiene nombres de columna repetidos, se conserva la primera ocurrencia y se emite un aviso.

### 7.5 Mapeo al esquema canónico

Los encabezados históricos se renombran al esquema vigente en dos pasadas (`LEGACY_MAP` y `CANONICAL_MAP`). Ejemplos de equivalencias:

| Encabezado histórico | Columna canónica |
|---|---|
| `IDSECTOR`, `ID_SECTOR` | `ID_SECTOR_IES` |
| `ID_GENERO`, `GENERO` | `ID_SEXO`, `SEXO` |
| `ID_METODOLOGIA`, `METODOLOGIA` | `ID_MODALIDAD`, `MODALIDAD` |
| `PRINCIPAL_O_SECCIONAL` | `TIPO_IES` |
| `IESPADRE` | `IES_PADRE` |
| `ID_NIVEL_FORMACION` | `ID_NIVEL_DE_FORMACION` |
| `CODIGO_DEL_MUNICIPIO` | `CODIGO_DEL_MUNICIPIO_IES` |
| `ADMITIDOS_2016`, `ADMISIONES_2017` | `ADMITIDOS` |
| `INSCRIPCIONES_2018` | `INSCRITOS` |
| `PRIMER_CURSO_2019` | `MATRICULADOS_PRIMER_CURSO` |
| `MATRICULADOS_2018` | `MATRICULADOS` |

Las columnas que no pertenecen al esquema canónico se conservan al final de la tabla y se informan como aviso (validación V8), junto con una sugerencia de la columna canónica más parecida.

### 7.6 Normalización de valores de texto

Las columnas descriptivas se normalizan: se eliminan saltos de línea, tabulaciones y espacios redundantes, se convierte a mayúsculas y se eliminan las tildes (se conserva la `Ñ`).

**No se normalizan** las siguientes columnas, cuyos valores se conservan exactamente como están en la fuente:

- Las que inician con `CODIGO_` o `ID`.
- `AÑO`, `SEMESTRE`, `POBLACION` y la columna de conteo.
- Las columnas enteras y las de código con marcadores de texto (véase 7.8).

### 7.7 Año del registro

Si el archivo contiene la columna `AÑO` con datos, se respeta. Si no existe o está completamente vacía, se asigna el año del nombre del archivo y se registra el hecho. Adicionalmente se compara el año interno con el del nombre (validación V10).

### 7.8 Asignación de tipos de datos

| Grupo de columnas | Tipo en el Parquet | Tratamiento |
|---|---|---|
| Enteras: códigos de institución, sector, carácter, modalidad, niveles, CINE, SNIES, `AÑO`, `SEMESTRE` y columnas de conteo | Entero de 64 bits (admite nulos) | Si contienen decimales se conservan como decimales y se emite un aviso. Si contienen texto no numérico, se conservan como texto y se emite un aviso. |
| Códigos con marcadores de texto: `ID_AREA`, `ID_NUCLEO`, `ID_SEXO`, `CODIGO_DEL_DEPARTAMENTO_PROGRAMA`, `CODIGO_DEL_MUNICIPIO_PROGRAMA` | Texto en **todas** las poblaciones | Los valores como `Sin clasificar` o `Sin información` se conservan. Los códigos numéricos se escriben sin decimales (`1101`, no `1101.0`). |
| Columnas descriptivas | Texto | — |
| Otras columnas (no canónicas) | Texto | Se convierten a texto para evitar errores de escritura. |

Si una columna que debe ser numérica contiene texto en `AÑO`, `SEMESTRE`, `CODIGO_SNIES_DEL_PROGRAMA` o la columna de conteo, el valor se conserva y la validación V6 impide publicar la población: estas columnas son la llave temporal, la llave de programa y la medida; un texto en ellas invalidaría su uso.

Los artefactos de codificación (por ejemplo, el texto literal `<U+FEFF>2021`, caracteres invisibles o espacios duros) se eliminan únicamente para interpretar el número; el valor recuperado queda registrado en el log.

### 7.9 Validaciones por población

Se ejecutan después de concatenar y asignar tipos, y antes de escribir. Si alguna produce FALLO, la población no se publica y su Parquet previo permanece intacto.

| Código | Qué verifica | Resultado | Acción recomendada ante la observación |
|---|---|---|---|
| **V1 Filas** | Las filas finales no son menos que las leídas menos las filtradas. | FALLO | Indica pérdida de filas durante el procesamiento. Conserve el registro y escale al administrador técnico. |
| **V2 Años** | Los años presentes en los datos coinciden con los de los nombres de archivo y no hay filas sin `AÑO`. Si ningún archivo tiene año en el nombre, la cobertura no es verificable. | FALLO / WARNING | Revise los nombres de archivo y la columna `AÑO` de los archivos citados. |
| **V3 Conteo** | La columna de conteo existe y tiene al menos un valor en **cada** año. | FALLO | Probable encabezado de conteo nuevo sin equivalencia. Agregue el mapeo (11.2). |
| **V4 SNIES** | Todos los códigos SNIES de la salida son enteros positivos. | FALLO | Control de seguridad del filtro; si falla, escale al administrador técnico. |
| **V5 Columnas** | No hay nombres de columna duplicados. | FALLO | Escale al administrador técnico. |
| **V6 Tipos** | `AÑO`, `SEMESTRE`, `CODIGO_SNIES_DEL_PROGRAMA` y el conteo son numéricos. Otras columnas enteras que no lo son se informan como aviso. | FALLO / WARNING | Corrija en la fuente los valores de texto en las columnas indicadas. |
| **V7 Universal** | Están presentes todas las columnas universales (presentes en todos los períodos de la fuente). | WARNING | Revise si el archivo de origen omitió columnas. |
| **V8 Schema** | No hay columnas fuera del esquema canónico (excepto las registradas en `ACCEPTED_EXTRA_COLS`). | WARNING | Si es un renombre, agregue el mapeo (11.2); si es una columna legítima nueva, regístrela (11.3). |
| **V9 Cobertura** | Ninguna columna universal queda completamente vacía en un año. Si coincide con la aparición de una columna no canónica en ese año, se interpreta como renombre sin mapear. | FALLO / WARNING | En FALLO, agregue el mapeo indicado en el mensaje. En WARNING, verifique el archivo del año señalado. |
| **V10 Año-archivo** | El `AÑO` interno de cada archivo coincide con el año de su nombre. Si más de la mitad de las filas de un archivo difiere, el archivo está mal nombrado o es incorrecto. | FALLO / WARNING | Corrija el nombre o reemplace el archivo. Con diferencias aisladas (WARNING), los valores se conservan. |

### 7.10 Escritura atómica

Cada Parquet se escribe primero en un archivo temporal (`<nombre>.parquet.tmp`) y se reemplaza al finalizar. Con ello:

- Un fallo durante la escritura no corrompe ni trunca el archivo anterior.
- Si el archivo de destino está abierto en otro programa, el reemplazo falla con un mensaje de permiso denegado y el archivo previo permanece intacto.
- El temporal se elimina siempre, incluso tras una cancelación.

Formato de salida: Parquet con compresión Snappy.

### 7.11 Consolidación

Tras procesar las poblaciones (salvo `--dry-run`), la herramienta:

1. Lee los cinco Parquets de `Salidas`. Si falta alguno, omite la consolidación y lo informa.
2. Informa las columnas presentes solo en algunos grupos (las columnas de conteo son parciales por diseño y no se reportan).
3. Convierte a texto las columnas que son texto en un grupo y de otro tipo en otro (aviso).
4. Concatena las tablas unificando anchos numéricos y tipos de texto.
5. Ejecuta las validaciones del consolidado: **V-Filas** (las filas equivalen a la suma de los Parquets; FALLO), **V-Tipos** (tipos coherentes con el esquema; WARNING) y **V-Poblacion** (están las cinco poblaciones; FALLO).
6. Escribe `Consolidado.parquet` de forma atómica.

Si una población falló en la misma ejecución, el consolidado se genera con su versión anterior del Parquet y se emite un aviso.

### 7.12 Registro de ejecución

- Archivo: `Logs/etl_AAAA-MM-DD_HH-MM-SS.log` (UTF-8). Formato de línea: `HH:MM:SS NIVEL mensaje`.
- Contenido: comando ejecutado, versiones de Python y pandas, detalle de filtrado por archivo, conversiones de columna, resultado de **todas** las validaciones, resumen por población, resumen global y totales.
- Retención: se conservan los diez registros más recientes. El criterio de antigüedad se obtiene de la fecha y hora del nombre.
- Si no puede crearse la carpeta o el archivo de registro, la ejecución continúa solo con registro en consola.

### 7.13 Control de ejecución única

Al iniciar, la herramienta obtiene un bloqueo del sistema operativo sobre `Scripts/.etl_consolidacion.lock`. Si otra ejecución lo mantiene, la nueva ejecución se rechaza con código 1. El sistema operativo libera el bloqueo al terminar el proceso, incluso de forma anómala. El archivo se elimina al finalizar normalmente; si llegara a quedar un archivo residual vacío, no impide nuevas ejecuciones.

### 7.14 Cancelación

Ctrl+C cancela la ejecución con el mensaje `Ejecucion cancelada por el usuario (Ctrl+C).` y el código 130. Los archivos de salida existentes no se modifican y no quedan temporales ni bloqueos.

---

## 8. Flujos de uso

### 8.1 Ejecución completa

1. Complete la lista de verificación de la sección 4.4.
2. Ejecute `python Scripts\etl_consolidacion.py`.
3. Observe el avance de las cinco poblaciones. Cada una debe mostrar `✓ 10/10 OK` o, en su defecto, las observaciones.
4. Al finalizar, verifique el banner `PROCESO COMPLETADO` y el código de salida `0`.
5. Confirme en `Salidas` los seis archivos Parquet y revise los avisos del registro.

### 8.2 Incorporación de un nuevo año

1. Copie el archivo de cada población a su carpeta, con el año en el nombre (por ejemplo, `Estudiantes admitidos 2026.xlsx`).
2. Si dispone de un catálogo actualizado, reemplace `Fuentes/Programas.xlsx`.
3. Ejecute `python Scripts\etl_consolidacion.py --dry-run`.
4. Revise el resultado:
   - Todas las poblaciones con `✓ 10/10 OK`: continúe con el paso 5.
   - FALLO en `V3 Conteo` o `V9 Cobertura`: los encabezados del nuevo archivo no están mapeados. Aplique el procedimiento 11.2 y repita el paso 3.
   - WARNING en `V8 Schema`: revise las columnas nuevas (11.2 o 11.3).
5. Ejecute el proceso completo sin `--dry-run`.
6. Verifique que el consolidado incluya el nuevo año.

### 8.3 Reprocesar una sola población

1. Reemplace o corrija los archivos de la población.
2. Ejecute `python Scripts\etl_consolidacion.py --group "<población>"`.
3. El Parquet de la población y `Consolidado.parquet` se actualizan; los demás Parquets no se modifican.

### 8.4 Verificar sin escribir (simulación)

Ejecute con `--dry-run`. Se validan todas las poblaciones y se informa el estado, sin alterar `Salidas`. El consolidado no se genera.

### 8.5 Completar una ejecución incompleta

Si una ejecución anterior se interrumpió o falló en algunas poblaciones, corrija la causa y ejecute con `--resume`: solo se procesan las poblaciones sin Parquet y el consolidado se reconstruye. Las poblaciones omitidas no se revalidan; para reprocesarlas utilice `--group`.

### 8.6 Ejecución programada

Para el Programador de tareas de Windows, configure como programa `cmd.exe` y como argumentos:

```
/c python "<raíz>\Scripts\etl_consolidacion.py" > "<raíz>\Logs\salida_programada.txt" 2>&1
```

- Utilice la ruta completa de `python.exe` si el ejecutable no está en el `PATH` de la cuenta que ejecuta la tarea.
- La carpeta `Logs` debe existir antes de la primera ejecución programada (la herramienta la crea al ejecutarse, pero la redirección se resuelve antes); créela previamente o redirija a otra ubicación.
- El resultado de la tarea se evalúa con el código de salida (`0` = éxito).
- La salida redirigida conserva las tablas completas (sección 6.3).
- El archivo `Logs\etl_*.log` se genera igualmente en cada ejecución.
- Evite programar ejecuciones que puedan coincidir con una ejecución manual o con el uso de los Parquets desde Power BI.

### 8.7 Atender un FALLO de validación

1. Identifique la población y la validación en la tabla de observaciones.
2. Consulte la sección 7.9 para interpretar el mensaje y la acción recomendada.
3. Corrija la causa (archivo, nombre o mapeo).
4. Repita con `--group "<población>"` o con una ejecución completa.

El Parquet existente de la población afectada no se modifica mientras el fallo persista.

### 8.8 Actualizar el catálogo de programas

1. Reemplace `Fuentes/Programas.xlsx` por la versión actualizada, conservando la columna con `SNIES` y `PROGRAMA` en el encabezado.
2. Ejecute el proceso. Los avisos de códigos ausentes del catálogo deben disminuir en consecuencia.

El catálogo no altera los datos publicados; solo afecta a los avisos informativos.

### 8.9 Consumo de los resultados en Power BI

1. En Power BI Desktop, seleccione **Obtener datos** y el conector **Parquet**.
2. Seleccione `Consolidado.parquet` (todas las poblaciones) o el Parquet de una población.
3. Utilice `POBLACION` para filtrar el tipo de información y sume la columna de conteo correspondiente. En el consolidado cada fila tiene valor únicamente en la columna de conteo de su población.
4. Cierre o actualice el modelo antes de ejecutar de nuevo el proceso si Power BI mantiene los archivos abiertos.

---

## 9. Diccionario de datos

Las secciones 9.1 a 9.3 describen las 40 columnas de atributos, comunes a los cinco Parquets y al consolidado; la sección 9.4 describe `POBLACION` (también común) y las columnas de conteo. Cada Parquet por población contiene las 40 columnas de atributos, `POBLACION` y su columna de conteo (42 columnas); el consolidado contiene las 40, `POBLACION` y las cinco columnas de conteo (46 columnas). Los tipos corresponden a los almacenados en los archivos de salida (`entero` = 64 bits, `texto` = cadena de caracteres).

### 9.1 Institución de educación superior (IES)

| Columna | Tipo | Descripción |
|---|---|---|
| `CODIGO_DE_LA_INSTITUCION` | entero | Código SNIES de la institución. |
| `IES_PADRE` | texto | Código de la IES principal a la que está asociada la institución. |
| `INSTITUCION_DE_EDUCACION_SUPERIOR_IES` | texto | Nombre de la institución. |
| `TIPO_IES` | texto | Tipo de institución: `PRINCIPAL` o `SECCIONAL`. |
| `ID_SECTOR_IES` | entero | Código del sector (1: oficial; 2: privado). |
| `SECTOR_IES` | texto | Sector de la institución (`OFICIAL`, `PRIVADA` o `PRIVADO`, según el período). |
| `ID_CARACTER_IES` | entero | Código del carácter académico. |
| `CARACTER_IES` | texto | Carácter académico (universidad, institución universitaria o escuela tecnológica, institución tecnológica, institución técnica profesional). |
| `CODIGO_DEL_DEPARTAMENTO_IES` | entero | Código del departamento de domicilio. |
| `DEPARTAMENTO_DE_DOMICILIO_DE_LA_IES` | texto | Departamento de domicilio. |
| `CODIGO_DEL_MUNICIPIO_IES` | entero | Código del municipio de domicilio. |
| `MUNICIPIO_DE_DOMICILIO_DE_LA_IES` | texto | Municipio de domicilio. |
| `IES_ACREDITADA` | texto | Indicador de acreditación de la institución (`SI`, `NO`, `S`, `N`). Disponible desde 2021; nulo en períodos anteriores. |

### 9.2 Programa académico

| Columna | Tipo | Descripción |
|---|---|---|
| `CODIGO_SNIES_DEL_PROGRAMA` | entero | Código SNIES del programa (entero positivo). |
| `PROGRAMA_ACADEMICO` | texto | Nombre del programa. |
| `PROGRAMA_ACREDITADO` | texto | Indicador de acreditación del programa (`SI`, `NO`, `S`, `N`). Disponible desde 2021; nulo en períodos anteriores. |
| `ID_NIVEL_ACADEMICO` | entero | Código del nivel académico. |
| `NIVEL_ACADEMICO` | texto | Nivel académico: `PREGRADO` o `POSGRADO`. |
| `ID_NIVEL_DE_FORMACION` | entero | Código del nivel de formación. |
| `NIVEL_DE_FORMACION` | texto | Nivel de formación (por ejemplo, especialización, maestría, doctorado, universitaria, tecnológica). La denominación varía entre períodos. |
| `ID_MODALIDAD` | entero | Código de la modalidad. |
| `MODALIDAD` | texto | Modalidad (presencial, distancia, virtual, entre otras). La denominación varía entre períodos. |
| `ID_AREA` | texto | Código del área de conocimiento. Puede contener `Sin clasificar`. |
| `AREA_DE_CONOCIMIENTO` | texto | Área de conocimiento. |
| `ID_NUCLEO` | texto | Código del núcleo básico del conocimiento. Puede contener códigos negativos y los marcadores `Sin clasificar` y `Sin información`. |
| `NUCLEO_BASICO_DEL_CONOCIMIENTO_NBC` | texto | Núcleo básico del conocimiento (NBC). |
| `ID_CINE_CAMPO_AMPLIO` | entero | Código CINE del campo amplio. Disponible desde 2019. |
| `DESC_CINE_CAMPO_AMPLIO` | texto | Descripción del campo amplio CINE. Disponible desde 2019. |
| `ID_CINE_CAMPO_ESPECIFICO` | entero | Código CINE del campo específico. Disponible desde 2019. |
| `DESC_CINE_CAMPO_ESPECIFICO` | texto | Descripción del campo específico CINE. Disponible desde 2019. |
| `ID_CINE_CAMPO_DETALLADO` | entero | Código CINE del campo detallado. Disponible desde 2019. |
| `DESC_CINE_CAMPO_DETALLADO` | texto | Descripción del campo detallado CINE. Disponible desde 2019. |
| `CODIGO_DEL_DEPARTAMENTO_PROGRAMA` | texto | Código del departamento de oferta del programa. |
| `DEPARTAMENTO_DE_OFERTA_DEL_PROGRAMA` | texto | Departamento de oferta del programa. |
| `CODIGO_DEL_MUNICIPIO_PROGRAMA` | texto | Código del municipio de oferta del programa. |
| `MUNICIPIO_DE_OFERTA_DEL_PROGRAMA` | texto | Municipio de oferta del programa. |

### 9.3 Estudiantes y período

| Columna | Tipo | Descripción |
|---|---|---|
| `ID_SEXO` | texto | Código del sexo. Puede contener el marcador `Sin información`. |
| `SEXO` | texto | Sexo, según la denominación de la fuente en cada período. |
| `AÑO` | entero | Año de referencia del registro. |
| `SEMESTRE` | entero | Semestre de referencia (1 o 2). |

### 9.4 Medida y clasificación

| Columna | Tipo | Descripción |
|---|---|---|
| `ADMITIDOS` | entero | Número de admitidos. Solo en admitidos y en el consolidado. |
| `INSCRITOS` | entero | Número de inscritos. Solo en inscritos y en el consolidado. |
| `MATRICULADOS_PRIMER_CURSO` | entero | Número de matriculados en primer curso. Solo en su población y en el consolidado. |
| `MATRICULADOS` | entero | Número de matriculados. Solo en matriculados y en el consolidado. |
| `GRADUADOS` | entero | Número de graduados. Solo en graduados y en el consolidado. |
| `POBLACION` | texto | Población a la que pertenece el registro (véase 2.2). |

Cada fila representa un registro agregado de la fuente: la combinación de atributos de institución, programa, sexo, año y semestre, con el número de estudiantes en la columna de conteo.

---

## 10. Reglas de tratamiento de datos

| Regla | Descripción | Ejemplo |
|---|---|---|
| Conservación de valores de la fuente | Los valores se conservan como fueron registrados. No se armonizan categorías entre períodos ni se anulan valores inválidos. | `SEXO` conserva `HOMBRE`, `MASCULINO`, `MUJER` y `FEMENINO`; `SECTOR_IES` conserva `PRIVADA` y `PRIVADO`. |
| Nulos | Solo la celda vacía es nula. | `N/A` permanece como el texto `N/A`. |
| Marcadores en columnas de código | Los valores no numéricos de las columnas de código se conservan como texto. | `Sin clasificar` en `ID_AREA`. |
| Códigos sin ceros a la izquierda | Los códigos numéricos se convierten a número y no conservan ceros a la izquierda. | El municipio `05001` se almacena como `5001`. |
| Códigos sin decimales | Los códigos numéricos almacenados como texto no incluyen decimales. | `1101`, no `1101.0`. |
| Texto normalizado | Columnas descriptivas en mayúsculas, sin tildes (se conserva la `Ñ`) y sin espacios redundantes. | `Institución` → `INSTITUCION`. |
| Artefactos de codificación | Se eliminan solo para interpretar números; el valor recuperado se registra en el log. | `<U+FEFF>2021` → `2021`. |
| Exclusión por SNIES inválido | Se excluyen las filas cuyo código SNIES no es un entero positivo. | Texto, vacío, `0`, negativos y decimales. |
| Año | Se utiliza la columna `AÑO`; si falta o está vacía, el año del nombre del archivo. | `Estudiantes admitidos 2025.xlsx` → 2025. |
| Columnas nuevas | Las columnas no canónicas se conservan al final con aviso. | Columna `SEXO_BIOLOGICO` nueva. |
| Columnas duplicadas | Se conserva la primera ocurrencia con aviso. | Dos columnas que se normalizan al mismo nombre. |
| Decimales en columnas enteras | La columna se conserva como decimal con aviso. | Un conteo con valor `10.5`. |

---

## 11. Administración y mantenimiento

### 11.1 Parámetros del script

Los parámetros se definen como constantes en `Scripts/etl_consolidacion.py`. La herramienta no utiliza variables de entorno ni archivos de configuración externos.

| Constante | Función | Valor vigente |
|---|---|---|
| `GROUPS` | Poblaciones: carpeta, archivo de salida, columna de conteo y etiqueta de `POBLACION`. | 5 poblaciones |
| `CANONICAL_ORDER` | Columnas del esquema y su orden de salida. | 41 columnas comunes |
| `UNIVERSAL_COLS` | Columnas presentes en todos los períodos (validaciones V7 y V9). | — |
| `LEGACY_MAP`, `CANONICAL_MAP` | Equivalencias de encabezados históricos al esquema canónico. | — |
| `ACCEPTED_EXTRA_COLS` | Columnas nuevas aceptadas fuera del esquema canónico. | Vacío |
| `INT64_COLS` | Columnas enteras. | — |
| `TEXT_PRESERVED_COLS` | Columnas de código almacenadas como texto en todas las poblaciones. | 5 columnas |
| `STRING_COLS` | Columnas de texto. | — |
| `MAX_LOG_FILES` | Registros de ejecución conservados. | 10 |
| `DEFAULT_WORKERS` | Hilos de lectura por defecto. | 4 |

Toda modificación debe validarse con `--dry-run` y, preferentemente, con `--base-dir` sobre una copia de los datos.

### 11.2 Incorporar una equivalencia de encabezado

Aplica cuando un archivo nuevo usa un nombre distinto para una columna existente. Síntomas: FALLO en `V3 Conteo` o `V9 Cobertura`, o aviso en `V8 Schema` con la sugerencia `<columna> -> posible: '<canónica>'`.

1. Identifique en el aviso (consola o registro) el nombre **normalizado** de la columna nueva; por ejemplo, el encabezado `ADMITIDOS 2026` se normaliza como `ADMITIDOS_2026`.
2. Abra `Scripts/etl_consolidacion.py` y agregue la equivalencia en `CANONICAL_MAP`, dentro del bloque correspondiente:

   ```python
   # Conteo — Admitidos
   "ADMITIDOS_2026": "ADMITIDOS",
   ```

3. Ejecute `--dry-run` y confirme que la población pasa las validaciones.
4. Ejecute el proceso completo.

### 11.3 Registrar una columna nueva legítima

Si la columna nueva no es un renombre sino información adicional que debe conservarse, agregue su nombre normalizado a `ACCEPTED_EXTRA_COLS`:

```python
ACCEPTED_EXTRA_COLS: set[str] = {"SEXO_BIOLOGICO"}
```

La columna se conserva al final de la tabla y deja de generar el aviso de `V8` y la detección de renombre de `V9`. Para incorporarla de forma permanente al esquema (orden y tipo) deben actualizarse además `CANONICAL_ORDER` y la constante de tipo correspondiente.

### 11.4 Actualización de dependencias

1. Cree una copia de los datos de entrada.
2. Actualice la dependencia en un entorno virtual independiente.
3. Ejecute el proceso con `--base-dir` apuntando a la copia.
4. Compare los Parquets resultantes con los vigentes (filas, esquema y contenido).
5. Si son idénticos, actualice `requirements.txt` con las versiones validadas.

### 11.5 Gestión de registros

Se conservan automáticamente los diez más recientes en `Logs`. Si requiere un historial mayor, copie los registros a otra ubicación o ajuste `MAX_LOG_FILES`.

### 11.6 Respaldo de resultados

Cada ejecución exitosa reemplaza los Parquets de `Salidas`. Si necesita conservar versiones anteriores, copie la carpeta antes de ejecutar.

### 11.7 Supervisión de ejecuciones programadas

Evalúe el código de salida de la tarea y revise el último archivo de `Logs`. Un código distinto de `0` exige revisar el mensaje `ERROR` correspondiente.

---

## 12. Limitaciones conocidas

| Limitación | Detalle |
|---|---|
| Formato de entrada | Solo archivos `.xlsx`; se lee la primera hoja y los encabezados deben estar en la fila 1. No se detecta automáticamente la fila de encabezados. |
| Año del archivo | Se obtiene del primer número de cuatro dígitos del nombre. Un nombre con otro número de cuatro dígitos antes del año produce un año incorrecto (se detecta mediante V10). |
| Unicidad por año | Solo un archivo por año y población. |
| Catálogo obligatorio | `Programas.xlsx` debe existir aunque su uso sea solo informativo. |
| Sin armonización de categorías | Las denominaciones de la fuente se conservan; una misma categoría puede aparecer con valores distintos en diferentes períodos. |
| Códigos | No conservan ceros a la izquierda. |
| Procesamiento completo | Cada ejecución reprocesa todos los archivos de las poblaciones seleccionadas; no existe procesamiento incremental por año. |
| `--resume` | No revalida los Parquets existentes. |
| Consolidado | Requiere los cinco Parquets en disco. |
| Plataforma | Validada en Windows. |
| Interfaz | Exclusivamente de línea de comandos. |
| Cancelación | En casos poco frecuentes la señal Ctrl+C puede no ser atendida de inmediato y el proceso concluye normalmente sin afectar los datos; repita la señal si desea cancelar. |

---

## 13. Buenas prácticas

- Ejecute `--dry-run` antes de incorporar datos nuevos.
- Mantenga un solo archivo por año y población, con el año en el nombre.
- Cierre Power BI y cualquier programa que use los Parquets antes de ejecutar.
- No modifique manualmente los archivos de `Salidas`; regenérelos con la herramienta.
- Revise los avisos del registro en cada ejecución, en particular V8 y V9.
- Corrija los errores en la fuente (Excel) en lugar de transformarlos en los resultados.
- Conserve copias de los archivos originales y, si lo requiere, de los Parquets previos.
- Valide cualquier cambio de configuración o de dependencias sobre una copia de los datos.
- Programe las ejecuciones fuera de los horarios de uso de los resultados.

---

## 14. Solución de problemas

### 14.1 Inicio y entorno

| Mensaje o síntoma | Causa | Solución |
|---|---|---|
| `La librería 'rich' no está instalada` | Falta una dependencia. | `python -m pip install -r requirements.txt`. |
| `python-calamine no disponible: lectura con openpyxl` | `python-calamine` no está instalado. | Instale las dependencias. La ejecución es válida, pero más lenta. |
| `ModuleNotFoundError` o error de importación | Dependencias ausentes o versión de Python no compatible. | Verifique `python --version` (3.12 o superior) e instale las dependencias. |
| `Ya hay otra ejecucion del ETL en curso` | Otra instancia mantiene el bloqueo. | Espere a que termine. Si no existe ninguna ejecución, verifique los procesos de Python activos. |
| `No se pudo crear el archivo de bloqueo` | Sin permisos de escritura en `Scripts`. | Otorgue permisos de escritura a la carpeta. |
| `--base-dir no existe o no es una carpeta` | Ruta inexistente. | Corrija la ruta. |
| `usage: ...` con código 2 | Argumento inválido. | Revise la sintaxis con `--help`. |

### 14.2 Datos de entrada

| Mensaje o síntoma | Causa | Solución |
|---|---|---|
| `No se encontro la carpeta de fuentes` | Falta la carpeta `Fuentes`. | Cree la carpeta y coloque `Programas.xlsx`. |
| `No se encontro 'Programas.xlsx'` o extensión incorrecta | Falta el catálogo o no es `.xlsx`. | Coloque `Programas.xlsx` en `Fuentes`. |
| `No se encontro columna con 'SNIES' y 'PROGRAMA'` | El catálogo no tiene la columna esperada. | Verifique los encabezados del catálogo. |
| `Validacion de estructura fallida: Carpeta no encontrada` | Falta una carpeta de población. | Cree la carpeta con el nombre exacto. |
| `Sin archivos .xlsx en: '<carpeta>'` | La carpeta está vacía. | Coloque los archivos de la población. |
| `N archivos para el año AAAA (se contaria dos veces)` | Archivos duplicados del mismo año. | Elimine o mueva el archivo sobrante. |
| `No se encontro ningun grupo con el nombre` | `--group` no coincide con ninguna población. | Use uno de los nombres listados en el mensaje. |
| `coincide con multiples grupos` | `--group` es ambiguo. | Use el nombre completo. |
| `Error procesando '<archivo>'` | Archivo dañado, sin columna SNIES o con encabezados fuera de la fila 1. | Revise el archivo; la población no se publica hasta corregirlo. |

### 14.3 Validaciones

| Mensaje | Causa | Solución |
|---|---|---|
| `V3 Conteo ... 100% NaN en año(s) [...]` | Encabezado de conteo sin equivalencia. | Procedimiento 11.2. |
| `V9 Cobertura ... posible renombre sin mapear` | Una columna cambió de nombre en un año. | Agregue el mapeo (11.2) o registre la columna (11.3). |
| `V9 Cobertura ... WARNING: columnas 100% NaN por año` | Columna vacía en un año sin explicación por renombre. | Verifique el archivo del año señalado. |
| `V10 Año-archivo ... FALLO` | El año interno no coincide con el del nombre. | Corrija el nombre o reemplace el archivo. |
| `V6 Tipos ... FALLO` | Texto en `AÑO`, `SEMESTRE`, código SNIES o conteo. | Corrija los valores en el Excel; el mensaje del registro indica columna y muestra. |
| `V2 Años ... FALLO` | Años faltantes, adicionales o filas sin `AÑO`. | Revise nombres de archivo y la columna `AÑO`. |
| `V8 Schema ... WARNING` | Columnas fuera del esquema. | Revise si son renombres (11.2) o columnas nuevas (11.3). |
| `Validaciones criticas fallidas en '<población>'` | Al menos una validación crítica falló. | Revise las líneas `FALLO` listadas bajo el mensaje. |
| `N programa(s) con codigo SNIES vacio` | Programas sin código SNIES en la fuente (filas excluidas). | Complete el código en el Excel; el aviso indica fila, programa e institución. |

### 14.4 Escritura de resultados

| Mensaje o síntoma | Causa | Solución |
|---|---|---|
| `FALLIDO — permiso denegado` | El Parquet está abierto en otro programa o no hay permisos. | Cierre Power BI, Excel u otro programa y repita. El archivo previo permanece intacto. |
| `Consolidacion omitida: faltan Parquets` | No existen los cinco Parquets. | Ejecute sin `--group`, o corrija las poblaciones fallidas. |
| `Consolidado se genera con la version anterior de: [...]` | Una población falló en esta ejecución. | Corrija la población y repita. |
| `Consolidado.parquet no se actualizo` | Falló la consolidación. | Revise el error `ERROR` previo en la consola y el registro. |
| Archivos `.tmp` en `Salidas` | Resto de una escritura interrumpida. | Se eliminan automáticamente al finalizar el proceso y se sobrescriben en la siguiente ejecución. |

### 14.5 Rendimiento

| Síntoma | Causa | Solución |
|---|---|---|
| Duración muy superior a 4 minutos | Lectura con `openpyxl`, antivirus o unidad de red lenta. | Verifique el motor (`Motor Excel:` al inicio), instale `python-calamine` y trabaje sobre disco local. |
| Consumo de memoria elevado | Lectura paralela de archivos grandes. | Reduzca los hilos con `--workers 2`, o a 1 si es necesario. |

---

## 15. Glosario

| Término | Definición |
|---|---|
| SNIES | Sistema Nacional de Información de la Educación Superior. |
| IES | Institución de educación superior. |
| ETL | Proceso de extracción, transformación y carga de datos. |
| Parquet | Formato de almacenamiento columnar comprimido, utilizado como salida. |
| Población | Cada tipo de información procesado: admitidos, inscritos, matriculados en primer curso, matriculados y graduados. |
| Columna de conteo | Columna que contiene el número de estudiantes de cada registro; una por población. |
| Consolidado | Archivo que reúne las cinco poblaciones. |
| Esquema canónico | Conjunto de nombres, orden y tipos de columnas definido para la salida. |
| Mapeo | Equivalencia entre un encabezado histórico y su nombre canónico. |
| Código SNIES del programa | Identificador numérico de un programa académico. |
| CINE | Clasificación Internacional Normalizada de la Educación. |
| NBC | Núcleo básico del conocimiento. |
| Artefacto de codificación | Secuencia espuria en un valor, como `<U+FEFF>` o caracteres invisibles. |
| Escritura atómica | Escritura en archivo temporal con reemplazo final, que evita archivos truncados. |
| Bloqueo de ejecución única | Mecanismo que impide dos ejecuciones simultáneas de la herramienta. |

---

## 16. Anexos

### Anexo A. Valores de referencia del conjunto de datos vigente (2014–2025)

Permiten contrastar el resultado de una ejecución completa. Varían al incorporar nuevos períodos o corregir archivos de origen.

| Población | Filas leídas | Filas filtradas | Filas finales | Columnas |
|---|---:|---:|---:|---:|
| Admitidos | 579,363 | 0 | 579,363 | 42 |
| Inscritos | 616,658 | 7,456 | 609,202 | 42 |
| Matriculados en primer curso | 549,909 | 0 | 549,909 | 42 |
| Matriculados | 846,018 | 0 | 846,018 | 42 |
| Graduados | 508,232 | 0 | 508,232 | 42 |
| **Total / Consolidado** | **3,100,180** | **7,456** | **3,092,724** | **46** |

Referencias de ejecución: 60 archivos procesados; 50 validaciones de población y 3 del consolidado exitosas; años 2014 a 2025; duración de 3 a 4 minutos con 4 hilos; pico de memoria física aproximado de 3.5 GB; tamaño total de salida cercano a 60 MB. Con el conjunto vigente se emite un aviso informativo por población sobre códigos SNIES ausentes del catálogo.

### Anexo B. Estructura de un registro de ejecución

```
HH:MM:SS INFO     Motor Excel: calamine (4 hilo(s))
HH:MM:SS INFO     Log de ejecucion: <raíz>\Logs\etl_AAAA-MM-DD_HH-MM-SS.log
HH:MM:SS INFO     Comando: Scripts/etl_consolidacion.py
HH:MM:SS INFO     Versiones: python 3.14.6, pandas 3.0.3
HH:MM:SS INFO     Programas.xlsx cargado: 32,214 codigos SNIES validos (columna: 'CODIGO_SNIES_DEL_PROGRAMA')
HH:MM:SS INFO     Estudiantes inscritos 2016.xlsx: 340 excluidos por SNIES invalido (de 42,764 filas): texto 340, vacio 0, cero 0, negativo 0, decimal 0
HH:MM:SS WARNING  12 codigo(s) SNIES no presentes en Programas.xlsx (5 archivo(s)). Muestra: [...]. Detalle por archivo en el log.
HH:MM:SS INFO     Estudiantes graduados — V1 Filas: OK
...
HH:MM:SS INFO     Estudiantes graduados — V10 Año-archivo: OK
HH:MM:SS INFO     Estudiantes graduados: 12 archivos, 508,232 leidas, 0 filtradas, 508,232 finales, 42 cols, 5.89 MB, 34.8s
HH:MM:SS INFO     Consolidado — V-Filas: OK
HH:MM:SS INFO     Consolidado: 3,092,724 filas, 46 cols, 29.38 MB, 9.4s
HH:MM:SS INFO     TOTAL: 60 archivos, 3,100,180 leidas, 7,456 filtradas, 3,092,724 finales, 29.38 MB, 210.5s
HH:MM:SS INFO     5/5 grupo(s) OK en 224.0s (3.7 min).
```

### Anexo C. Resumen de comportamiento ante fallos

| Situación | Parquet de la población | Otras poblaciones | Consolidado | Código de salida |
|---|---|---|---|---|
| Validación crítica fallida en una población | No se modifica | Se procesan | Se genera con la versión anterior (aviso) | 1 |
| Archivo de una población no procesable | No se modifica | Se procesan | Se genera con la versión anterior (aviso) | 1 |
| Parquet abierto en otro programa | No se modifica | Se procesan | Se genera con la versión anterior (aviso) | 1 |
| Falla la consolidación | Sin cambios | Sin cambios | No se modifica | 1 |
| Estructura de entrada inválida | No se procesa nada | — | — | 1 |
| Cancelación con Ctrl+C | No se modifica | Se detiene | No se modifica | 130 |
