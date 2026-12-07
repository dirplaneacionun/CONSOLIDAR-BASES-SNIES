# CONSOLIDAR-BASES-SNIES

Herramienta de extracción, transformación y carga (ETL) que consolida los archivos Excel anuales publicados por el Sistema Nacional de Información de la Educación Superior (SNIES) de Colombia en conjuntos de datos en formato Parquet, listos para su análisis y su consumo en herramientas de inteligencia de negocio como Power BI.

Documentación complementaria: [MANUAL.md](MANUAL.md) (guía operativa para usuarios y administradores).

---

## Tabla de contenido

1. [Propósito](#1-propósito)
2. [Capacidades](#2-capacidades)
3. [Arquitectura y flujo funcional](#3-arquitectura-y-flujo-funcional)
4. [Requisitos](#4-requisitos)
5. [Instalación](#5-instalación)
6. [Estructura del proyecto](#6-estructura-del-proyecto)
7. [Datos de entrada](#7-datos-de-entrada)
8. [Configuración](#8-configuración)
9. [Ejecución](#9-ejecución)
10. [Resultados](#10-resultados)
11. [Validaciones de integridad](#11-validaciones-de-integridad)
12. [Registro de ejecución](#12-registro-de-ejecución)
13. [Consideraciones operativas](#13-consideraciones-operativas)
14. [Solución de problemas](#14-solución-de-problemas)
15. [Preguntas frecuentes](#15-preguntas-frecuentes)

---

## 1. Propósito

El SNIES publica la información de la educación superior en archivos Excel independientes por población (admitidos, inscritos, matriculados en primer curso, matriculados y graduados) y por año. A lo largo de los períodos, los archivos presentan variaciones de formato: encabezados con nombres distintos, columnas que aparecen o desaparecen, códigos almacenados como texto o como número y artefactos de codificación.

La herramienta resuelve este problema mediante un proceso automatizado, repetible y auditable que:

- Unifica los 60 archivos Excel vigentes (5 poblaciones × 12 años, 2014–2025) bajo un esquema único de columnas y tipos de datos.
- Conserva los valores de la fuente tal como fueron registrados, sin armonizar categorías ni anular valores inválidos.
- Verifica la integridad del resultado antes de publicarlo y detiene la publicación cuando detecta una inconsistencia crítica.
- Entrega cinco archivos Parquet (uno por población) y un archivo `Consolidado.parquet` que reúne las cinco poblaciones.

## 2. Capacidades

| Capacidad | Descripción |
|---|---|
| Consolidación por población | Procesa en paralelo los archivos anuales de cada población y genera un Parquet por población. |
| Consolidado general | Reúne las cinco poblaciones en `Consolidado.parquet`, con una columna de conteo por población y la columna `POBLACION` como discriminador. |
| Normalización de encabezados | Convierte los encabezados a un formato uniforme (mayúsculas, sin tildes salvo la Ñ, separados por guion bajo) y los mapea al esquema canónico. |
| Normalización de valores de texto | Aplica mayúsculas, elimina tildes y espacios redundantes en las columnas descriptivas. Las columnas de código y los marcadores de la fuente se conservan sin modificación. |
| Filtrado de códigos SNIES inválidos | Excluye las filas cuyo código SNIES de programa no es un entero positivo (texto, vacío, cero, negativo o decimal) y registra el detalle de cada exclusión. |
| Conservación de valores fuente | Los valores no numéricos en columnas de código (por ejemplo, `Sin clasificar`) se conservan como texto; solo la celda vacía se considera nula. |
| Limpieza de artefactos de codificación | Recupera valores numéricos afectados por secuencias como `<U+FEFF>` o caracteres invisibles. |
| Validaciones de integridad | Ejecuta diez validaciones por población y tres sobre el consolidado antes de escribir cualquier archivo. |
| Escritura atómica | Escribe en un archivo temporal y lo reemplaza al finalizar; un fallo nunca deja un Parquet truncado o corrupto. |
| Aislamiento de fallos | El fallo de una población no impide procesar las demás ni altera su Parquet previo. |
| Ejecución única | Impide dos ejecuciones simultáneas mediante un bloqueo del sistema operativo. |
| Registro auditable | Cada ejecución genera un archivo de registro con el detalle completo; se conservan los diez más recientes. |
| Interfaz de consola | Barras de progreso, tablas de resumen, validaciones y avisos con códigos de color; salida legible también cuando se redirige a un archivo. |

## 3. Arquitectura y flujo funcional

La herramienta es un único script (`Scripts/etl_consolidacion.py`) organizado en etapas secuenciales por población, seguidas de una etapa de consolidación.

```
Fuentes/Programas.xlsx ──► Carga de códigos SNIES de referencia
                                      │
Estudiantes <población>/*.xlsx        ▼
        │              ┌─────────────────────────────────────────────┐
        └─────────────►│ Por cada población (5)                      │
                       │  Etapa 0   Recopilación de archivos         │
                       │  Etapas 1-4 (en paralelo, por archivo)      │
                       │     1  Lectura sin conversión de tipos      │
                       │     2  Filtrado de códigos SNIES inválidos  │
                       │     3  Normalización y mapeo de encabezados │
                       │        Normalización de valores de texto    │
                       │     4  Detección de columnas no canónicas   │
                       │        y verificación del año               │
                       │  Etapa 5   Concatenación                    │
                       │  Etapa 6   Asignación de tipos de datos     │
                       │  Etapa 7   Validaciones V1 a V10            │
                       │  Etapa 8   Escritura atómica del Parquet    │
                       └───────────────────────┬─────────────────────┘
                                               ▼
                       Salidas/Estudiantes <población>.parquet  (×5)
                                               │
                                               ▼
                       Consolidación: lectura de los 5 Parquets,
                       validaciones V-Filas / V-Tipos / V-Poblacion
                                               │
                                               ▼
                       Salidas/Consolidado.parquet
```

| Etapa | Descripción |
|---|---|
| Previa | Carga del catálogo `Programas.xlsx` y validación de la estructura de entrada: existencia de las carpetas, presencia de archivos `.xlsx` y un único archivo por año. Si falla, la ejecución se cancela antes de procesar datos. |
| 0 | Recopilación de los archivos de la población y extracción del año desde el nombre de cada archivo. |
| 1 | Lectura de cada archivo sin conversión automática de tipos. Solo la celda vacía se interpreta como nula; textos como `N/A` o `NULL` se conservan como valores. |
| 2 | Filtrado de filas con código SNIES inválido, con registro del motivo de cada exclusión. |
| 3 | Normalización de encabezados, mapeo al esquema canónico y normalización de valores de texto. |
| 4 | Identificación de columnas fuera del esquema canónico, inyección del año desde el nombre si el archivo no lo trae y comparación del año interno con el del nombre. |
| 5 | Concatenación de los archivos de la población. |
| 6 | Asignación de tipos de datos finales. |
| 7 | Validaciones V1 a V10. |
| 8 | Ordenamiento de columnas y escritura atómica del Parquet. |
| Consolidación | Lectura de los cinco Parquets, resolución de conflictos de tipo, validaciones del consolidado y escritura atómica de `Consolidado.parquet`. |

Principios de diseño:

- **Los datos fuente no se alteran en su contenido.** La herramienta limpia la forma (encabezados, mayúsculas, tildes, tipos) pero no recodifica categorías ni convierte valores inválidos en nulos.
- **No se publica información no validada.** Una validación crítica fallida cancela la escritura de la población afectada y deja intacto el Parquet existente.
- **El consolidado siempre refleja los Parquets en disco.** Se reconstruye en cada ejecución (salvo simulación) a partir de los cinco Parquets individuales.

## 4. Requisitos

### 4.1 Entorno

| Elemento | Requisito |
|---|---|
| Sistema operativo | Windows (plataforma de validación). El bloqueo de ejecución única incluye soporte para sistemas POSIX. |
| Python | 3.12 o superior (requisito de `numpy 2.5.1`). Validado con Python 3.14. |
| Memoria RAM | Se recomiendan 8 GB o más. En la ejecución completa de referencia el pico de memoria física fue de aproximadamente 3.5 GB. |
| Espacio en disco | Aproximadamente 60 MB para los Parquets de salida con el conjunto de datos vigente, más el espacio de los archivos de entrada. |
| Permisos | Lectura sobre las carpetas de entrada; escritura sobre `Salidas`, `Logs` y la carpeta `Scripts` (archivo de bloqueo temporal). |

### 4.2 Dependencias

Definidas en [requirements.txt](requirements.txt).

| Paquete | Versión | Función |
|---|---|---|
| `pandas` | `>=3.0.3,<3.1` (validado con 3.0.3, 3.0.5 y 3.0.6) | Lectura de Excel, transformación y escritura de Parquet. |
| `numpy` | `2.5.1` | Dependencia de pandas. |
| `pyarrow` | `25.0.1` | Motor de lectura y escritura de Parquet y concatenación de tablas. |
| `python-calamine` | `0.8.2` | Motor principal de lectura de Excel (rápido y apto para hilos). |
| `openpyxl` | `3.1.5` | Motor de respaldo si `python-calamine` no está disponible. |
| `rich` | `15.0.0` | Interfaz de consola: registro, barras de progreso y tablas. |

## 5. Instalación

1. Ubique la carpeta del proyecto, por ejemplo `C:\Users\<usuario>\Desktop\CONSOLIDAR-BASES-SNIES`.
2. (Recomendado) Cree y active un entorno virtual:

   ```powershell
   cd "C:\Users\<usuario>\Desktop\CONSOLIDAR-BASES-SNIES"
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

3. Instale las dependencias:

   ```powershell
   python -m pip install -r requirements.txt
   ```

4. Verifique la instalación:

   ```powershell
   python -m pip check
   python Scripts\etl_consolidacion.py --help
   ```

   `pip check` debe informar `No broken requirements found` y el comando de ayuda debe mostrar las opciones disponibles.

Antes de actualizar cualquier dependencia, ejecute el proceso con `--base-dir` sobre una copia de los datos y compare los Parquets resultantes con los vigentes.

## 6. Estructura del proyecto

```
CONSOLIDAR-BASES-SNIES/
├── Estudiantes admitidos/                      Archivos anuales de admitidos
├── Estudiantes inscritos/                      Archivos anuales de inscritos
├── Estudiantes matriculados en primer curso/   Archivos anuales de matriculados en primer curso
├── Estudiantes matriculados/                   Archivos anuales de matriculados
├── Estudiantes graduados/                      Archivos anuales de graduados
├── Fuentes/
│   └── Programas.xlsx                          Catálogo de códigos SNIES de referencia
├── Salidas/                                    Parquets generados (se crea automáticamente)
├── Logs/                                       Registros de ejecución (se crea automáticamente)
├── Scripts/
│   └── etl_consolidacion.py                    Script de la herramienta
├── requirements.txt                            Dependencias
├── README.md                                   Esta documentación
└── MANUAL.md                                   Guía operativa
```

Elementos transitorios que la herramienta crea y elimina por sí misma: `Scripts/.etl_consolidacion.lock` (bloqueo de ejecución única) y `Salidas/*.tmp` (escritura atómica).

Por defecto, la raíz del proyecto es la carpeta que contiene `Scripts`. Puede modificarse con la opción `--base-dir`.

## 7. Datos de entrada

### 7.1 Archivos por población

Los archivos de las cinco poblaciones se descargan de las bases consolidadas del SNIES: <https://snies.mineducacion.gov.co/portal/ESTADISTICAS/Bases-consolidadas/>. Después de descargarlos se preparan manualmente: se conserva únicamente la tabla de datos y se renombra la hoja según su tipo (`Admitidos`, `Inscritos`, `Primer curso`, `Matriculados` o `Graduados`).

Cada población dispone de una carpeta con un archivo `.xlsx` por año. Condiciones que la herramienta exige:

| Condición | Detalle |
|---|---|
| Nombre de carpeta | Debe coincidir exactamente con el nombre de la población (sección 6). |
| Nombre de archivo | Debe contener el año como número de cuatro dígitos (por ejemplo, `Estudiantes admitidos 2025.xlsx`). Se toma el primer número de cuatro dígitos del nombre. |
| Un archivo por año | Dos archivos del mismo año en una carpeta cancelan la ejecución para evitar duplicar información. |
| Estructura interna | Se lee la primera hoja del libro; la fila 1 debe contener los encabezados. |
| Columna SNIES | Debe existir una columna cuyo encabezado contenga la palabra `SNIES`. |
| Archivos temporales | Los archivos que inician con `~$` (temporales de Excel) se ignoran. |

### 7.2 Catálogo de programas

`Fuentes/Programas.xlsx` es el documento de salida generado por la herramienta ETL-PROGRAMAS-SNIES ([repositorio](https://github.com/dirplaneacionun/ETL-PROGRAMAS-SNIES)). Es obligatorio. Debe contener una columna cuyo encabezado incluya las palabras `SNIES` y `PROGRAMA` (por ejemplo, `CODIGO_SNIES_DEL_PROGRAMA`). El catálogo se utiliza únicamente para emitir un aviso informativo cuando un código SNIES presente en los datos no figura en el catálogo; **esas filas se conservan**.

## 8. Configuración

### 8.1 Opciones de línea de comandos

| Opción | Descripción | Valor por defecto |
|---|---|---|
| `--base-dir RUTA` | Directorio raíz del proyecto. Debe existir. | Carpeta que contiene `Scripts` |
| `--group NOMBRE` | Procesa solo una población. Acepta el nombre completo, el nombre sin distinguir mayúsculas o un fragmento único. | Todas las poblaciones |
| `--dry-run` | Ejecuta lectura, transformación y validaciones sin escribir ningún Parquet y omite la consolidación. | Desactivado |
| `--resume` | Omite las poblaciones cuyo Parquet de salida ya existe. | Desactivado |
| `--workers N` | Número de hilos para leer archivos Excel en paralelo (entero ≥ 1). | 4 con `python-calamine`; 1 con `openpyxl` |
| `--log-level NIVEL` | Nivel mínimo de registro: `DEBUG`, `INFO`, `WARNING` o `ERROR`. | `INFO` |
| `-h`, `--help` | Muestra la ayuda. | — |

La herramienta **no utiliza variables de entorno**.

### 8.2 Parámetros internos

Los siguientes parámetros se definen como constantes en la sección de configuración del script y rara vez requieren cambios. Su uso se detalla en el [MANUAL.md](MANUAL.md).

| Constante | Función |
|---|---|
| `GROUPS` | Definición de las poblaciones: carpeta, archivo de salida, columna de conteo y etiqueta de `POBLACION`. |
| `CANONICAL_ORDER` | Orden y nombres de las columnas del esquema de salida. |
| `CANONICAL_MAP`, `LEGACY_MAP` | Equivalencias entre encabezados históricos y nombres canónicos. |
| `ACCEPTED_EXTRA_COLS` | Columnas nuevas legítimas que no deben reportarse como desviación de esquema. |
| `INT64_COLS`, `TEXT_PRESERVED_COLS`, `STRING_COLS` | Tipo de dato asignado a cada columna. |
| `MAX_LOG_FILES` | Cantidad de registros de ejecución conservados (10). |
| `DEFAULT_WORKERS` | Hilos de lectura por defecto (4). |

## 9. Ejecución

Desde la raíz del proyecto:

```powershell
# Ejecución completa
python Scripts\etl_consolidacion.py

# Una sola población
python Scripts\etl_consolidacion.py --group "Estudiantes graduados"

# Simulación sin escritura de archivos
python Scripts\etl_consolidacion.py --dry-run

# Omitir poblaciones con Parquet existente
python Scripts\etl_consolidacion.py --resume

# Proyecto ubicado en otra ruta
python Scripts\etl_consolidacion.py --base-dir "D:\Datos\SNIES"
```

### Códigos de salida

| Código | Significado |
|---|---|
| `0` | Proceso completado sin errores. |
| `1` | Al menos una población o el consolidado fallaron, o se produjo un error fatal (ruta inválida, estructura de entrada incorrecta, ejecución simultánea). |
| `2` | Argumentos de línea de comandos inválidos. |
| `130` | Ejecución cancelada por el usuario (Ctrl+C). |

### Ejecución desatendida

El script admite la redirección de la salida a un archivo (por ejemplo, desde el Programador de tareas de Windows). En ese caso utiliza codificación UTF-8 y un ancho de consola fijo de 140 columnas para conservar íntegras las tablas. El código de salida permite evaluar el resultado de la tarea.

## 10. Resultados

### 10.1 Archivos generados en `Salidas/`

| Archivo | Contenido |
|---|---|
| `Estudiantes admitidos.parquet` | Registros de admitidos. Columna de conteo: `ADMITIDOS`. |
| `Estudiantes inscritos.parquet` | Registros de inscritos. Columna de conteo: `INSCRITOS`. |
| `Estudiantes matriculados en primer curso.parquet` | Registros de matriculados en primer curso. Columna de conteo: `MATRICULADOS_PRIMER_CURSO`. |
| `Estudiantes matriculados.parquet` | Registros de matriculados. Columna de conteo: `MATRICULADOS`. |
| `Estudiantes graduados.parquet` | Registros de graduados. Columna de conteo: `GRADUADOS`. |
| `Consolidado.parquet` | Unión de las cinco poblaciones. |

Formato: Parquet con compresión Snappy.

### 10.2 Esquema

- Cada Parquet por población contiene **42 columnas**: 41 columnas comunes más la columna de conteo de la población.
- `Consolidado.parquet` contiene **46 columnas**: las 41 comunes y las cinco columnas de conteo. Cada fila tiene valor únicamente en la columna de conteo de su población; la columna `POBLACION` identifica a cuál pertenece.
- Los códigos numéricos se almacenan como enteros; las columnas descriptivas, como texto. Cinco columnas de código (`ID_AREA`, `ID_NUCLEO`, `ID_SEXO`, `CODIGO_DEL_DEPARTAMENTO_PROGRAMA`, `CODIGO_DEL_MUNICIPIO_PROGRAMA`) se almacenan como texto porque la fuente incluye marcadores como `Sin clasificar` o `Sin información`.

El diccionario completo de columnas se encuentra en el [MANUAL.md](MANUAL.md#9-diccionario-de-datos).

## 11. Validaciones de integridad

Todas las validaciones se ejecutan antes de escribir. Un resultado `FALLO` cancela la publicación de la población (o del consolidado); un resultado `WARNING` se informa sin detener el proceso.

| Validación | Verifica | Severidad |
|---|---|---|
| V1 Filas | Las filas finales no son menores que las leídas menos las filtradas. | FALLO |
| V2 Años | Los años de los datos coinciden con los de los nombres de archivo y no existen filas sin año. | FALLO |
| V3 Conteo | La columna de conteo existe y tiene datos en cada año. | FALLO |
| V4 SNIES | Todos los códigos SNIES de salida son enteros positivos. | FALLO |
| V5 Columnas | No existen columnas duplicadas. | FALLO |
| V6 Tipos | `AÑO`, `SEMESTRE`, `CODIGO_SNIES_DEL_PROGRAMA` y el conteo son numéricos. Otras columnas enteras con tipo distinto generan aviso. | FALLO / WARNING |
| V7 Universal | Están presentes todas las columnas universales. | WARNING |
| V8 Schema | No hay columnas fuera del esquema canónico. | WARNING |
| V9 Cobertura | Ninguna columna queda vacía en un año completo. Si coincide con la aparición de una columna nueva (probable renombre sin mapear), se considera fallo. | FALLO / WARNING |
| V10 Año-archivo | El año interno de cada archivo coincide con el de su nombre. | FALLO / WARNING |
| V-Filas (consolidado) | Las filas del consolidado equivalen a la suma de los Parquets. | FALLO |
| V-Tipos (consolidado) | Tipos de columna coherentes con el esquema. | WARNING |
| V-Poblacion (consolidado) | Están presentes las cinco poblaciones. | FALLO |

## 12. Registro de ejecución

- Cada ejecución crea un archivo `Logs/etl_AAAA-MM-DD_HH-MM-SS.log` (codificación UTF-8).
- Contiene el comando ejecutado, las versiones de Python y pandas, el detalle de filtrado por archivo, las conversiones de columnas, el resultado de todas las validaciones (incluidas las exitosas) y los resúmenes por población y global.
- Se conservan los diez registros más recientes; los anteriores se eliminan automáticamente.
- El nivel `--log-level` determina qué mensajes se escriben tanto en consola como en el archivo.
- Si no puede crearse la carpeta o el archivo de registro, la ejecución continúa con registro solo en consola y emite un aviso.

## 13. Consideraciones operativas

| Aspecto | Comportamiento |
|---|---|
| Rendimiento | La ejecución completa (60 archivos, aproximadamente 3.1 millones de filas) tarda entre 3 y 4 minutos con 4 hilos. |
| Memoria | Pico de memoria física aproximado de 3.5 GB en la ejecución completa. |
| Ejecución única | Una segunda ejecución simultánea se rechaza con un mensaje claro. El bloqueo es global por instalación, independientemente de `--base-dir`, y se libera al finalizar. |
| Archivos en uso | Si otro programa (Power BI, Excel) mantiene abierto un Parquet de salida, su reemplazo falla con un mensaje de permiso denegado; el archivo previo permanece intacto. Cierre el programa y repita. |
| Fallo de una población | Las demás se procesan; el consolidado se genera con la versión anterior del Parquet fallido y se emite un aviso; el código de salida es 1. |
| Cancelación | Con Ctrl+C la ejecución se detiene con código 130 sin dejar archivos temporales. Los Parquets existentes no se modifican. |
| Archivos de entrada | Son de solo lectura para la herramienta; nunca se modifican. |
| Nuevos períodos | Agregue el archivo del nuevo año a cada carpeta con el año en el nombre y ejecute. Si los encabezados cambian, V3 o V9 detendrán la publicación indicando el mapeo requerido (véase el manual). |

## 14. Solución de problemas

| Mensaje o síntoma | Causa probable | Acción |
|---|---|---|
| `Ya hay otra ejecucion del ETL en curso` | Existe otra instancia en ejecución. | Espere a que finalice o cierre el proceso activo. |
| `--base-dir no existe o no es una carpeta` | Ruta incorrecta. | Verifique la ruta indicada. |
| `No se encontro la carpeta de fuentes` / `No se encontro 'Programas.xlsx'` | Falta la carpeta `Fuentes` o el catálogo, o tiene extensión distinta de `.xlsx`. | Coloque `Programas.xlsx` en `Fuentes`. |
| `No se encontro columna con 'SNIES' y 'PROGRAMA'` | El catálogo no contiene la columna esperada. | Verifique los encabezados del catálogo. |
| `Validacion de estructura fallida` | Falta una carpeta, está vacía o contiene dos archivos del mismo año. | Corrija la estructura indicada en el mensaje. |
| `No se encontro ningun grupo` / `coincide con multiples grupos` | `--group` no identifica una única población. | Use el nombre completo, por ejemplo `"Estudiantes matriculados"`. |
| `permiso denegado` | Un Parquet de salida está abierto en otro programa o no hay permisos de escritura. | Cierre el programa que lo usa y repita la ejecución. |
| `V3 Conteo ... FALLO` | Encabezado de conteo nuevo sin equivalencia en `CANONICAL_MAP`. | Agregue la equivalencia (véase el manual). |
| `V9 Cobertura ... FALLO` | Posible renombre de una columna sin mapear. | Agregue el mapeo o registre la columna en `ACCEPTED_EXTRA_COLS`. |
| `V10 Año-archivo ... FALLO` | El archivo contiene datos de un año distinto al de su nombre. | Corrija el nombre o reemplace el archivo. |
| `V6 Tipos ... FALLO` | Texto en `AÑO`, `SEMESTRE`, código SNIES o conteo. | Corrija el valor en el Excel de origen. |
| `Error procesando '<archivo>'` | Archivo dañado, sin columna SNIES o con encabezados fuera de la fila 1. | Revise el archivo indicado. |
| `python-calamine no disponible` | El paquete no está instalado. | Ejecute `python -m pip install -r requirements.txt`. |
| `La librería 'rich' no está instalada` | Falta una dependencia. | Ejecute `python -m pip install -r requirements.txt`. |

La guía ampliada se encuentra en el [MANUAL.md](MANUAL.md#14-solución-de-problemas).

## 15. Preguntas frecuentes

**¿La herramienta modifica los archivos Excel de origen?**
No. Los archivos de entrada se leen en modo de solo lectura.

**¿Por qué algunas filas se excluyen?**
Porque su código SNIES de programa no es un entero positivo. El archivo de registro detalla, por archivo, cuántas filas se excluyeron por texto, vacío, cero, negativo o decimal.

**¿Por qué una misma categoría aparece con valores distintos (por ejemplo, `MASCULINO` y `HOMBRE`)?**
La herramienta conserva los valores de la fuente y no armoniza categorías entre períodos. La armonización, si se requiere, debe realizarse en la capa de análisis.

**¿Por qué el código de municipio `05001` aparece como `5001`?**
Los códigos se convierten a valores numéricos y no conservan ceros a la izquierda.

**¿Por qué `IES_ACREDITADA` y los campos CINE tienen valores nulos?**
Esas columnas existen únicamente en algunos períodos de la fuente (CINE desde 2019; acreditación desde 2021). En los demás años permanecen vacías.

**¿Los avisos de "códigos SNIES no presentes en Programas.xlsx" afectan el resultado?**
No. Son informativos; las filas correspondientes se conservan.

**¿Cómo reprocesar una sola población?**
Con `--group`. El consolidado se reconstruye automáticamente con los cinco Parquets en disco.

**¿Puedo programar la ejecución?**
Sí. Utilice el código de salida para evaluar el resultado y redirija la salida a un archivo si requiere conservarla.
