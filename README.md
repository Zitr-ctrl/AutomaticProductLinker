# Vinculador de Productos LOLFAR - SIGACT

Sistema automatizado para vincular productos de la base de datos LOLFAR (Farmacia Bolívar) con los códigos correspondientes en la base de datos SIGACT.

## Descripción

Este script permite cruzar información entre dos bases de datos de productos farmacéuticos, identificando coincidencias basándose en tres criterios estrictos:

1. **Nombre del producto** (con fuzzy matching para variaciones menores)
2. **Laboratorio** (debe coincidir exactamente)
3. **Medida/Concentración** (debe coincidir exactamente)

## Requisitos

- Python 3.8 o superior
- Librerías requeridas:
  ```
  pandas
  openpyxl
  ```

## Instalación

1. Clonar o descargar el proyecto
2. Instalar dependencias:
   ```bash
   pip install pandas openpyxl
   ```

## Estructura de Carpetas

```
proyecto/
│
├── app.py                          # Script principal
├── README.md                       # Esta documentación
│
├── excel/                          # Carpeta con archivos de entrada
│   ├── BASE LOLFAR - FARMACIA BOLIVAR.xlsx
│   └── BASE SIGACT.xlsx
│
└── result/                         # Carpeta con archivos de salida
    └── BASE_LOLFAR_CON_SIGACT.xlsx
```

## Configuración

Editar las siguientes variables al inicio del archivo `app.py` según sea necesario:

```python
ARCHIVO_LOLFAR = "excel/BASE LOLFAR - FARMACIA BOLIVAR.xlsx"
ARCHIVO_SIGACT = "excel/BASE SIGACT.xlsx"
ARCHIVO_SALIDA = "result/BASE_LOLFAR_CON_SIGACT.xlsx"

# Umbral de similitud para fuzzy matching (0.75 = 75%)
UMBRAL_SIMILITUD = 0.75
```

## Uso

1. Colocar los archivos Excel en la carpeta `excel/`
2. Ejecutar el script:
   ```bash
   python app.py
   ```
3. El resultado se guardará en `result/BASE_LOLFAR_CON_SIGACT.xlsx`

## Columnas Requeridas

### BASE LOLFAR
| Columna | Descripción |
|---------|-------------|
| `DESPRO` | Nombre del producto |
| `LABORATORIO` | Código del laboratorio |
| `CODIGO SIGACT` | Columna donde se escribirá el código vinculado |

### BASE SIGACT
| Columna | Descripción |
|---------|-------------|
| `Codigo` | Código único del producto en SIGACT |
| `Nombre` | Nombre del producto |
| `Labor_1` | Código del laboratorio |

## Algoritmo de Vinculación

El script utiliza un proceso de dos fases:

### Fase 1: Match Exacto
Busca coincidencia exacta del nombre normalizado + laboratorio + medida.

### Fase 2: Fuzzy Match
Si no hay match exacto, busca productos con:
- Mismo nombre base (primera palabra)
- Mismo laboratorio
- Misma medida/concentración
- Similitud de nombre ≥ 75%

### Normalización de Nombres
El script normaliza los nombres aplicando las siguientes transformaciones:
- `SOL-INY` → `AMP`
- `COM-REC` → `COM`
- `AMP-INY` → `AMP`
- `SOL-ORAL` → `JBE`
- Elimina espacios, guiones y barras

### Normalización de Medidas
- `CC` se considera equivalente a `ML`
- `G` se considera equivalente a `GR`
- Compara valores numéricos con tolerancia mínima

## Ejemplo de Ejecución

```
============================================================
VINCULADOR DE PRODUCTOS LOLFAR - SIGACT
(ESTRICTO: NOMBRE + LABORATORIO + MEDIDA)
============================================================

Cargando excel/BASE SIGACT.xlsx...
  -> 114918 productos cargados

Creando índices de búsqueda...
  -> 11410 combinaciones indexadas

Cargando excel/BASE LOLFAR - FARMACIA BOLIVAR.xlsx (preservando formato)...
  -> Columna DESPRO: 2
  -> Columna LABORATORIO: 4
  -> Columna CODIGO SIGACT: 85
  -> Total filas: 15049

Procesando productos...
  -> Progreso: 3000/15049
  -> Progreso: 6000/15049
  -> Progreso: 9000/15049
  -> Progreso: 12000/15049
  -> Progreso: 15000/15049

============================================================
RESUMEN DE VINCULACIÓN
============================================================
Total productos:              15,049
Match exacto (nombre+lab+med): 3,200 (21.3%)
Match fuzzy (nombre+lab+med):  4,500 (29.9%)
Sin laboratorio en LOLFAR:       150 (1.0%)
Sin coincidencia:              7,199 (47.8%)
------------------------------------------------------------
TOTAL VINCULADOS:              7,700 (51.2%)
============================================================

Guardando en 'result/BASE_LOLFAR_CON_SIGACT.xlsx'...
¡Archivo guardado exitosamente!

¡Proceso completado!
```

## Notas Importantes

1. **El archivo original no se modifica** - Se crea una copia con los códigos vinculados
2. **Se preserva el formato** - Colores, estilos y estructura del Excel original se mantienen
3. **Criterios estrictos** - Solo se vinculan productos que coinciden en nombre, laboratorio Y medida
4. **Sin fallback** - Si no hay coincidencia exacta en los tres criterios, el producto queda sin vincular

## Solución de Problemas

### Error: No se encontró el archivo
Verificar que los nombres de los archivos coincidan exactamente con la configuración, incluyendo espacios.

### Pocos productos vinculados
- Verificar que los códigos de laboratorio coincidan entre ambas bases
- Revisar que los formatos de medida sean compatibles
- Considerar ajustar el `UMBRAL_SIMILITUD` (no recomendado bajar de 0.70)

### El script es muy lento
- Normal para bases de datos grandes (>100,000 productos)
- El proceso puede tomar 1-3 minutos dependiendo del tamaño

## Autor

Desarrollado para Farmacia Bolívar - Sistema de vinculación de inventarios.

## Versión

v5.0 - Incluye validación estricta de medidas y concentraciones.