# Cartas de futuro

Para imaginar futuros regenerativos y los objetos que los harán posibles.

36 cartas para imaginar futuros y diseñar los objetos que tendrían sentido en ellos. Cada carta es un fenómeno
(un cambio en el mundo), escrito en neutro: si es una amenaza o una oportunidad, y para quién, lo decide quien juega.

**Jugar en el navegador:** abre `index.html` (o la página publicada de este repositorio).
**Imprimir:** `Cartas_futuro.pdf` (A4 apaisado, cartas a tamaño real de 63 × 88 mm).

## Cómo son las cartas

| | Tendencia | Emergente | Ruptura |
|---|---|---|---|
| Qué es | Ya está pasando y seguirá | Hoy existe en pequeño | Poco probable, lo cambia todo |
| En el cono de futuros | probable | plausible | posible |
| En la tirada | el problema | la palanca | la sacudida |

- **Color y banda** = tipo (tendencia, emergente, ruptura). Se juega con tres montones, uno por color.
- **Símbolo de la esquina y pie** = ámbito: Planeta y vida · Sociedad · Técnica y materia.
- **Dorso**: los símbolos del montón y su tipo.

## Cómo se juega

Se roba una carta de cada montón y se diseña **el objeto que usa la emergente (la palanca) contra la tendencia
(el problema), en el mundo de la ruptura (la sacudida)**. Se puede cambiar una carta, una sola vez.

Otras maneras: **Palanca** (tendencia + emergente) y **Sacudida** (emergente + ruptura). En el tirador se puede
pedir que las cartas sean de ámbitos distintos, de cualquier ámbito o de uno solo.

Preguntas para cada tirada: ¿amenaza u oportunidad? ¿Para quién? ¿Qué deja mejor el objeto, y para quién?

## Regenerar las cartas

El contenido está en `fuente/cartas.yaml`. Con Python 3.12:

```
pip install python-pptx pyyaml pillow lxml
python fuente/cartas.py
```

Genera `fuente/salida/Cartas_futuro.pptx` y `fuente/salida/tirador.html`. Con Windows y PowerPoint, además, una
vista previa en `fuente/revision/` (necesita `pip install pywin32`). Los símbolos son vectores dibujados en
`cartas.py`; se editan también directamente en PowerPoint.

## Créditos y licencia

Desarrollado por Grata – Associació Cultural, Social i Educativa per al Bé Comú.

Licencia Creative Commons Atribución-CompartirIgual 4.0: se puede copiar, adaptar y compartir citando a Grata y con la misma licencia. Texto completo de la licencia: https://creativecommons.org/licenses/by-sa/4.0/deed.es
