# Edificio desde plantas DXF — extensión para IngeTrazo

Genera en [IngeTrazo](https://ingetrazo.com) el modelo 3D de un edificio a
partir de **un archivo DXF** en el que cada planta está definida como
**bloque**, con muros, puertas y ventanas paramétricas, forjados, falsos
techos, suelos, escaleras, mobiliario y mediciones.

**Versión actual: 0.11.1** (constante `VERSION` en `edificio_plantas_dxf.py`).

## Cómo se dibuja el DXF

- Cada planta es un **bloque**; el punto base de todos los bloques es el
  punto común de replanteo (se coloca en el origen de IngeTrazo).
- **Contorno** (capa `A-MURO EXTERIOR`): polilínea cerrada por la cara
  exterior del edificio.
- **Recintos** (capa `A-RECINTOS`): una polilínea cerrada por recinto, por la
  cara interior de muros y tabiques. Muros = contorno − recintos.
- **Puertas y ventanas**: bloques insertados sobre el muro (también
  dinámicos), reconocidos por su nombre (`PUERTA`/`DOOR`, `VENTANA`/`WINDOW`).
- **Altura libre distinta** en un recinto: texto `H=2,50` dentro del recinto.
- Huecos de forjado, huecos en muro y huecos de escalera en sus capas
  (`A-HUECO …`). Las capas se reconocen también con nombres en inglés.

## Contenido del modelo

- Por planta: muros con los huecos vaciados, puertas y ventanas, forjado,
  falsos techos y suelos; el edificio entero es **un bloque** que se mueve,
  gira y escala de una vez y se regenera en su sitio al editarlo.
- **Puertas y ventanas paramétricas** (abatibles, correderas, oscilobatientes,
  fijas, balconeras…) como **componentes**: se editan una a una (clic derecho
  o «Editar puertas y ventanas con un clic») o todas a la vez; cada hueco
  puede pasar de puerta a ventana y al revés.
- Fachada con vierteaguas; azotea con pretil, albardilla y solado; balcones
  y barandillas de vidrio.
- **Escaleras** paramétricas en los huecos de escalera.
- **Habitaciones** con tipo (salón, cocina, dormitorio, baño…) y mobiliario
  tipo opcional; los muebles del DXF se levantan a su altura.
- **Rótulos** de recintos (número y superficie) y de carpinterías.
- **Mediciones** por planta y totales (fachada, trasdosados, tabiques,
  solería, rodapié, falsos techos, pinturas, forjados, azotea, carpinterías,
  vierteaguas, mobiliario…) y **cuadro de superficies** útiles y
  construidas; exportación a Excel (.xlsx) o CSV.
- Panel **Edificio** con las capas del modelo y las plantas visibles.
- Exportación a **Hew** (.hew / .skp) o **COLLADA** (.dae) con los
  componentes conservados.
- Interfaz en español, o en inglés si IngeTrazo funciona en otro idioma.

Cambios en **tiempo real**: con el edificio generado, cualquier cambio se
aplica al momento; los pasos seguidos cuentan como uno de deshacer.

## Instalación

1. En IngeTrazo: **Extensiones ▸ Abrir carpeta de complementos**
   (Windows: `%APPDATA%\ingetrazo\plugins\`).
2. Copie `edificio_plantas_dxf.py` en esa carpeta **con ese nombre** y
   reinicie IngeTrazo.
3. Orden en **Extensiones ▸ Edificio desde plantas DXF…**

## Historial de versiones

- **0.11.1** — Autoría a nombre de Donas Ingenieros (30 de noviembre de 2026).
- **0.11.0** — Versión incorporada al repositorio (30 de noviembre de 2026):
  capas del modelo con nombres en español y panel «Edificio» con capas y
  plantas visibles. Las versiones anteriores no tienen historial registrado.

A partir de esta versión, cada modificación incrementa el número de versión
y añade aquí su descripción.

## Licencia

GPL-3.0-or-later. © 2026 Donas Ingenieros.
