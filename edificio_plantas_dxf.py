# -*- coding: utf-8 -*-
# SPDX-License-Identifier: GPL-3.0-or-later
# Edificio desde plantas DXF — extensión de IngeTrazo
# (c) 2026 Donas Ingenieros (José María Martín García-Donas), con ayuda de Claude.
"""Edificio desde plantas DXF.

Genera el modelo 3D de un edificio a partir de UN archivo DXF en el que cada
planta está definida como BLOQUE. El punto base de todos los bloques es el
punto común de replanteo: en IngeTrazo se coloca en el origen (0, 0, 0), de
modo que las plantas quedan superpuestas en su posición real.

Criterio de dibujo de cada bloque de planta
  · Capa de contorno («A-MURO EXTERIOR»): polilínea cerrada por la cara
    exterior del edificio.
  · Capa de recintos («A-RECINTOS»): una polilínea cerrada por recinto, por
    la cara interior de muros y tabiques.
  · Muros = contorno − recintos (espesor real de muros y tabiques).
  · Puertas y ventanas: bloques insertados sobre el muro (también dinámicos),
    reconocidos por su nombre («PUERTA»/«DOOR», «VENTANA»/«WINDOW»). El ancho
    del hueco es la extensión del bloque según su eje X local. Atributos
    opcionales: ALTURA (puerta), ALFEIZAR y ALTURA_TOTAL (ventana, dintel
    sobre el suelo).
  · Altura libre distinta en un recinto: texto «H=2,50» dentro del recinto.
  · Si el DXF no tiene bloques de planta, se toma el espacio modelo como una
    única planta.

Por planta se generan, en un grupo contenedor «Planta <nombre>»:
  Muros (con los huecos vaciados), Puertas y Ventanas (marco + hoja o
  vidrio, del ancho real de cada bloque dinámico), Forjado, Falsos techos
  y Suelos.
  Altura de muros = altura libre + cámara de falso techo.
  Cota de la planta siguiente = cota + altura libre + cámara + canto.
  Las plantas se listan con la planta baja (PB) primero, luego P1, P2…

Puertas y ventanas paramétricas: cada una tiene su tipo (puerta abatible
1 ó 2 hojas, entrada, corredera vista u oculta, hueco de paso; ventana
practicable 1 ó 2 hojas, oscilobatiente, corredera, fija, balconera), su
ancho, dintel, alféizar, mano, sentido de apertura (interior/exterior) y
apertura (° en abatibles, % en correderas). Se cambian una a una (clic
derecho sobre la puerta/ventana, sin entrar en grupos ▸ Editar puerta P3…;
o Extensiones ▸ Editar puertas y ventanas con un clic) o todas en la pestaña
«Puertas y ventanas» del cuadro; el hueco del muro se ajusta a la medida.

Numeración: en cada planta las puertas son P1, P2… y las ventanas V1, V2…;
los números se dibujan en el suelo junto a cada una (capa Rótulos) y
aparecen en el nombre del grupo y en la pestaña «Puertas y ventanas».
Cada puerta/ventana es un COMPONENTE: las iguales comparten definición.
Fachada: el muro exterior sube hasta la cara superior del forjado y tapa su
canto (sin línea de forjado en fachada); las ventanas de fachada llevan
vierteaguas (3 cm de alto, 2 cm de vuelo). Azotea: donde una planta no
tiene otra encima se crea pretil (en el mismo sólido que el muro), albardilla
y solado.

Todo el edificio es UN bloque («Edificio <dxf>»): se mueve, gira y escala
de una vez y, al editarlo, se regenera conservando esa colocación. Los
muros de todas las plantas forman un solo sólido (sin línea entre plantas).
Colores (paredes y puertas blancas, solería gris por defecto) en la pestaña
«Acabados y azotea». Las puertas llevan manillas (tiradores las correderas)
y cada puerta/ventana se puede mover a izquierda o derecha a lo largo del muro.
Habitaciones: en la pestaña «Habitaciones» se elige el tipo de cada recinto
(salón-comedor, cocina, dormitorio, baño…) y se amuebla con muebles tipo,
cada uno un componente, sin tapar puertas ni (los altos) ventanas.

Rótulos de habitación: número (del DXF) y superficie en el suelo de cada
recinto. Muebles del DXF: los bloques insertados en la planta que no son
puertas ni ventanas, y las polilíneas de la capa de mobiliario, se levantan
a su altura típica (según el nombre: cama, armario, sofá, inodoro…) y se
usan en su habitación en lugar de los muebles tipo.
Mediciones: superficies, fachada (deducidos huecos), trasdosado, tabiques
(capa A-TABIQUES), habitaciones, solería, rodapié, falso techo, pinturas,
forjado, azotea, carpinterías por tipo y medida, vierteaguas, manillas y
mobiliario, por planta y total; se exportan a Excel (.xlsx) o CSV.

Tiempo real: con el edificio generado, cualquier cambio en el cuadro o en
«Editar puerta…» se aplica al momento (sin «Actualizar»); los pasos seguidos
cuentan como uno de deshacer y «Cancelar» deja el modelo como estaba.
Cada hueco puede pasar de puerta a ventana (y al revés). Baño con plato de
ducha y mampara de vidrio como tipo de habitación. Balconeras y puertas de
fachada: balcón volado hacia el exterior y/o barandilla de vidrio.
Cuadro de superficies útiles (por recinto) y construidas (por planta).

Edificio editable: los parámetros se guardan en el edificio. Seleccione una
planta ▸ clic derecho ▸ Edificio desde plantas DXF ▸ Editar edificio… (o
Extensiones ▸ Editar edificio desde DXF…), cambie lo que quiera y pulse
«Actualizar»: las plantas se regeneran en su sitio (también relee el DXF,
así que recoge los cambios hechos en el dibujo).

Instalación: copiar este archivo en Extensiones ▸ Abrir carpeta de
complementos (%APPDATA%\\ingetrazo\\plugins\\) y reiniciar IngeTrazo.
Menú: Extensiones ▸ Edificio desde plantas DXF…

Toda la generación es UN paso de deshacer. Volver a generar el mismo DXF
sustituye las plantas generadas antes desde ese archivo.
"""
from __future__ import annotations

import json
import logging
import math
import os
import re
from pathlib import Path

log = logging.getLogger("ingetrazo.plugins.edificio_plantas_dxf")

KEY = "edificio_plantas_dxf"   # fija: no depende del nombre del archivo (que lleva la versión)
VERSION = "0.11.0"


# ---------------------------------------------------------------- idioma
# El código y los datos guardados están en español; si IngeTrazo funciona en
# otro idioma, lo que se ve (menús, cuadros, avisos, mediciones) sale en inglés.
# tr(texto): primero la frase entera; si no está, se cambian las frases y
# palabras conocidas que contenga (textos con números, nombres de planta…).
_EN = {
    # menús y títulos
    "Edificio desde plantas DXF": "Building from DXF floor plans",
    "Editar edificio desde DXF…": "Edit building from DXF…",
    "Editar edificio…": "Edit building…",
    "Editar edificio": "Edit building",
    "Hoja de mediciones…": "Bill of quantities…",
    "Hoja de mediciones del edificio…": "Building bill of quantities…",
    "Cuadro de superficies del edificio…": "Building area schedule…",
    "Exportar edificio a Hew…": "Export building to Hew…",
    "Exportar a Hew…": "Export to Hew…",
    "Exportar a Hew": "Export to Hew",
    "Importar configuración de la página web…": "Import configuration from the web page…",
    "Importar configuración de la página web": "Import configuration from the web page",
    "Importar configuración": "Import configuration",
    "Editar puertas y ventanas con un clic": "Edit doors and windows with one click",
    "Puertas y ventanas: clic para editar (Esc para terminar)": "Doors and windows: click to edit (Esc to finish)",
    "Exportar edificio (Hew, SketchUp o COLLADA)": "Export building (Hew, SketchUp or COLLADA)",
    "Editar puerta": "Edit door", "Editar ventana": "Edit window", "Editar hueco": "Edit opening",
    # botones
    "Aceptar": "OK", "Aplicar": "Apply", "Cancelar": "Cancel", "Cerrar": "Close", "Abrir": "Open",
    "Generar": "Generate", "Actualizar": "Update", "Examinar…": "Browse…", "Leer plantas": "Read floors",
    "Superficies…": "Areas…", "Mediciones…": "Quantities…", "Cuadro de superficies…": "Area schedule…",
    "Exportar a Excel…": "Export to Excel…", "Exportar CSV…": "Export CSV…",
    "Restablecer (como el DXF)": "Reset (as in the DXF)", "Restablecer todas (como el DXF)": "Reset all (as in the DXF)",
    "Aplicar a todas las plantas": "Apply to all floors", "Amueblar todas": "Furnish all", "Vaciar todas": "Empty all",
    "Abrir dibujo guardado en la página (.json)…": "Open drawing saved in the web page (.json)…",
    "Generar el edificio": "Generate the building",
    # pestañas y grupos
    "Plantas": "Floors", "Puertas y ventanas": "Doors and windows", "Habitaciones": "Rooms",
    "Escaleras": "Stairs", "Fachada": "Façade", "Rótulos": "Labels", "Colores": "Colours",
    "Acabados y azotea": "Finishes and roof", "Valores por defecto de planta": "Floor defaults",
    "Huecos (si el bloque no lleva atributos)": "Openings (when the block has no attributes)",
    "Capas y elementos": "Layers and elements", "Carpinterías": "Joinery",
    "Azotea (donde no hay planta encima)": "Flat roof (where there is no floor above)",
    # columnas
    "Planta": "Floor", "Ref.": "Ref.", "Bloque": "Block", "Elemento": "Element", "Tipo": "Type",
    "Ancho (m)": "Width (m)", "Dintel (m)": "Head (m)", "Alféizar (m)": "Sill (m)", "Mano": "Hand",
    "Abre": "Opens", "Apertura (° / %)": "Opening (° / %)", "Mover (m) −izq/+der": "Move (m) −left/+right",
    "Balcón (m)": "Balcony (m)", "Barandilla": "Railing", "Nº": "No.", "Superficie (m²)": "Area (m²)",
    "Tipo de habitación": "Room type", "Muebles": "Furniture", "Hueco (m)": "Opening (m)",
    "Arranque": "Start", "Giro": "Turn", "Peldaños": "Steps", "Resultado": "Result",
    "Cota suelo (m)": "Floor level (m)", "Altura libre (m)": "Clear height (m)",
    "Cámara F.T. (m)": "Ceiling void (m)", "Canto forjado (m)": "Slab depth (m)", "Muros (m)": "Walls (m)",
    "Uso": "Use", "Sup. útil (m²)": "Net area (m²)", "Sup. construida (m²)": "Gross area (m²)",
    "Concepto": "Item", "Ud": "Unit", "Capítulo": "Chapter", "Total": "Total", "TOTAL": "TOTAL",
    # etiquetas del cuadro
    "DXF:": "DXF:", "Cotas encadenadas (cota = cota anterior + altura libre + cámara + canto)":
        "Chained levels (level = previous level + clear height + void + slab depth)",
    "Las medidas que no cambie siguen al DXF. «Tipo: Automático» elige según el ancho.":
        "Sizes you do not change follow the DXF. «Type: Automatic» chooses by width.",
    "Ocultar el canto del forjado (el muro lo cubre)": "Hide the slab edge (the wall covers it)",
    "Vierteaguas en ventanas de fachada": "Sills on façade windows",
    "Espesor que tapa el canto (m)": "Thickness covering the slab edge (m)",
    "Altura del vierteaguas (m)": "Sill height (m)", "Vuelo sobre el muro (m)": "Projection over the wall (m)",
    "Pretil, albardilla y solado": "Parapet, coping and paving", "Altura del pretil (m)": "Parapet height (m)",
    "Espesor del pretil (m)": "Parapet thickness (m)",
    "P1, P2… V1, V2… en el suelo (capa Rótulos)": "P1, P2… V1, V2… on the floor (layer Rótulos)",
    "Altura del texto (m)": "Text height (m)",
    "Amueblar TODAS las habitaciones con muebles tipo (si no, solo las marcadas en «Muebles»)":
        "Furnish ALL rooms with standard furniture (otherwise only those ticked in «Furniture»)",
    "Si el DXF trae muebles (bloques o capa de mobiliario), usar esos en su habitación":
        "If the DXF has furniture (blocks or furniture layer), use it in its room",
    "Número y superficie de cada habitación en el suelo (capa Rótulos)":
        "Number and area of each room on the floor (layer Rótulos)",
    "Marca «Muebles» en todas las habitaciones (las que traen muebles en el DXF los conservan).":
        "Ticks «Furniture» in every room (rooms with furniture in the DXF keep it).",
    "Quita los muebles tipo de todas las habitaciones; los del DXF se mantienen.":
        "Removes standard furniture from every room; DXF furniture stays.",
    "Por defecto solo salen los muebles dibujados en el DXF. Marque «Muebles» en una habitación para amueblarla según su tipo. «Automático» propone el tipo por superficie y forma.":
        "By default only the furniture drawn in the DXF is created. Tick «Furniture» in a room to furnish it by its type. «Automatic» proposes the type from area and shape.",
    "Amueblar esta habitación según su tipo": "Furnish this room by its type",
    "Generar una escalera en cada hueco de escalera (capa Escaleras)":
        "Create a stair in each stair opening (layer Escaleras)",
    "Tipo por defecto": "Default type", "Ancho de tramo por defecto (m)": "Default flight width (m)",
    "Espesor de la losa (m)": "Waist slab thickness (m)",
    "Cada polilínea de la capa «A-HUECO ESCALERA» (o «A-STAIR-OPENING») perfora el suelo de su planta y lleva una escalera desde el suelo de la planta de abajo. Peldaños 0 = automático (tabica de":
        "Each polyline on layer «A-HUECO ESCALERA» (or «A-STAIR-OPENING») cuts the floor of its storey and holds a stair from the floor below. Steps 0 = automatic (riser of",
    "cm como máximo). Arranque: por qué extremo del lado largo empieza; giro: hacia qué lado vuelve (L, U, compensada, helicoidal).":
        "cm at most). Start: which end of the long side it begins at; turn: which way it turns (L, U, winder, spiral).",
    "Cámara de falso techo (m)": "Suspended ceiling void (m)", "Canto de forjado (m)": "Slab depth (m)",
    "Espesor falso techo (m)": "Suspended ceiling thickness (m)",
    "Dintel de puertas (m)": "Door head height (m)", "Alféizar de ventanas (m)": "Window sill height (m)",
    "Dintel de ventanas (m)": "Window head height (m)",
    "Espesor máx. de muro bajo hueco (m)": "Max. wall thickness under opening (m)",
    "Forjados": "Slabs", "Falsos techos": "Suspended ceilings", "Suelos": "Floor finishes",
    "Capa contorno": "Outline layer", "Capa recintos": "Rooms layer", "Capa tabiques": "Partitions layer",
    "Capa mobiliario": "Furniture layer", "Capa huecos de forjado": "Slab openings layer",
    "Capa huecos en muro": "Wall openings layer", "Capa huecos de escalera": "Stair openings layer",
    "Polilínea cerrada dentro del bloque de una planta: perfora el SUELO de esa planta (forjado de techo de la planta de abajo, su falso techo y la solería).":
        "Closed polyline inside a floor block: cuts the FLOOR of that storey (slab of the storey below, its ceiling and the flooring).",
    "Polilínea cerrada sobre un muro: hueco sin carpintería (de puerta; se cambia a hueco de ventana en la pestaña «Puertas y ventanas»).":
        "Closed polyline over a wall: opening without joinery (door type; switch it to a window opening in the «Doors and windows» tab).",
    "Polilínea cerrada en la planta cuyo suelo se perfora: hueco de forjado con escalera.":
        "Closed polyline on the storey whose floor is cut: slab opening with a stair.",
    "Solera bajo la planta más baja": "Ground slab under the lowest floor",
    "Espesor de solera (m)": "Ground slab thickness (m)", "Puertas y ventanas 3D": "3D doors and windows",
    "Ancho de marco (m)": "Frame width (m)", "Fondo de marco (m)": "Frame depth (m)",
    "Grosor de hoja (m)": "Leaf thickness (m)", "Puertas por defecto": "Default doors",
    "Ventanas por defecto": "Default windows", "Cambios en tiempo real": "Live changes",
    "Con el edificio ya generado, cada cambio se aplica al momento (todos juntos cuentan como un paso de deshacer).":
        "Once the building exists, every change is applied at once (all together count as one undo step).",
    "Abra el dibujo guardado en la página web («Guardar dibujo», .json) o pegue su contenido. Se generará el mismo edificio, con sus puertas, ventanas y muebles como componentes.":
        "Open the drawing saved in the web page («Save drawing», .json) or paste its contents. The same building is generated, with its doors, windows and furniture as components.",
    "DXF del edificio": "Building DXF", "DXF (el mismo que abrió en la página):": "DXF (the same one opened in the page):",
    "Dibujo guardado en la página web": "Drawing saved in the web page", "Dibujo (*.json)": "Drawing (*.json)",
    "Plantas DXF": "DXF floor plans",
    "Guardar cuadro de superficies": "Save area schedule", "Guardar mediciones": "Save quantities",
    "● Los cambios se ven en el modelo al momento. «Cancelar» lo deja como estaba.":
        "● Changes show in the model at once. «Cancel» puts it back as it was.",
    # editor de hueco
    "Izquierda": "Left", "Derecha": "Right", "Hacia el interior": "Inwards", "Hacia el exterior": "Outwards",
    "Sin barandilla": "No railing", "Barandilla de vidrio": "Glass railing",
    "Mover (− izquierda / + derecha, mirando desde dentro)": "Move (− left / + right, seen from inside)",
    "Ancho del hueco": "Opening width", "Altura (dintel desde el suelo)": "Height (head from the floor)",
    "Alféizar": "Sill", "Mano (bisagras / hacia dónde corre)": "Hand (hinges / sliding side)",
    "Apertura": "Opening", "Balcón hacia el exterior (vuelo)": "Balcony outwards (projection)",
    "Hueco sin carpintería: de puerta (desde el suelo) o de ventana (con alféizar). Ancho de partida":
        "Opening without joinery: door type (from the floor) or window type (with sill). Initial width",
    "Medidas de partida para": "Initial sizes for", "Ancho de partida": "Initial width",
    "Balcón y barandilla: en huecos de fachada que llegan al suelo (balconeras y puertas).":
        "Balcony and railing: on façade openings that reach the floor (French windows and doors).",
    "Aplicar el tipo y la apertura a todas las puertas de esta planta": "Apply the type and opening to every door on this floor",
    "Aplicar el tipo y la apertura a todas las ventanas de esta planta": "Apply the type and opening to every window on this floor",
    "Automático": "Automatic", "Por defecto": "Default", "Inicio": "Start", "Fin": "End",
    "Interior": "Interior", "Exterior": "Exterior", "Vidrio": "Glass",
    "Puerta": "Door", "Ventana": "Window", "Hueco": "Opening", "Hueco sin carpintería": "Opening without joinery",
    # tipos de habitación
    "Salón-comedor": "Living-dining room", "Salón": "Living room", "Comedor": "Dining room", "Cocina": "Kitchen",
    "Dormitorio principal (cama doble)": "Master bedroom (double bed)", "Dormitorio (cama individual)": "Bedroom (single bed)",
    "Baño con bañera": "Bathroom with bathtub", "Baño con plato de ducha y mampara": "Bathroom with shower tray and screen",
    "Aseo": "Toilet", "Despacho": "Study", "Lavadero": "Utility room", "Vestíbulo / recibidor": "Hall / entrance",
    "Pasillo / distribuidor": "Corridor / landing", "Terraza": "Terrace", "Garaje": "Garage",
    "Almacén / trastero": "Store room", "Sin muebles": "No furniture",
    # modelos de carpintería
    "Abatible 1 hoja": "Hinged, 1 leaf", "Abatible 2 hojas": "Hinged, 2 leaves", "Entrada / blindada": "Entrance / security",
    "Acristalada 1 hoja": "Glazed, 1 leaf", "Acristalada 2 hojas": "Glazed, 2 leaves", "Corredera vista": "Exposed sliding",
    "Corredera oculta (cajón)": "Pocket sliding", "Hueco de paso (solo marco)": "Passage opening (frame only)",
    "Practicable 1 hoja": "Casement, 1 leaf", "Practicable 2 hojas": "Casement, 2 leaves",
    "Oscilobatiente 1 hoja": "Tilt and turn, 1 leaf", "Corredera 2 hojas": "Sliding, 2 leaves", "Fija": "Fixed",
    "Balconera 2 hojas": "French window, 2 leaves", "Hueco de puerta sin carpintería": "Door opening without joinery",
    "Hueco de ventana sin carpintería": "Window opening without joinery",
    # escaleras
    "Automática (según el hueco)": "Automatic (from the opening)", "Recta de un tramo": "Straight, one flight",
    "En L (dos tramos y meseta)": "L-shaped (two flights and landing)", "En U (ida y vuelta)": "U-shaped (dog-leg)",
    "Compensada (en L con peldaños girados)": "Winder (L with turned steps)", "Helicoidal (de caracol)": "Spiral",
    "Sin planta debajo: no se genera": "No floor below: not created",
    # piezas del modelo
    "Muros": "Walls", "Forjado": "Slab", "Solera": "Ground slab", "Azotea": "Flat roof",
    "Albardilla": "Coping", "Edificio": "Building",
    # mediciones: capítulos
    "01 Superficies": "01 Areas", "02 Fachada": "02 Façade", "03 Trasdosados": "03 Linings",
    "04 Tabiquería": "04 Partitions", "05 Habitaciones": "05 Rooms", "06 Solados": "06 Flooring",
    "07 Techos": "07 Ceilings", "08 Pinturas": "08 Painting", "09 Estructura": "09 Structure",
    "10 Cubierta": "10 Roof", "11 Carpintería": "11 Joinery", "12 Mobiliario": "12 Furniture",
    "13 Huecos sin carpintería": "13 Openings without joinery", "14 Escaleras": "14 Stairs",
    # mediciones: conceptos
    "Superficie construida": "Gross floor area", "Superficie útil": "Net floor area",
    "Fábrica de muro exterior, deducidos huecos": "External wall masonry, openings deducted",
    "Fábrica de muro exterior, volumen": "External wall masonry, volume", "Perímetro de fachada": "Façade perimeter",
    "Revestimiento de frente de forjado": "Slab edge cladding",
    "Trasdosado interior de fachada, deducidos huecos": "Internal façade lining, openings deducted",
    "Tabique interior, deducidos huecos": "Internal partition, openings deducted",
    "Tabique interior, longitud": "Internal partition, length", "Solería": "Floor tiling", "Rodapié": "Skirting",
    "Falso techo": "Suspended ceiling", "Pintura en paramentos verticales, deducidos huecos": "Wall painting, openings deducted",
    "Pintura en techos": "Ceiling painting", "Solera de hormigón": "Concrete ground slab",
    "Solera de hormigón, volumen": "Concrete ground slab, volume", "Forjado, volumen": "Slab, volume",
    "Huecos de forjado (deducidos)": "Slab openings (deducted)",
    "Huecos de forjado, superficie deducida": "Slab openings, area deducted",
    "Borde de hueco de forjado (zuncho)": "Slab opening edge (edge beam)", "Solado de azotea": "Roof paving",
    "Pretil de azotea": "Roof parapet", "Pretil de azotea, volumen": "Roof parapet, volume",
    "Acristalamiento de ventanas": "Window glazing", "Vierteaguas": "Window sills",
    "Manillas de puerta (juegos)": "Door handles (sets)", "Balcón volado (losa)": "Cantilevered balcony (slab)",
    "Barandilla de vidrio con pasamanos": "Glass railing with handrail", "volumen de hormigón": "concrete volume",
    "Superficie útil de la planta": "Net area of the floor", "Superficie construida de la planta": "Gross area of the floor",
    "Balcones volados (no incluidos)": "Cantilevered balconies (not included)",
    "Superficie útil del edificio": "Net area of the building", "Superficie construida del edificio": "Gross area of the building",
    "Balcones volados": "Cantilevered balconies", "Cuadro de superficies": "Area schedule",
    "Mediciones": "Quantities", "Superficies": "Areas", "Recinto": "Room",
    # muebles
    "Cama doble con mesitas": "Double bed with bedside tables", "Cama individual con mesitas": "Single bed with bedside tables",
    "Cama doble": "Double bed", "Cama individual": "Single bed", "Armario": "Wardrobe",
    "Sofá con mesa baja": "Sofa with coffee table", "Mueble TV": "TV unit",
    "Mesa de comedor con 4 sillas": "Dining table with 4 chairs", "Mesa de cocina con 2 sillas": "Kitchen table with 2 chairs",
    "Aparador": "Sideboard", "con frigorífico": "with fridge", "Inodoro": "WC", "Lavabo con mueble": "Basin with vanity unit",
    "Bañera": "Bathtub", "Plato de ducha con mampara de vidrio": "Shower tray with glass screen",
    "Mesa de despacho con silla": "Desk with chair", "Estantería": "Bookcase", "Lavadora y pila": "Washing machine and sink",
    "Zapatero": "Shoe cabinet",
    # mensajes
    "No se pudo guardar:": "Could not save:", "Guardado:": "Saved:", "No se pudo aplicar:": "Could not apply:",
    "No se pudo aplicar": "Could not apply", "Avisos:": "Warnings:", "No se encuentra el archivo DXF:": "DXF file not found:",
    "Seleccione un archivo DXF.": "Select a DXF file.", "No se pudo leer el DXF:": "Could not read the DXF:",
    "Error inesperado:": "Unexpected error:", "No hay plantas marcadas.": "No floors are ticked.",
    "Error al generar:": "Error while generating:", "No se generó nada.": "Nothing was generated.",
    "Seleccione una planta generada con esta extensión.": "Select a floor generated with this extension.",
    "Seleccione un edificio generado con esta extensión (versión 0.6 o posterior).":
        "Select a building generated with this extension (version 0.6 or later).",
    "Este edificio no tiene medición guardada: vuelva a generarlo.": "This building has no stored quantities: generate it again.",
    "Seleccione un edificio generado con esta extensión.": "Select a building generated with this extension.",
    "Seleccione el edificio que quiere exportar.": "Select the building you want to export.",
    "No se pudo exportar:": "Could not export:", "No se pudo abrir:": "Could not open:",
    "Elija el archivo DXF del edificio.": "Choose the building's DXF file.", "No se pudo importar:": "Could not import:",
    "Edificio generado:": "Building generated:", "Edificio exportado:": "Building exported:",
    "No se pudo calcular": "Could not compute", "No se encuentra el DXF del edificio:": "Building DXF not found:",
    "planta(s) generada(s)": "floor(s) generated", "planta(s)": "floor(s)", "actualizada la planta": "floor updated:",
    "no se pudo medir": "could not measure", "se omite": "skipped", "se limita": "limited",
    "sin contorno cerrado en la capa": "no closed outline on layer",
    "los recintos cubren todo el contorno; no quedan muros": "the rooms cover the whole outline; no walls are left",
    "no está sobre ningún muro": "is not on any wall", "por encima del muro": "above the wall",
    "por encima del falso techo del recinto": "above the ceiling of room",
    "no cabe bajo el forjado": "does not fit under the slab", "ya no está en el DXF": "is no longer in the DXF",
    "puerta(s)/ventana(s) no encontradas en este DXF": "door(s)/window(s) not found in this DXF",
    "la huella sale de": "the tread comes out at", "la tabica sale de": "the riser comes out at",
    "más de": "more than", "ponga más peldaños o deje «0» (automático)": "add steps or leave «0» (automatic)", "el hueco es corto para": "the opening is short for",
    "pruebe otro tipo, menos peldaños o un hueco mayor": "try another type, fewer steps or a larger opening",
    "no hay planta debajo": "there is no floor below", "hueco corto": "short opening",
    "recintos": "rooms", "huecos": "openings", "puertas": "doors", "ventanas": "windows",
    "peldaños": "steps", "huella": "tread", "tabica": "riser", "ancho": "width", "dintel": "head",
    "alféizar": "sill", "cota": "level", "muros": "walls", "útil": "net", "sup. construida": "gross area",
    "vol. muros": "wall vol.", "escalera": "stair", "Escalera": "Stair", "recinto": "room", "falso techo": "ceiling",
    "Haga clic en una puerta o ventana del edificio para editarla (Esc para terminar).":
        "Click a door or window of the building to edit it (Esc to finish).",
    "Ahí no hay ninguna puerta o ventana visible.": "There is no visible door or window there.",
    "Edificio actualizado": "Building updated", "aviso(s)": "warning(s)", "Exportando a Hew…": "Exporting to Hew…",
    "vista previa aplicada": "preview applied", "fachada": "façade", "interior": "interior", "Excel (*.xlsx)": "Excel (*.xlsx)",
    "componentes distintos": "distinct components", "Edificio:": "Building:",
    "Capas y plantas": "Layers and floors", "Capas y plantas del edificio…": "Building layers and floors…",
    "Plantas visibles": "Visible floors", "Todas las plantas": "All floors", "Hasta": "Up to", "Capas": "Layers",
    "No hay ningún edificio generado con esta extensión.": "There is no building generated with this extension.",
    "«Hasta» corta el edificio justo por debajo del falso techo más bajo de esa planta (sin el forjado de encima) para ver su interior.":
        "«Up to» cuts the building just below the lowest ceiling of that floor (without the slab above) to see inside.",
    "puerta": "door", "ventana": "window", "hueco": "opening",
}
_LANG = None


def _ingles():
    """True si IngeTrazo no funciona en español (fuera de IngeTrazo: español)."""
    global _LANG
    if _LANG is None:
        try:
            from core.i18n import current_language
            _LANG = (current_language() or "en").lower()
        except Exception:  # noqa: BLE001
            _LANG = "es"
    return not _LANG.startswith("es")


_RE_TR = None


def tr(texto):
    """El texto en el idioma de IngeTrazo (los datos siguen en español)."""
    if not texto or not isinstance(texto, str) or not _ingles():
        return texto
    r = _EN.get(texto)
    if r is not None:
        return r
    global _RE_TR
    if _RE_TR is None:
        for k, v in list(_EN.items()):     # también con minúscula inicial («puerta abatible 1 hoja»)
            if len(k) > 3 and k[0].isupper() and not k[1].isupper():
                _EN.setdefault(k[0].lower() + k[1:], v[0].lower() + v[1:] if not v[1:2].isupper() else v)
        claves = sorted((k for k in _EN if len(k) > 1), key=len, reverse=True)
        _RE_TR = re.compile(r"(?<!\w)(?:" + "|".join(re.escape(k) for k in claves) + r")(?!\w)")
    return _RE_TR.sub(lambda m: _EN[m.group(0)], texto)


def _msg(fn, parent, titulo, texto, *a):
    """QMessageBox.xxx con título y texto traducidos."""
    return fn(parent, tr(titulo), tr(texto), *a)


def traducir_arbol(raiz):
    """Traduce lo que muestran raiz y sus widgets (etiquetas, botones, casillas,
    grupos, pestañas, cabeceras, listas desplegables, títulos y ayudas)."""
    if not _ingles() or raiz is None:
        return
    from PySide6.QtWidgets import (QAbstractButton, QComboBox, QGroupBox, QLabel, QLineEdit,
                                   QTabWidget, QTableWidget, QWidget)
    for w in [raiz, *raiz.findChildren(QWidget)]:
        try:
            if w.isWindow() and w.windowTitle():
                w.setWindowTitle(tr(w.windowTitle()))
            if w.toolTip():
                w.setToolTip(tr(w.toolTip()))
            if isinstance(w, (QLabel, QAbstractButton)):
                w.setText(tr(w.text()))
            elif isinstance(w, QGroupBox):
                w.setTitle(tr(w.title()))
            elif isinstance(w, QTabWidget):
                for i in range(w.count()):
                    w.setTabText(i, tr(w.tabText(i)))
            elif isinstance(w, QComboBox):      # el código lee currentData, no el texto
                for i in range(w.count()):
                    w.setItemText(i, tr(w.itemText(i)))
            elif isinstance(w, QLineEdit):
                if w.placeholderText():
                    w.setPlaceholderText(tr(w.placeholderText()))
            elif isinstance(w, QTableWidget):
                for i in range(w.columnCount()):
                    it = w.horizontalHeaderItem(i)
                    if it is not None:
                        it.setText(tr(it.text()))
        except Exception:  # noqa: BLE001 - un texto sin traducir nunca rompe un cuadro
            pass


NOMBRE = f"{tr('Edificio desde plantas DXF')} v{VERSION}"   # nombre visible (menús, títulos, avisos)

DEFAULTS = {
    "capa_contorno": "A-MURO EXTERIOR",
    "capa_recintos": "A-RECINTOS",
    "capa_tabiques": "A-TABIQUES",
    "capa_muebles": "A-MOBILIARIO",
    "capa_huecos_forjado": "A-HUECO FORJADO",   # polilínea cerrada: perfora el SUELO de esa planta
    "capa_huecos_muro": "A-HUECO MURO",         # polilínea cerrada: hueco sin carpintería
    "capa_huecos_escalera": "A-HUECO ESCALERA",  # polilínea cerrada: hueco de forjado CON escalera
    "gen_escaleras": True,
    "esc_tipo": "auto",       # recta, l, u, compensada, helicoidal (auto: según la forma del hueco)
    "esc_ancho": 1.00,        # ancho de tramo (m)
    "esc_losa": 0.15,         # espesor de la losa de la escalera (m)
    "gen_solera": True,       # solera bajo la planta más baja (de −esp a 0)
    "esp_solera": 0.10,
    "muebles_dxf": True,     # si el DXF trae muebles, se usan en vez de los tipo
    "rotulos_hab": True,      # nº y superficie de cada habitación en el suelo
    "altura_libre": 2.70,
    "camara": 0.30,
    "canto": 0.30,
    "dintel_puerta": 2.10,
    "alfeizar": 1.00,
    "dintel_ventana": 2.30,
    "esp_falso_techo": 0.015,
    "franja": 0.45,          # semiancho de búsqueda del muro bajo un hueco (m)
    "gen_forjado": True,
    "gen_falso_techo": True,
    "gen_suelos": True,
    "gen_carpinteria": True,
    "marco_ancho": 0.05,     # ancho visto del marco (m)
    "marco_fondo": 0.07,     # fondo del marco (m, limitado al espesor del muro)
    "hoja_esp": 0.04,        # grosor de la hoja de puerta (m)
    "modelo_puerta": "auto",  # tipo por defecto (ver MODELOS)
    "modelo_ventana": "auto",
    "alfeizar_ext": True,     # vierteaguas exterior en ventanas de fachada
    "vierte_alto": 0.03,
    "vierte_vuelo": 0.02,
    "ocultar_frente": True,   # el muro exterior cubre el canto del forjado
    "frente_esp": 0.05,
    "gen_azotea": True,       # pretil + albardilla + solado donde no hay planta encima
    "pretil_alto": 1.10,
    "pretil_esp": 0.15,
    "balcon_balconera": 0.80,   # toda balconera de fachada lleva este balcón (vuelo, m)…
    "baranda_balconera": "cristal",  # …y esta barandilla, salvo que se cambie en ella
    "gen_rotulos": True,      # P1, P2… V1, V2… dibujados en el suelo
    "rotulo_alto": 0.25,
    "gen_muebles": False,     # amueblar TODAS las habitaciones con muebles tipo (si no: solo
                              # los muebles del DXF y las habitaciones marcadas «Muebles»)
    "color_muro": "#FFFFFF",
    "color_puerta": "#FFFFFF",
    "color_carpinteria": "#4D4D52",
    "color_suelo": "#9E9E9E",
    "color_techo": "#FFFFFF",
}

# clave de material -> opción de color que la gobierna
COLOR_OP = {"muro": "color_muro", "hoja": "color_puerta", "marco_puerta": "color_puerta",
            "marco": "color_carpinteria", "suelo": "color_suelo", "techo": "color_techo"}
_COLORES = {}      # colores activos durante una generación (clave -> (r, g, b))

MATERIALES = {
    "muro":   ("Muro enlucido",      (0.93, 0.92, 0.88)),
    "forjado": ("Forjado hormigón",  (0.68, 0.68, 0.66)),
    "solera": ("Solera hormigón",    (0.62, 0.62, 0.60)),
    "escalera": ("Escalera",         (0.78, 0.76, 0.72)),
    "techo":  ("Falso techo yeso",   (0.98, 0.98, 0.97)),
    "suelo":  ("Pavimento",          (0.80, 0.70, 0.56)),
    "marco":  ("Carpintería",        (0.30, 0.30, 0.32)),
    "hoja":   ("Hoja de puerta",     (0.62, 0.45, 0.30)),
    "hoja_entrada": ("Hoja de entrada", (0.33, 0.22, 0.15)),
    "vidrio": ("Vidrio",             (0.70, 0.85, 0.95)),
    "vierte": ("Vierteaguas",        (0.86, 0.84, 0.80)),
    "albardilla": ("Albardilla",     (0.80, 0.78, 0.74)),
    "azotea": ("Solado azotea",      (0.62, 0.55, 0.50)),
    "rotulo": ("Rótulos",            (0.12, 0.12, 0.12)),
    "marco_puerta": ("Marco de puerta", (1.0, 1.0, 1.0)),
    "manilla": ("Manilla",           (0.78, 0.78, 0.80)),
    "mueble": ("Madera mueble",      (0.72, 0.58, 0.42)),
    "lacado": ("Lacado blanco",      (0.93, 0.93, 0.91)),
    "tela":   ("Tapizado",           (0.55, 0.60, 0.68)),
    "colchon": ("Ropa de cama",      (0.92, 0.92, 0.90)),
    "sanitario": ("Porcelana",       (0.97, 0.97, 0.97)),
    "encimera": ("Encimera",         (0.25, 0.25, 0.27)),
    "electro": ("Electrodoméstico",  (0.85, 0.86, 0.88)),
}


def _hex(c):
    c = str(c or "").lstrip("#")
    try:
        return tuple(int(c[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
    except ValueError:
        return None
OPACIDAD = {"vidrio": 0.35}
# capas del modelo: las mismas que las de la vista de la página web
CAPAS = {"muro": "Muros", "forjado": "Forjados", "solera": "Forjados", "mueble": "Muebles",
         "techo": "Falsos techos", "suelo": "Suelos",
         "azotea": "Azotea", "albardilla": "Azotea", "rotulo": "Rótulos",
         "Puerta": "Carpinterías", "Ventana": "Carpinterías"}
CAPAS_VISTA = ("Muros", "Forjados", "Falsos techos", "Suelos", "Carpinterías", "Azotea", "Escaleras", "Muebles", "Rótulos")
IFC = {"muro": "IfcWall", "forjado": "IfcSlab", "solera": "IfcSlab", "mueble": "IfcFurniture",
       "techo": "IfcCovering", "suelo": "IfcCovering",
       "azotea": "IfcCovering", "albardilla": "IfcCovering", "rotulo": "IfcAnnotation",
       "Puerta": "IfcDoor", "Ventana": "IfcWindow"}
# piezas de cada planta que van como grupo de sólidos (en este orden)
PIEZAS_PLANTA = ("solera", "forjado", "escalera", "techo", "azotea", "albardilla", "rotulo", "suelo")
CAPAS["escalera"] = "Escaleras"
IFC["escalera"] = "IfcStair"
NOMBRES = {"muro": "Muros", "forjado": "Forjado", "solera": "Solera", "escalera": "Escaleras",
           "techo": "Falsos techos", "suelo": "Suelos",
           "azotea": "Azotea", "albardilla": "Albardilla", "rotulo": "Rótulos"}

_EPS = 1e-4
_RE_H = re.compile(r"\bH\s*=\s*([0-9]+(?:[.,][0-9]+)?)", re.IGNORECASE)


class ErrorPlanta(Exception):
    pass


# =============================================================================
# 1. Lectura del DXF (solo ezdxf; sin Qt)
# =============================================================================

def _ccw(pts):
    a = 0.0
    n = len(pts)
    for i in range(n):
        x1, y1 = pts[i]
        x2, y2 = pts[(i + 1) % n]
        a += x1 * y2 - x2 * y1
    return pts if a > 0 else list(reversed(pts)), abs(a) / 2


def _limpia(pts, tol=1e-7):
    out = []
    for p in pts:
        if not out or math.hypot(p[0] - out[-1][0], p[1] - out[-1][1]) > tol:
            out.append(p)
    if len(out) > 1 and math.hypot(out[0][0] - out[-1][0], out[0][1] - out[-1][1]) <= tol:
        out.pop()
    return out


def _poli(e, base, m=None):
    """Polilínea cerrada → lista de (x, y) relativa al punto base del bloque."""
    from ezdxf import path as ezpath
    if e.dxftype() == "POLYLINE" and (e.is_3d_polyline or e.is_poly_face_mesh
                                      or e.is_polygon_mesh):
        return None
    if not e.is_closed:
        return None
    pts = []
    for v in ezpath.make_path(e).flattening(0.01):
        if m is not None:
            v = m.transform(v)
        pts.append((v.x - base[0], v.y - base[1]))
    pts = _limpia(pts)
    if len(pts) < 3:
        return None
    pts, area = _ccw(pts)
    return pts if area > 1e-6 else None


def _cerrada(e):
    if e.dxftype() == "LINE":
        return False
    try:
        return bool(e.is_closed)
    except Exception:  # noqa: BLE001
        return True


def _longitud_linea(e):
    """Longitud de una línea o polilínea abierta (con arcos)."""
    from ezdxf import path as ezpath
    try:
        if e.dxftype() == "LINE":
            a, b = e.dxf.start, e.dxf.end
            return math.hypot(b[0] - a[0], b[1] - a[1])
        pts = list(ezpath.make_path(e).flattening(0.01))
        return sum(math.hypot(pts[i].x - pts[i - 1].x, pts[i].y - pts[i - 1].y) for i in range(1, len(pts)))
    except Exception:  # noqa: BLE001
        return 0.0


def nombre_efectivo(doc, ins):
    """Nombre del bloque; en bloques dinámicos (*U…), el del bloque original."""
    n = ins.dxf.name
    if n.startswith("*"):
        try:
            br = doc.blocks[n].block_record
            if br.has_xdata("AcDbBlockRepBTag"):
                for code, val in br.get_xdata("AcDbBlockRepBTag"):
                    if code == 1005 and val in doc.entitydb:
                        return doc.entitydb[val].dxf.name
        except Exception:  # noqa: BLE001
            pass
    return n


def _atributo(ins, *tags):
    for a in getattr(ins, "attribs", []):
        if a.dxf.tag.upper() in tags:
            try:
                return float(a.dxf.text.replace(",", "."))
            except ValueError:
                pass
    return None


# nombres de capa en inglés que se aceptan además del configurado (y del de por defecto)
CAPAS_EN = {
    "capa_contorno": ("A-WALL-EXT",),
    "capa_recintos": ("A-ROOMS", "A-AREA"),
    "capa_tabiques": ("A-WALL-INT",),
    "capa_muebles": ("A-FURN",),
    "capa_huecos_forjado": ("A-SLAB-OPENING",),
    "capa_huecos_muro": ("A-WALL-OPENING",),
    "capa_huecos_escalera": ("A-STAIR-OPENING",),
}


def capas_de(opciones, clave):
    """Nombres (en mayúsculas) que valen para una capa: el del cuadro, el de
    por defecto en español y su equivalente en inglés."""
    out = {str(opciones.get(clave) or DEFAULTS[clave]).upper(), DEFAULTS[clave].upper()}
    out.update(n.upper() for n in CAPAS_EN.get(clave, ()))
    return frozenset(out)


def _es_capa(e, capa):
    capa_e = e.dxf.layer.upper()
    if isinstance(capa, (set, frozenset, tuple, list)):
        return capa_e in capa
    return capa_e == capa.upper()


def _bloques_planta(doc, capa_contorno):
    """Bloques que contienen el contorno: [(nombre, layout_de_bloque, base)]."""
    usados = []
    for ins in doc.modelspace().query("INSERT"):
        if ins.dxf.name not in usados:
            usados.append(ins.dxf.name)
    res = []
    candidatos = usados + [b.name for b in doc.blocks if b.name not in usados]
    for nombre in candidatos:
        if nombre.startswith("*"):
            continue
        try:
            blk = doc.blocks[nombre]
        except Exception:  # noqa: BLE001
            continue
        if any(_es_capa(e, capa_contorno) and e.dxftype() in ("LWPOLYLINE", "POLYLINE")
               for e in blk):
            bp = blk.block.dxf.base_point
            res.append((nombre, blk, (bp[0], bp[1])))
    return res


def leer_plantas(ruta, opciones):
    """Lee el DXF. Devuelve {"plantas": [dict], "avisos": [str]}.

    Cada planta: nombre, contornos, recintos [(pts, h_override|None, nombre)],
    huecos [dict(tipo, nombre, ancho, eje, rect, z0, z1, attr_z0, attr_z1)]."""
    import ezdxf
    from ezdxf import bbox

    doc = ezdxf.readfile(ruta)
    cc, cr = capas_de(opciones, "capa_contorno"), capas_de(opciones, "capa_recintos")
    fuentes = _bloques_planta(doc, cc)
    avisos = []
    if not fuentes:
        fuentes = [("Planta", doc.modelspace(), (0.0, 0.0))]
        avisos.append("No hay bloques de planta: se toma el espacio modelo como una única planta.")

    ext_cache = {}

    def extension_bloque(nombre):
        if nombre not in ext_cache:
            ext_cache[nombre] = bbox.extents(doc.blocks[nombre])
        return ext_cache[nombre]

    ct = capas_de(opciones, "capa_tabiques")
    cm = capas_de(opciones, "capa_muebles")
    chf = capas_de(opciones, "capa_huecos_forjado")
    chm = capas_de(opciones, "capa_huecos_muro")
    che = capas_de(opciones, "capa_huecos_escalera")
    huella_cache = {}

    def huella_bloque(nombre_bloque):
        """Contornos cerrados de un bloque de mueble en coordenadas del bloque
        (matrix44() de la inserción ya descuenta el punto base); si no tiene,
        su rectángulo envolvente."""
        if nombre_bloque in huella_cache:
            return huella_cache[nombre_bloque]
        blk = doc.blocks[nombre_bloque]
        bp = (0.0, 0.0)
        formas = []
        for ent in blk:
            tt = ent.dxftype()
            try:
                if tt in ("LWPOLYLINE", "POLYLINE"):
                    p = _poli(ent, (bp[0], bp[1]))
                    if p:
                        formas.append(p)
                elif tt == "CIRCLE":
                    c, r = ent.dxf.center, ent.dxf.radius
                    formas.append([(c[0] - bp[0] + r * math.cos(a * math.pi / 12),
                                    c[1] - bp[1] + r * math.sin(a * math.pi / 12)) for a in range(24)])
            except Exception:  # noqa: BLE001
                pass
        if not formas:
            ext = extension_bloque(nombre_bloque)
            if ext.has_data and ext.size.x > 0.05 and ext.size.y > 0.05:
                x0, y0 = ext.extmin.x - bp[0], ext.extmin.y - bp[1]
                x1, y1 = ext.extmax.x - bp[0], ext.extmax.y - bp[1]
                formas = [[(x0, y0), (x1, y0), (x1, y1), (x0, y1)]]
        huella_cache[nombre_bloque] = formas
        return formas

    nombres_planta = {f[0] for f in fuentes}

    def _es_bloque_planta(n):
        return n in nombres_planta

    plantas = []
    for nombre, layout, base in fuentes:
        contornos, recintos, textos, huecos, numeros = [], [], [], [], []
        tabiques, muebles_dxf, huecos_forjado, huecos_escalera = [], [], [], []
        caras_fachada, caras_tabique = [], []       # líneas abiertas: caras de muros
        for e in layout:
            t = e.dxftype()
            if t in ("LWPOLYLINE", "POLYLINE", "LINE") and not _cerrada(e):
                lg = _longitud_linea(e)
                if lg > 0:
                    if _es_capa(e, cc):
                        caras_fachada.append(lg)
                    elif _es_capa(e, ct):
                        caras_tabique.append(lg)
                continue
            if t in ("LWPOLYLINE", "POLYLINE"):
                if _es_capa(e, cc):
                    p = _poli(e, base)
                    if p:
                        contornos.append(p)
                elif _es_capa(e, cr):
                    p = _poli(e, base)
                    if p:
                        recintos.append(p)
                elif _es_capa(e, ct):
                    p = _poli(e, base)
                    if p:
                        tabiques.append(p)
                elif _es_capa(e, che):                   # hueco de escalera: perfora el suelo y lleva escalera
                    p = _poli(e, base)
                    if p:
                        huecos_forjado.append(p)
                        huecos_escalera.append(p)
                elif _es_capa(e, chf):                   # hueco en el suelo de esta planta
                    p = _poli(e, base)
                    if p:
                        huecos_forjado.append(p)
                elif _es_capa(e, chm):                   # hueco en muro sin carpintería
                    p = _poli(e, base)
                    if p:
                        huecos.append(hueco_de_poligono(p))
                elif _es_capa(e, cm):                  # mueble dibujado suelto
                    p = _poli(e, base)
                    if p:
                        muebles_dxf.append({"bloque": "Mueble", "formas": [p], "xform": None})
            elif t in ("TEXT", "MTEXT"):
                txt = e.plain_text() if t == "MTEXT" else e.dxf.text
                mm = _RE_H.search(txt or "")
                ip = e.dxf.insert
                if mm:
                    textos.append(((ip[0] - base[0], ip[1] - base[1]),
                                   float(mm.group(1).replace(",", "."))))
                elif (txt or "").strip().isdigit():          # número de recinto
                    numeros.append(((ip[0] - base[0], ip[1] - base[1]), txt.strip()))
            elif t == "INSERT":
                nom = nombre_efectivo(doc, e)
                u = nom.upper()
                if "HUECO" in u or "OPENING" in u:
                    tipo = "Hueco"
                elif "PUERTA" in u or "DOOR" in u:
                    tipo = "Puerta"
                elif "VENTANA" in u or "WINDOW" in u:
                    tipo = "Ventana"
                else:
                    # cualquier otro bloque dentro de la planta: un mueble
                    if e.dxf.name in doc.blocks and not _es_bloque_planta(e.dxf.name):
                        formas = huella_bloque(e.dxf.name)
                        if formas:
                            mm4 = e.matrix44()
                            r = [list(mm4.get_row(i)) for i in range(4)]
                            # ezdxf: vectores fila → aquí, columnas (traspuesta)
                            xf = [r[0][0], r[1][0], r[2][0], r[3][0] - base[0],
                                  r[0][1], r[1][1], r[2][1], r[3][1] - base[1],
                                  r[0][2], r[1][2], r[2][2], 0.0,
                                  0.0, 0.0, 0.0, 1.0]
                            muebles_dxf.append({"bloque": nom, "formas": formas, "xform": xf})
                    continue
                ext = extension_bloque(e.dxf.name)
                if not ext.has_data:
                    continue
                xa, xb = ext.extmin.x, ext.extmax.x
                m = e.matrix44()

                def w(x, y, m=m):
                    v = m.transform((x, y, 0))
                    return (v.x - base[0], v.y - base[1])

                huecos.append({
                    "tipo": tipo, "bloque": nom,
                    "eje": (w(xa, 0), w(xb, 0)),
                    "local": (xa, xb),
                    "m": m, "base": base,
                    "attr_alto": (_atributo(e, "ALTURA", "H") if tipo == "Puerta"
                                  else _atributo(e, "ALTURA", "DINTEL", "H") if tipo == "Hueco"
                                  else _atributo(e, "ALTURA_TOTAL", "DINTEL")),
                    "attr_alfeizar": _atributo(e, "ALFEIZAR", "ALFÉIZAR", "ANTEPECHO") if tipo != "Puerta" else None,
                })
        if not contornos:
            avisos.append(f"Planta «{nombre}»: sin contorno cerrado en la capa «{' / '.join(sorted(cc))}»; se omite.")
            continue
        rec = []
        for i, p in enumerate(recintos):
            h = None
            for (tx, ty), hv in textos:
                if _dentro((tx, ty), p):
                    h = hv
                    break
            num = next((s for pt, s in numeros if _dentro(pt, p)), None)
            area = _ccw(list(p))[1]
            cx = sum(q[0] for q in p) / len(p)
            cy = sum(q[1] for q in p) / len(p)
            rec.append({"pts": p, "h": h, "n": i + 1, "num": num or str(i + 1),
                        "area": area, "clave": f"R:{_r2(cx):.2f}:{_r2(cy):.2f}"})
        plantas.append({"nombre": nombre, "contornos": contornos,
                        "recintos": rec, "huecos": huecos,
                        "tabiques": tabiques, "muebles_dxf": muebles_dxf,
                        "huecos_forjado": huecos_forjado, "huecos_escalera": huecos_escalera,
                        "caras_fachada": caras_fachada, "caras_tabique": caras_tabique})
    plantas.sort(key=lambda p: orden_planta(p["nombre"]))
    return {"plantas": plantas, "avisos": avisos}


_RE_PB = re.compile(r"^(PB|P\.?\s*B\.?|P0|PLANTA\s*BAJA|BAJA|GROUND(?:\s*FLOOR)?|GF|PL?\s*0+)$")
_RE_SOT = re.compile(r"^(S|SOT|SOTANO|SÓTANO|B|BASEMENT|-)\s*\.?\s*(\d*)$")
_RE_PN = re.compile(r"^(?:P|PL|PLANTA|NIVEL|N|F|FLOOR|L|LEVEL)?\s*\.?\s*(\d+)\s*(?:ª|º|A)?$")


def orden_planta(nombre):
    """Clave de orden: planta baja primero, luego P1, P2… y al final el resto
    (ático, cubierta…) y los sótanos."""
    n = nombre.strip().upper()
    if _RE_PB.match(n):
        return (0, 0, n)
    m = _RE_PN.match(n)
    if m:
        return (1, int(m.group(1)), n)
    m = _RE_SOT.match(n)
    if m and (m.group(2) or m.group(1) != "B"):
        return (3, int(m.group(2) or 1), n)
    return (2, 0, n)


def hueco_de_poligono(p):
    """Polilínea cerrada de la capa de huecos en muro → hueco sin carpintería:
    el ancho es el lado mayor y el eje pasa por el centro del lado menor."""
    mejor, u = 0.0, (1.0, 0.0)
    for i in range(len(p)):
        (ax, ay), (bx, by) = p[i - 1], p[i]
        L = math.hypot(bx - ax, by - ay)
        if L > mejor:
            mejor, u = L, ((bx - ax) / L, (by - ay) / L)
    n = (-u[1], u[0])
    a = [q[0] * u[0] + q[1] * u[1] for q in p]
    b = [q[0] * n[0] + q[1] * n[1] for q in p]
    bm = (min(b) + max(b)) / 2

    def pt(s, t):
        return (u[0] * s + n[0] * t, u[1] * s + n[1] * t)
    return {"tipo": "Hueco", "bloque": "Polilínea de hueco", "eje": (pt(min(a), bm), pt(max(a), bm)),
            "attr_alto": None, "attr_alfeizar": None}


def _dentro(pt, poly):
    x, y = pt
    c = False
    n = len(poly)
    for i in range(n):
        x1, y1 = poly[i]
        x2, y2 = poly[(i + 1) % n]
        if (y1 > y) != (y2 > y):
            xi = x1 + (y - y1) * (x2 - x1) / (y2 - y1)
            if xi > x:
                c = not c
    return c


# =============================================================================
# 2. Geometría (manifold3d; sin Qt)
# =============================================================================

def _cs(polys):
    import manifold3d as m3d
    if not polys:
        return m3d.CrossSection()
    out = m3d.CrossSection()
    for p in polys:
        out = out + m3d.CrossSection([_ccw(list(p))[0]])
    return out


def _cs_dentro(cs, pt):
    """Punto dentro de una sección (regla par-impar sobre sus contornos)."""
    c = False
    for poly in cs.to_polygons():
        if _dentro(pt, [tuple(q) for q in poly]):
            c = not c
    return c


def construir_planta(pl, cota, altura_libre, camara, canto, op):
    """Sólidos de una planta. Devuelve (dict tipo -> [Manifold | caras], info, avisos)."""
    import manifold3d as m3d

    avisos = []
    hm = altura_libre + camara                       # altura de muros
    contorno = _cs(pl["contornos"])
    rec_cs = [(r, _cs([r["pts"]])) for r in pl["recintos"]]
    union_rec = _cs([r["pts"] for r in pl["recintos"]])
    muros = contorno - union_rec
    # huecos de forjado: los dibujados en ESTA planta perforan su suelo (el
    # forjado de techo de la planta de abajo); los de la planta de ENCIMA, el
    # forjado de techo de esta (y su falso techo)
    hf_propio = _cs(pl.get("huecos_forjado") or []) ^ contorno
    hf_arriba = _cs(op.get("hf_arriba") or []) ^ contorno
    if muros.is_empty():
        raise ErrorPlanta(f"Planta «{pl['nombre']}»: los recintos cubren todo el contorno; no quedan muros.")

    # ---- Huecos
    huecos_ok = []
    D = float(op["franja"])
    ov_planta = op.get("huecos_ov") or {}
    for e in lista_huecos(pl, op, ov_planta):
        h = dict(e["h"], tipo=e["tipo"])          # tipo final (puede venir cambiado)
        p = resolver(e, ov_planta.get(e["clave"]), op)
        z0, z1 = p["alfeizar"], p["dintel"]
        (ax, ay), (bx, by) = h["eje"]
        L = math.hypot(bx - ax, by - ay)
        ux, uy = (bx - ax) / L, (by - ay) / L
        if abs(p["ancho"] - L) > 5e-4 or abs(p["desplaza"]) > 5e-4:
            # ancho cambiado (centrado en el del DXF) y/o hueco desplazado a lo
            # largo del muro: + = a la derecha mirando el muro desde dentro
            mx, my = (ax + bx) / 2, (ay + by) / 2
            fuera_mas = not _cs_dentro(contorno, (mx - uy * 0.6, my + ux * 0.6))
            fuera_menos = not _cs_dentro(contorno, (mx + uy * 0.6, my - ux * 0.6))
            li = -1 if (fuera_mas and not fuera_menos) else 1
            mx -= li * ux * p["desplaza"]
            my -= li * uy * p["desplaza"]
            L = p["ancho"]
            ax, ay = mx - ux * L / 2, my - uy * L / 2
            bx, by = mx + ux * L / 2, my + uy * L / 2
        nx, ny = -uy, ux
        rect = [(ax - nx * D, ay - ny * D), (bx - nx * D, by - ny * D),
                (bx + nx * D, by + ny * D), (ax + nx * D, ay + ny * D)]
        banda = m3d.CrossSection([_ccw(rect)[0]])
        trozo = banda ^ muros
        sondas = []
        for t in (0.25, 0.5, 0.75):
            px, py = ax + (bx - ax) * t, ay + (by - ay) * t
            for s in (0.02, -0.02):
                sondas.append((px + nx * s, py + ny * s))
        piezas = [c for c in trozo.decompose() if any(_cs_dentro(c, s) for s in sondas)]
        pos = f"({(ax + bx) / 2:.2f}; {(ay + by) / 2:.2f})"
        if not piezas:
            avisos.append(f"{pl['nombre']}: {h['tipo'].lower()} «{h['bloque']}» en {pos} no está sobre ningún muro.")
            continue
        corte = m3d.CrossSection()
        for c in piezas:
            corte = corte + c
        if z1 > hm + 1e-6:
            avisos.append(f"{pl['nombre']}: {h['tipo'].lower()} en {pos} con dintel {z1:.2f} m por encima del muro ({hm:.2f} m); se limita.")
            z1 = hm
        if z1 <= z0:
            continue
        # recintos a los que abre el hueco: aviso si el dintel supera el falso techo
        if camara > 0:
            cerca = corte.offset(0.05, m3d.JoinType.Miter)
            for r, rcs in rec_cs:
                hr = r["h"] if r["h"] is not None else altura_libre
                if (cerca ^ rcs).area() > 1e-6 and z1 > hr + 1e-6:
                    avisos.append(f"{pl['nombre']}: {h['tipo'].lower()} en {pos}: dintel {z1:.2f} m por encima del falso techo del recinto {r['n']} ({hr:.2f} m).")
        # posición real del hueco en el muro: tramo a lo largo del eje y fondo
        pa, pb = [], []
        for poly in corte.to_polygons():
            for q in poly:
                dx, dy = q[0] - ax, q[1] - ay
                pa.append(dx * ux + dy * uy)
                pb.append(dx * nx + dy * ny)
        geo = {"o": (ax, ay), "u": (ux, uy), "n": (nx, ny),
               "a0": max(min(pa), 0.0), "a1": min(max(pa), L),
               "b0": min(pb), "b1": max(pb)}
        # lado interior: el que cae dentro del contorno del edificio
        mx, my = (ax + bx) / 2, (ay + by) / 2
        dentro_mas = _cs_dentro(contorno, (mx + nx * (geo["b1"] + 0.1), my + ny * (geo["b1"] + 0.1)))
        dentro_menos = _cs_dentro(contorno, (mx + nx * (geo["b0"] - 0.1), my + ny * (geo["b0"] - 0.1)))
        lado_int = -1 if (dentro_menos and not dentro_mas) else 1
        exterior = dentro_mas != dentro_menos
        sentido = lado_int if p["abre"] == "interior" else -lado_int
        huecos_ok.append({"tipo": e["tipo"], "tipo_dxf": e["tipo_dxf"], "bloque": h["bloque"], "corte": corte,
                          "ref": e["ref"], "clave": e["clave"], "params": p,
                          "sentido": sentido, "muro_exterior": exterior, "lado_int": lado_int,
                          "dxf": {"ancho": e["ancho"], "dintel": e["dintel"], "alfeizar": e["alfeizar"]},
                          "z0": z0, "z1": z1, "ancho": geo["a1"] - geo["a0"],
                          "espesor_muro": geo["b1"] - geo["b0"], "geo": geo,
                          "eje": [[ax, ay], [bx, by]]})

    solido = m3d.Manifold.extrude(muros, hm)
    for h in huecos_ok:
        za = h["z0"] - (_EPS if h["z0"] <= _EPS else 0.0)
        zb = h["z1"] + (_EPS if h["z1"] >= hm - _EPS else 0.0)
        solido = solido - m3d.Manifold.extrude(h["corte"], zb - za).translate((0, 0, za))
    res = {}
    losa = contorno
    if op["gen_forjado"] and canto > 0:
        if op.get("ocultar_frente", True):
            # el muro exterior sube hasta la cara superior del forjado y tapa su
            # canto: la fachada es una sola superficie, sin la línea del forjado
            tf = max(0.01, float(op.get("frente_esp", 0.05)))
            interior = contorno.offset(-tf, m3d.JoinType.Miter)
            frente = contorno - interior
            if not frente.is_empty():
                solido = solido + m3d.Manifold.extrude(frente, canto).translate((0, 0, hm))
                losa = interior
        if not hf_arriba.is_empty():                # huecos dibujados en la planta de encima
            losa = losa - hf_arriba
        res["forjado"] = [m3d.Manifold.extrude(losa, canto).translate((0, 0, cota + hm))]

    # ---- solera bajo la planta más baja: de −esp a 0 bajo los recintos
    if op.get("es_inferior") and op.get("gen_solera", True):
        esp_sol = float(op.get("esp_solera", 0.10))
        solera = union_rec - hf_propio if not hf_propio.is_empty() else union_rec
        if esp_sol > 0 and solera.area() > 1e-6:
            res["solera"] = [m3d.Manifold.extrude(solera, esp_sol).translate((0, 0, cota - esp_sol))]

    # ---- escaleras: en cada hueco de escalera, del suelo de la planta de abajo al de esta
    esc_info = []
    if op.get("gen_escaleras", True) and pl.get("huecos_escalera"):
        if op.get("cota_abajo") is None:
            avisos.append(f"{pl['nombre']}: hay hueco de escalera pero ninguna planta debajo; no se genera la escalera.")
        else:
            H = cota - float(op["cota_abajo"])
            ov_esc = op.get("escaleras_ov") or {}
            for k, p in enumerate(pl["huecos_escalera"], 1):
                clave = clave_escalera(p)
                _o, _u, _n, L, W = _rect_orientado(p)
                prm = parametros_escalera(ov_esc.get(clave), op, L, W, H)
                piezas_e, info_e, av_e = escalera(p, float(op["cota_abajo"]), H, prm)
                res.setdefault("escalera", []).extend(piezas_e)
                info_e.update({"clave": clave, "ref": f"E{k}", "planta": pl["nombre"], "params": prm})
                esc_info.append(info_e)
                avisos.extend(f"{pl['nombre']} E{k}: {a}" for a in av_e)
    res["escaleras_info"] = esc_info

    # ---- azotea: donde esta planta no tiene otra encima
    med_az = {}
    if op.get("gen_azotea", True):
        sup = _cs(op["contorno_sup"]) if op.get("contorno_sup") else None
        expuesta = contorno - sup if sup is not None else contorno
        if expuesta.area() > 0.5:
            zb = hm + max(canto, 0.0)
            ep = float(op.get("pretil_esp", 0.15))
            hp = float(op.get("pretil_alto", 1.10))
            anillo = contorno - contorno.offset(-ep, m3d.JoinType.Miter)
            if sup is not None:
                anillo = anillo - sup
            if hp > 0 and anillo.area() > 1e-4:
                med_az["pretil_ml"] = anillo.area() / ep             # por el eje (albardilla)
                # superficie por la cara exterior, con el mismo criterio que la fachada
                med_az["pretil_m2"] = _largo_sobre_borde(anillo, contorno) * hp
                med_az["pretil_m3"] = anillo.area() * hp
                solido = solido + m3d.Manifold.extrude(anillo, hp).translate((0, 0, zb))
                alb = anillo.offset(0.03, m3d.JoinType.Miter)
                if sup is not None:
                    alb = alb - sup
                res["albardilla"] = [m3d.Manifold.extrude(alb, 0.04).translate((0, 0, cota + zb + hp))]
            solado = expuesta - anillo
            med_az["azotea_m2"] = solado.area()
            if solado.area() > 1e-4:
                res["azotea"] = [m3d.Manifold.extrude(solado, 0.02).translate((0, 0, cota + zb))]
    res["muro"] = [solido.translate((0, 0, cota))]

    # ---- mobiliario según el tipo de cada habitación
    if rec_cs:
        puertas, ventanas = [], []
        for h in huecos_ok:
            g = h["geo"]
            am = (g["a0"] + g["a1"]) / 2
            mid = (g["o"][0] + g["u"][0] * am, g["o"][1] + g["u"][1] * am)
            al_suelo = h["tipo"] == "Puerta" or (h["tipo"] == "Hueco" and h["z0"] < 0.1)
            (puertas if al_suelo else ventanas).append((mid, g["u"], g["a1"] - g["a0"]))
        elegidos = op.get("habitaciones") or {}
        muebles = []
        con_dxf = set()                  # recintos que ya traen muebles en el DXF
        if op.get("muebles_dxf", True):
            for md in pl.get("muebles_dxf", []):
                mb = mueble_dxf(md, cota)
                if mb is None:
                    continue
                cxm, cym = mb.pop("centro")
                sala = next((r for r, _ in rec_cs if _dentro((cxm, cym), r["pts"])), None)
                mb["sala"] = sala["num"] if sala else "-"
                mb["tipo_hab"] = "dxf"
                if sala:
                    con_dxf.add(sala["clave"])
                muebles.append(mb)
        # muebles tipo: en todas si se pide, o solo en las habitaciones marcadas en la app
        a_amueblar = set(elegidos.get("_amueblar") or [])
        for r, _rcs in rec_cs:
            if r["clave"] in con_dxf:
                continue
            if not (op.get("gen_muebles", False) or r["clave"] in a_amueblar):
                continue
            tipo = tipo_hab(r, pl["recintos"], elegidos.get(r["clave"]))
            for mb in amueblar(r, tipo, puertas, ventanas, cota):
                mb["sala"] = r["num"]
                mb["tipo_hab"] = tipo
                muebles.append(mb)
        if muebles:
            res["muebles"] = muebles

    # ---- rótulos P1, P2… V1, V2… en el suelo, del lado interior
    if op.get("gen_rotulos", True):
        ht = float(op.get("rotulo_alto", 0.25))
        trazos = []
        for h in huecos_ok:
            g = h["geo"]
            (ox, oy), (ux, uy), (nx, ny) = g["o"], g["u"], g["n"]
            am = (g["a0"] + g["a1"]) / 2
            li = h.get("lado_int", 1)
            bt = (g["b1"] if li > 0 else g["b0"]) + li * (0.25 + ht / 2)
            cx, cy = ox + ux * am + nx * bt, oy + uy * am + ny * bt
            t = texto_trazos(h["ref"], cx, cy, ht)
            if t is not None:
                trazos.append(t)
        if op.get("rotulos_hab", True):
            for r, rcs in rec_cs:
                px, py = punto_interior(r["pts"])
                for txt, alto, dy in ((r["num"], ht * 1.6, ht * 0.75),
                                      (f"{r['area']:.2f}".replace(".", ",") + " m²", ht * 0.8, -ht * 0.6)):
                    t = texto_trazos(txt, px, py + dy, alto)
                    if t is not None:
                        trazos.append(t ^ rcs)
        if trazos:
            cs = m3d.CrossSection()
            for t in trazos:
                cs = cs + t
            res["rotulo"] = [m3d.Manifold.extrude(cs, 0.004).translate((0, 0, cota + 0.012))]

    if op["gen_falso_techo"] and camara > 0:
        esp = float(op["esp_falso_techo"])
        techos = []
        for r, rcs in rec_cs:
            hr = r["h"] if r["h"] is not None else altura_libre
            if hr + esp > hm + 1e-6:
                avisos.append(f"{pl['nombre']}: recinto {r['n']}: falso techo a {hr:.2f} m no cabe bajo el forjado ({hm:.2f} m); se omite.")
                continue
            reg = rcs - hf_arriba if not hf_arriba.is_empty() else rcs
            if reg.area() > 1e-6:
                techos.append(m3d.Manifold.extrude(reg, esp).translate((0, 0, cota + hr)))
        if techos:
            res["techo"] = techos

    if op["gen_suelos"]:
        if hf_propio.is_empty():
            res["suelo_caras"] = [[(x, y, cota) for x, y in r["pts"]] for r, _ in rec_cs]
        else:
            # con huecos en el suelo, el pavimento va como lámina fina (una cara no admite agujeros)
            suelo = union_rec - hf_propio
            if suelo.area() > 1e-6:
                res["suelo"] = [m3d.Manifold.extrude(suelo, 0.003).translate((0, 0, cota))]

    if op.get("gen_carpinteria", True):
        carp = []
        for h in huecos_ok:
            if h["tipo"] == "Hueco":                  # hueco sin carpintería
                continue
            piezas, xform = carpinteria(h, cota, op)
            if piezas:
                defin = (f"{h['tipo']} {etiqueta_modelo(h['tipo'], h['params']['modelo'])} "
                         f"{_dim(h['ancho'])}×{_dim(h['z1'] - h['z0'])}")
                firma = tuple((k, tuple(round(x, 4) for x in m.bounding_box()), round(m.volume(), 7))
                              for m, k in piezas)
                carp.append({"tipo": h["tipo"], "ref": h["ref"], "definicion": defin,
                             "piezas": piezas, "xform": xform, "firma": firma,
                             "info": _info_hueco(h)})
        if carp:
            res["carpinterias"] = carp

    try:
        medicion = medir_planta(pl, op, contorno=contorno, union_rec=union_rec, muros=muros,
                                rec_cs=rec_cs, huecos=huecos_ok, res=res, hm=hm,
                                altura_libre=altura_libre, camara=camara, canto=canto,
                                losa=losa, med_az=med_az, hf_propio=hf_propio, hf_arriba=hf_arriba)
    except Exception as ex:  # noqa: BLE001
        log.exception("medición")
        medicion = []
        avisos.append(f"{pl['nombre']}: no se pudo medir ({ex}).")
    info = {
        "medicion": medicion,
        "cota": cota, "altura_muros": hm, "altura_libre": altura_libre,
        "camara": camara, "canto": canto,
        "sup_contorno": contorno.area(), "sup_util": union_rec.area(),
        "sup_muros": muros.area(), "vol_muros": res["muro"][0].volume(),
        "puertas": sum(1 for h in huecos_ok if h["tipo"] == "Puerta"),
        "ventanas": sum(1 for h in huecos_ok if h["tipo"] == "Ventana"),
        "huecos": [_info_hueco(h) for h in huecos_ok],
        "escaleras": json.loads(json.dumps(esc_info)),
        "recintos": [{"clave": r["clave"], "num": r["num"], "area": r["area"],
                      "tipo": tipo_hab(r, pl["recintos"], (op.get("habitaciones") or {}).get(r["clave"]))}
                     for r in pl["recintos"]],
    }
    return res, info, avisos


# =============================================================================
# 2a. Mediciones
# =============================================================================

def _perimetro(pts):
    return sum(math.hypot(pts[i][0] - pts[i - 1][0], pts[i][1] - pts[i - 1][1]) for i in range(len(pts)))


def _dist_borde(pt, pts):
    """Distancia de un punto al contorno de un polígono."""
    x, y = pt
    d = float("inf")
    for i in range(len(pts)):
        (ax, ay), (bx, by) = pts[i - 1], pts[i]
        vx, vy = bx - ax, by - ay
        L2 = vx * vx + vy * vy
        t = 0.0 if L2 < 1e-12 else max(0.0, min(1.0, ((x - ax) * vx + (y - ay) * vy) / L2))
        d = min(d, math.hypot(x - ax - t * vx, y - ay - t * vy))
    return d


def _largo_sobre_borde(cs, borde, tol=1e-3):
    """Longitud del contorno de «cs» que va sobre el contorno de «borde»
    (p. ej. la cara exterior de un pretil, que coincide con la fachada)."""
    bordes = [[tuple(q) for q in p] for p in borde.to_polygons()]
    L = 0.0
    for poly in cs.to_polygons():
        pts = [tuple(q) for q in poly]
        for i in range(len(pts)):
            (ax, ay), (bx, by) = pts[i - 1], pts[i]
            m = ((ax + bx) / 2, (ay + by) / 2)
            if bordes and min(_dist_borde(m, b) for b in bordes) < tol:
                L += math.hypot(bx - ax, by - ay)
    return L


def _dim(v):
    """Medida con 2 decimales para los nombres (0.91×2.10), redondeada al mm y
    luego al cm, mitad hacia arriba: igual que la página web (3,605 → 3,61)."""
    cm = (math.floor(v * 1000 + 0.5) + 5) // 10
    return f"{cm // 100}.{cm % 100:02d}"


def _largo_tabique(poly):
    """Longitud de un tabique a partir de su polígono (exacta en rectángulos)."""
    pts = [tuple(q) for q in poly]
    A = _ccw(pts)[1]
    sp = _perimetro(pts) / 2
    return (sp + math.sqrt(max(0.0, sp * sp - 4 * A))) / 2


def medir_planta(pl, op, *, contorno, union_rec, muros, rec_cs, huecos, res, hm,
                 altura_libre, camara, canto, losa, med_az, hf_propio=None, hf_arriba=None):
    """Líneas de medición de una planta: [{cap, concepto, ud, cant}]."""
    import manifold3d as m3d
    L = []
    hf_propio = hf_propio if hf_propio is not None else m3d.CrossSection()
    hf_arriba = hf_arriba if hf_arriba is not None else m3d.CrossSection()

    def add(cap, concepto, ud, q):
        if q is not None and abs(q) > 1e-6:
            L.append({"cap": cap, "concepto": concepto, "ud": ud, "cant": round(float(q), 3)})

    def per(cs):
        return sum(_perimetro([tuple(q) for q in p]) for p in cs.to_polygons())

    add("01 Superficies", "Superficie construida", "m²", contorno.area())
    add("01 Superficies", "Superficie útil", "m²", union_rec.area())

    # muro exterior / tabiques: los tabiques vienen dibujados en su capa; si no,
    # se toma como muro exterior la franja de 40 cm junto al contorno
    tab = _cs(pl.get("tabiques") or [])
    if not tab.is_empty():
        tab = tab ^ muros
        ext = muros - tab
    else:
        ext = muros ^ (contorno - contorno.offset(-0.40, m3d.JoinType.Miter))
        tab = muros - ext
    frente = bool(op.get("ocultar_frente", True) and op.get("gen_forjado", True) and canto > 0)
    # la fábrica se mide solo en la altura del muro (hm): la franja del canto del
    # forjado va aparte, en «Revestimiento de frente de forjado» (no se mide dos veces)
    h_fach = hm
    h_ext = [h for h in huecos if h.get("muro_exterior")]
    h_int = [h for h in huecos if not h.get("muro_exterior")]
    a_ext = sum(h["ancho"] * (h["z1"] - h["z0"]) for h in h_ext)
    a_int = sum(h["ancho"] * (h["z1"] - h["z0"]) for h in h_int)
    P = per(contorno)
    add("02 Fachada", "Fábrica de muro exterior, deducidos huecos", "m²", P * h_fach - a_ext)
    add("02 Fachada", "Fábrica de muro exterior, volumen", "m³",
        ext.area() * hm - sum(h["ancho"] * (h["z1"] - h["z0"]) * h.get("espesor_muro", 0) for h in h_ext))
    add("02 Fachada", "Perímetro de fachada", "ml", P)
    if frente:
        add("02 Fachada", "Revestimiento de frente de forjado", "ml", P)

    # caras de las habitaciones: contra fachada (trasdosado) o contra tabique
    L_tras = 0.0
    for r, _rcs in rec_cs:
        pts = _ccw(list(r["pts"]))[0]
        for i in range(len(pts)):
            (ax, ay), (bx, by) = pts[i - 1], pts[i]
            lg = math.hypot(bx - ax, by - ay)
            if lg < 1e-6:
                continue
            ox, oy = (by - ay) / lg, -(bx - ax) / lg            # hacia fuera (CCW)
            prb = ((ax + bx) / 2 + ox * 0.03, (ay + by) / 2 + oy * 0.03)
            if _cs_dentro(ext, prb):
                L_tras += lg
    if pl.get("caras_fachada"):              # caras interiores dibujadas en el DXF
        L_tras = sum(pl["caras_fachada"])
    add("03 Trasdosados", "Trasdosado interior de fachada, deducidos huecos", "m²", L_tras * hm - a_ext)

    if pl.get("caras_tabique"):              # cada tabique tiene sus dos caras dibujadas
        L_tab = sum(pl["caras_tabique"]) / 2
    else:
        L_tab = sum(_largo_tabique(p) for p in tab.to_polygons()) if not tab.is_empty() else 0.0
    add("04 Tabiquería", "Tabique interior, deducidos huecos", "m²", L_tab * hm - a_int)
    add("04 Tabiquería", "Tabique interior, longitud", "ml", L_tab)

    # habitaciones: superficie, pintura y rodapié
    pintura = rodapie = 0.0
    elegidos = op.get("habitaciones") or {}
    for r, _rcs in rec_cs:
        pts = r["pts"]
        hr = r["h"] if r["h"] is not None else altura_libre
        pr = _perimetro(pts)
        huecos_cara = puertas_ancho = 0.0
        for h in huecos:
            g = h["geo"]
            am = (g["a0"] + g["a1"]) / 2
            mid = (g["o"][0] + g["u"][0] * am, g["o"][1] + g["u"][1] * am)
            esp = h.get("espesor_muro", 0.0)
            if _dist_borde(mid, pts) <= esp + 0.05:
                huecos_cara += h["ancho"] * max(0.0, min(h["z1"], hr) - h["z0"])
                if h["tipo"] == "Puerta" or (h["tipo"] == "Hueco" and h["z0"] < 0.1):
                    puertas_ancho += h["ancho"]
        tipo = etiqueta_hab(tipo_hab(r, pl["recintos"], elegidos.get(r["clave"])))
        add("05 Habitaciones", f"Recinto {r['num']} ({tipo})", "m²", r["area"])
        pintura += pr * hr - huecos_cara
        rodapie += pr - puertas_ancho
    util_suelo = (union_rec - hf_propio).area() if not hf_propio.is_empty() else union_rec.area()
    add("06 Solados", "Solería", "m²", util_suelo)
    add("06 Solados", "Rodapié", "ml", rodapie)

    techo = 0.0
    if op.get("gen_falso_techo", True) and camara > 0:
        esp_ft = float(op.get("esp_falso_techo", 0.015))
        for r, rcs in rec_cs:
            hr = r["h"] if r["h"] is not None else altura_libre
            if hr + esp_ft <= hm + 1e-6:
                techo += (rcs - hf_arriba).area() if not hf_arriba.is_empty() else rcs.area()
    util_techo = (union_rec - hf_arriba).area() if not hf_arriba.is_empty() else union_rec.area()
    add("07 Techos", "Falso techo", "m²", techo)
    add("08 Pinturas", "Pintura en paramentos verticales, deducidos huecos", "m²", pintura)
    add("08 Pinturas", "Pintura en techos", "m²", techo if techo > 0 else util_techo)

    if op.get("es_inferior") and op.get("gen_solera", True):
        esp_sol = float(op.get("esp_solera", 0.10))
        if esp_sol > 0:
            add("09 Estructura", f"Solera de hormigón, e={esp_sol:.2f} m".replace(".", ","), "m²", util_suelo)
            add("09 Estructura", "Solera de hormigón, volumen", "m³", util_suelo * esp_sol)
    if op.get("gen_forjado", True) and canto > 0:
        add("09 Estructura", "Forjado", "m²", losa.area())
        add("09 Estructura", "Forjado, volumen", "m³", losa.area() * canto)
        if not hf_arriba.is_empty():
            add("09 Estructura", "Huecos de forjado (deducidos)", "ud", len(hf_arriba.decompose()))
            add("09 Estructura", "Huecos de forjado, superficie deducida", "m²", hf_arriba.area())
            add("09 Estructura", "Borde de hueco de forjado (zuncho)", "ml", per(hf_arriba))

    add("10 Cubierta", "Solado de azotea", "m²", med_az.get("azotea_m2"))
    add("10 Cubierta", "Pretil de azotea", "m²", med_az.get("pretil_m2"))
    add("10 Cubierta", "Pretil de azotea, volumen", "m³", med_az.get("pretil_m3"))
    add("10 Cubierta", "Albardilla", "ml", med_az.get("pretil_ml"))

    # carpinterías por tipo y medida
    cuenta, vidrio, vierte, manillas = {}, 0.0, 0.0, 0
    balcon_m2 = baranda_ml = 0.0
    f = float(op.get("marco_ancho", 0.05))
    for h in huecos:
        p = h["params"]
        if h.get("muro_exterior") and h["z0"] < 0.1:
            vb = float(p.get("balcon", 0.0))
            if vb > 0.01:
                balcon_m2 += (h["ancho"] + 2 * BALCON_LATERAL) * vb
                if p.get("baranda") == "cristal":
                    baranda_ml += h["ancho"] + 2 * BALCON_LATERAL + 2 * vb
            elif p.get("baranda") == "cristal":
                baranda_ml += h["ancho"]
        medida = f"{_dim(h['ancho'])}×{_dim(h['z1'] - h['z0'])}".replace(".", ",")
        if h["tipo"] == "Hueco":
            k = (h["tipo"], f"{etiqueta_modelo('Hueco', p['modelo'])} {medida} "
                            f"({'fachada' if h.get('muro_exterior') else 'interior'})")
            cuenta[k] = cuenta.get(k, 0) + 1
            continue
        k = (h["tipo"], f"{h['tipo']} {etiqueta_modelo(h['tipo'], p['modelo']).lower()} {medida}")
        cuenta[k] = cuenta.get(k, 0) + 1
        if h["tipo"] == "Ventana":
            vidrio += max(0.0, h["ancho"] - 2 * f) * max(0.0, h["z1"] - h["z0"] - 2 * f)
            if op.get("alfeizar_ext", True) and h.get("muro_exterior") and h["z0"] > 0.1:
                vierte += h["ancho"] + 2 * float(op.get("vierte_vuelo", 0.02))
        else:
            if p["modelo"] in ("abatible_1", "entrada", "acristalada"):
                manillas += 1
            elif p["modelo"] in ("abatible_2", "acristalada_2"):
                manillas += 2
    for (tipo, txt), n in sorted(cuenta.items()):
        add("13 Huecos sin carpintería" if tipo == "Hueco" else "11 Carpintería", txt, "ud", n)
    add("11 Carpintería", "Acristalamiento de ventanas", "m²", vidrio)
    add("11 Carpintería", "Vierteaguas", "ml", vierte)
    add("11 Carpintería", "Manillas de puerta (juegos)", "ud", manillas)
    for e in res.get("escaleras_info") or []:
        etiqueta = dict(TIPOS_ESCALERA).get(e["tipo"], e["tipo"])
        add("14 Escaleras", f"Escalera {etiqueta.lower()} {e['ref']}, ancho {_dim(e['ancho'])} m".replace(".", ","),
            "ud", 1)
        add("14 Escaleras", f"Peldaños {e['ref']} (huella {_dim(e['huella'])} × tabica {e['tabica']:.3f} m)".replace(".", ","),
            "ud", e["peldanos"])
        add("14 Escaleras", f"Escalera {e['ref']}, volumen de hormigón", "m³", e["volumen"])
    add("10 Cubierta", "Balcón volado (losa)", "m²", balcon_m2)
    add("11 Carpintería", f"Barandilla de vidrio con pasamanos, h={BARANDA_ALTO:.2f} m".replace(".", ","),
        "ml", baranda_ml)

    cm = {}
    for mb in res.get("muebles", []):
        cm[mb["nombre"]] = cm.get(mb["nombre"], 0) + 1
    for nombre, n in sorted(cm.items()):
        add("12 Mobiliario", nombre, "ud", n)
    return L


def tabla_mediciones(por_planta):
    """{planta: [líneas]} → (columnas de planta, [(cap, concepto, ud, {planta: cant}, total)])."""
    plantas = list(por_planta)
    filas, orden = {}, []
    for pn in plantas:
        for ln in por_planta[pn]:
            k = (ln["cap"], ln["concepto"], ln["ud"])
            if k not in filas:
                filas[k] = {}
                orden.append(k)
            filas[k][pn] = filas[k].get(pn, 0.0) + ln["cant"]
    pos = {k: i for i, k in enumerate(orden)}
    orden.sort(key=lambda k: (k[0], pos[k]))
    return plantas, [(tr(c), tr(t), u, filas[(c, t, u)], sum(filas[(c, t, u)].values())) for c, t, u in orden]


def exportar_csv(ruta, por_planta, titulo=""):
    import csv
    plantas, filas = tabla_mediciones(por_planta)
    with open(ruta, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh, delimiter=";")
        if titulo:
            w.writerow([titulo])
        w.writerow([tr(x) for x in ["Capítulo", "Concepto", "Ud"]] + plantas + ["Total"])
        for c, t, u, q, tot in filas:
            w.writerow([c, t, u] + [f"{q.get(p, 0):.2f}".replace(".", ",") if p in q else ""
                                    for p in plantas] + [f"{tot:.2f}".replace(".", ",")])


def filas_superficies(sup):
    """Cuadro de superficies: [(planta, nº, uso, útil, construida, negrita)]."""
    out = []
    tu = tc = tb = 0.0
    for pn, d in sup.items():
        for r in d.get("recintos", []):
            out.append((pn, r.get("num", ""), etiqueta_hab(r.get("tipo", "")), r.get("area", 0.0), None, False))
        out.append((pn, "", "Superficie útil de la planta", d.get("util", 0.0), None, True))
        out.append((pn, "", "Superficie construida de la planta", None, d.get("construida", 0.0), True))
        if d.get("balcones", 0.0) > 1e-6:
            out.append((pn, "", "Balcones volados (no incluidos)", d["balcones"], None, False))
        tu += d.get("util", 0.0)
        tc += d.get("construida", 0.0)
        tb += d.get("balcones", 0.0)
    out.append(("TOTAL", "", "Superficie útil del edificio", tu, None, True))
    out.append(("TOTAL", "", "Superficie construida del edificio", None, tc, True))
    if tb > 1e-6:
        out.append(("TOTAL", "", "Balcones volados", tb, None, False))
    return [(pn, num, tr(uso), su, sc, neg) for pn, num, uso, su, sc, neg in out]


def superficies_de(edif):
    d = edif.ext[KEY]
    out = {}
    for n, p in (d.get("plantas") or {}).items():
        med = p.get("medicion", [])
        def q(concepto):
            return sum(x["cant"] for x in med if x["concepto"] == concepto)
        out[n] = {"recintos": p.get("recintos", []),
                  "util": p.get("sup_util", q("Superficie útil")),
                  "construida": p.get("sup_construida", q("Superficie construida")),
                  "balcones": q("Balcón volado (losa)")}
    return out


def exportar_xlsx(ruta, por_planta, titulo="", sup=None):
    """Libro Excel sin dependencias: hoja «Mediciones» y, si se da, «Superficies»."""
    plantas, filas = tabla_mediciones(por_planta)
    h1 = []
    if titulo:
        h1 += [[(titulo, 1)], []]
    h1.append([(tr(v), 1) for v in ["Capítulo", "Concepto", "Ud"] + plantas + ["Total"]])
    cap_ant = None
    for c, t, u, q, tot in filas:
        if c != cap_ant:
            h1.append([(c, 1)])
            cap_ant = c
        h1.append([("", 0), (t, 0), (u, 0)] + [(round(q[p], 3), 2) if p in q else ("", 0) for p in plantas]
                  + [(round(tot, 3), 3)])
    hojas = [(tr("Mediciones"), h1, [16, 52, 6] + [11] * len(plantas) + [12])]
    if sup:
        h2 = [[(tr("Cuadro de superficies") + (f" — {titulo}" if titulo else ""), 1)], [],
              [(tr(v), 1) for v in ("Planta", "Nº", "Uso", "Sup. útil (m²)", "Sup. construida (m²)")]]
        for pn, num, uso, su, sc, neg in filas_superficies(sup):
            h2.append([(pn, 1 if neg else 0), (num, 0), (uso, 1 if neg else 0),
                       (round(su, 2), 3 if neg else 2) if su is not None else ("", 0),
                       (round(sc, 2), 3 if neg else 2) if sc is not None else ("", 0)])
        hojas.append((tr("Superficies"), h2, [10, 6, 40, 16, 20]))
    _escribir_xlsx(ruta, hojas)


def exportar_superficies_csv(ruta, sup, titulo=""):
    import csv
    with open(ruta, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh, delimiter=";")
        if titulo:
            w.writerow([titulo])
        w.writerow([tr(x) for x in ["Planta", "Nº", "Uso", "Sup. útil (m²)", "Sup. construida (m²)"]])
        for pn, num, uso, su, sc, _neg in filas_superficies(sup):
            w.writerow([pn, num, uso,
                        f"{su:.2f}".replace(".", ",") if su is not None else "",
                        f"{sc:.2f}".replace(".", ",") if sc is not None else ""])


def _escribir_xlsx(ruta, hojas):
    """hojas = [(nombre, filas [[(valor, estilo)…]…], anchos)]. Estilos: 0 normal,
    1 negrita, 2 número 0,00, 3 número 0,00 en negrita."""
    import zipfile
    from xml.sax.saxutils import escape

    def col(i):
        s = ""
        i += 1
        while i:
            i, r = divmod(i - 1, 26)
            s = chr(65 + r) + s
        return s

    def celda(r, c, v, estilo=0):
        ref = f"{col(c)}{r}"
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return f'<c r="{ref}" s="{estilo if estilo in (2, 3) else 2}"><v>{v}</v></c>'
        if v in ("", None):
            return ""
        return f'<c r="{ref}" t="inlineStr" s="{estilo}"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>'

    def hoja_xml(filas, anchos):
        xs = []
        for r, fila in enumerate(filas, 1):
            xs.append(f'<row r="{r}">' + "".join(celda(r, c, v, s) for c, (v, s) in enumerate(fila)) + "</row>")
        cols = "".join(f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>' for i, w in enumerate(anchos))
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f'<cols>{cols}</cols><sheetData>{"".join(xs)}</sheetData></worksheet>')
    estilos = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
               '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
               '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
               '<fills count="2"><fill><patternFill patternType="none"/></fill>'
               '<fill><patternFill patternType="gray125"/></fill></fills>'
               '<borders count="1"><border/></borders>'
               '<cellStyleXfs count="1"><xf/></cellStyleXfs>'
               '<cellXfs count="4"><xf/><xf fontId="1" applyFont="1"/>'
               '<xf numFmtId="4" applyNumberFormat="1"/>'
               '<xf numFmtId="4" fontId="1" applyNumberFormat="1" applyFont="1"/></cellXfs>'
               '</styleSheet>')
    n = len(hojas)
    ws = "".join(f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" ContentType="application/'
                 f'vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(n))
    sheets = "".join(f'<sheet name="{escape(nombre[:31])}" sheetId="{i + 1}" r:id="rId{i + 1}"/>'
                     for i, (nombre, _f, _a) in enumerate(hojas))
    rels = "".join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/'
                   f'2006/relationships/worksheet" Target="worksheets/sheet{i + 1}.xml"/>' for i in range(n))
    rels += (f'<Relationship Id="rId{n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/'
             f'2006/relationships/styles" Target="styles.xml"/>')
    with zipfile.ZipFile(ruta, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                   + ws +
                   '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                   '</Types>')
        z.writestr("_rels/.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                   '</Relationships>')
        z.writestr("xl/workbook.xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                   'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                   f'<sheets>{sheets}</sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + rels + '</Relationships>')
        for i, (_nombre, filas, anchos) in enumerate(hojas):
            z.writestr(f"xl/worksheets/sheet{i + 1}.xml", hoja_xml(filas, anchos))
        z.writestr("xl/styles.xml", estilos)


# Tipografía de trazos para los rótulos (caja 0.6 × 1.0)
_GLIFOS = {
    "0": [[(0, 0), (0.6, 0), (0.6, 1), (0, 1), (0, 0)]],
    "1": [[(0.15, 0.8), (0.35, 1), (0.35, 0)], [(0.15, 0), (0.55, 0)]],
    "2": [[(0, 1), (0.6, 1), (0.6, 0.5), (0, 0.5), (0, 0), (0.6, 0)]],
    "3": [[(0, 1), (0.6, 1), (0.6, 0), (0, 0)], [(0.1, 0.5), (0.6, 0.5)]],
    "4": [[(0, 1), (0, 0.45), (0.6, 0.45)], [(0.45, 0.75), (0.45, 0)]],
    "5": [[(0.6, 1), (0, 1), (0, 0.5), (0.6, 0.5), (0.6, 0), (0, 0)]],
    "6": [[(0.6, 1), (0, 1), (0, 0), (0.6, 0), (0.6, 0.5), (0, 0.5)]],
    "7": [[(0, 1), (0.6, 1), (0.25, 0)]],
    "8": [[(0, 0), (0.6, 0), (0.6, 1), (0, 1), (0, 0)], [(0, 0.5), (0.6, 0.5)]],
    "9": [[(0.6, 0.5), (0, 0.5), (0, 1), (0.6, 1), (0.6, 0), (0, 0)]],
    "P": [[(0, 0), (0, 1), (0.6, 1), (0.6, 0.5), (0, 0.5)]],
    "V": [[(0, 1), (0.3, 0), (0.6, 1)]],
    ",": [[(0.3, 0.12), (0.18, -0.18)]],
    "m": [[(0, 0), (0, 0.6), (0.3, 0.6), (0.3, 0)], [(0.3, 0.6), (0.6, 0.6), (0.6, 0)]],
    "²": [[(0.05, 1.05), (0.4, 1.05), (0.4, 0.88), (0.05, 0.78), (0.05, 0.65), (0.42, 0.65)]],
}


def punto_interior(pts):
    """Un punto dentro del polígono, lo más centrado posible (para rótulos)."""
    cx = sum(p[0] for p in pts) / len(pts)
    cy = sum(p[1] for p in pts) / len(pts)
    if _dentro((cx, cy), pts):
        return cx, cy
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    mejor, dmejor = (cx, cy), -1.0
    for i in range(1, 10):
        for j in range(1, 10):
            q = (min(xs) + (max(xs) - min(xs)) * i / 10, min(ys) + (max(ys) - min(ys)) * j / 10)
            if _dentro(q, pts):
                d = min(math.hypot(q[0] - a[0], q[1] - a[1]) for a in pts)
                if d > dmejor:
                    mejor, dmejor = q, d
    return mejor


# Muebles del DXF: alto y material según el nombre del bloque
_MUEBLE_DXF = [
    (("ARMARIO", "WARDROBE", "ROPERO", "CLOSET"), 2.20, "lacado"),
    (("FRIGO", "NEVERA", "FRIDGE"), 1.85, "electro"),
    (("ESTANTER", "LIBRER", "SHELF", "BOOKCASE"), 1.90, "mueble"),
    (("SOFA", "SOFÁ", "SILLON", "SILLÓN", "COUCH"), 0.85, "tela"),
    (("SILLA", "CHAIR"), 0.90, "mueble"),
    (("MESITA", "NOCHE", "NIGHTSTAND"), 0.55, "mueble"),
    (("CAMA", "BED"), 0.55, "colchon"),
    (("INODORO", "WC", "VATER", "TOILET"), 0.80, "sanitario"),
    (("BIDE", "BIDÉ"), 0.40, "sanitario"),
    (("LAVABO", "SINK", "BASIN"), 0.85, "sanitario"),
    (("BAÑERA", "BANERA", "BATH"), 0.55, "sanitario"),
    (("DUCHA", "PLATO", "SHOWER"), 0.05, "sanitario"),
    (("LAVADORA", "SECADORA", "LAVAVAJ", "WASH"), 0.85, "electro"),
    (("COCINA", "ENCIMERA", "FREGADERO", "PLACA", "HORNO", "KITCHEN", "COUNTER", "OVEN", "STOVE"), 0.90, "lacado"),
    (("TV", "TELE"), 0.50, "mueble"),
    (("COCHE", "CAR", "AUTO"), 1.45, "electro"),
    (("MESA", "TABLE", "ESCRITORIO", "DESK"), 0.75, "mueble"),
]


def mueble_dxf(md, cota):
    """Mueble del DXF extruido a su altura típica, colocado como su bloque."""
    import manifold3d as m3d
    u = md["bloque"].upper()
    alto, mat = 0.75, "mueble"
    for claves, h, k in _MUEBLE_DXF:
        if any(c in u for c in claves):
            alto, mat = h, k
            break
    cs = m3d.CrossSection()
    for f in md["formas"]:
        try:
            cs = cs + m3d.CrossSection([_ccw(list(f))[0]])
        except Exception:  # noqa: BLE001
            pass
    if cs.is_empty() or cs.area() < 1e-4:
        return None
    sol = m3d.Manifold.extrude(cs, alto)
    xf = md["xform"]
    if xf is None:                                   # polilínea suelta: ya en planta
        xf = [1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0]
    xf = list(xf)
    xf[11] = cota
    bb = cs.bounds()
    lx, ly = (bb[0] + bb[2]) / 2, (bb[1] + bb[3]) / 2
    centro = (xf[0] * lx + xf[1] * ly + xf[3], xf[4] * lx + xf[5] * ly + xf[7])
    nombre = md["bloque"] if not md["bloque"].startswith("*") else "Mueble"
    return {"nombre": nombre, "piezas": [(sol, mat)], "xform": xf,
            "firma": ("dxf", md["bloque"], round(cs.area(), 5), alto) if md["xform"] is not None
            else ("dxf", id(md)), "centro": centro}


def texto_trazos(texto, cx, cy, alto):
    """Texto (P, V y cifras) como sección plana centrada en (cx, cy), legible en planta."""
    import manifold3d as m3d
    w = alto * 0.14                       # grueso del trazo
    paso = alto * 0.85
    total = paso * (len(texto) - 1) + alto * 0.6
    x0, y0 = cx - total / 2, cy - alto / 2
    out = m3d.CrossSection()
    for i, ch in enumerate(texto.upper()):
        for linea in _GLIFOS.get(ch, []):
            for (xa, ya), (xb, yb) in zip(linea, linea[1:]):
                ax, ay = x0 + i * paso + xa * alto, y0 + ya * alto
                bx, by = x0 + i * paso + xb * alto, y0 + yb * alto
                L = math.hypot(bx - ax, by - ay)
                if L < 1e-9:
                    continue
                ux, uy = (bx - ax) / L, (by - ay) / L
                nx, ny = -uy * w / 2, ux * w / 2
                ex, ey = ux * w / 2, uy * w / 2       # remate cuadrado
                pts = [(ax - ex - nx, ay - ey - ny), (bx + ex - nx, by + ey - ny),
                       (bx + ex + nx, by + ey + ny), (ax - ex + nx, ay - ey + ny)]
                out = out + m3d.CrossSection([_ccw(pts)[0]])
    return None if out.is_empty() else out


# =============================================================================
# 2b. Habitaciones y mobiliario
# =============================================================================

TIPOS_HAB = [("salon_comedor", "Salón-comedor"), ("salon", "Salón"), ("comedor", "Comedor"),
             ("cocina", "Cocina"), ("dormitorio_principal", "Dormitorio principal (cama doble)"),
             ("dormitorio", "Dormitorio (cama individual)"), ("bano", "Baño con bañera"),
             ("bano_ducha", "Baño con plato de ducha y mampara"), ("aseo", "Aseo"),
             ("despacho", "Despacho"), ("lavadero", "Lavadero"), ("vestibulo", "Vestíbulo / recibidor"),
             ("pasillo", "Pasillo / distribuidor"), ("terraza", "Terraza"), ("garaje", "Garaje"),
             ("almacen", "Almacén / trastero"), ("ninguno", "Sin muebles")]


def etiqueta_hab(tipo):
    return dict(TIPOS_HAB).get(tipo, tipo)


def sugerir_tipo(rec, recs):
    """Tipo de habitación propuesto por superficie y forma (el usuario decide)."""
    xs = [p[0] for p in rec["pts"]]
    ys = [p[1] for p in rec["pts"]]
    a, b = max(xs) - min(xs), max(ys) - min(ys)
    corto, largo = min(a, b), max(a, b)
    A = rec["area"]
    if corto < 1.3 and largo / max(corto, 0.01) >= 2.2:
        return "pasillo"
    if A < 3.5:
        return "aseo"
    if A < 7.0:
        return "bano"
    if A >= 15 and A >= max(r["area"] for r in recs) - 1e-6:
        return "salon_comedor"
    if A >= 12:
        return "dormitorio_principal"
    return "dormitorio"


def lista_recintos(pl):
    """Recintos de una planta con su número (del DXF) y tipo sugerido."""
    out = []
    for r in pl["recintos"]:
        out.append({"clave": r["clave"], "num": r["num"], "area": r["area"],
                    "sugerido": sugerir_tipo(r, pl["recintos"])})
    return out


def tipo_hab(rec, recs, elegido):
    if not elegido or elegido == "auto":
        return sugerir_tipo(rec, recs)
    return elegido


# ---- piezas de mobiliario (x a lo largo de la pared, y hacia la sala, z arriba)

def _patas(x0, x1, y0, y1, h, g=0.04, k="mueble"):
    return [(_bx(x, x + g, y, y + g, 0, h), k)
            for x in (x0, x1 - g) for y in (y0, y1 - g)]


def _silla(x, y, mirando_y=True):
    """Silla de 0,45 × 0,45 con el respaldo del lado contrario a la mesa."""
    p = _patas(x, x + 0.45, y, y + 0.45, 0.43)
    p.append((_bx(x, x + 0.45, y, y + 0.45, 0.43, 0.47), "mueble"))
    yb = (y + 0.41, y + 0.45) if mirando_y else (y, y + 0.04)
    p.append((_bx(x, x + 0.45, yb[0], yb[1], 0.47, 0.90), "mueble"))
    return p


def _cama(x, wc, lc=2.0):
    p = [(_bx(x, x + wc, 0.05, lc, 0, 0.30), "mueble"),
         (_bx(x + 0.02, x + wc - 0.02, 0.07, lc - 0.02, 0.30, 0.50), "colchon"),
         (_bx(x - 0.01, x + wc + 0.01, 0.75, lc, 0.48, 0.55), "tela"),
         (_bx(x, x + wc, 0, 0.05, 0, 1.0), "mueble")]
    n = 2 if wc > 1.2 else 1
    wa = (wc - 0.15) / n - 0.05
    for i in range(n):
        xa = x + 0.1 + i * (wa + 0.05)
        p.append((_bx(xa, xa + wa, 0.12, 0.50, 0.50, 0.62), "colchon"))
    return p


def mueble(nombre, w=None):
    """(ancho, fondo, piezas, etiqueta) de una pieza o conjunto del catálogo."""
    if nombre in ("dorm_doble", "dorm_ind"):
        wc = 1.5 if nombre == "dorm_doble" else 0.9
        p = [(_bx(0, 0.45, 0, 0.40, 0, 0.55), "mueble")]
        p += _cama(0.5, wc)
        p.append((_bx(wc + 0.55, wc + 1.0, 0, 0.40, 0, 0.55), "mueble"))
        return wc + 1.0, 2.05, p, "Cama doble con mesitas" if wc > 1.2 else "Cama individual con mesitas"
    if nombre in ("cama_doble", "cama_ind"):
        wc = 1.5 if nombre == "cama_doble" else 0.9
        return wc, 2.05, _cama(0.0, wc), "Cama doble" if wc > 1.2 else "Cama individual"
    if nombre == "armario":
        w = w or 1.8
        p = [(_bx(0, w, 0, 0.60, 0, 2.20), "lacado")]
        n = max(2, round(w / 0.5))
        for i in range(1, n):
            xi = i * w / n
            p.append((_bx(xi - 0.002, xi + 0.002, 0.60, 0.605, 0.05, 2.15), "mueble"))
            if i % 2 == 1:
                p.append((_bx(xi - 0.03, xi - 0.015, 0.60, 0.625, 0.95, 1.25), "manilla"))
                p.append((_bx(xi + 0.015, xi + 0.03, 0.60, 0.625, 0.95, 1.25), "manilla"))
        return w, 0.62, p, f"Armario {w:.2f} m"
    if nombre == "estar":
        w = 2.1
        p = [(_bx(0, w, 0.15, 0.90, 0, 0.42), "tela"), (_bx(0, w, 0, 0.22, 0, 0.85), "tela"),
             (_bx(0, 0.18, 0, 0.90, 0, 0.62), "tela"), (_bx(w - 0.18, w, 0, 0.90, 0, 0.62), "tela")]
        p += _patas(0.5, 1.6, 1.30, 1.90, 0.36)
        p.append((_bx(0.5, 1.6, 1.30, 1.90, 0.36, 0.40), "mueble"))
        return w, 1.90, p, "Sofá con mesa baja"
    if nombre == "tv":
        w = 1.6
        return w, 0.42, [(_bx(0, w, 0, 0.42, 0, 0.50), "mueble"),
                         (_bx(0.25, 1.35, 0.12, 0.17, 0.55, 1.20), "encimera"),
                         (_bx(0.7, 0.9, 0.08, 0.22, 0.50, 0.55), "encimera")], "Mueble TV"
    if nombre == "comedor":
        w, d = 1.60, 2.00          # mesa 1,60 × 0,90 + sillas a los lados largos
        p = _patas(0.0, 1.60, 0.55, 1.45, 0.71)
        p.append((_bx(0.0, 1.60, 0.55, 1.45, 0.71, 0.75), "mueble"))
        for x in (0.25, 0.90):
            p += _silla(x, 0.05, mirando_y=False)
            p += _silla(x, 1.50, mirando_y=True)
        return w, d, p, "Mesa de comedor con 4 sillas"
    if nombre == "mesa_cocina":
        p = _patas(0.0, 1.0, 0.5, 1.2, 0.71)
        p.append((_bx(0.0, 1.0, 0.5, 1.2, 0.71, 0.75), "mueble"))
        p += _silla(0.28, 0.0, mirando_y=False)
        p += _silla(0.28, 1.25, mirando_y=True)
        return 1.0, 1.70, p, "Mesa de cocina con 2 sillas"
    if nombre == "aparador":
        return 1.6, 0.45, [(_bx(0, 1.6, 0, 0.45, 0, 0.85), "mueble")], "Aparador"
    if nombre == "cocina":
        w = max(1.8, w or 2.4)
        wb = w - 0.62                              # muebles bajos; al final, frigorífico
        p = [(_bx(0, wb, 0.05, 0.58, 0, 0.10), "encimera"),
             (_bx(0, wb, 0, 0.58, 0.10, 0.86), "lacado"),
             (_bx(0, wb, 0, 0.62, 0.86, 0.90), "encimera"),
             (_bx(0, wb, 0, 0.35, 1.45, 2.15), "lacado"),
             (_bx(wb * 0.15, wb * 0.15 + 0.6, 0.06, 0.56, 0.90, 0.905), "encimera"),   # placa
             (_bx(wb * 0.6, min(wb - 0.05, wb * 0.6 + 0.8), 0.10, 0.50, 0.895, 0.91), "electro"),  # fregadero
             (_bx(wb + 0.02, w, 0, 0.65, 0, 1.85), "electro")]
        for i in range(1, max(2, int(wb / 0.6)) + 1):
            xi = min(wb - 0.05, i * wb / max(2, int(wb / 0.6)) - 0.3)
            p.append((_bx(xi - 0.1, xi + 0.1, 0.58, 0.60, 0.78, 0.80), "manilla"))
        return w, 0.65, p, f"Cocina {w:.2f} m con frigorífico"
    if nombre == "inodoro":
        return 0.40, 0.70, [(_bx(0.01, 0.39, 0, 0.18, 0.40, 0.80), "sanitario"),
                            (_bx(0.03, 0.37, 0.15, 0.68, 0, 0.42), "sanitario")], "Inodoro"
    if nombre == "lavabo":
        return 0.60, 0.47, [(_bx(0, 0.60, 0, 0.45, 0.10, 0.82), "lacado"),
                            (_bx(0, 0.60, 0, 0.47, 0.82, 0.86), "sanitario"),
                            (_bx(0.1, 0.5, 0, 0.02, 1.0, 1.7), "vidrio")], "Lavabo con mueble"
    if nombre == "banera":
        caja = _bx(0, 1.60, 0, 0.70, 0, 0.55) - _bx(0.07, 1.53, 0.07, 0.63, 0.12, 0.60)
        return 1.60, 0.70, [(caja, "sanitario")], "Bañera"
    if nombre == "ducha":
        # plato 1,20 × 0,80 y mampara de vidrio: frontal (fija + corredera) y lateral
        p = [(_bx(0, 1.20, 0, 0.80, 0, 0.04), "sanitario"),
             (_bx(0.02, 0.64, 0.775, 0.785, 0.04, 2.0), "vidrio"),         # hoja fija
             (_bx(0.58, 1.18, 0.787, 0.797, 0.04, 2.0), "vidrio"),         # hoja corredera
             (_bx(1.185, 1.195, 0.02, 0.78, 0.04, 2.0), "vidrio"),         # lateral
             (_bx(0.0, 1.20, 0.77, 0.80, 2.0, 2.02), "manilla"),           # perfil superior
             (_bx(1.18, 1.20, 0.0, 0.80, 2.0, 2.02), "manilla"),
             (_bx(0.66, 0.68, 0.797, 0.81, 0.95, 1.25), "manilla")]        # tirador
        return 1.20, 0.80, p, "Plato de ducha con mampara de vidrio"
    if nombre == "despacho":
        p = _patas(0, 1.4, 0, 0.7, 0.72)
        p.append((_bx(0, 1.4, 0, 0.7, 0.72, 0.75), "mueble"))
        p += _silla(0.47, 0.80, mirando_y=True)
        return 1.4, 1.25, p, "Mesa de despacho con silla"
    if nombre == "estanteria":
        p = [(_bx(0, 0.9, 0, 0.35, 0, 0.02), "mueble"), (_bx(0, 0.02, 0, 0.35, 0, 1.9), "mueble"),
             (_bx(0.88, 0.9, 0, 0.35, 0, 1.9), "mueble"), (_bx(0, 0.9, 0, 0.02, 0, 1.9), "mueble")]
        for z in (0.4, 0.8, 1.2, 1.6, 1.88):
            p.append((_bx(0, 0.9, 0, 0.35, z, z + 0.02), "mueble"))
        return 0.9, 0.35, p, "Estantería"
    if nombre == "lavadero":
        return 1.22, 0.60, [(_bx(0, 0.60, 0, 0.60, 0, 0.85), "electro"),
                            (_bx(0.62, 1.22, 0, 0.50, 0, 0.85), "sanitario")], "Lavadora y pila"
    if nombre == "zapatero":
        return 1.0, 0.35, [(_bx(0, 1.0, 0, 0.35, 0, 0.90), "mueble")], "Zapatero"
    raise KeyError(nombre)


# Qué lleva cada tipo: (pieza, «pared» | «centro», alto que no debe tapar ventanas)
PROGRAMA = {
    "dormitorio_principal": [("dorm_doble|cama_doble", "pared", False), ("armario", "pared", True)],
    "dormitorio": [("dorm_ind|cama_ind", "pared", False), ("armario", "pared", True),
                   ("despacho", "pared", False)],
    "salon": [("estar", "pared", False), ("tv", "frente", False)],
    "salon_comedor": [("estar", "pared", False), ("tv", "frente", False), ("comedor", "centro", False)],
    "comedor": [("comedor", "centro", False), ("aparador", "pared", False)],
    "cocina": [("cocina", "pared", True), ("mesa_cocina", "centro", False)],
    "bano": [("banera", "pared", False), ("inodoro", "pared", False), ("lavabo", "pared", False)],
    "bano_ducha": [("ducha", "pared", False), ("inodoro", "pared", False), ("lavabo", "pared", False)],
    "aseo": [("inodoro", "pared", False), ("lavabo", "pared", False)],
    "despacho": [("despacho", "pared", False), ("estanteria", "pared", True)],
    "lavadero": [("lavadero", "pared", False)],
    "vestibulo": [("zapatero", "pared", False)],
}


class _Sala:
    """Coloca muebles en un recinto sin invadir puertas (ni ventanas, los altos)."""

    def __init__(self, pts, puertas, ventanas):
        import manifold3d as m3d
        self.m3d = m3d
        self.pts = _ccw(list(pts))[0]
        self.cs = m3d.CrossSection([self.pts])
        self.ocupado = m3d.CrossSection()
        self.ventanas = m3d.CrossSection()
        for (mx, my), (ux, uy), w in puertas:          # zona de paso y de giro
            # a lo largo del muro: el hueco + 10 cm; a través: el giro de la hoja
            self.ocupado = self.ocupado + self._rect(0, 0, (ux, uy), (-uy, ux), w + 0.2,
                                                     2 * (w + 0.1), centro=(mx, my))
        for (mx, my), (ux, uy), w in ventanas:
            self.ventanas = self.ventanas + self._rect(0, 0, (ux, uy), (-uy, ux), w + 0.2, 1.4,
                                                       centro=(mx, my))
        self.normales = []

    def _rect(self, ox, oy, t, n, w, d, centro=None):
        if centro is not None:
            ox = centro[0] - t[0] * w / 2 - n[0] * d / 2
            oy = centro[1] - t[1] * w / 2 - n[1] * d / 2
        pts = [(ox, oy), (ox + t[0] * w, oy + t[1] * w),
               (ox + t[0] * w + n[0] * d, oy + t[1] * w + n[1] * d), (ox + n[0] * d, oy + n[1] * d)]
        return self.m3d.CrossSection([_ccw(pts)[0]])

    def _cabe(self, fp, alto):
        if (fp - self.cs).area() > 1e-4:
            return False
        if (fp ^ self.ocupado).area() > 1e-4:
            return False
        if alto and (fp ^ self.ventanas).area() > 1e-4:
            return False
        return True

    def contra_pared(self, w, d, alto=False, frente_a=None, anchos=None):
        """Coloca w × d con la espalda a una pared. Devuelve (origen, t, n, w) o None."""
        aristas = []
        n_p = len(self.pts)
        for i in range(n_p):
            (x0, y0), (x1, y1) = self.pts[i], self.pts[(i + 1) % n_p]
            L = math.hypot(x1 - x0, y1 - y0)
            if L < 0.3:
                continue
            t = ((x1 - x0) / L, (y1 - y0) / L)
            n = (-t[1], t[0])                              # hacia dentro (polígono CCW)
            pref = L
            if frente_a is not None:                       # p. ej. la TV frente al sofá
                pref = L - 100 * (n[0] * frente_a[0] + n[1] * frente_a[1])
            aristas.append((pref, (x0, y0), t, n, L))
        aristas.sort(key=lambda a: -a[0])
        for ww in (anchos or [w]):
            for _pref, (x0, y0), t, n, L in aristas:
                if L < ww + 0.02:
                    continue
                pos = [(L - ww) / 2] + [0.02 + k * 0.1 for k in range(int((L - ww - 0.04) / 0.1) + 1)]
                for s in pos:
                    ox, oy = x0 + t[0] * s + n[0] * 0.01, y0 + t[1] * s + n[1] * 0.01
                    fp = self._rect(ox, oy, t, n, ww, d)
                    if self._cabe(fp, alto):
                        self.ocupado = self.ocupado + fp.offset(0.05, self.m3d.JoinType.Miter)
                        return (ox, oy), t, n, ww
        return None

    def centro(self, w, d):
        """En el centro de la sala, alineado con su pared más larga."""
        A = cx = cy = 0.0
        n_p = len(self.pts)
        mejor = (0.0, (1.0, 0.0))
        for i in range(n_p):
            (x0, y0), (x1, y1) = self.pts[i], self.pts[(i + 1) % n_p]
            cr = x0 * y1 - x1 * y0
            A += cr
            cx += (x0 + x1) * cr
            cy += (y0 + y1) * cr
            L = math.hypot(x1 - x0, y1 - y0)
            if L > mejor[0]:
                mejor = (L, ((x1 - x0) / L, (y1 - y0) / L))
        if abs(A) < 1e-9:
            return None
        cx, cy = cx / (3 * A), cy / (3 * A)
        t = mejor[1]
        n = (-t[1], t[0])
        for dx, dy in [(0, 0)] + [(i * 0.25, j * 0.25) for i in range(-4, 5) for j in range(-4, 5) if i or j]:
            c = (cx + t[0] * dx + n[0] * dy, cy + t[1] * dx + n[1] * dy)
            fp = self._rect(0, 0, t, n, w, d, centro=c)
            if self._cabe(fp, False):
                self.ocupado = self.ocupado + fp.offset(0.05, self.m3d.JoinType.Miter)
                return (c[0] - t[0] * w / 2 - n[0] * d / 2, c[1] - t[1] * w / 2 - n[1] * d / 2), t, n, w
        return None


def amueblar(rec, tipo, puertas, ventanas, cota):
    """Muebles de un recinto: [{nombre, piezas (locales), xform, firma}]."""
    out = []
    sala = _Sala(rec["pts"], puertas, ventanas)
    normal_estar = None
    for opciones_pieza, modo, alto in PROGRAMA.get(tipo, []):
        alternativas = opciones_pieza.split("|")
        if alternativas[0] == "banera":
            alternativas = ["banera", "ducha"]
        colocado = None
        for pieza in alternativas:
            colocado = _colocar(sala, pieza, modo, alto, normal_estar)
            if colocado is not None:
                break
        if colocado is None:
            continue
        (ox, oy), t, n, ww = colocado
        w, d, piezas, etiqueta = mueble(pieza, ww if pieza in ("armario", "cocina") else None)
        if pieza == "estar":
            normal_estar = n
        piezas = [(m, k) for m, k in piezas if m is not None]
        firma = (pieza, round(w, 3))
        xform = [t[0], n[0], 0.0, ox, t[1], n[1], 0.0, oy, 0.0, 0.0, 1.0, cota, 0.0, 0.0, 0.0, 1.0]
        out.append({"nombre": etiqueta, "piezas": piezas, "xform": xform, "firma": firma})
    return out


def _colocar(sala, pieza, modo, alto, normal_estar):
    """Busca sitio para una pieza; (origen, t, n, ancho) o None."""
    w0, d0, _p, _e = mueble(pieza)
    if modo == "centro":
        return sala.centro(w0, d0)
    if pieza in ("armario", "cocina"):
        anchos = ([2.4, 2.0, 1.8, 1.5, 1.2, 1.0] if pieza == "armario"
                  else [3.6, 3.2, 3.0, 2.7, 2.4, 2.1, 1.8])
        return sala.contra_pared(None, d0, alto, anchos=anchos)
    return sala.contra_pared(w0, d0, alto, frente_a=normal_estar if modo == "frente" else None)


def _info_hueco(h):
    """Lo que se guarda de cada hueco (solo datos JSON)."""
    return json.loads(json.dumps(
        {k: v for k, v in h.items() if k not in ("corte", "geo")}))


# ---- Tipos de carpintería --------------------------------------------------

MODELOS = {
    "Puerta": [("abatible_1", "Abatible 1 hoja"),
               ("abatible_2", "Abatible 2 hojas"),
               ("entrada", "Entrada / blindada"),
               ("acristalada", "Acristalada 1 hoja"),
               ("acristalada_2", "Acristalada 2 hojas"),
               ("corredera", "Corredera vista"),
               ("corredera_oculta", "Corredera oculta (cajón)"),
               ("paso", "Hueco de paso (solo marco)")],
    "Ventana": [("abatible_1", "Practicable 1 hoja"),
                ("abatible_2", "Practicable 2 hojas"),
                ("oscilobatiente", "Oscilobatiente 1 hoja"),
                ("corredera", "Corredera 2 hojas"),
                ("fija", "Fija"),
                ("balconera", "Balconera 2 hojas")],
    # huecos en muro SIN carpintería (capa de huecos en muro o bloque «HUECO»)
    "Hueco": [("hueco_puerta", "Hueco de puerta sin carpintería"),
              ("hueco_ventana", "Hueco de ventana sin carpintería")],
}
CORREDERAS = ("corredera", "corredera_oculta")
ELEMENTOS = (("Puerta", "Puerta"), ("Ventana", "Ventana"), ("Hueco", "Hueco sin carpintería"))


def etiqueta_modelo(tipo, modelo):
    return dict(MODELOS[tipo]).get(modelo, modelo)


def modelo_auto(tipo, ancho, alfeizar):
    if tipo == "Hueco":
        return "hueco_puerta"
    if tipo == "Puerta":
        return "abatible_2" if ancho > 1.2 else "abatible_1"
    if alfeizar < 0.1:
        return "balconera"
    if ancho > 2.0:
        return "corredera"
    return "abatible_2" if ancho > 1.2 else "abatible_1"


def _r2(v):
    return round(v, 2) + 0.0          # sin «-0.00»


def lista_huecos(pl, op, ovp=None, inicio=None):
    """Huecos de una planta con su referencia (P1, V1…), su clave estable
    (tipo y centro en el DXF) y las medidas de partida. Si el usuario ha
    cambiado una puerta por ventana (o al revés), cuenta el tipo nuevo.
    `inicio` = cuántas puertas/ventanas hay en las plantas de abajo: la
    numeración sigue en todo el edificio (PB: P1, V1; P1: P2, V2…)."""
    inicio = inicio if inicio is not None else (op.get("ref_inicio") or {})
    out = []
    cont = {t: int(inicio.get(t, 0)) for t, _ in ELEMENTOS}
    ovp = ovp or {}
    for h in pl["huecos"]:
        (ax, ay), (bx, by) = h["eje"]
        L = math.hypot(bx - ax, by - ay)
        if L < 1e-3:
            continue
        t_dxf = h["tipo"]
        clave = f"{t_dxf[0]}:{_r2((ax + bx) / 2):.2f}:{_r2((ay + by) / 2):.2f}"
        t = (ovp.get(clave) or {}).get("elemento") or t_dxf
        if t not in cont:
            t = t_dxf
        cont[t] += 1
        mismo = t == t_dxf
        if t == "Puerta":
            z0 = 0.0
            z1 = (h["attr_alto"] if mismo else None) or op["dintel_puerta"]
        elif t == "Hueco":
            # de puerta: desde el suelo; de ventana: con alféizar (medidas de ventana)
            if (ovp.get(clave) or {}).get("modelo") == "hueco_ventana":
                z0 = h["attr_alfeizar"] if (mismo and h["attr_alfeizar"] is not None) else op["alfeizar"]
                z1 = (h["attr_alto"] if mismo else None) or op["dintel_ventana"]
            else:
                z0 = 0.0
                z1 = (h["attr_alto"] if mismo else None) or op["dintel_puerta"]
        else:
            z0 = h["attr_alfeizar"] if (mismo and h["attr_alfeizar"] is not None) else op["alfeizar"]
            z1 = (h["attr_alto"] if mismo else None) or op["dintel_ventana"]
        out.append({"h": h, "tipo": t, "tipo_dxf": t_dxf, "bloque": h["bloque"],
                    "ref": f"{t[0]}{cont[t]}", "clave": clave,
                    "ancho": L, "dintel": float(z1), "alfeizar": float(z0)})
    return out


def resolver(e, ov, op):
    """Parámetros finales de un hueco: DXF + valores por defecto + los que
    el usuario haya cambiado (ov)."""
    t = e["tipo"]
    ov = ov or {}
    ancho = float(ov.get("ancho") or e["ancho"])
    dintel = float(ov.get("dintel") or e["dintel"])
    if t == "Puerta":
        alf = 0.0
    else:
        alf = float(ov["alfeizar"]) if ov.get("alfeizar") is not None else e["alfeizar"]
    defecto = {"Puerta": op.get("modelo_puerta"), "Ventana": op.get("modelo_ventana")}.get(t) or "auto"
    modelo = ov.get("modelo") or defecto
    if modelo == "auto" or modelo not in dict(MODELOS[t]):
        modelo = modelo_auto(t, ancho, alf)
    if t == "Hueco" and modelo == "hueco_puerta":
        alf = 0.0
    if t == "Ventana" and modelo == "balconera" and ov.get("alfeizar") is None:
        alf = 0.0
    balconera = t == "Ventana" and modelo == "balconera"
    return {"modelo": modelo, "ancho": ancho, "dintel": dintel, "alfeizar": alf,
            "mano": ov.get("mano", "izq"), "abre": ov.get("abre", "interior"),
            "apertura": float(ov.get("apertura", 0.0)),
            "desplaza": float(ov.get("desplaza", 0.0)),
            "elemento": t,
            # las balconeras traen balcón y barandilla de vidrio por defecto
            "balcon": max(0.0, float(ov["balcon"]) if ov.get("balcon") is not None
                          else (float(op.get("balcon_balconera", 0.0)) if balconera else 0.0)),
            "baranda": ov.get("baranda") or (op.get("baranda_balconera", "ninguna") if balconera else "ninguna")}


def _bx(a0, a1, b0, b1, z0, z1):
    import manifold3d as m3d
    if a1 - a0 < 1e-4 or b1 - b0 < 1e-4 or z1 - z0 < 1e-4:
        return None
    return m3d.Manifold.cube((a1 - a0, b1 - b0, z1 - z0)).translate((a0, b0, z0))


def _union(trozos):
    out = None
    for t in trozos:
        if t is not None:
            out = t if out is None else out + t
    return out


def _manilla(xf, hacia, e, zh):
    """Manilla de palanca a las dos caras de una hoja: roseta, vástago y
    palanca de 13 cm hacia la bisagra («hacia» = −1 ó +1 en x)."""
    out = []
    for lado in (1, -1):
        b0 = lado * e / 2
        def rng(a, b):
            return (min(a, b), max(a, b))
        rb = rng(b0, b0 + lado * 0.008)
        out.append(_bx(xf - 0.025, xf + 0.025, *rb, zh - 0.035, zh + 0.035))      # roseta
        vb = rng(b0, b0 + lado * 0.05)
        out.append(_bx(xf - 0.008, xf + 0.008, *vb, zh - 0.008, zh + 0.008))      # vástago
        pb = rng(b0 + lado * 0.035, b0 + lado * 0.053)
        xa, xb = sorted((xf, xf + hacia * 0.13))
        out.append(_bx(xa, xb, *pb, zh - 0.009, zh + 0.009))                      # palanca
    return [(m, "manilla") for m in out if m is not None]


def _hoja(w, z0, z1, e, ha, hb, izq, grados, s, acristalada, clave="hoja", perfil=0.05,
          clave_aro="marco", manilla=False):
    """Hoja con la bisagra en (ha, hb). Gira «grados» hacia el lado s (±1)."""
    if w < 0.05 or z1 - z0 < 0.05:
        return []
    x0, x1 = (0.0, w) if izq else (-w, 0.0)
    if acristalada:
        pr = min(perfil, w / 3, (z1 - z0) / 3)
        aro = _bx(x0, x1, -e / 2, e / 2, z0, z1) - _bx(x0 + pr, x1 - pr, -e, e, z0 + pr, z1 - pr)
        partes = [(aro, clave_aro), (_bx(x0 + pr, x1 - pr, -0.004, 0.004, z0 + pr, z1 - pr), "vidrio")]
    else:
        partes = [(_bx(x0, x1, -e / 2, e / 2, z0, z1), clave)]
    if manilla and w > 0.3:
        xf = (w - 0.065) if izq else -(w - 0.065)       # junto al canto libre
        partes += _manilla(xf, -1 if izq else 1, e, z0 + 1.04)
    rot = grados * s if izq else -grados * s
    return [(m.rotate((0, 0, rot)).translate((ha, hb, 0)), k) for m, k in partes if m is not None]


BARANDA_ALTO = 1.10        # CTE DB-SUA 1: 1,10 m si la caída supera 6 m (0,90 m si no)
BALCON_LATERAL = 0.30      # el balcón sobresale 30 cm a cada lado del hueco
BALCON_CANTO = 0.15


def balcon_y_baranda(g, h, p, z0):
    """Losa de balcón hacia el exterior con barandilla de vidrio en sus tres
    lados libres, o (sin vuelo) barandilla de vidrio delante del hueco."""
    a0, a1 = g["a0"], g["a1"]
    ve = -h.get("lado_int", 1)                          # exterior en b
    cara = g["b0"] if ve < 0 else g["b1"]
    vuelo = max(0.0, float(p.get("balcon", 0.0)))
    cristal = p.get("baranda") == "cristal"
    out = []

    def bb(a_0, a_1, b_0, b_1, za, zb, k):
        b_0, b_1 = sorted((b_0, b_1))
        m = _bx(a_0, a_1, b_0, b_1, za, zb)
        if m is not None:
            out.append((m, k))

    if vuelo > 0.01:
        la0, la1 = a0 - BALCON_LATERAL, a1 + BALCON_LATERAL
        bb(la0, la1, cara, cara + ve * vuelo, z0 - BALCON_CANTO, z0, "albardilla")       # losa
        if cristal:
            bf = cara + ve * (vuelo - 0.04)                                              # frente
            bb(la0 + 0.02, la1 - 0.02, bf - 0.006, bf + 0.006, z0 + 0.02, z0 + BARANDA_ALTO - 0.04, "vidrio")
            bb(la0, la1, bf - 0.025, bf + 0.025, z0 + BARANDA_ALTO - 0.04, z0 + BARANDA_ALTO, "manilla")
            for ax in (la0 + 0.04, la1 - 0.04):                                          # laterales
                bb(ax - 0.006, ax + 0.006, cara, bf, z0 + 0.02, z0 + BARANDA_ALTO - 0.04, "vidrio")
                bb(ax - 0.025, ax + 0.025, cara, bf, z0 + BARANDA_ALTO - 0.04, z0 + BARANDA_ALTO, "manilla")
    elif cristal:                                       # «balcón francés»: vidrio ante el hueco
        bf = cara + ve * 0.03
        bb(a0, a1, bf - 0.006, bf + 0.006, z0 + 0.05, z0 + BARANDA_ALTO - 0.04, "vidrio")
        bb(a0 - 0.02, a1 + 0.02, bf - 0.025, bf + 0.025, z0 + BARANDA_ALTO - 0.04, z0 + BARANDA_ALTO, "manilla")
        for ax in (a0 + 0.08, a1 - 0.08):                                                # anclajes
            bb(ax - 0.02, ax + 0.02, cara, bf, z0 + 0.25, z0 + 0.32, "manilla")
            bb(ax - 0.02, ax + 0.02, cara, bf, z0 + 0.80, z0 + 0.87, "manilla")
    return out


# ---- Escaleras paramétricas (en los huecos de la capa de huecos de escalera) -----

TIPOS_ESCALERA = [("auto", "Automática (según el hueco)"), ("recta", "Recta de un tramo"),
                  ("l", "En L (dos tramos y meseta)"), ("u", "En U (ida y vuelta)"),
                  ("compensada", "Compensada (en L con peldaños girados)"),
                  ("helicoidal", "Helicoidal (de caracol)")]
TABICA_MAX = 0.185          # altura máxima de peldaño (m)


def clave_escalera(p):
    cx = sum(q[0] for q in p) / len(p)
    cy = sum(q[1] for q in p) / len(p)
    return f"E:{_r2(cx):.2f}:{_r2(cy):.2f}"


def _rect_orientado(p):
    """Rectángulo orientado del hueco: (origen, u, n, largo L, ancho W), con u a lo
    largo del lado mayor y n hacia dentro."""
    mejor, u = 0.0, (1.0, 0.0)
    for i in range(len(p)):
        (ax, ay), (bx, by) = p[i - 1], p[i]
        L = math.hypot(bx - ax, by - ay)
        if L > mejor:
            mejor, u = L, ((bx - ax) / L, (by - ay) / L)
    n = (-u[1], u[0])
    a = [q[0] * u[0] + q[1] * u[1] for q in p]
    b = [q[0] * n[0] + q[1] * n[1] for q in p]
    a0, b0 = min(a), min(b)
    o = (u[0] * a0 + n[0] * b0, u[1] * a0 + n[1] * b0)
    return o, u, n, max(a) - a0, max(b) - b0


def parametros_escalera(ov, op, L, W, H):
    """Parámetros finales de una escalera: los cambiados (ov) sobre los de por defecto."""
    ov = ov or {}
    ancho = float(ov.get("ancho") or op.get("esc_ancho", 1.0))
    tipo = ov.get("tipo") or op.get("esc_tipo", "auto")
    n = int(ov.get("peldanos") or 0) or max(2, math.ceil(H / TABICA_MAX - 1e-9))
    if tipo == "auto":
        if L >= 0.26 * n:
            tipo = "recta"
        elif W >= 2 * min(ancho, 1.2) + 0.05:
            tipo = "u"
        elif abs(L - W) < 0.25 * max(L, W):
            tipo = "helicoidal"
        else:
            tipo = "l"
    return {"tipo": tipo, "ancho": ancho, "peldanos": n,
            "arranque": ov.get("arranque", "inicio"), "giro": ov.get("giro", "izq"),
            "losa": float(ov.get("losa") or op.get("esc_losa", 0.15))}


def escalera(p, z0, H, prm):
    """Geometría de una escalera dentro del hueco p (coordenadas de planta), del
    nivel z0 al z0+H. Devuelve ([Manifold], info, avisos)."""
    import manifold3d as m3d
    o, u, nn, L, W = _rect_orientado(p)
    tipo, n, losa = prm["tipo"], prm["peldanos"], prm["losa"]
    r = H / n
    avisos = []

    def mundo(s, t):
        if prm["arranque"] == "fin":
            s = L - s
        if prm["giro"] == "der":
            t = W - t
        return (o[0] + u[0] * s + nn[0] * t, o[1] + u[1] * s + nn[1] * t)

    piezas = []

    def peldano(poly_st, k):
        """Peldaño k (0 = el primero): su huella poly_st a la altura (k+1)·r, con la
        losa debajo (escalonada)."""
        pts = _ccw([mundo(s, t) for s, t in poly_st])[0]
        zt = z0 + (k + 1) * r
        zb = max(z0, zt - r - losa)
        piezas.append(m3d.Manifold.extrude(m3d.CrossSection([pts]), zt - zb).translate((0, 0, zb)))

    def caja(s0, s1, t0, t1):
        return [(s0, t0), (s1, t0), (s1, t1), (s0, t1)]

    huella = 0.0
    if tipo == "recta":
        w = min(prm["ancho"], W)
        t0 = (W - w) / 2
        g = L / n
        huella = g
        for k in range(n):
            peldano(caja(k * g, (k + 1) * g, t0, t0 + w), k)
    elif tipo == "u":
        w = min(prm["ancho"], (W - 0.05) / 2)
        n1 = (n + 1) // 2                       # peldaños hasta la meseta (incluida)
        n2 = n - n1
        g1 = (L - w) / max(1, n1 - 1)
        g2 = (L - w) / max(1, n2)
        huella = min(g1, g2)
        for k in range(n1 - 1):
            peldano(caja(k * g1, (k + 1) * g1, 0, w), k)
        peldano(caja(L - w, L, 0, W), n1 - 1)  # meseta
        for j in range(n2):
            s1 = L - w - j * g2
            peldano(caja(s1 - g2, s1, W - w, W), n1 + j)
    elif tipo in ("l", "compensada"):
        w = min(prm["ancho"], W, L)
        if tipo == "l":
            esquina = 1
            n1 = max(2, round((n - esquina) * (L - w) / max(1e-6, (L - w) + (W - w)))) + 1
        else:
            esquina = 3
            n1 = max(1, round((n - esquina) * (L - w) / max(1e-6, (L - w) + (W - w))))
        n2 = n - n1 - (esquina if tipo == "compensada" else 0)
        if tipo == "l":
            n2 = n - n1
            g1 = (L - w) / max(1, n1 - 1)
            for k in range(n1 - 1):
                peldano(caja(k * g1, (k + 1) * g1, 0, w), k)
            peldano(caja(L - w, L, 0, w), n1 - 1)              # meseta en la esquina
            base = n1
        else:
            g1 = (L - w) / max(1, n1)
            for k in range(n1):
                peldano(caja(k * g1, (k + 1) * g1, 0, w), k)
            c, p0, p1, p2, p3 = (L - w, w), (L - w, 0), (L - w / 3, 0), (L, w / 3), (L, w)
            peldano([c, p0, p1], n1)
            peldano([c, p1, (L, 0), p2], n1 + 1)
            peldano([c, p2, p3], n1 + 2)
            base = n1 + 3
        g2 = (W - w) / max(1, n2)
        huella = min(g1, g2)
        for j in range(n2):
            peldano(caja(L - w, L, w + j * g2, w + (j + 1) * g2), base + j)
    elif tipo == "helicoidal":
        R = min(L, W) / 2 - 0.02
        r_in = 0.10
        cx, cy = L / 2, W / 2
        paso = 0.27 / (0.6 * R)                 # ángulo por peldaño: huella de 27 cm a 0,6·R
        huella = paso * 0.6 * R
        for k in range(n):
            a0, a1 = k * paso, (k + 1) * paso
            arco = [(cx + R * math.cos(a0 + (a1 - a0) * i / 6), cy + R * math.sin(a0 + (a1 - a0) * i / 6)) for i in range(7)]
            interior = [(cx + r_in * math.cos(a1), cy + r_in * math.sin(a1)), (cx + r_in * math.cos(a0), cy + r_in * math.sin(a0))]
            peldano(arco + interior, k)
        poste = [mundo(cx + r_in * math.cos(2 * math.pi * i / 16), cy + r_in * math.sin(2 * math.pi * i / 16)) for i in range(16)]
        piezas.append(m3d.Manifold.extrude(m3d.CrossSection([_ccw(poste)[0]]), H).translate((0, 0, z0)))
    if r > TABICA_MAX + 1e-6:
        avisos.append(f"{dict(TIPOS_ESCALERA).get(tipo, tipo)}: la tabica sale de {r * 100:.1f} cm "
                      f"(más de {TABICA_MAX * 100:.1f}); ponga más peldaños o deje «0» (automático).")
    if huella < 0.22:
        avisos.append(f"{dict(TIPOS_ESCALERA).get(tipo, tipo)}: la huella sale de {huella * 100:.0f} cm; el hueco es corto para "
                      f"{n} peldaños (pruebe otro tipo, menos peldaños o un hueco mayor).")
    info = {"tipo": tipo, "peldanos": n, "tabica": r, "huella": huella, "largo": L, "ancho_hueco": W,
            "ancho": prm["ancho"], "altura": H,
            "volumen": sum(m.volume() for m in piezas)}
    return piezas, info, avisos


def carpinteria(h, cota, op):
    """Carpintería del hueco según su tipo y parámetros.
    Devuelve [(Manifold, clave_material)] en coordenadas del modelo."""
    g, p = h["geo"], h["params"]
    a0, a1 = g["a0"], g["a1"]
    esp = g["b1"] - g["b0"]
    c = (g["b0"] + g["b1"]) / 2
    f = float(op.get("marco_ancho", 0.05))
    fd = min(float(op.get("marco_fondo", 0.07)), esp)
    z0, z1 = cota + h["z0"], cota + h["z1"]
    if a1 - a0 <= 2 * f + 0.02 or z1 - z0 <= 2 * f + 0.02 or fd <= 0:
        return [], None
    s = h["sentido"]                       # lado hacia el que abre (±1 en b)
    modelo, izq = p["modelo"], p["mano"] != "der"
    grados = max(0.0, min(180.0, p["apertura"]))
    pct = max(0.0, min(100.0, p["apertura"])) / 100.0
    ventana = h["tipo"] == "Ventana"
    fb0, fb1 = c - fd / 2, c + fd / 2
    peana = 0.02 if modelo == "balconera" else f
    marco = [_bx(a0, a0 + f, fb0, fb1, z0, z1), _bx(a1 - f, a1, fb0, fb1, z0, z1),
             _bx(a0, a1, fb0, fb1, z1 - f, z1)]
    if ventana:
        marco.append(_bx(a0, a1, fb0, fb1, z0, z0 + peana))
    piezas = [(_union(marco), "marco" if ventana else "marco_puerta")]
    ia0, ia1 = a0 + f, a1 - f                       # luz libre
    W = ia1 - ia0
    zi0, zi1 = (z0 + peana if ventana else z0 + 0.01), z1 - f

    if not ventana:
        e = float(op.get("hoja_esp", 0.04))
        kw = {"clave_aro": "marco_puerta", "manilla": True}
        if modelo in ("abatible_1", "entrada"):
            ee = max(e, 0.07) if modelo == "entrada" else e
            clave = "hoja_entrada" if modelo == "entrada" else "hoja"
            hb = c + s * (fd / 2 - min(ee, fd) / 2)
            piezas += _hoja(W - 0.006, zi0, zi1 - 0.003, ee, ia0 + 0.003 if izq else ia1 - 0.003,
                            hb, izq, grados, s, False, clave, **kw)
        elif modelo == "abatible_2":
            hb = c + s * (fd / 2 - min(e, fd) / 2)
            w = W / 2 - 0.004
            piezas += _hoja(w, zi0, zi1 - 0.003, e, ia0 + 0.003, hb, True, grados, s, False, **kw)
            piezas += _hoja(w, zi0, zi1 - 0.003, e, ia1 - 0.003, hb, False, grados, s, False, **kw)
        elif modelo == "acristalada":
            ee = max(e, 0.05)
            hb = c + s * (fd / 2 - min(ee, fd) / 2)
            piezas += _hoja(W - 0.006, zi0, zi1 - 0.003, ee, ia0 + 0.003 if izq else ia1 - 0.003,
                            hb, izq, grados, s, True, perfil=0.10, **kw)
        elif modelo == "acristalada_2":
            ee = max(e, 0.05)
            hb = c + s * (fd / 2 - min(ee, fd) / 2)
            w = W / 2 - 0.004
            piezas += _hoja(w, zi0, zi1 - 0.003, ee, ia0 + 0.003, hb, True, grados, s, True, perfil=0.10, **kw)
            piezas += _hoja(w, zi0, zi1 - 0.003, ee, ia1 - 0.003, hb, False, grados, s, True, perfil=0.10, **kw)
        elif modelo in CORREDERAS:
            off = pct * W * (-1 if izq else 1)
            if modelo == "corredera":
                cara = g["b1"] if s > 0 else g["b0"]
                hb = cara + s * (e / 2 + 0.01)
                guia_a0, guia_a1 = (ia0 - W - 0.06, ia1 + 0.03) if izq else (ia0 - 0.03, ia1 + W + 0.06)
                piezas.append((_bx(guia_a0, guia_a1, hb - 0.02, hb + 0.02, z1, z1 + 0.05), "marco_puerta"))
            else:
                hb = c
            ha0, ha1 = ia0 - 0.03 + off, ia1 + 0.03 + off
            hoja = _bx(ha0, ha1, hb - e / 2, hb + e / 2, zi0, zi1 - 0.003)
            if hoja is not None:
                piezas.append((hoja, "hoja"))
                # tiradores verticales junto al canto que abre, a las dos caras
                xt = ha0 + 0.06 if izq else ha1 - 0.06
                for lado in (1, -1):
                    bt = sorted((hb + lado * e / 2, hb + lado * (e / 2 + 0.025)))
                    t = _bx(xt - 0.012, xt + 0.012, *bt, zi0 + 0.85, zi0 + 1.25)
                    if t is not None:
                        piezas.append((t, "manilla"))
        # «paso»: solo el marco
    else:
        es = 0.05                                    # fondo de la hoja de ventana
        hb = c + s * (fd / 2 - min(es, fd) / 2)
        if modelo == "fija":
            vid = _bx(ia0, ia1, c - 0.004, c + 0.004, zi0, zi1)
            if vid is not None:
                piezas.append((vid, "vidrio"))
        elif modelo in ("abatible_1", "oscilobatiente"):
            piezas += _hoja(W, zi0, zi1, es, ia0 if izq else ia1, hb, izq, grados, s, True)
        elif modelo in ("abatible_2", "balconera"):
            piezas += _hoja(W / 2, zi0, zi1, es, ia0, hb, True, grados, s, True)
            piezas += _hoja(W / 2, zi0, zi1, es, ia1, hb, False, grados, s, True)
        elif modelo == "corredera":
            ws = W / 2 + 0.03
            off = pct * (W / 2) * (-1 if izq else 1)
            # mano izq: la hoja móvil (la de la derecha) corre hacia la izquierda
            fija_a, movil_a = (ia0, ia1 - ws) if izq else (ia1 - ws, ia0)
            # hoja fija detrás, hoja móvil delante (hacia s)
            piezas += _hoja(ws, zi0, zi1, 0.04, fija_a, c - s * 0.022, True, 0, s, True)
            piezas += _hoja(ws, zi0, zi1, 0.04, movil_a + off, c + s * 0.022, True, 0, s, True)

        # vierteaguas exterior: de la cara exterior del marco a 2 cm fuera del muro
        if op.get("alfeizar_ext", True) and h.get("muro_exterior") and h["z0"] > 0.1:
            ve = -h.get("lado_int", 1)                  # lado exterior en b
            cara = g["b0"] if ve < 0 else g["b1"]
            vuelo = float(op.get("vierte_vuelo", 0.02))
            alto = float(op.get("vierte_alto", 0.03))
            m_ext = c + ve * fd / 2
            vb0, vb1 = sorted((m_ext, cara + ve * vuelo))
            v = _bx(a0 - vuelo, a1 + vuelo, vb0, vb1, z0, z0 + alto)
            if v is not None:
                piezas.append((v, "vierte"))

    # balcón volado y/o barandilla de vidrio: huecos de fachada que llegan al suelo
    if h.get("muro_exterior") and h["z0"] < 0.1 and (p.get("balcon", 0) > 0.01 or p.get("baranda") == "cristal"):
        piezas += balcon_y_baranda(g, h, p, z0)

    # geometría local (origen en el arranque del hueco, a ras de suelo de la
    # planta) + colocación: así las carpinterías iguales comparten definición
    loc = [(m.translate((-a0, 0.0, -cota)), k) for m, k in piezas if m is not None]
    (ox, oy), (ux, uy), (nx, ny) = g["o"], g["u"], g["n"]
    px, py = ox + ux * a0, oy + uy * a0
    xform = [ux, nx, 0.0, px, uy, ny, 0.0, py, 0.0, 0.0, 1.0, cota, 0.0, 0.0, 0.0, 1.0]
    return loc, xform


def triangulos(man):
    """Manifold → (vértices Nx3, triángulos Mx3) en listas de Python."""
    mesh = man.to_mesh()
    import numpy as np
    v = np.asarray(mesh.vert_properties, dtype=float)[:, :3]
    t = np.asarray(mesh.tri_verts, dtype=int)
    return v.tolist(), t.tolist()


# =============================================================================
# 3. Paso al documento de IngeTrazo
# =============================================================================

def _material(scene, clave):
    from core.materials import Material, register
    nombre, color = MATERIALES[clave]
    if clave in _COLORES:                     # color elegido por el usuario
        color = _COLORES[clave]
        nombre = f"{nombre} #{''.join(f'{round(v * 255):02X}' for v in color)}"
    mat = scene.materials.get(nombre)
    if mat is None:
        nombre = register(scene.materials, Material(name=nombre, color=color))
        mat = scene.materials[nombre]
    return mat.face_attrs()


def _capa(scene, nombre):
    from core.layers import Layer
    if not any(ly.name == nombre for ly in scene.layers):
        scene.layers.append(Layer(nombre))
    return nombre


def _grupo_de_solidos(scene, mans, clave, nombre):
    return _grupo_mixto(scene, [(m, clave) for m in mans], nombre,
                        CAPAS[clave], IFC[clave])


def _grupo_mixto(scene, piezas, nombre, capa, ifc):
    """Un grupo con varios sólidos, cada uno con su material: [(Manifold, clave)]."""
    from PySide6.QtGui import QMatrix4x4
    from core.group import Group
    g = Group(_malla(scene, piezas), name=nombre)
    g.layer = _capa(scene, capa)
    g.xform = QMatrix4x4()
    g.component = False
    try:
        from core.bim import tag_group
        tag_group(g, ifc, nombre)
    except Exception:  # noqa: BLE001
        pass
    return g


def _malla(scene, piezas):
    """Malla de IngeTrazo con los sólidos [(Manifold, clave_material)]."""
    from PySide6.QtGui import QVector3D
    from core.mesh import Mesh
    from formats.fuse import fuse_coplanar_loops

    loops = []
    attrs = {}
    for man, clave in piezas:
        attrs = dict(_material(scene, clave))
        if clave in OPACIDAD:
            attrs["opacity"] = OPACIDAD[clave]
        v, t = triangulos(man)
        for i, j, k in t:
            loops.append(([QVector3D(*v[i]), QVector3D(*v[j]), QVector3D(*v[k])], dict(attrs)))
    mesh = Mesh()
    for outer, holes, a, originals in fuse_coplanar_loops(loops):
        try:
            f = mesh.add_face(list(outer), [list(h) for h in (holes or [])] or None)
            f.attrs.update(a or attrs)
        except Exception:  # noqa: BLE001 — se recurre a los triángulos de origen
            for pts in originals:
                try:
                    mesh.add_face(pts).attrs.update(a or attrs)
                except Exception:  # noqa: BLE001
                    pass
    return mesh


def _grupo_de_caras(scene, caras, clave, nombre):
    from PySide6.QtGui import QVector3D, QMatrix4x4
    from core.group import Group
    from core.mesh import Mesh
    attrs = _material(scene, clave)
    mesh = Mesh()
    for c in caras:
        f = mesh.add_face([QVector3D(*p) for p in c])
        f.attrs.update(attrs)
    g = Group(mesh, name=nombre)
    g.layer = _capa(scene, CAPAS[clave])
    g.xform = QMatrix4x4()
    g.component = False
    try:
        from core.bim import tag_group
        tag_group(g, IFC[clave], nombre)
    except Exception:  # noqa: BLE001
        pass
    return g


_CACHE_DXF = {}
_ULTIMO = {"cmd": None}


def leer_plantas_cache(ruta, op):
    """leer_plantas con memoria: solo vuelve a leer si cambia el archivo o las capas."""
    try:
        mt = os.path.getmtime(ruta)
    except OSError:
        mt = None
    clave = (os.path.normcase(os.path.abspath(ruta)), mt,
             tuple(str(op.get(k) or DEFAULTS[k]) for k in
                   ("capa_contorno", "capa_recintos", "capa_tabiques", "capa_muebles",
                    "capa_huecos_forjado", "capa_huecos_muro", "capa_huecos_escalera")))
    if clave not in _CACHE_DXF:
        _CACHE_DXF.clear()
        _CACHE_DXF[clave] = leer_plantas(ruta, op)
    return _CACHE_DXF[clave]


def _pila_deshacer(hist):
    for n in ("undo_stack", "_undo_stack", "_undo", "undo_list", "_stack", "stack",
              "_commands", "commands", "_done", "done"):
        v = getattr(hist, n, None)
        if isinstance(v, list):
            return v
    return None


def deshacer_si_es_nuestro(viewport, cmd):
    """Deshace el último paso SOLO si es el que creó esta extensión (para que
    los cambios en tiempo real cuenten como un único paso). True si lo hizo."""
    if cmd is None:
        return False
    hist = viewport.history
    pila = _pila_deshacer(hist)
    undo = getattr(hist, "undo", None)
    if pila is None or not callable(undo):
        return False
    try:
        if pila and pila[-1] is cmd:
            undo()
            notify = getattr(viewport, "notify_scene_changed", None)
            if callable(notify):
                notify()
            return True
    except Exception:  # noqa: BLE001
        log.exception("deshacer")
    return False


def _orden_activas(config, filas):
    """Nombres de las plantas del edificio, de abajo arriba (las marcadas)."""
    todas = [f for f in ((config or {}).get("filas") or filas) if f.get("activa", True)]
    return [f["nombre"] for f in sorted(todas, key=lambda f: f.get("cota", 0.0))]


def calcular_edificio(filas, opciones, datos, config=None):
    """Geometría de todo el edificio, sin tocar el documento.
    Devuelve (resultados [(fila, res, info)], avisos, muros_edif)."""
    por_nombre = {p["nombre"]: p for p in datos["plantas"]}
    resultados, avisos = [], []
    ov_todas = (config or {}).get("huecos") or {}
    hab_todas = (config or {}).get("habitaciones") or {}
    orden = _orden_activas(config, filas)
    # numeración de puertas y ventanas seguida en todo el edificio, de abajo arriba
    numeracion, cuenta = {}, {t: 0 for t, _ in ELEMENTOS}
    huecos_cfg = (config or {}).get("huecos") or {}
    for nombre_p in orden:
        if nombre_p in por_nombre:
            numeracion[nombre_p] = dict(cuenta)
            for e in lista_huecos(por_nombre[nombre_p], opciones, huecos_cfg.get(nombre_p) or {},
                                  inicio={t: 0 for t, _ in ELEMENTOS}):
                cuenta[e["tipo"]] += 1
    _COLORES.clear()
    for clave, k_op in COLOR_OP.items():
        c = _hex(opciones.get(k_op))
        if c is not None:
            _COLORES[clave] = c
    for f in filas:
        pl = por_nombre.get(f["nombre"])
        if pl is None:
            avisos.append(f"La planta «{f['nombre']}» ya no está en el DXF; se omite.")
            continue
        op_p = dict(opciones)
        op_p["huecos_ov"] = ov_todas.get(f["nombre"]) or {}
        op_p["habitaciones"] = hab_todas.get(f["nombre"]) or {}
        op_p["ref_inicio"] = numeracion.get(f["nombre"], {t: 0 for t, _ in ELEMENTOS})
        i = orden.index(f["nombre"]) if f["nombre"] in orden else -1
        op_p["es_inferior"] = i == 0                  # lleva solera
        filas_por = {ff["nombre"]: ff for ff in filas}
        if i > 0 and orden[i - 1] in filas_por:       # las escaleras salen del suelo de la planta de abajo
            op_p["cota_abajo"] = float(filas_por[orden[i - 1]]["cota"])
        op_p["escaleras_ov"] = (opciones.get("escaleras_ov") or {}).get(f["nombre"]) or {}
        if 0 <= i < len(orden) - 1 and orden[i + 1] in por_nombre:
            op_p["contorno_sup"] = por_nombre[orden[i + 1]]["contornos"]
            # los huecos dibujados en la planta de encima perforan el forjado de techo de esta
            op_p["hf_arriba"] = por_nombre[orden[i + 1]].get("huecos_forjado") or []
        try:
            res, info, av = construir_planta(pl, f["cota"], f["altura_libre"],
                                             f["camara"], f["canto"], op_p)
        except ErrorPlanta as ex:
            avisos.append(str(ex))
            continue
        resultados.append((f, res, info))
        avisos.extend(av)
    # todos los muros del edificio en UN sólido: la fachada queda sin juntas
    # entre plantas (y el pretil y el canto del forjado, también dentro)
    muros_edif = None
    for _f, res, _i in resultados:
        for mm in res["muro"]:
            try:
                muros_edif = mm if muros_edif is None else muros_edif + mm
            except Exception:  # noqa: BLE001
                muros_edif = None
                break
    if resultados and muros_edif is None:
        avisos.append("No se pudieron fusionar los muros de todas las plantas; van por separado.")
    return resultados, avisos, muros_edif


def generar(viewport, ruta, filas, opciones, datos, config=None):
    """Crea (o sustituye) el edificio en el documento. UN paso de deshacer.

    filas: [{"nombre", "cota", "altura_libre", "camara", "canto"}] en orden.
    config: todo lo del cuadro de diálogo; se guarda en el edificio para
    poder editarlo después."""
    from PySide6.QtGui import QMatrix4x4
    from core.group import Group
    from core.history import SnapshotImport

    resultados, avisos, muros_edif = calcular_edificio(filas, opciones, datos, config)
    if not resultados:
        return [], avisos
    origen = os.path.normcase(os.path.abspath(ruta))

    def mutar(scene):
        from core.group import Group as _G
        # quitar el edificio anterior de este DXF (y las plantas sueltas de v0.4 o anteriores)
        quitar = [g for g in scene.groups
                  if g.ext and KEY in g.ext and g.ext[KEY].get("origen") == origen]
        idx, previo = None, None
        for g in quitar:
            if g.ext[KEY].get("edificio") or previo is None:
                idx, previo = scene.groups.index(g), g
        for g in quitar:
            scene.groups.remove(g)
            try:
                scene.selection.discard(g)
            except Exception:  # noqa: BLE001
                pass
        mallas = {}          # firma -> malla compartida (definición de componente)
        bloques = []
        if muros_edif is not None:
            bloques.append(_grupo_de_solidos(scene, [muros_edif], "muro", "Muros"))
        plantas_info = {}
        for f, res, info in resultados:
            n = f["nombre"]
            partes = []
            if muros_edif is None:
                partes.append(_grupo_de_solidos(scene, res["muro"], "muro", f"{n} · {tr(NOMBRES['muro'])}"))
            for clave in PIEZAS_PLANTA:
                if clave in res:
                    partes.append(_grupo_de_solidos(scene, res[clave], clave, f"{n} · {tr(NOMBRES[clave])}"))
            if res.get("suelo_caras"):
                partes.append(_grupo_de_caras(scene, res["suelo_caras"], "suelo", f"{n} · {tr(NOMBRES['suelo'])}"))
            for tipo, plural in (("Puerta", "Puertas"), ("Ventana", "Ventanas")):
                uds = []
                for cp in res.get("carpinterias", []):
                    if cp["tipo"] != tipo:
                        continue
                    # componente: las carpinterías idénticas comparten su malla
                    malla = mallas.get(cp["firma"])
                    if malla is None:
                        malla = mallas[cp["firma"]] = _malla(scene, cp["piezas"])
                    ud = Group(malla, name=f"{n} · {cp['ref']} · {cp['definicion']}")
                    ud.xform = QMatrix4x4(*cp["xform"])
                    ud.component = True
                    ud.layer = _capa(scene, CAPAS[tipo])
                    try:
                        from core.bim import tag_group
                        tag_group(ud, IFC[tipo], f"{n} {cp['ref']}")
                    except Exception:  # noqa: BLE001
                        pass
                    hi = cp["info"]
                    ud.ext = {KEY: {"hueco": hi["clave"], "planta": n, "tipo": tipo,
                                    "ref": hi["ref"], "definicion": cp["definicion"], "info": hi}}
                    uds.append(ud)
                if uds:
                    sub = Group(name=f"{n} · {plural}")
                    sub.adopt(uds)
                    sub.component = False
                    sub.layer = _capa(scene, CAPAS[tipo])
                    partes.append(sub)
            # mobiliario: cada mueble es un componente (los iguales comparten definición)
            mbs = []
            for mb in res.get("muebles", []):
                malla = mallas.get(("mueble",) + mb["firma"])
                if malla is None:
                    malla = mallas[("mueble",) + mb["firma"]] = _malla(scene, mb["piezas"])
                u = Group(malla, name=f"{n} · R{mb['sala']} · {mb['nombre']}")
                u.xform = QMatrix4x4(*mb["xform"])
                u.component = True
                u.layer = _capa(scene, CAPAS["mueble"])
                try:
                    from core.bim import tag_group
                    tag_group(u, IFC["mueble"], mb["nombre"])
                except Exception:  # noqa: BLE001
                    pass
                mbs.append(u)
            if mbs:
                sub = Group(name=f"{n} · Mobiliario")
                sub.adopt(mbs)
                sub.component = False
                sub.layer = _capa(scene, CAPAS["mueble"])
                partes.append(sub)
            cont = Group(name=f"{tr('Planta')} {n}")
            cont.adopt(partes)
            cont.component = False
            params = {k: f[k] for k in ("cota", "altura_libre", "camara", "canto")}
            cont.ext = {KEY: {"planta": n, "parametros": params, "huecos": info["huecos"]}}
            plantas_info[n] = {"parametros": params, "huecos": info["huecos"],
                               "recintos": info.get("recintos", []),
                               "medicion": info.get("medicion", []),
                               "sup_construida": info.get("sup_contorno", 0.0),
                               "sup_util": info.get("sup_util", 0.0)}
            bloques.append(cont)

        # el edificio entero es UN bloque: se mueve, gira y escala de una vez
        edif = _G(name=f"{tr('Edificio')} {os.path.splitext(os.path.basename(ruta))[0]}")
        edif.adopt(bloques)
        edif.component = False
        edif.ext = {KEY: {"edificio": True, "version": VERSION, "origen": origen,
                          "config": json.loads(json.dumps(config or {})),
                          "plantas": json.loads(json.dumps(plantas_info))}}
        if previo is not None and previo.ext[KEY].get("edificio"):
            try:
                edif.xform = QMatrix4x4(previo.xform)     # conserva posición, giro y escala
            except Exception:  # noqa: BLE001
                pass
            if getattr(previo, "uid", None):
                edif.uid = previo.uid
            if getattr(previo, "layer", None):
                edif.layer = previo.layer
        if idx is not None and idx <= len(scene.groups):
            scene.groups.insert(idx, edif)
        else:
            scene.groups.append(edif)
        try:
            scene.selection.clear()
            scene.selection.add(edif)
        except Exception:  # noqa: BLE001
            pass

    hist = viewport.history
    cmd = SnapshotImport(mutar)
    hist.execute(cmd)
    err = getattr(hist, "last_error", None)
    if err:
        raise RuntimeError(str(err))
    _ULTIMO["cmd"] = cmd
    viewport.notify_scene_changed()
    return [(f, info) for f, _, info in resultados], avisos


def config_de_planta(edif):
    """Configuración guardada en el edificio (o en una planta suelta de
    versiones anteriores; en la v0.1, una mínima)."""
    d = edif.ext[KEY]
    cfg = json.loads(json.dumps(d.get("config") or {}))
    if not cfg:
        cfg = {"ruta": d.get("origen", ""),
               "filas": [dict(nombre=d.get("planta", "Planta"), activa=True, **d.get("parametros", {}))]}
    cfg.setdefault("opciones", {})
    cfg.setdefault("huecos", {})
    cfg.setdefault("habitaciones", {})
    return cfg


def huecos_guardados(edif, planta):
    d = edif.ext[KEY]
    if d.get("edificio"):
        return ((d.get("plantas") or {}).get(planta) or {}).get("huecos", [])
    return d.get("huecos", [])


def regenerar_planta(viewport, edif, cambios, planta=None):
    """Aplica cambios a huecos ({clave: parámetros | None para volver a lo del
    DXF}) de una planta y regenera el edificio en su sitio. UN paso de deshacer."""
    d = edif.ext[KEY]
    nombre = planta or d.get("planta")
    cfg = config_de_planta(edif)
    ov = cfg["huecos"].setdefault(nombre, {})
    for k, v in cambios.items():
        if v:
            ov[k] = v
        else:
            ov.pop(k, None)
    filas = [f for f in cfg.get("filas", []) if f.get("activa", True)]
    if not filas:
        cfg["filas"] = [dict(nombre=nombre, activa=True, **d.get("parametros", {}))]
    if not cfg.get("ruta"):
        cfg["ruta"] = d.get("origen", "")
    return aplicar_config(viewport, cfg)


def aplicar_config(viewport, cfg):
    """Genera el edificio con una configuración completa (la que se guarda en él)."""
    op = dict(DEFAULTS)
    op.update(cfg.get("opciones") or {})
    ruta = cfg.get("ruta", "")
    if not os.path.isfile(ruta):
        raise ErrorPlanta(f"No se encuentra el DXF del edificio:\n{ruta}")
    datos = leer_plantas_cache(ruta, op)
    filas = [f for f in cfg.get("filas", []) if f.get("activa", True)]
    return generar(viewport, ruta, filas, op, datos, cfg)


# =============================================================================
# 3b. Exportar a Hew (glTF con componentes) e importar la configuración de la web
# =============================================================================

class _GLTF:
    """glTF 2.0 mínimo. Las mallas se escriben una vez y los nodos que las
    usan son sus instancias: Hew (y otros) las importan como componentes."""

    def __init__(self):
        self.nodes, self.meshes, self.materials = [], [], []
        self.accessors, self.views = [], []
        self.buf = bytearray()
        self._mat = {}

    def _vista(self, datos, target):
        while len(self.buf) % 4:
            self.buf.append(0)
        self.views.append({"buffer": 0, "byteOffset": len(self.buf), "byteLength": len(datos), "target": target})
        self.buf.extend(datos)
        return len(self.views) - 1

    def material(self, clave):
        if clave not in self._mat:
            nombre, color = MATERIALES[clave]
            if clave in _COLORES:
                color = _COLORES[clave]
            # Hew funde los materiales de igual color: un toque imperceptible
            # (1/255) mantiene separados p. ej. paredes y puertas blancas
            usados = {tuple(round(c * 255) for c in m["pbrMetallicRoughness"]["baseColorFactor"][:3])
                      for m in self.materials}
            rgb = [round(c * 255) for c in color]
            while tuple(rgb) in usados:
                rgb = [c - 1 if c > 0 else c + 1 for c in rgb]
            color = tuple(c / 255 for c in rgb)
            alfa = OPACIDAD.get(clave, 1.0)
            m = {"name": nombre, "pbrMetallicRoughness": {"baseColorFactor": [*color, alfa],
                                                           "metallicFactor": 0.0, "roughnessFactor": 0.8}}
            if alfa < 1.0:
                m["alphaMode"] = "BLEND"
                m["doubleSided"] = True
            self.materials.append(m)
            self._mat[clave] = len(self.materials) - 1
        return self._mat[clave]

    def malla(self, nombre, piezas):
        """piezas [(Manifold, clave_material)] en Z arriba → malla glTF (Y arriba)."""
        import numpy as np
        por_mat = {}
        for man, clave in piezas:
            if man is None:
                continue
            mesh = man.to_mesh()
            v = np.asarray(mesh.vert_properties, dtype=np.float32)[:, :3]
            t = np.asarray(mesh.tri_verts, dtype=np.uint32)
            if not len(t):
                continue
            por_mat.setdefault(clave, []).append((v, t))
        prims = []
        for clave, partes in por_mat.items():
            vs, ts, off = [], [], 0
            for v, t in partes:
                vs.append(v)
                ts.append(t + off)
                off += len(v)
            v = np.concatenate(vs)
            v = np.stack([v[:, 0], v[:, 2], -v[:, 1]], axis=1).astype(np.float32)   # Z arriba → Y arriba
            t = np.concatenate(ts).astype(np.uint32).ravel()
            iv = self._vista(t.tobytes(), 34963)
            self.accessors.append({"bufferView": iv, "componentType": 5125, "count": int(t.size), "type": "SCALAR"})
            ia = len(self.accessors) - 1
            pv = self._vista(v.tobytes(), 34962)
            self.accessors.append({"bufferView": pv, "componentType": 5126, "count": int(len(v)), "type": "VEC3",
                                   "min": [float(x) for x in v.min(axis=0)], "max": [float(x) for x in v.max(axis=0)]})
            prims.append({"attributes": {"POSITION": len(self.accessors) - 1}, "indices": ia,
                          "material": self.material(clave)})
        if not prims:
            return None
        self.meshes.append({"name": nombre, "primitives": prims})
        return len(self.meshes) - 1

    def nodo(self, nombre, malla=None, xform=None, hijos=None):
        import numpy as np
        n = {"name": nombre}
        if malla is not None:
            n["mesh"] = malla
        if xform is not None:
            M = np.array(xform, dtype=float).reshape(4, 4)               # filas, Z arriba
            C = np.array([[1, 0, 0, 0], [0, 0, 1, 0], [0, -1, 0, 0], [0, 0, 0, 1]], dtype=float)
            My = C @ M @ np.linalg.inv(C)
            n["matrix"] = [float(x) for x in My.T.ravel()]               # glTF: por columnas
        if hijos:
            n["children"] = [h for h in hijos if h is not None]
        self.nodes.append(n)
        return len(self.nodes) - 1

    def guardar(self, ruta, raiz):
        import base64
        doc = {"asset": {"version": "2.0", "generator": f"Edificio desde plantas DXF {VERSION}"},
               "scene": 0, "scenes": [{"nodes": [raiz]}], "nodes": self.nodes, "meshes": self.meshes,
               "materials": self.materials, "accessors": self.accessors, "bufferViews": self.views,
               "buffers": [{"byteLength": len(self.buf),
                            "uri": "data:application/octet-stream;base64," + base64.b64encode(bytes(self.buf)).decode()}]}
        with open(ruta, "w", encoding="utf-8") as fh:
            json.dump(doc, fh)


def edificio_a_gltf(ruta_gltf, nombre, resultados, muros_edif):
    """Escribe el edificio como glTF: muros, una carpeta por planta y cada
    puerta, ventana y mueble como instancia de su componente."""
    import manifold3d as m3d
    g = _GLTF()
    definiciones = {}          # firma -> índice de malla
    nombres_usados = {}

    def def_malla(firma, nombre_def, piezas):
        if firma not in definiciones:
            n = nombres_usados.get(nombre_def, 0)
            nombres_usados[nombre_def] = n + 1
            definiciones[firma] = g.malla(nombre_def if n == 0 else f"{nombre_def} ({n + 1})", piezas)
        return definiciones[firma]

    hijos = []
    if muros_edif is not None:
        hijos.append(g.nodo("Muros", g.malla("Muros", [(muros_edif, "muro")])))
    for f, res, info in resultados:
        n = f["nombre"]
        partes = []
        if muros_edif is None:
            partes.append(g.nodo(f"{n} · Muros", g.malla(f"{n} · Muros", [(m, "muro") for m in res["muro"]])))
        for clave in PIEZAS_PLANTA:
            if res.get(clave):
                partes.append(g.nodo(f"{n} · {tr(NOMBRES[clave])}",
                                     g.malla(f"{n} · {tr(NOMBRES[clave])}", [(m, clave) for m in res[clave]])))
        if res.get("suelo_caras"):
            sol = []
            for cara in res["suelo_caras"]:
                cs = m3d.CrossSection([_ccw([(p[0], p[1]) for p in cara])[0]])
                sol.append((m3d.Manifold.extrude(cs, 0.003).translate((0, 0, cara[0][2])), "suelo"))
            partes.append(g.nodo(f"{n} · Suelos", g.malla(f"{n} · Suelos", sol)))
        for tipo, plural in (("Puerta", "Puertas"), ("Ventana", "Ventanas")):
            inst = []
            for cp in res.get("carpinterias", []):
                if cp["tipo"] != tipo:
                    continue
                mi = def_malla(("carp",) + cp["firma"], cp["definicion"], cp["piezas"])
                if mi is not None:
                    inst.append(g.nodo(f"{n} · {cp['ref']} · {cp['definicion']}", mi, cp["xform"]))
            if inst:
                partes.append(g.nodo(f"{n} · {plural}", hijos=inst))
        inst = []
        for mb in res.get("muebles", []):
            mi = def_malla(("mueble",) + tuple(mb["firma"]), mb["nombre"], mb["piezas"])
            if mi is not None:
                inst.append(g.nodo(f"{n} · R{mb['sala']} · {mb['nombre']}", mi, mb["xform"]))
        if inst:
            partes.append(g.nodo(f"{n} · Mobiliario", hijos=inst))
        hijos.append(g.nodo(f"{tr('Planta')} {n}", hijos=partes))
    raiz = g.nodo(f"{tr('Edificio')} {nombre}", hijos=hijos)
    g.guardar(ruta_gltf, raiz)
    return len(definiciones)


def edificio_a_dae(ruta_dae, nombre, resultados, muros_edif):
    """COLLADA 1.4 (como el que exporta SketchUp): Z arriba, metros, cada
    puerta, ventana y mueble como <instance_node> de su componente."""
    import manifold3d as m3d
    import numpy as np
    from xml.sax.saxutils import escape, quoteattr
    geoms, nodos_lib, mats = [], [], {}

    def material(clave):
        if clave not in mats:
            nom, color = MATERIALES[clave]
            if clave in _COLORES:
                color = _COLORES[clave]
            mats[clave] = (f"mat{len(mats)}", nom, color, OPACIDAD.get(clave, 1.0))
        return mats[clave][0]

    def geometria(nombre_g, piezas):
        por_mat = {}
        for man, clave in piezas:
            if man is None:
                continue
            mesh = man.to_mesh()
            v = np.asarray(mesh.vert_properties, dtype=float)[:, :3]
            t = np.asarray(mesh.tri_verts, dtype=np.int64)
            if len(t):
                por_mat.setdefault(clave, []).append((v, t))
        if not por_mat:
            return None
        gid = f"geom{len(geoms)}"
        vs, tris, off = [], [], 0
        for clave, partes in por_mat.items():
            ts = []
            for v, t in partes:
                vs.append(v)
                ts.append(t + off)
                off += len(v)
            tris.append((material(clave), np.concatenate(ts)))
        v = np.concatenate(vs)
        pos = " ".join(f"{x:.5f}" for x in v.ravel())
        x = [f'<geometry id="{gid}" name={quoteattr(nombre_g)}><mesh>',
             f'<source id="{gid}-pos"><float_array id="{gid}-pos-a" count="{v.size}">{pos}</float_array>',
             f'<technique_common><accessor source="#{gid}-pos-a" count="{len(v)}" stride="3">',
             '<param name="X" type="float"/><param name="Y" type="float"/><param name="Z" type="float"/>',
             '</accessor></technique_common></source>',
             f'<vertices id="{gid}-vtx"><input semantic="POSITION" source="#{gid}-pos"/></vertices>']
        for mid, t in tris:
            x.append(f'<triangles material="{mid}" count="{len(t)}"><input semantic="VERTEX" source="#{gid}-vtx" offset="0"/>'
                     f'<p>{" ".join(str(int(i)) for i in t.ravel())}</p></triangles>')
        x.append("</mesh></geometry>")
        geoms.append("".join(x))
        return gid, [mid for mid, _t in tris]

    def instancia_geom(g):
        gid, mids = g
        b = "".join(f'<instance_material symbol="{m}" target="#{m}"/>' for m in mids)
        return f'<instance_geometry url="#{gid}"><bind_material><technique_common>{b}</technique_common></bind_material></instance_geometry>'

    definiciones, usados = {}, {}

    def componente(firma, nombre_def, piezas):
        if firma not in definiciones:
            g = geometria(nombre_def, piezas)
            if g is None:
                definiciones[firma] = None
            else:
                n = usados.get(nombre_def, 0)
                usados[nombre_def] = n + 1
                cid = f"comp{len(nodos_lib)}"
                nodos_lib.append(f'<node id="{cid}" name={quoteattr(nombre_def if n == 0 else f"{nombre_def} ({n + 1})")}>'
                                 f'{instancia_geom(g)}</node>')
                definiciones[firma] = cid
        return definiciones[firma]

    def nodo(nom, contenido="", xform=None):
        m = f'<matrix>{" ".join(f"{v:.6f}" for v in xform)}</matrix>' if xform else ""
        return f"<node name={quoteattr(nom)}>{m}{contenido}</node>"

    def objeto(nom, piezas):
        g = geometria(nom, piezas)
        return nodo(nom, instancia_geom(g)) if g else ""

    cuerpo = []
    if muros_edif is not None:
        cuerpo.append(objeto("Muros", [(muros_edif, "muro")]))
    for f, res, info in resultados:
        n = f["nombre"]
        partes = []
        if muros_edif is None:
            partes.append(objeto(f"{n} · Muros", [(mm, "muro") for mm in res["muro"]]))
        for clave in PIEZAS_PLANTA:
            if res.get(clave):
                partes.append(objeto(f"{n} · {tr(NOMBRES[clave])}", [(mm, clave) for mm in res[clave]]))
        if res.get("suelo_caras"):
            sol = [(m3d.Manifold.extrude(m3d.CrossSection([_ccw([(p[0], p[1]) for p in c])[0]]), 0.003)
                    .translate((0, 0, c[0][2])), "suelo") for c in res["suelo_caras"]]
            partes.append(objeto(f"{n} · Suelos", sol))
        for tipo, plural in (("Puerta", "Puertas"), ("Ventana", "Ventanas")):
            inst = []
            for cp in res.get("carpinterias", []):
                if cp["tipo"] == tipo:
                    cid = componente(("carp",) + cp["firma"], cp["definicion"], cp["piezas"])
                    if cid:
                        inst.append(nodo(f"{n} · {cp['ref']} · {cp['definicion']}", f'<instance_node url="#{cid}"/>', cp["xform"]))
            if inst:
                partes.append(nodo(f"{n} · {plural}", "".join(inst)))
        inst = []
        for mb in res.get("muebles", []):
            cid = componente(("mueble",) + tuple(mb["firma"]), mb["nombre"], mb["piezas"])
            if cid:
                inst.append(nodo(f"{n} · R{mb['sala']} · {mb['nombre']}", f'<instance_node url="#{cid}"/>', mb["xform"]))
        if inst:
            partes.append(nodo(f"{n} · Mobiliario", "".join(inst)))
        cuerpo.append(nodo(f"{tr('Planta')} {n}", "".join(partes)))
    efectos = "".join(
        f'<effect id="{mid}-fx"><profile_COMMON><technique sid="t"><lambert>'
        f'<diffuse><color>{c[0]:.4f} {c[1]:.4f} {c[2]:.4f} 1</color></diffuse>'
        + (f'<transparent opaque="A_ONE"><color>1 1 1 {a:.3f}</color></transparent><transparency><float>1</float></transparency>'
           if a < 1 else "")
        + '</lambert></technique></profile_COMMON></effect>' for mid, _n, c, a in mats.values())
    materiales = "".join(f'<material id="{mid}" name={quoteattr(nom)}><instance_effect url="#{mid}-fx"/></material>'
                         for mid, nom, _c, _a in mats.values())
    import datetime
    ahora = datetime.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
    xml = ('<?xml version="1.0" encoding="utf-8"?>\n'
           '<COLLADA xmlns="http://www.collada.org/2005/11/COLLADASchema" version="1.4.1">'
           f'<asset><contributor><authoring_tool>Edificio desde plantas DXF {VERSION}</authoring_tool></contributor>'
           f'<created>{ahora}</created><modified>{ahora}</modified>'
           '<unit name="meter" meter="1"/><up_axis>Z_UP</up_axis></asset>'
           f'<library_effects>{efectos}</library_effects><library_materials>{materiales}</library_materials>'
           f'<library_geometries>{"".join(geoms)}</library_geometries>'
           f'<library_nodes>{"".join(nodos_lib)}</library_nodes>'
           f'<library_visual_scenes><visual_scene id="escena" name="escena">'
           f'{nodo("Edificio " + nombre, "".join(cuerpo))}</visual_scene></library_visual_scenes>'
           '<scene><instance_visual_scene url="#escena"/></scene></COLLADA>')
    with open(ruta_dae, "w", encoding="utf-8") as fh:
        fh.write(xml)
    return sum(1 for v in definiciones.values() if v)


def ruta_hew_cli():
    import shutil
    for c in (os.environ.get("HEW_CLI"), shutil.which("hew-cli"),
              os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), "Hew", "hew-cli.exe"),
              os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Hew", "hew-cli.exe")):
        if c and os.path.isfile(c):
            return c
    return None


def exportar_hew(cfg, ruta_salida, hew_cli=None):
    """Construye el edificio en Hew (componentes) y lo guarda como .hew o .skp.
    Devuelve (nº de componentes, avisos)."""
    import subprocess
    import tempfile
    dae = ruta_salida.lower().endswith(".dae")
    hew_cli = hew_cli or ruta_hew_cli()
    if not hew_cli and not dae:
        raise ErrorPlanta("No se encuentra hew-cli.exe (se instala con Hew). Exporte a .dae, que no lo necesita.")
    op = dict(DEFAULTS)
    op.update(cfg.get("opciones") or {})
    ruta = cfg.get("ruta", "")
    if not os.path.isfile(ruta):
        raise ErrorPlanta(f"No se encuentra el DXF del edificio:\n{ruta}")
    datos = leer_plantas_cache(ruta, op)
    filas = [f for f in cfg.get("filas", []) if f.get("activa", True)]
    for clave, k_op in COLOR_OP.items():
        c = _hex(op.get(k_op))
        if c is not None:
            _COLORES[clave] = c
    resultados, avisos, muros = calcular_edificio(filas, op, datos, cfg)
    if not resultados:
        raise ErrorPlanta("No hay ninguna planta que exportar.\n" + "\n".join(avisos))
    nombre = os.path.splitext(os.path.basename(ruta))[0]
    if dae:                                    # COLLADA: lo escribe la extensión, sin Hew
        return edificio_a_dae(os.path.abspath(ruta_salida), nombre, resultados, muros), avisos
    tmp = tempfile.mkdtemp(prefix="edif_hew_")
    gltf = os.path.join(tmp, "edificio.gltf")
    n_def = edificio_a_gltf(gltf, nombre, resultados, muros)
    salida = os.path.abspath(ruta_salida)
    intermedio = os.path.join(tmp, "importado.hew")
    sin_ventana = getattr(subprocess, "CREATE_NO_WINDOW", 0)

    def correr(lineas, nombre):
        guion = os.path.join(tmp, nombre)
        with open(guion, "w", encoding="utf-8") as fh:
            fh.write("\n".join(json.dumps(x, ensure_ascii=False) for x in lineas) + "\n")
        r = subprocess.run([hew_cli, "run", guion], capture_output=True, text=True, encoding="utf-8",
                           timeout=600, creationflags=sin_ventana)
        if r.returncode != 0:
            raise ErrorPlanta("Hew no pudo completar la exportación:\n" + (r.stderr or r.stdout)[-1500:])
        return r.stdout.splitlines()

    hola = {"jsonrpc": "2.0", "id": 1, "method": "hew.meta.hello", "params": {"protocol": 1}}
    # 1) importar el glTF: las mallas repetidas llegan ya como componentes
    out = correr([hola,
                  {"jsonrpc": "2.0", "id": 2, "method": "hew.doc.new", "params": {}},
                  {"jsonrpc": "2.0", "id": 3, "method": "hew.doc.import", "params": {"path": gltf, "units": "m"}},
                  {"jsonrpc": "2.0", "id": 4, "method": "hew.doc.save", "params": {"path": intermedio}}], "importar.jsonl")
    try:
        rep = json.loads(out[2])["result"]["report"]
        if rep.get("leaky"):
            avisos.append(f"Hew: {rep['leaky']} pieza(s) no cerradas del todo.")
    except Exception:  # noqa: BLE001
        pass
    # 2) los elementos únicos (una sola copia) llegan como objeto o grupo: a componente
    r = subprocess.run([hew_cli, "dispatch", "hew.query.scene", "--file", intermedio], capture_output=True,
                       text=True, encoding="utf-8", timeout=300, creationflags=sin_ventana)
    ordenes = []
    try:
        arbol = json.loads(r.stdout)["result"]["tree"]

        def recorrer(nodos, padre=""):
            for nd in nodos:
                nombre_nd = nd.get("name") or ""
                if padre.endswith((" · Puertas", " · Ventanas", " · Mobiliario")) and nd["kind"] in ("object", "group"):
                    k = len(ordenes)
                    defin = nombre_nd.split(" · ", 2)[-1]
                    ordenes.extend([
                        {"method": "hew.component.create", "as": f"c{k}", "params": {"members": [nd["id"]]}},
                        {"method": "hew.entity.rename", "params": {"id": {"$ref": f"c{k}#/component"}, "name": defin}},
                        {"method": "hew.entity.rename", "params": {"id": {"$ref": f"c{k}#/instance"}, "name": nombre_nd}}])
                elif nd.get("members"):
                    recorrer(nd["members"], nombre_nd)
        recorrer(arbol)
    except Exception:  # noqa: BLE001
        log.exception("leer escena de Hew")
    # 3) guardar en el destino (.hew o .skp)
    guardar = {"path": salida}
    if salida.lower().endswith(".skp"):
        guardar["units"] = "m"
    lineas = [hola, {"jsonrpc": "2.0", "id": 2, "method": "hew.doc.open", "params": {"path": intermedio}}]
    if ordenes:
        lineas.append({"jsonrpc": "2.0", "id": 3, "method": "hew.doc.transact",
                       "params": {"label": "Componentes del edificio", "commands": ordenes}})
    lineas.append({"jsonrpc": "2.0", "id": 4, "method": "hew.doc.save", "params": guardar})
    correr(lineas, "componentes.jsonl")
    return n_def, avisos


def _emparejar(claves_web, claves_dxf, tol=0.03):
    """Claves de la web («P:3.07:5.35», «R:2.11:6.38») → claves de aquí:
    mismo prefijo y centro a menos de 3 cm (redondeos distintos)."""
    def leer(k):
        p = k.split(":")
        try:
            return p[0], float(p[1]), float(p[2])
        except (IndexError, ValueError):
            return None
    out = {}
    dxf = [(k, leer(k)) for k in claves_dxf]
    for kw in claves_web:
        a = leer(kw)
        if not a:
            continue
        mejor = min((math.hypot(a[1] - b[1], a[2] - b[2]), k) for k, b in dxf if b and b[0] == a[0]) if dxf else None
        if mejor and mejor[0] <= tol:
            out[kw] = mejor[1]
    return out


def config_desde_web(texto, ruta_dxf):
    """Configuración copiada en la página web → configuración de la extensión."""
    try:
        w = json.loads(texto)
    except ValueError as ex:
        raise ErrorPlanta(f"El texto pegado no es una configuración válida ({ex}).")
    if not isinstance(w, dict) or w.get("formato") != "edificio-dxf":
        raise ErrorPlanta("El texto pegado no es una configuración de «Edificio desde plantas DXF».")
    op = dict(DEFAULTS)
    op.update({k: v for k, v in (w.get("op") or {}).items() if k in DEFAULTS})
    if isinstance((w.get("op") or {}).get("escaleras_ov"), dict):   # escaleras cambiadas en la web
        op["escaleras_ov"] = w["op"]["escaleras_ov"]
    datos = leer_plantas_cache(ruta_dxf, op)
    por = {p["nombre"]: p for p in datos["plantas"]}
    huecos, habs, avisos = {}, {}, []
    for planta, ovs in (w.get("huecos") or {}).items():
        if planta not in por or not ovs:
            continue
        mapa = _emparejar(ovs.keys(), [e["clave"] for e in lista_huecos(por[planta], op)])
        huecos[planta] = {mapa[k]: v for k, v in ovs.items() if k in mapa}
        if len(mapa) < len(ovs):
            avisos.append(f"{planta}: {len(ovs) - len(mapa)} puerta(s)/ventana(s) no encontradas en este DXF.")
    for planta, tipos in (w.get("habitaciones") or {}).items():
        if planta not in por or not tipos:
            continue
        mapa = _emparejar(tipos.keys(), [r["clave"] for r in por[planta]["recintos"]])
        habs[planta] = {mapa[k]: v for k, v in tipos.items() if k in mapa}
    filas = [dict(f) for f in (w.get("filas") or []) if f.get("nombre") in por]
    if not filas:
        raise ErrorPlanta("Ninguna planta de la configuración está en este DXF "
                          f"(el DXF tiene: {', '.join(por) or 'ninguna'}).")
    cfg = {"ruta": ruta_dxf, "filas": filas, "encadenar": bool(w.get("encadenar", True)),
           "opciones": op, "huecos": huecos, "habitaciones": habs}
    return cfg, avisos


def _descendientes(g):
    for c in (getattr(g, "children", None) or ()):
        yield c
        yield from _descendientes(c)


def _seleccion(scene):
    out = [getattr(e, "owner", None) or e for e in (scene.selection or ())]
    eg = getattr(scene, "edit_group", None)
    if eg is not None:
        out.append(eg)
    return out


def hueco_seleccionado(scene):
    """(edificio, grupo_de_la_puerta_o_ventana) de lo seleccionado, o (None, None)."""
    candidatos = _seleccion(scene)
    for p in _plantas_generadas(scene):
        uds = [g for g in _descendientes(p)
               if (getattr(g, "ext", None) or {}).get(KEY, {}).get("hueco")]
        for obj in candidatos:
            for u in uds:
                if _contiene(u, obj):
                    return p, u
    return None, None


# --- Puerta/ventana bajo el ratón (sin entrar en grupos) ----------------------
# Se proyectan al píxel los triángulos de cada edificio generado y gana el más
# cercano a la cámara: si es de una puerta o ventana, esa es la tocada; si es
# un muro, forjado, mueble…, no hay ninguna (lo tapado no se puede tocar).

_TRIS = {}      # (id(malla), nº caras) -> (malla, triángulos locales (T, 3, 3))


def _np_mat(m):
    import numpy as np
    if m is None:
        return np.eye(4)
    return np.array(m.data(), dtype=float).reshape(4, 4, order="F")   # QMatrix4x4: por columnas


def _tris_malla(mesh):
    import numpy as np
    try:
        n = len(mesh.faces)
    except Exception:  # noqa: BLE001
        n = -1
    k = (id(mesh), n)
    hit = _TRIS.get(k)
    if hit is not None and hit[0] is mesh:
        return hit[1]
    out = []
    for f in mesh.faces:
        if (getattr(f, "attrs", None) or {}).get("hidden"):
            continue
        for a, b, c in f.triangulate():
            out.append(((a.x(), a.y(), a.z()), (b.x(), b.y(), b.z()), (c.x(), c.y(), c.z())))
    t = np.array(out, dtype=float).reshape(-1, 3, 3)
    if len(_TRIS) > 400:
        _TRIS.clear()
    _TRIS[k] = (mesh, t)
    return t


def _piezas_mundo(scene, raiz):
    """(triángulos en coordenadas del mundo, grupo puerta/ventana o None) de
    cada malla visible bajo «raiz»."""
    import numpy as np

    def visible(g):
        fn = getattr(scene, "entity_visible", None)
        if fn is None:
            return True
        try:
            return bool(fn(g))
        except Exception:  # noqa: BLE001
            return True

    def rec(g, W, hueco):
        if not visible(g):
            return
        W = W @ _np_mat(getattr(g, "xform", None))
        if (getattr(g, "ext", None) or {}).get(KEY, {}).get("hueco"):
            hueco = g
        m = getattr(g, "mesh", None)
        if m is not None:
            t = _tris_malla(m)
            if len(t):
                yield t @ W[:3, :3].T + W[:3, 3], hueco
        for c in (getattr(g, "children", None) or ()):
            yield from rec(c, W, hueco)

    yield from rec(raiz, np.eye(4), None)


def planos_de_corte(viewport):
    """Planos de corte activos como filas (a, b, c, d): se VE lo que cumple
    a·x + b·y + c·z + d ≥ 0 en todos. None si no hay corte.
    Primero los que usa el propio visor (viewport._clip_vecs); si no están,
    los planos activos de scene.section_planes (se quita el lado de la normal)."""
    import numpy as np
    filas = []
    try:
        for v in (getattr(viewport, "_clip_vecs", None) or []):
            filas.append((v.x(), v.y(), v.z(), v.w()))
    except Exception:  # noqa: BLE001
        filas = []
    if not filas:
        try:
            for sp in (getattr(viewport.scene, "section_planes", None) or []):
                if not getattr(sp, "active", False):
                    continue
                n, p = sp.normal, sp.point
                nx, ny, nz = n.x(), n.y(), n.z()
                filas.append((-nx, -ny, -nz, nx * p.x() + ny * p.y() + nz * p.z()))
        except Exception:  # noqa: BLE001
            filas = []
    return np.array(filas, dtype=float) if filas else None


def hueco_en_pixel(viewport, x, y):
    """(edificio, puerta/ventana) visible en el píxel (x, y) de la vista, o (None, None)."""
    import numpy as np
    scene = viewport.scene
    V = _np_mat(viewport.camera.view_matrix())
    cortes = planos_de_corte(viewport)
    try:
        Pm = _np_mat(viewport.camera.projection_matrix())
        perspectiva = abs(Pm[3, 3]) < 0.5            # ortográfica: última fila (0, 0, 0, 1)
    except Exception:  # noqa: BLE001
        perspectiva = True
    mejor = None                       # (profundidad: mayor = más cerca, edificio, hueco)
    for edif in _plantas_generadas(scene):
        for tw, hueco in _piezas_mundo(scene, edif):
            px, py, fr = viewport.world_to_pixels(tw.reshape(-1, 3))
            px = np.asarray(px, dtype=float).reshape(-1, 3)
            py = np.asarray(py, dtype=float).reshape(-1, 3)
            fr = np.asarray(fr, dtype=bool).reshape(-1, 3).all(axis=1)
            sel = (fr & (px.min(1) <= x) & (px.max(1) >= x)
                   & (py.min(1) <= y) & (py.max(1) >= y))
            if not sel.any():
                continue
            ax, bx, cx = px[sel].T
            ay, by, cy = py[sel].T
            den = (by - cy) * (ax - cx) + (cx - bx) * (ay - cy)
            ok = np.abs(den) > 1e-12
            den = np.where(ok, den, 1.0)
            l1 = ((by - cy) * (x - cx) + (cx - bx) * (y - cy)) / den
            l2 = ((cy - ay) * (x - cx) + (ax - cx) * (y - cy)) / den
            l3 = 1.0 - l1 - l2
            dentro = ok & (l1 >= -1e-6) & (l2 >= -1e-6) & (l3 >= -1e-6)
            if not dentro.any():
                continue
            zv = tw[sel] @ V[2, :3] + V[2, 3]          # z de vista de cada vértice
            z = np.where(dentro, l1 * zv[:, 0] + l2 * zv[:, 1] + l3 * zv[:, 2], -np.inf)
            if cortes is not None:
                # punto del triángulo bajo el ratón (en perspectiva, corregido por la profundidad)
                if perspectiva:
                    w = np.stack([l1, l2, l3], axis=1) / np.maximum(-zv, 1e-9)
                    w /= np.where(np.abs(w.sum(1, keepdims=True)) > 1e-12, w.sum(1, keepdims=True), 1.0)
                else:
                    w = np.stack([l1, l2, l3], axis=1)
                P = np.einsum("ti,tij->tj", w, tw[sel])
                # lo que el corte quita no tapa ni se puede tocar
                visible = (P @ cortes[:, :3].T + cortes[:, 3] >= -1e-6).all(axis=1)
                z = np.where(visible, z, -np.inf)
            if not np.isfinite(z).any():
                continue
            i = int(np.argmax(z))
            if mejor is None or z[i] > mejor[0]:
                mejor = (float(z[i]), edif, hueco)
    if mejor is None or mejor[2] is None:
        return None, None
    return mejor[1], mejor[2]


def hueco_bajo_cursor(viewport):
    """hueco_en_pixel en la posición actual del ratón (para el clic derecho)."""
    from PySide6.QtGui import QCursor
    w = viewport if hasattr(viewport, "mapFromGlobal") else getattr(viewport, "widget", None)
    if w is None:
        return None, None
    p = w.mapFromGlobal(QCursor.pos())
    if not (0 <= p.x() < w.width() and 0 <= p.y() < w.height()):
        return None, None
    return hueco_en_pixel(viewport, float(p.x()), float(p.y()))


def _clase_herramienta_huecos(app):
    """Herramienta «clic en una puerta o ventana para editarla». Se crea dentro
    de una función: una subclase de Tool a nivel de módulo saldría en el menú."""
    from PySide6.QtCore import Qt, QTimer
    from tools.base import Tool

    class HerramientaHuecos(Tool):
        name = "Puertas y ventanas"
        shortcut = None
        description = "Clic en una puerta o ventana para editarla."
        uses_snap = False
        box_select = False

        def on_activate(self, viewport) -> None:
            viewport.flash_status(tr("Haga clic en una puerta o ventana del edificio para editarla "
                                  "(Esc para terminar)."), 8000)

        def on_deactivate(self, viewport) -> None:
            viewport.update()

        def on_hover(self, ctx) -> None:
            pass

        def on_click(self, ctx) -> None:
            vp = ctx.viewport
            try:
                edif, ud = hueco_en_pixel(vp, float(ctx.screen.x()), float(ctx.screen.y()))
            except Exception:  # noqa: BLE001
                log.exception("buscar puerta/ventana bajo el ratón")
                edif, ud = None, None
            if ud is None:
                vp.flash_status(tr("Ahí no hay ninguna puerta o ventana visible."), 3000)
                return
            QTimer.singleShot(0, lambda: editar_hueco(app, edif, ud))

        def on_key(self, viewport, key, modifiers) -> bool:
            if key == Qt.Key_Escape:
                fn = getattr(app.window, "_activate_tool", None)
                if callable(fn):
                    try:
                        fn("select")
                        return True
                    except Exception:  # noqa: BLE001
                        pass
            return False

    return HerramientaHuecos


# =============================================================================
# 4. Interfaz (Qt)
# =============================================================================

def _formulario_hueco(parent, tipo, valores, base, titulo, con_todas=True, en_vivo=None):
    """Cuadro para los parámetros de UNA puerta o ventana.

    base = {"Puerta": {ancho, dintel, alfeizar}, "Ventana": {…}}: medidas de
    partida de cada tipo (las del DXF para su tipo original). Con «en_vivo»
    (función que recibe (valores, todas)) cada cambio se aplica al momento.
    Devuelve (dict | None para restablecer, aplicar_a_todas) o (False, _) si se cancela."""
    from PySide6.QtCore import QTimer
    from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QDialogButtonBox,
                                   QDoubleSpinBox, QFormLayout, QLabel, QVBoxLayout)
    dlg = QDialog(parent)
    dlg.setWindowTitle(titulo)
    lay = QVBoxLayout(dlg)
    form = QFormLayout()
    lay.addLayout(form)
    estado = {"r": False, "tipo": tipo, "cargando": True}

    def spin(v, lo, hi, dec=3, paso=0.01, suf=" m"):
        s = QDoubleSpinBox()
        s.setRange(lo, hi)
        s.setDecimals(dec)
        s.setSingleStep(paso)
        s.setSuffix(suf)
        s.setValue(float(v))
        return s

    elemento = QComboBox()
    for k_el, t_el in ELEMENTOS:
        if k_el in base:
            elemento.addItem(t_el, k_el)
    elemento.setCurrentIndex(elemento.findData(tipo))
    modelo = QComboBox()

    def llenar_modelos(t, actual=None):
        modelo.blockSignals(True)
        modelo.clear()
        for k, tt in MODELOS[t]:
            modelo.addItem(tt, k)
        modelo.setCurrentIndex(max(0, modelo.findData(actual)) if actual else 0)
        modelo.blockSignals(False)
    llenar_modelos(tipo, valores["modelo"])
    ancho = spin(valores["ancho"], 0.3, 10.0)
    dintel = spin(valores["dintel"], 0.3, 10.0)
    alf = spin(valores["alfeizar"], 0.0, 5.0)
    mano = QComboBox()
    mano.addItem("Izquierda", "izq")
    mano.addItem("Derecha", "der")
    mano.setCurrentIndex(max(0, mano.findData(valores["mano"])))
    abre = QComboBox()
    abre.addItem("Hacia el interior", "interior")
    abre.addItem("Hacia el exterior", "exterior")
    abre.setCurrentIndex(max(0, abre.findData(valores["abre"])))
    apert = spin(valores["apertura"], 0.0, 180.0, 0, 5.0, " °")
    desp = spin(valores.get("desplaza", 0.0), -20.0, 20.0, 3, 0.05)
    from PySide6.QtWidgets import QHBoxLayout, QPushButton, QWidget
    caja_d = QWidget()
    ld = QHBoxLayout(caja_d)
    ld.setContentsMargins(0, 0, 0, 0)
    b_izq = QPushButton("◀ 5 cm")
    b_der = QPushButton("5 cm ▶")
    b_izq.clicked.connect(lambda: desp.setValue(desp.value() - 0.05))
    b_der.clicked.connect(lambda: desp.setValue(desp.value() + 0.05))
    ld.addWidget(b_izq)
    ld.addWidget(desp, 1)
    ld.addWidget(b_der)

    balcon = spin(valores.get("balcon", 0.0), 0.0, 3.0, 2, 0.05)
    baranda = QComboBox()
    baranda.addItem("Sin barandilla", "ninguna")
    baranda.addItem("Barandilla de vidrio", "cristal")
    baranda.setCurrentIndex(max(0, baranda.findData(valores.get("baranda", "ninguna"))))

    form.addRow("Elemento", elemento)
    form.addRow("Tipo", modelo)
    form.addRow("Mover (− izquierda / + derecha, mirando desde dentro)", caja_d)
    form.addRow("Ancho del hueco", ancho)
    form.addRow("Altura (dintel desde el suelo)", dintel)
    form.addRow("Alféizar", alf)
    form.addRow("Mano (bisagras / hacia dónde corre)", mano)
    form.addRow("Abre", abre)
    form.addRow("Apertura", apert)
    form.addRow("Balcón hacia el exterior (vuelo)", balcon)
    form.addRow("Barandilla", baranda)
    nota = QLabel("")
    nota.setEnabled(False)
    nota.setWordWrap(True)
    lay.addWidget(nota)

    def ajustar(*_):
        t = elemento.currentData()
        b = base[t]
        corre = modelo.currentData() in CORREDERAS or (t == "Ventana" and modelo.currentData() == "corredera")
        fija = modelo.currentData() in ("fija", "paso")
        apert.setSuffix(" %" if corre else " °")
        apert.setMaximum(100.0 if corre else 180.0)
        hueco = t == "Hueco"
        apert.setEnabled(not fija and not hueco)
        mano.setEnabled(not hueco)
        abre.setEnabled(not hueco)
        alf.setEnabled(t == "Ventana" or (hueco and modelo.currentData() == "hueco_ventana"))
        al_suelo = not hueco and ((t == "Puerta") or alf.value() < 0.1 or modelo.currentData() == "balconera")
        balcon.setEnabled(al_suelo)
        baranda.setEnabled(al_suelo)
        if hueco:
            nota.setText(tr("Hueco sin carpintería: de puerta (desde el suelo) o de ventana (con alféizar). "
                            f"Ancho de partida {b['ancho']:.3f} m."))
            return
        nota.setText(f"Medidas de partida para {t.lower()}: ancho {b['ancho']:.3f} m · dintel {b['dintel']:.2f} m"
                     + (f" · alféizar {b['alfeizar']:.2f} m" if t == "Ventana" else "")
                     + ".  Balcón y barandilla: en huecos de fachada que llegan al suelo (balconeras y puertas).")
        nota.setText(tr(nota.text()))

    def cambiar_modelo_hueco(*_):
        # hueco de puerta ↔ de ventana: alturas de partida del tipo nuevo
        if elemento.currentData() != "Hueco" or estado["cargando"]:
            return
        fuente = base.get("Ventana" if modelo.currentData() == "hueco_ventana" else "Puerta")
        if fuente:
            for w, k in ((dintel, "dintel"), (alf, "alfeizar")):
                w.blockSignals(True)
                w.setValue(fuente[k] if modelo.currentData() == "hueco_ventana" or k == "dintel" else 0.0)
                w.blockSignals(False)

    def cambiar_elemento(*_):
        t = elemento.currentData()
        if t == estado["tipo"]:
            return
        estado["tipo"] = t
        llenar_modelos(t, modelo_auto(t, ancho.value(), base[t]["alfeizar"]))
        for w, k in ((dintel, "dintel"), (alf, "alfeizar")):
            w.blockSignals(True)
            w.setValue(base[t][k])
            w.blockSignals(False)
        ajustar()
        programar()

    def leer():
        t = elemento.currentData()
        b = base[t]
        v = {"modelo": modelo.currentData(), "mano": mano.currentData(),
             "abre": abre.currentData(), "apertura": apert.value()}
        if t != base.get("_dxf", tipo):              # cambiado respecto al DXF
            v["elemento"] = t
        if abs(desp.value()) > 5e-4:
            v["desplaza"] = desp.value()
        if abs(ancho.value() - b["ancho"]) > 5e-4:
            v["ancho"] = ancho.value()
        if abs(dintel.value() - b["dintel"]) > 5e-4:
            v["dintel"] = dintel.value()
        if t == "Ventana" and abs(alf.value() - b["alfeizar"]) > 5e-4:
            v["alfeizar"] = alf.value()
        if t == "Hueco":
            v.pop("mano", None)
            v.pop("abre", None)
            v.pop("apertura", None)
            if modelo.currentData() == "hueco_ventana":     # alturas siempre explícitas
                v["alfeizar"] = alf.value()
                v["dintel"] = dintel.value()
        if balcon.isEnabled():                     # también 0: quita el balcón de una balconera
            v["balcon"] = balcon.value()
        if baranda.isEnabled():
            v["baranda"] = baranda.currentData()
        return v

    # tiempo real: medio segundo después del último cambio
    reloj = QTimer(dlg)
    reloj.setSingleShot(True)
    reloj.setInterval(450)

    def programar(*_):
        ajustar()
        if en_vivo is not None and not estado["cargando"]:
            reloj.start()
    reloj.timeout.connect(lambda: en_vivo(leer(), todas.isChecked()))

    elemento.currentIndexChanged.connect(cambiar_elemento)
    modelo.currentIndexChanged.connect(cambiar_modelo_hueco)
    for w in (modelo, mano, abre, baranda):
        w.currentIndexChanged.connect(programar)
    for w in (ancho, dintel, alf, apert, desp, balcon):
        w.valueChanged.connect(programar)

    todas = QCheckBox(f"Aplicar el tipo y la apertura a todas las {'puertas' if tipo == 'Puerta' else 'ventanas'} de esta planta")
    if con_todas:
        lay.addWidget(todas)
        todas.toggled.connect(programar)
    if en_vivo is not None:
        vivo = QLabel("● Los cambios se ven en el modelo al momento. «Cancelar» lo deja como estaba.")
        lay.addWidget(vivo)
    bot = QDialogButtonBox()
    b_ok = bot.addButton("Aceptar" if en_vivo else "Aplicar", QDialogButtonBox.AcceptRole)
    b_reset = bot.addButton("Restablecer (como el DXF)", QDialogButtonBox.ResetRole)
    bot.addButton("Cancelar", QDialogButtonBox.RejectRole)
    lay.addWidget(bot)
    ajustar()
    estado["cargando"] = False

    def ok():
        reloj.stop()
        estado["r"] = leer()
        dlg.accept()

    def reset():
        reloj.stop()
        estado["r"] = None
        dlg.accept()
    b_ok.clicked.connect(ok)
    b_reset.clicked.connect(reset)
    bot.rejected.connect(dlg.reject)
    traducir_arbol(dlg)
    resultado = dlg.exec()
    reloj.stop()
    if resultado != QDialog.Accepted:
        return False, False
    return estado["r"], todas.isChecked()


def sup_de_hechos(hechos):
    out = {}
    for f, i in hechos:
        med = i.get("medicion", [])
        out[f["nombre"]] = {"recintos": i.get("recintos", []), "util": i.get("sup_util", 0.0),
                            "construida": i.get("sup_contorno", 0.0),
                            "balcones": sum(x["cant"] for x in med if x["concepto"] == "Balcón volado (losa)")}
    return out


def mediciones_de(edif):
    d = edif.ext[KEY]
    return {n: p.get("medicion", []) for n, p in (d.get("plantas") or {}).items()}


def _num_es(v, dec=2):
    return f"{v:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def mostrar_superficies(parent, sup, titulo, por_planta=None):
    """Cuadro de superficies útiles y construidas, con exportación."""
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QFont
    from PySide6.QtWidgets import (QDialog, QFileDialog, QHBoxLayout, QHeaderView, QMessageBox,
                                   QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout)
    dlg = QDialog(parent)
    dlg.setWindowTitle(f"{tr('Cuadro de superficies')} — {titulo}")
    dlg.resize(720, 620)
    lay = QVBoxLayout(dlg)
    cab = ["Planta", "Nº", "Uso", "Sup. útil (m²)", "Sup. construida (m²)"]
    t = QTableWidget(0, len(cab))
    t.setHorizontalHeaderLabels(cab)
    t.verticalHeader().setVisible(False)
    t.setEditTriggers(QTableWidget.NoEditTriggers)
    t.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
    negrita = QFont()
    negrita.setBold(True)
    for pn, num, uso, su, sc, neg in filas_superficies(sup):
        r = t.rowCount()
        t.insertRow(r)
        for c, v in enumerate((pn, num, uso, su, sc)):
            if v is None:
                continue
            it = QTableWidgetItem(_num_es(v) if isinstance(v, float) else str(v))
            if isinstance(v, float):
                it.setTextAlignment(int(Qt.AlignRight | Qt.AlignVCenter))
            if neg:
                it.setFont(negrita)
            t.setItem(r, c, it)
    lay.addWidget(t, 1)
    fila = QHBoxLayout()
    fila.addStretch(1)

    def exportar(ext_):
        filtro = "Excel (*.xlsx)" if ext_ == "xlsx" else "CSV (*.csv)"
        ruta, _ = QFileDialog.getSaveFileName(dlg, tr("Guardar cuadro de superficies"),
                                              f"{tr('Superficies')} {titulo}.{ext_}", filtro)
        if not ruta:
            return
        try:
            if ext_ == "xlsx":
                exportar_xlsx(ruta, por_planta or {}, titulo, sup=sup)
            else:
                exportar_superficies_csv(ruta, sup, f"{tr('Cuadro de superficies')} — {titulo}")
        except Exception as ex:  # noqa: BLE001
            _msg(QMessageBox.critical, dlg, "Superficies", f"No se pudo guardar:\n{ex}")
            return
        _msg(QMessageBox.information, dlg, "Superficies", f"Guardado:\n{ruta}")

    for txt, e_ in (("Exportar a Excel…", "xlsx"), ("Exportar CSV…", "csv")):
        b = QPushButton(txt)
        b.clicked.connect(lambda *_, e_=e_: exportar(e_))
        fila.addWidget(b)
    bc = QPushButton("Cerrar")
    bc.clicked.connect(dlg.accept)
    fila.addWidget(bc)
    lay.addLayout(fila)
    traducir_arbol(dlg)
    dlg.exec()


def mostrar_mediciones(parent, por_planta, titulo, sup=None):
    """Hoja de mediciones en pantalla, con exportación a Excel y CSV."""
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QFont
    from PySide6.QtWidgets import (QDialog, QFileDialog, QHBoxLayout, QHeaderView, QMessageBox,
                                   QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout)
    plantas, filas = tabla_mediciones(por_planta)
    dlg = QDialog(parent)
    dlg.setWindowTitle(f"{tr('Mediciones')} — {titulo}")
    dlg.resize(980, 680)
    lay = QVBoxLayout(dlg)
    cab = ["Concepto", "Ud"] + plantas + ["Total"]
    t = QTableWidget(0, len(cab))
    t.setHorizontalHeaderLabels(cab)
    t.verticalHeader().setVisible(False)
    t.setEditTriggers(QTableWidget.NoEditTriggers)
    t.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
    negrita = QFont()
    negrita.setBold(True)
    cap_ant = None
    for c, txt, u, q, tot in filas:
        if c != cap_ant:
            r = t.rowCount()
            t.insertRow(r)
            it = QTableWidgetItem(c)
            it.setFont(negrita)
            t.setItem(r, 0, it)
            cap_ant = c
        r = t.rowCount()
        t.insertRow(r)
        t.setItem(r, 0, QTableWidgetItem("   " + txt))
        t.setItem(r, 1, QTableWidgetItem(u))
        for i, p in enumerate(plantas + ["Total"]):
            v = tot if p == "Total" else q.get(p)
            if v is None:
                continue
            it = QTableWidgetItem((f"{v:,.0f}" if u == "ud" else f"{v:,.2f}")
                                  .replace(",", "X").replace(".", ",").replace("X", "."))
            it.setTextAlignment(int(Qt.AlignRight | Qt.AlignVCenter))
            if p == "Total":
                it.setFont(negrita)
            t.setItem(r, 2 + i, it)
    lay.addWidget(t, 1)
    fila = QHBoxLayout()
    fila.addStretch(1)

    def exportar(ext_):
        filtro = "Excel (*.xlsx)" if ext_ == "xlsx" else "CSV (*.csv)"
        ruta, _ = QFileDialog.getSaveFileName(dlg, tr("Guardar mediciones"), f"{tr('Mediciones')} {titulo}.{ext_}", filtro)
        if not ruta:
            return
        try:
            if ext_ == "xlsx":
                exportar_xlsx(ruta, por_planta, f"{tr('Mediciones')} — {titulo}", sup=sup)
            else:
                exportar_csv(ruta, por_planta, f"{tr('Mediciones')} — {titulo}")
        except Exception as ex:  # noqa: BLE001
            _msg(QMessageBox.critical, dlg, "Mediciones", f"No se pudo guardar:\n{ex}")
            return
        _msg(QMessageBox.information, dlg, "Mediciones", f"Guardado:\n{ruta}")

    if sup:
        bs = QPushButton("Cuadro de superficies…")
        bs.clicked.connect(lambda: mostrar_superficies(dlg, sup, titulo, por_planta))
        fila.addWidget(bs)
    for txt, e_ in (("Exportar a Excel…", "xlsx"), ("Exportar CSV…", "csv")):
        b = QPushButton(txt)
        b.clicked.connect(lambda *_, e_=e_: exportar(e_))
        fila.addWidget(b)
    bc = QPushButton("Cerrar")
    bc.clicked.connect(dlg.accept)
    fila.addWidget(bc)
    lay.addLayout(fila)
    traducir_arbol(dlg)
    dlg.exec()


def editar_hueco(app, planta, ud):
    """Clic derecho ▸ Editar puerta/ventana…"""
    from PySide6.QtWidgets import QMessageBox
    d = ud.ext[KEY]
    info = d.get("info") or {}
    tipo = d.get("tipo", "Puerta")
    valores = dict(info.get("params") or {})
    dxf = info.get("dxf") or {"ancho": valores.get("ancho", 0.9),
                              "dintel": valores.get("dintel", 2.1),
                              "alfeizar": valores.get("alfeizar", 0.0)}
    nombre = d.get("planta") or planta.ext[KEY].get("planta")
    vp = app.viewport
    base_cfg = config_de_planta(planta)                 # cómo estaba al abrir
    if not base_cfg.get("ruta"):
        base_cfg["ruta"] = planta.ext[KEY].get("origen", "")
    huecos_planta = huecos_guardados(planta, nombre)
    clave = d["hueco"]
    op = dict(DEFAULTS)
    op.update(base_cfg.get("opciones") or {})
    # medidas de partida de cada tipo: las del DXF para su tipo original y las
    # de por defecto para el otro (como hace lista_huecos)
    tipo_dxf = info.get("tipo_dxf") or tipo
    defecto = {"Puerta": {"ancho": dxf["ancho"], "dintel": float(op["dintel_puerta"]), "alfeizar": 0.0},
               "Ventana": {"ancho": dxf["ancho"], "dintel": float(op["dintel_ventana"]),
                           "alfeizar": float(op["alfeizar"])},
               "Hueco": {"ancho": dxf["ancho"], "dintel": float(op["dintel_puerta"]), "alfeizar": 0.0}}
    base = dict(defecto)
    base[tipo] = dict(dxf)          # «dxf» guarda las medidas de partida del tipo actual
    base["_dxf"] = tipo_dxf
    estado = {"pasos": 0}

    def config_con(r, todas):
        cfg = json.loads(json.dumps(base_cfg))
        ovp = cfg["huecos"].setdefault(nombre, {})
        if r:
            ovp[clave] = r
        else:
            ovp.pop(clave, None)
        if todas and r:
            for h in huecos_planta:
                if h.get("tipo") == (r.get("elemento") or tipo) and h.get("clave") != clave:
                    nuevo = dict(ovp.get(h["clave"]) or {})
                    nuevo.update({"modelo": r["modelo"], "apertura": r["apertura"], "abre": r["abre"]})
                    ovp[h["clave"]] = nuevo
        return cfg

    def aplicar(cfg):
        # los pasos en vivo se funden en uno: se deshace el anterior si es nuestro
        if estado["pasos"] and deshacer_si_es_nuestro(vp, _ULTIMO["cmd"]):
            estado["pasos"] -= 1
        res = aplicar_config(vp, cfg)
        estado["pasos"] += 1
        return res

    def en_vivo(r, todas):
        try:
            aplicar(config_con(r, todas))
            vp.flash_status(tr(f"{d.get('ref', '')}: vista previa aplicada."), 2000)
        except Exception as ex:  # noqa: BLE001
            log.exception("vista previa hueco")
            try:
                vp.flash_status(tr(f"No se pudo aplicar: {ex}"), 5000)
            except Exception:  # noqa: BLE001
                pass

    r, todas = _formulario_hueco(app.window, tipo, valores, base,
                                 f"{dict(ELEMENTOS).get(tipo, tipo)} {d.get('ref', '')} — Planta {nombre}",
                                 en_vivo=en_vivo)
    try:
        if r is False:                                   # Cancelar: dejarlo como estaba
            if estado["pasos"] and not deshacer_si_es_nuestro(vp, _ULTIMO["cmd"]):
                aplicar_config(vp, base_cfg)
            return
        hechos, avisos = aplicar(config_con(r, todas))
    except Exception as ex:  # noqa: BLE001
        log.exception("editar hueco")
        _msg(QMessageBox.critical, app.window, NOMBRE, f"No se pudo aplicar:\n{ex}")
        return
    if avisos:
        _msg(QMessageBox.information, app.window, NOMBRE,
                                "Avisos:\n" + "\n".join(f"· {a}" for a in avisos))
    try:
        vp.flash_status(tr(f"{d.get('ref', '')}: actualizada la planta {nombre}."), 4000)
    except Exception:  # noqa: BLE001
        pass

def _dialogo_clase():
    from PySide6.QtCore import Qt, QSettings
    from PySide6.QtWidgets import (
        QCheckBox, QDialog, QDialogButtonBox, QDoubleSpinBox, QFileDialog,
        QFormLayout, QGroupBox, QHBoxLayout, QHeaderView, QLabel, QLineEdit,
        QMessageBox, QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout,
        QWidget, QTabWidget, QComboBox,
    )
    _HC = [("planta", "Planta"), ("ref", "Ref."), ("bloque", "Bloque"), ("elemento", "Elemento"),
           ("tipo", "Tipo"), ("ancho", "Ancho (m)"), ("dintel", "Dintel (m)"), ("alfeizar", "Alféizar (m)"),
           ("mano", "Mano"), ("abre", "Abre"), ("apertura", "Apertura (° / %)"),
           ("desplaza", "Mover (m) −izq/+der"), ("balcon", "Balcón (m)"), ("baranda", "Barandilla")]
    HCOLS = [t for _k, t in _HC]
    HC = {k: i for i, (k, _t) in enumerate(_HC)}
    RCOLS = ["Planta", "Nº", "Superficie (m²)", "Tipo de habitación", "Muebles"]
    ECOLS = ["Planta", "Ref.", "Hueco (m)", "Tipo", "Ancho (m)", "Arranque", "Giro", "Peldaños", "Resultado"]

    COLS = ["", "Planta", "Cota suelo (m)", "Altura libre (m)",
            "Cámara F.T. (m)", "Canto forjado (m)", "Muros (m)"]

    def spin(v, lo=0.0, hi=100.0, dec=3, paso=0.05):
        s = QDoubleSpinBox()
        s.setRange(lo, hi)
        s.setDecimals(dec)
        s.setSingleStep(paso)
        s.setValue(float(v))
        s.setLocale(s.locale())
        return s

    class Dialogo(QDialog):
        def __init__(self, app):
            super().__init__(app.window)
            self.app = app
            self.datos = None
            self._ov = {}              # cambios por hueco: {planta: {clave: {...}}}
            self._llenando = False
            self._cargando = True
            self.setWindowTitle(NOMBRE)
            self.resize(1000, 660)
            self.cfg = QSettings("DonasIngenieros", KEY)
            op = {k: self.cfg.value(k, v, type=type(v)) for k, v in DEFAULTS.items()}

            lay = QVBoxLayout(self)
            # --- Archivo
            fila = QHBoxLayout()
            self.ruta = QLineEdit(self.cfg.value("ruta", "", type=str))
            b = QPushButton("Examinar…")
            b.clicked.connect(self.examinar)
            bl = QPushButton("Leer plantas")
            bl.clicked.connect(self.leer)
            fila.addWidget(QLabel("DXF:"))
            fila.addWidget(self.ruta, 1)
            fila.addWidget(b)
            fila.addWidget(bl)
            lay.addLayout(fila)

            # --- Tabla de plantas
            self.tabla = QTableWidget(0, len(COLS))
            self.tabla.setHorizontalHeaderLabels(COLS)
            hh = self.tabla.horizontalHeader()
            hh.setSectionResizeMode(QHeaderView.ResizeToContents)
            hh.setSectionResizeMode(1, QHeaderView.Stretch)
            self.pestanas = QTabWidget()
            lay.addWidget(self.pestanas, 1)
            pag1 = QWidget()
            l1 = QVBoxLayout(pag1)
            l1.addWidget(self.tabla, 1)
            self.pestanas.addTab(pag1, "Plantas")
            fb = QHBoxLayout()
            for txt, fn in (("▲ Subir", lambda: self.mover(-1)),
                            ("▼ Bajar", lambda: self.mover(1))):
                bb = QPushButton(txt)
                bb.clicked.connect(fn)
                fb.addWidget(bb)
            self.encadenar = QCheckBox("Cotas encadenadas (cota = cota anterior + altura libre + cámara + canto)")
            self.encadenar.setChecked(True)
            self.encadenar.toggled.connect(self.recalcular)
            fb.addWidget(self.encadenar, 1)
            l1.addLayout(fb)

            # --- Pestaña de puertas y ventanas: cada una con su tipo y medidas
            pag2 = QWidget()
            l2 = QVBoxLayout(pag2)
            self.thuecos = QTableWidget(0, len(HCOLS))
            self.thuecos.setHorizontalHeaderLabels(HCOLS)
            self.thuecos.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
            self.thuecos.verticalHeader().setVisible(False)
            l2.addWidget(self.thuecos, 1)
            fh = QHBoxLayout()
            nota = QLabel("Las medidas que no cambie siguen al DXF. «Tipo: Automático» elige según el ancho.")
            nota.setEnabled(False)
            fh.addWidget(nota, 1)
            br = QPushButton("Restablecer todas (como el DXF)")
            br.clicked.connect(self.restablecer_huecos)
            fh.addWidget(br)
            l2.addLayout(fh)
            self.pestanas.addTab(pag2, "Puertas y ventanas")

            # --- Pestaña de fachada y azotea
            pag3 = QWidget()
            l3 = QHBoxLayout(pag3)
            g5 = QGroupBox("Fachada")
            f5 = QFormLayout(g5)
            self.o_frente = QCheckBox("Ocultar el canto del forjado (el muro lo cubre)")
            self.o_frente.setChecked(op["ocultar_frente"])
            self.k_frente = spin(op["frente_esp"], 0.01, 0.5, 3, 0.01)
            self.o_vierte = QCheckBox("Vierteaguas en ventanas de fachada")
            self.o_vierte.setChecked(op["alfeizar_ext"])
            self.k_valto = spin(op["vierte_alto"], 0.005, 0.2, 3, 0.005)
            self.k_vvuelo = spin(op["vierte_vuelo"], 0.0, 0.2, 3, 0.005)
            f5.addRow(self.o_frente)
            f5.addRow("Espesor que tapa el canto (m)", self.k_frente)
            f5.addRow(self.o_vierte)
            f5.addRow("Altura del vierteaguas (m)", self.k_valto)
            f5.addRow("Vuelo sobre el muro (m)", self.k_vvuelo)
            l3.addWidget(g5)
            g6 = QGroupBox("Azotea (donde no hay planta encima)")
            f6 = QFormLayout(g6)
            self.o_azotea = QCheckBox("Pretil, albardilla y solado")
            self.o_azotea.setChecked(op["gen_azotea"])
            self.k_palto = spin(op["pretil_alto"], 0.0, 3.0, 2, 0.05)
            self.k_pesp = spin(op["pretil_esp"], 0.05, 1.0, 3, 0.01)
            f6.addRow(self.o_azotea)
            f6.addRow("Altura del pretil (m)", self.k_palto)
            f6.addRow("Espesor del pretil (m)", self.k_pesp)
            l3.addWidget(g6)
            g7 = QGroupBox("Rótulos")
            f7 = QFormLayout(g7)
            self.o_rot = QCheckBox("P1, P2… V1, V2… en el suelo (capa Rótulos)")
            self.o_rot.setChecked(op["gen_rotulos"])
            self.k_rot = spin(op["rotulo_alto"], 0.05, 2.0, 2, 0.05)
            f7.addRow(self.o_rot)
            f7.addRow("Altura del texto (m)", self.k_rot)
            l3.addWidget(g7)
            g8 = QGroupBox("Colores")
            f8 = QFormLayout(g8)
            self.colores = {}
            for k, txt in (("color_muro", "Paredes"), ("color_puerta", "Puertas"),
                           ("color_carpinteria", "Carpintería de ventanas"),
                           ("color_suelo", "Solería"), ("color_techo", "Falsos techos")):
                b = QPushButton()
                b.setMinimumWidth(110)
                b.clicked.connect(lambda *_, k=k: self.elegir_color(k))
                self.colores[k] = b
                self._pinta_color(k, op[k])
                f8.addRow(txt, b)
            l3.addWidget(g8)
            self.pestanas.addTab(pag3, "Acabados y azotea")

            # --- Pestaña de habitaciones: tipo de cada recinto → mobiliario
            pag4 = QWidget()
            l4 = QVBoxLayout(pag4)
            self.o_muebles = QCheckBox("Amueblar TODAS las habitaciones con muebles tipo (si no, solo las marcadas en «Muebles»)")
            self.o_muebles.setChecked(op["gen_muebles"])
            l4.addWidget(self.o_muebles)
            self.o_mdxf = QCheckBox("Si el DXF trae muebles (bloques o capa de mobiliario), usar esos en su habitación")
            self.o_mdxf.setChecked(op["muebles_dxf"])
            l4.addWidget(self.o_mdxf)
            self.o_rhab = QCheckBox("Número y superficie de cada habitación en el suelo (capa Rótulos)")
            self.o_rhab.setChecked(op["rotulos_hab"])
            l4.addWidget(self.o_rhab)
            self.thab = QTableWidget(0, len(RCOLS))
            self.thab.setHorizontalHeaderLabels(RCOLS)
            self.thab.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
            self.thab.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
            self.thab.verticalHeader().setVisible(False)
            l4.addWidget(self.thab, 1)
            fila_m = QHBoxLayout()
            b_todas = QPushButton("Amueblar todas")
            b_todas.setToolTip("Marca «Muebles» en todas las habitaciones (las que traen muebles en el DXF los conservan).")
            b_todas.clicked.connect(lambda: self._amueblar_todas(True))
            b_ninguna = QPushButton("Vaciar todas")
            b_ninguna.setToolTip("Quita los muebles tipo de todas las habitaciones; los del DXF se mantienen.")
            b_ninguna.clicked.connect(lambda: self._amueblar_todas(False))
            fila_m.addWidget(b_todas)
            fila_m.addWidget(b_ninguna)
            fila_m.addStretch(1)
            l4.addLayout(fila_m)
            nota4 = QLabel("Por defecto solo salen los muebles dibujados en el DXF. Marque «Muebles» en una habitación "
                           "para amueblarla según su tipo. «Automático» propone el tipo por superficie y forma.")
            nota4.setWordWrap(True)
            nota4.setEnabled(False)
            l4.addWidget(nota4)
            self.pestanas.addTab(pag4, "Habitaciones")
            self._hab = {}

            # --- Pestaña de escaleras: una por hueco de la capa de huecos de escalera
            pag5 = QWidget()
            l5 = QVBoxLayout(pag5)
            f5e = QFormLayout()
            self.o_esc = QCheckBox("Generar una escalera en cada hueco de escalera (capa Escaleras)")
            self.o_esc.setChecked(op["gen_escaleras"])
            f5e.addRow(self.o_esc)
            self.esc_tipo = QComboBox()
            for k, tt in TIPOS_ESCALERA:
                self.esc_tipo.addItem(tt, k)
            self.esc_tipo.setCurrentIndex(max(0, self.esc_tipo.findData(op["esc_tipo"])))
            f5e.addRow("Tipo por defecto", self.esc_tipo)
            self.esc_ancho = spin(op["esc_ancho"], 0.6, 3.0, 2, 0.05)
            f5e.addRow("Ancho de tramo por defecto (m)", self.esc_ancho)
            self.esc_losa = spin(op["esc_losa"], 0.05, 0.4, 2, 0.01)
            f5e.addRow("Espesor de la losa (m)", self.esc_losa)
            l5.addLayout(f5e)
            self.tesc = QTableWidget(0, len(ECOLS))
            self.tesc.setHorizontalHeaderLabels(ECOLS)
            self.tesc.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
            self.tesc.horizontalHeader().setSectionResizeMode(len(ECOLS) - 1, QHeaderView.Stretch)
            self.tesc.verticalHeader().setVisible(False)
            l5.addWidget(self.tesc, 1)
            nota5 = QLabel("Cada polilínea de la capa «A-HUECO ESCALERA» (o «A-STAIR-OPENING») perfora el suelo de su planta "
                           "y lleva una escalera desde el suelo de la planta de abajo. Peldaños 0 = automático "
                           f"(tabica de {TABICA_MAX * 100:.1f} cm como máximo). Arranque: por qué extremo del lado largo "
                           "empieza; giro: hacia qué lado vuelve (L, U, compensada, helicoidal).")
            nota5.setWordWrap(True)
            nota5.setEnabled(False)
            l5.addWidget(nota5)
            self.pestanas.addTab(pag5, "Escaleras")
            self._esc_ov = {}
            self._filas_e = []

            # --- Valores por defecto y huecos
            cajas = QHBoxLayout()
            g1 = QGroupBox("Valores por defecto de planta")
            f1 = QFormLayout(g1)
            self.d_libre = spin(op["altura_libre"])
            self.d_camara = spin(op["camara"])
            self.d_canto = spin(op["canto"])
            self.d_esp = spin(op["esp_falso_techo"], 0.0, 0.2, 3, 0.005)
            f1.addRow("Altura libre (m)", self.d_libre)
            f1.addRow("Cámara de falso techo (m)", self.d_camara)
            f1.addRow("Canto de forjado (m)", self.d_canto)
            f1.addRow("Espesor falso techo (m)", self.d_esp)
            ap = QPushButton("Aplicar a todas las plantas")
            ap.clicked.connect(self.aplicar_defecto)
            f1.addRow(ap)
            cajas.addWidget(g1)

            g2 = QGroupBox("Huecos (si el bloque no lleva atributos)")
            f2 = QFormLayout(g2)
            self.h_puerta = spin(op["dintel_puerta"])
            self.h_alf = spin(op["alfeizar"])
            self.h_vent = spin(op["dintel_ventana"])
            self.h_franja = spin(op["franja"], 0.05, 2.0, 2, 0.05)
            f2.addRow("Dintel de puertas (m)", self.h_puerta)
            f2.addRow("Alféizar de ventanas (m)", self.h_alf)
            f2.addRow("Dintel de ventanas (m)", self.h_vent)
            f2.addRow("Espesor máx. de muro bajo hueco (m)", self.h_franja)
            cajas.addWidget(g2)

            g3 = QGroupBox("Capas y elementos")
            f3 = QFormLayout(g3)
            self.c_cont = QLineEdit(op["capa_contorno"])
            self.c_rec = QLineEdit(op["capa_recintos"])
            self.o_forj = QCheckBox("Forjados")
            self.o_forj.setChecked(op["gen_forjado"])
            self.o_ft = QCheckBox("Falsos techos")
            self.o_ft.setChecked(op["gen_falso_techo"])
            self.o_suelo = QCheckBox("Suelos")
            self.o_suelo.setChecked(op["gen_suelos"])
            f3.addRow("Capa contorno", self.c_cont)
            f3.addRow("Capa recintos", self.c_rec)
            self.c_tab = QLineEdit(op["capa_tabiques"])
            self.c_mue = QLineEdit(op["capa_muebles"])
            f3.addRow("Capa tabiques", self.c_tab)
            f3.addRow("Capa mobiliario", self.c_mue)
            self.c_hf = QLineEdit(op["capa_huecos_forjado"])
            self.c_hf.setToolTip("Polilínea cerrada dentro del bloque de una planta: perfora el SUELO de esa "
                                 "planta (forjado de techo de la planta de abajo, su falso techo y la solería).")
            self.c_hm = QLineEdit(op["capa_huecos_muro"])
            self.c_hm.setToolTip("Polilínea cerrada sobre un muro: hueco sin carpintería (de puerta; "
                                 "se cambia a hueco de ventana en la pestaña «Puertas y ventanas»).")
            f3.addRow("Capa huecos de forjado", self.c_hf)
            f3.addRow("Capa huecos en muro", self.c_hm)
            self.c_he = QLineEdit(op["capa_huecos_escalera"])
            self.c_he.setToolTip("Polilínea cerrada en la planta cuyo suelo se perfora: hueco de forjado con escalera.")
            f3.addRow("Capa huecos de escalera", self.c_he)
            f3.addRow(self.o_forj)
            f3.addRow(self.o_ft)
            f3.addRow(self.o_suelo)
            self.o_solera = QCheckBox("Solera bajo la planta más baja")
            self.o_solera.setChecked(op["gen_solera"])
            self.d_solera = spin(op["esp_solera"], 0.0, 1.0, 3, 0.01)
            f3.addRow(self.o_solera)
            f3.addRow("Espesor de solera (m)", self.d_solera)
            cajas.addWidget(g3)

            g4 = QGroupBox("Carpinterías")
            f4 = QFormLayout(g4)
            self.o_carp = QCheckBox("Puertas y ventanas 3D")
            self.o_carp.setChecked(op["gen_carpinteria"])
            self.k_ancho = spin(op["marco_ancho"], 0.01, 0.3, 3, 0.005)
            self.k_fondo = spin(op["marco_fondo"], 0.01, 0.5, 3, 0.005)
            self.k_hoja = spin(op["hoja_esp"], 0.01, 0.2, 3, 0.005)
            f4.addRow(self.o_carp)
            f4.addRow("Ancho de marco (m)", self.k_ancho)
            f4.addRow("Fondo de marco (m)", self.k_fondo)
            f4.addRow("Grosor de hoja (m)", self.k_hoja)
            self.m_puerta = QComboBox()
            self.m_ventana = QComboBox()
            for cb, tipo, k in ((self.m_puerta, "Puerta", "modelo_puerta"),
                                (self.m_ventana, "Ventana", "modelo_ventana")):
                cb.addItem("Automático", "auto")
                for kk, tt in MODELOS[tipo]:
                    cb.addItem(tt, kk)
                cb.setCurrentIndex(max(0, cb.findData(op[k])))
                cb.currentIndexChanged.connect(self.llenar_huecos)
            f4.addRow("Puertas por defecto", self.m_puerta)
            f4.addRow("Ventanas por defecto", self.m_ventana)
            cajas.addWidget(g4)
            lay.addLayout(cajas)

            bot = QDialogButtonBox()
            self.o_vivo = QCheckBox("Cambios en tiempo real")
            self.o_vivo.setToolTip("Con el edificio ya generado, cada cambio se aplica al momento "
                                   "(todos juntos cuentan como un paso de deshacer).")
            self.o_vivo.setChecked(True)
            bot.addButton(self.o_vivo, QDialogButtonBox.ActionRole)
            self.b_sup = bot.addButton("Superficies…", QDialogButtonBox.ActionRole)
            self.b_sup.setEnabled(False)
            self.b_sup.clicked.connect(self.ver_superficies)
            self.b_med = bot.addButton("Mediciones…", QDialogButtonBox.ActionRole)
            self.b_med.setEnabled(False)
            self.b_med.clicked.connect(self.ver_mediciones)
            self._medicion = None
            self._sup = None
            self.b_gen = bot.addButton("Generar", QDialogButtonBox.AcceptRole)
            bot.addButton("Cerrar", QDialogButtonBox.RejectRole)
            self.b_gen.clicked.connect(self._ejecutar_seguro)
            bot.rejected.connect(self.reject)
            lay.addWidget(bot)
            self.QMessageBox, self.QFileDialog = QMessageBox, QFileDialog
            self.QTableWidgetItem, self.spin = QTableWidgetItem, spin
            self.Qt, self.QCheckBox, self.QWidget = Qt, QCheckBox, QWidget
            self.QHBoxLayout = QHBoxLayout
            self.QComboBox, self.QDoubleSpinBox = QComboBox, QDoubleSpinBox
            self.HC = HC
            # tiempo real: cualquier cambio regenera el edificio al momento
            from PySide6.QtCore import QTimer
            self._reloj = QTimer(self)
            self._reloj.setSingleShot(True)
            self._reloj.setInterval(600)
            self._reloj.timeout.connect(self._aplicar_vivo)
            self._ultimo_vivo = None
            for w in self.findChildren(QDoubleSpinBox):
                w.valueChanged.connect(self._cambio_vivo)
            for w in self.findChildren(QCheckBox):
                if w is not self.o_vivo:
                    w.toggled.connect(self._cambio_vivo)
            for w in self.findChildren(QComboBox):
                w.currentIndexChanged.connect(self._cambio_vivo)
            for w in self.findChildren(QLineEdit):
                if w is not self.ruta:
                    w.editingFinished.connect(self._cambio_vivo)
            self.esc_tipo.currentIndexChanged.connect(self.llenar_escaleras)
            self.esc_ancho.valueChanged.connect(self.llenar_escaleras)
            traducir_arbol(self)
            self._cargando = False
            if self.ruta.text() and os.path.isfile(self.ruta.text()):
                self.leer()

        # ---- opciones
        def opciones(self):
            return {
                "capa_contorno": self.c_cont.text().strip() or DEFAULTS["capa_contorno"],
                "capa_recintos": self.c_rec.text().strip() or DEFAULTS["capa_recintos"],
                "altura_libre": self.d_libre.value(), "camara": self.d_camara.value(),
                "canto": self.d_canto.value(), "esp_falso_techo": self.d_esp.value(),
                "dintel_puerta": self.h_puerta.value(), "alfeizar": self.h_alf.value(),
                "dintel_ventana": self.h_vent.value(), "franja": self.h_franja.value(),
                "gen_forjado": self.o_forj.isChecked(), "gen_falso_techo": self.o_ft.isChecked(),
                "gen_suelos": self.o_suelo.isChecked(),
                "gen_carpinteria": self.o_carp.isChecked(),
                "marco_ancho": self.k_ancho.value(), "marco_fondo": self.k_fondo.value(),
                "hoja_esp": self.k_hoja.value(),
                "modelo_puerta": self.m_puerta.currentData() or "auto",
                "modelo_ventana": self.m_ventana.currentData() or "auto",
                "ocultar_frente": self.o_frente.isChecked(), "frente_esp": self.k_frente.value(),
                "alfeizar_ext": self.o_vierte.isChecked(), "vierte_alto": self.k_valto.value(),
                "vierte_vuelo": self.k_vvuelo.value(),
                "gen_azotea": self.o_azotea.isChecked(), "pretil_alto": self.k_palto.value(),
                "pretil_esp": self.k_pesp.value(),
                "gen_rotulos": self.o_rot.isChecked(), "rotulo_alto": self.k_rot.value(),
                "gen_muebles": self.o_muebles.isChecked(),
                "muebles_dxf": self.o_mdxf.isChecked(), "rotulos_hab": self.o_rhab.isChecked(),
                "capa_tabiques": self.c_tab.text().strip() or DEFAULTS["capa_tabiques"],
                "capa_muebles": self.c_mue.text().strip() or DEFAULTS["capa_muebles"],
                "capa_huecos_forjado": self.c_hf.text().strip() or DEFAULTS["capa_huecos_forjado"],
                "capa_huecos_muro": self.c_hm.text().strip() or DEFAULTS["capa_huecos_muro"],
                "gen_solera": self.o_solera.isChecked(), "esp_solera": self.d_solera.value(),
                "capa_huecos_escalera": self.c_he.text().strip() or DEFAULTS["capa_huecos_escalera"],
                "gen_escaleras": self.o_esc.isChecked(), "esc_tipo": self.esc_tipo.currentData() or "auto",
                "esc_ancho": self.esc_ancho.value(), "esc_losa": self.esc_losa.value(),
                "escaleras_ov": json.loads(json.dumps(self._esc_ov)),
                **{k: str(b.property("color") or DEFAULTS[k]) for k, b in self.colores.items()},
            }

        # ---- pestaña de puertas y ventanas
        def llenar_huecos(self, *_):
            if not self.datos:
                return
            op = self.opciones()
            Qt, t = self.Qt, self.thuecos
            self._llenando = True
            t.setRowCount(0)
            self._filas_h = []
            cuenta = {t: 0 for t, _ in ELEMENTOS}         # numeración seguida en el edificio
            for pl in self.datos["plantas"]:
                ovp = self._ov.get(pl["nombre"], {})
                lh = lista_huecos(pl, op, ovp, inicio=dict(cuenta))
                for e in lh:
                    cuenta[e["tipo"]] += 1
                for e in lh:
                    ov = ovp.get(e["clave"]) or {}
                    p = resolver(e, ov, op)
                    r = t.rowCount()
                    t.insertRow(r)
                    self._filas_h.append((pl["nombre"], e))
                    C = self.HC
                    for c, txt in ((C["planta"], pl["nombre"]), (C["ref"], e["ref"]), (C["bloque"], e["bloque"])):
                        it = self.QTableWidgetItem(txt)
                        it.setFlags(it.flags() & ~Qt.ItemIsEditable)
                        t.setItem(r, c, it)
                    el = self.QComboBox()
                    for k_el, t_el in ELEMENTOS:
                        el.addItem(t_el, k_el)
                    el.setCurrentIndex(el.findData(e["tipo"]))
                    t.setCellWidget(r, C["elemento"], el)
                    cb = self.QComboBox()
                    cb.addItem("Automático (" + etiqueta_modelo(e["tipo"], p["modelo"]) + ")"
                               if not ov.get("modelo") else "Automático", "auto")
                    for k, tt in MODELOS[e["tipo"]]:
                        cb.addItem(tt, k)
                    cb.setCurrentIndex(max(0, cb.findData(ov.get("modelo") or "auto")))
                    t.setCellWidget(r, C["tipo"], cb)
                    sp = []
                    for k, v, lo, hi, dec, paso in (("ancho", p["ancho"], 0.0, 10.0, 3, 0.01),
                                                    ("dintel", p["dintel"], 0.0, 10.0, 3, 0.01),
                                                    ("alfeizar", p["alfeizar"], 0.0, 5.0, 3, 0.01),
                                                    ("apertura", p["apertura"], 0.0, 180.0, 0, 5.0),
                                                    ("desplaza", p["desplaza"], -20.0, 20.0, 3, 0.05),
                                                    ("balcon", p["balcon"], 0.0, 3.0, 2, 0.05)):
                        s = self.spin(v, lo, hi, dec, paso)
                        t.setCellWidget(r, C[k], s)
                        sp.append(s)
                    sp[2].setEnabled(e["tipo"] == "Ventana" or p["modelo"] == "hueco_ventana")
                    if e["tipo"] == "Hueco":            # sin carpintería: ni apertura ni balcón
                        for s in (sp[3], sp[5]):
                            s.setEnabled(False)
                    mano = self.QComboBox()
                    mano.addItem("Izquierda", "izq")
                    mano.addItem("Derecha", "der")
                    mano.setCurrentIndex(max(0, mano.findData(p["mano"])))
                    abre = self.QComboBox()
                    abre.addItem("Interior", "interior")
                    abre.addItem("Exterior", "exterior")
                    abre.setCurrentIndex(max(0, abre.findData(p["abre"])))
                    bar = self.QComboBox()
                    bar.addItem("—", "ninguna")
                    bar.addItem("Vidrio", "cristal")
                    bar.setCurrentIndex(max(0, bar.findData(p["baranda"])))
                    t.setCellWidget(r, C["mano"], mano)
                    t.setCellWidget(r, C["abre"], abre)
                    t.setCellWidget(r, C["baranda"], bar)
                    el.currentIndexChanged.connect(lambda *_, r=r: self._hueco_cambiado(r, elemento=True))
                    for w in (cb, mano, abre, bar):
                        w.currentIndexChanged.connect(lambda *_, r=r: self._hueco_cambiado(r))
                    for s in sp:
                        s.valueChanged.connect(lambda *_, r=r: self._hueco_cambiado(r))
            self._llenando = False
            traducir_arbol(t)

        def _hueco_cambiado(self, r, elemento=False):
            if self._llenando:
                return
            nombre, e = self._filas_h[r]
            w = self.thuecos.cellWidget
            C = self.HC
            ovp = self._ov.setdefault(nombre, {})
            nuevo_tipo = w(r, C["elemento"]).currentData()
            if elemento:
                # puerta ↔ ventana: tipo y medidas de partida del elemento nuevo
                v = {}
                if nuevo_tipo != e["tipo_dxf"]:
                    v["elemento"] = nuevo_tipo
                if abs(w(r, C["desplaza"]).value()) > 5e-4:
                    v["desplaza"] = w(r, C["desplaza"]).value()
                if v:
                    ovp[e["clave"]] = v
                else:
                    ovp.pop(e["clave"], None)
                self.llenar_huecos()               # cambia la numeración y los tipos posibles
                self._cambio_vivo()
                return
            v = {}
            if e["tipo"] != e["tipo_dxf"]:
                v["elemento"] = e["tipo"]
            if w(r, C["tipo"]).currentData() != "auto":
                v["modelo"] = w(r, C["tipo"]).currentData()
            if e["tipo"] == "Hueco":
                antes = (ovp.get(e["clave"]) or {}).get("modelo") or "hueco_puerta"
                ahora = v.get("modelo") or "hueco_puerta"
                if antes != ahora:
                    # hueco de puerta ↔ de ventana: alturas de partida del tipo nuevo
                    for k in ("ancho", "desplaza"):
                        if abs(w(r, C[k]).value() - (e[k] if k == "ancho" else 0.0)) > 5e-4:
                            v[k] = w(r, C[k]).value()
                    ovp[e["clave"]] = v
                    self.llenar_huecos()
                    self._cambio_vivo()
                    return
            if abs(w(r, C["ancho"]).value() - e["ancho"]) > 5e-4:
                v["ancho"] = w(r, C["ancho"]).value()
            if abs(w(r, C["dintel"]).value() - e["dintel"]) > 5e-4:
                v["dintel"] = w(r, C["dintel"]).value()
            con_alf = e["tipo"] == "Ventana" or (e["tipo"] == "Hueco" and v.get("modelo") == "hueco_ventana")
            if con_alf and abs(w(r, C["alfeizar"]).value() - e["alfeizar"]) > 5e-4:
                v["alfeizar"] = w(r, C["alfeizar"]).value()
            if w(r, C["mano"]).currentData() != "izq":
                v["mano"] = w(r, C["mano"]).currentData()
            if w(r, C["abre"]).currentData() != "interior":
                v["abre"] = w(r, C["abre"]).currentData()
            if w(r, C["apertura"]).value() > 0:
                v["apertura"] = w(r, C["apertura"]).value()
            if abs(w(r, C["desplaza"]).value()) > 5e-4:
                v["desplaza"] = w(r, C["desplaza"]).value()
            es_balconera = v.get("modelo") == "balconera" or (
                "modelo" not in v and resolver(e, {}, self.opciones())["modelo"] == "balconera")
            if w(r, C["balcon"]).value() > 0.005 or es_balconera:
                v["balcon"] = w(r, C["balcon"]).value()
            if w(r, C["baranda"]).currentData() != "ninguna" or es_balconera:
                v["baranda"] = w(r, C["baranda"]).currentData()
            if v:
                ovp[e["clave"]] = v
            else:
                ovp.pop(e["clave"], None)
            self._cambio_vivo()

        # ---- colores
        def _pinta_color(self, k, valor):
            b = self.colores[k]
            b.setProperty("color", valor)
            b.setText(valor.upper())
            c = _hex(valor) or (1, 1, 1)
            tinta = "#000000" if sum(c) > 1.5 else "#FFFFFF"
            b.setStyleSheet(f"background-color: {valor}; color: {tinta};")

        def elegir_color(self, k):
            from PySide6.QtGui import QColor
            from PySide6.QtWidgets import QColorDialog
            c = QColorDialog.getColor(QColor(self.colores[k].property("color")), self, "Color")
            if c.isValid():
                self._pinta_color(k, c.name().upper())
                self._cambio_vivo()

        # ---- tiempo real
        def _edificio_en_escena(self):
            try:
                origen = os.path.normcase(os.path.abspath(self.ruta.text().strip()))
                return any(((getattr(g, "ext", None) or {}).get(KEY) or {}).get("origen") == origen
                           for g in self.app.viewport.scene.groups)
            except Exception:  # noqa: BLE001
                return False

        def _cambio_vivo(self, *_):
            if (getattr(self, "_cargando", True) or self._llenando or not hasattr(self, "_reloj")
                    or not self.o_vivo.isChecked() or not self.datos):
                return
            if self._edificio_en_escena():
                self._reloj.start()

        def _aplicar_vivo(self):
            try:
                self.ejecutar(silencioso=True)
            except Exception as ex:  # noqa: BLE001
                log.exception("tiempo real")
                try:
                    self.app.viewport.flash_status(tr(f"Edificio: {ex}"), 5000)
                except Exception:  # noqa: BLE001
                    pass

        # ---- habitaciones
        def llenar_habitaciones(self):
            if not self.datos:
                return
            Qt, t = self.Qt, self.thab
            t.setRowCount(0)
            for pl in self.datos["plantas"]:
                elegidos = self._hab.get(pl["nombre"], {})
                for rc in lista_recintos(pl):
                    r = t.rowCount()
                    t.insertRow(r)
                    for c, txt in ((0, pl["nombre"]), (1, rc["num"]), (2, f"{rc['area']:.2f}")):
                        it = self.QTableWidgetItem(txt)
                        it.setFlags(it.flags() & ~Qt.ItemIsEditable)
                        t.setItem(r, c, it)
                    cb = self.QComboBox()
                    cb.addItem(f"Automático ({etiqueta_hab(rc['sugerido'])})", "auto")
                    for k, tt in TIPOS_HAB:
                        cb.addItem(tt, k)
                    cb.setCurrentIndex(max(0, cb.findData(elegidos.get(rc["clave"], "auto"))))
                    cb.currentIndexChanged.connect(
                        lambda *_, cb=cb, n=pl["nombre"], k=rc["clave"]: self._hab_cambiada(n, k, cb))
                    t.setCellWidget(r, 3, cb)
                    ch = self.QCheckBox()
                    ch.setChecked(rc["clave"] in (elegidos.get("_amueblar") or []))
                    ch.setToolTip("Amueblar esta habitación según su tipo")
                    ch.toggled.connect(lambda on, n=pl["nombre"], k=rc["clave"]: self._amueblar(n, k, on))
                    t.setCellWidget(r, 4, ch)
            traducir_arbol(t)

        def _hab_cambiada(self, planta, clave, cb):
            d = self._hab.setdefault(planta, {})
            if cb.currentData() == "auto":
                d.pop(clave, None)
            else:
                d[clave] = cb.currentData()
            self._cambio_vivo()

        def _amueblar(self, planta, clave, on, vivo=True):
            d = self._hab.setdefault(planta, {})
            lista = [k for k in (d.get("_amueblar") or []) if k != clave]
            if on:
                lista.append(clave)
            if lista:
                d["_amueblar"] = lista
            else:
                d.pop("_amueblar", None)
            if vivo:
                self._cambio_vivo()

        # ---- escaleras
        def llenar_escaleras(self, *_):
            if not self.datos:
                return
            t = self.tesc
            self._llenando_e = True
            t.setRowCount(0)
            self._filas_e = []
            op = self.opciones()
            filas = [self._valores(r) for r in range(self.tabla.rowCount())]
            orden = sorted((f for f in filas if f["activa"]), key=lambda f: f["cota"])
            cotas = [f["cota"] for f in orden]
            nombres = [f["nombre"] for f in orden]
            for pl in self.datos["plantas"]:
                for k, p in enumerate(pl.get("huecos_escalera") or [], 1):
                    clave = clave_escalera(p)
                    _o, _u, _n, L, W = _rect_orientado(p)
                    ov = (self._esc_ov.get(pl["nombre"]) or {}).get(clave) or {}
                    if pl["nombre"] in nombres and nombres.index(pl["nombre"]) > 0:
                        i = nombres.index(pl["nombre"])
                        H = cotas[i] - cotas[i - 1]
                    else:
                        H = None
                    r = t.rowCount()
                    t.insertRow(r)
                    self._filas_e.append((pl["nombre"], clave))
                    for c, txt in ((0, pl["nombre"]), (1, f"E{k}"), (2, f"{L:.2f} × {W:.2f}")):
                        it = self.QTableWidgetItem(txt)
                        it.setFlags(it.flags() & ~self.Qt.ItemIsEditable)
                        t.setItem(r, c, it)
                    tipo = self.QComboBox()
                    tipo.addItem("Por defecto", "")
                    for kk, tt in TIPOS_ESCALERA:
                        tipo.addItem(tt, kk)
                    tipo.setCurrentIndex(max(0, tipo.findData(ov.get("tipo", ""))))
                    ancho = self.spin(float(ov.get("ancho") or op["esc_ancho"]), 0.6, 3.0, 2, 0.05)
                    arr = self.QComboBox()
                    arr.addItem("Inicio", "inicio")
                    arr.addItem("Fin", "fin")
                    arr.setCurrentIndex(max(0, arr.findData(ov.get("arranque", "inicio"))))
                    giro = self.QComboBox()
                    giro.addItem("Izquierda", "izq")
                    giro.addItem("Derecha", "der")
                    giro.setCurrentIndex(max(0, giro.findData(ov.get("giro", "izq"))))
                    pel = self.spin(float(ov.get("peldanos") or 0), 0, 60, 0, 1)
                    for c, w in ((3, tipo), (4, ancho), (5, arr), (6, giro), (7, pel)):
                        t.setCellWidget(r, c, w)
                    if H is None:
                        txt = "Sin planta debajo: no se genera"
                    else:
                        prm = parametros_escalera(ov, op, L, W, H)
                        try:
                            _pz, inf, av = escalera(p, 0.0, H, prm)
                            txt = (f"{dict(TIPOS_ESCALERA).get(inf['tipo'], inf['tipo'])}: {inf['peldanos']} peldaños, "
                                   f"huella {inf['huella'] * 100:.0f} cm, tabica {inf['tabica'] * 100:.1f} cm"
                                   + "".join(f"  ⚠ {a.split(': ', 1)[-1]}" for a in av))
                        except Exception as ex:  # noqa: BLE001
                            txt = f"No se pudo calcular: {ex}"
                    it = self.QTableWidgetItem(tr(txt))
                    it.setFlags(it.flags() & ~self.Qt.ItemIsEditable)
                    t.setItem(r, 8, it)
                    for w in (tipo, arr, giro):
                        w.currentIndexChanged.connect(lambda *_, r=r: self._esc_cambiada(r))
                    for w in (ancho, pel):
                        w.valueChanged.connect(lambda *_, r=r: self._esc_cambiada(r))
            self._llenando_e = False
            traducir_arbol(t)

        def _esc_cambiada(self, r):
            if getattr(self, "_llenando_e", False):
                return
            nombre, clave = self._filas_e[r]
            w = self.tesc.cellWidget
            op = self.opciones()
            v = {}
            if w(r, 3).currentData():
                v["tipo"] = w(r, 3).currentData()
            if abs(w(r, 4).value() - op["esc_ancho"]) > 5e-4:
                v["ancho"] = w(r, 4).value()
            if w(r, 5).currentData() != "inicio":
                v["arranque"] = w(r, 5).currentData()
            if w(r, 6).currentData() != "izq":
                v["giro"] = w(r, 6).currentData()
            if int(w(r, 7).value()) > 0:
                v["peldanos"] = int(w(r, 7).value())
            d = self._esc_ov.setdefault(nombre, {})
            if v:
                d[clave] = v
            else:
                d.pop(clave, None)
            self.llenar_escaleras()
            self._cambio_vivo()

        def _amueblar_todas(self, on):
            if not self.datos:
                return
            for pl in self.datos["plantas"]:
                for rc in lista_recintos(pl):
                    self._amueblar(pl["nombre"], rc["clave"], on, vivo=False)
            self.llenar_habitaciones()
            self._cambio_vivo()

        def restablecer_huecos(self):
            for planta in self._ov.values():
                planta.clear()
            self.llenar_huecos()

        def _cfg_de_escena(self, ruta):
            """Configuración ya guardada en un edificio de este DXF."""
            try:
                origen = os.path.normcase(os.path.abspath(ruta))
                for g in self.app.viewport.scene.groups:
                    d = (getattr(g, "ext", None) or {}).get(KEY) or {}
                    if d.get("origen") == origen and d.get("config"):
                        return json.loads(json.dumps(d["config"]))
            except Exception:  # noqa: BLE001
                pass
            return {}

        def config(self):
            """Todo lo necesario para volver a abrir y editar el edificio."""
            return {"ruta": self.ruta.text().strip(),
                    "encadenar": self.encadenar.isChecked(),
                    "opciones": self.opciones(),
                    "filas": [self._valores(r) for r in range(self.tabla.rowCount())],
                    "huecos": json.loads(json.dumps(self._ov)),
                    "habitaciones": json.loads(json.dumps(self._hab))}

        def cargar_config(self, cfg, titulo=None):
            """Rellena el cuadro con la configuración guardada en el edificio."""
            previo = self._cargando
            self._cargando = True
            self._ultimo_vivo = None
            try:
                self._cargar_config(cfg, titulo)
            finally:
                self._cargando = previo

        def _cargar_config(self, cfg, titulo=None):
            op = dict(DEFAULTS)
            op.update(cfg.get("opciones") or {})
            self.c_cont.setText(op["capa_contorno"])
            self.c_rec.setText(op["capa_recintos"])
            self.c_tab.setText(op["capa_tabiques"])
            self.c_mue.setText(op["capa_muebles"])
            self.c_hf.setText(op["capa_huecos_forjado"])
            self.c_hm.setText(op["capa_huecos_muro"])
            self.c_he.setText(op["capa_huecos_escalera"])
            self.o_esc.setChecked(bool(op["gen_escaleras"]))
            self.esc_tipo.blockSignals(True)
            self.esc_tipo.setCurrentIndex(max(0, self.esc_tipo.findData(op.get("esc_tipo", "auto"))))
            self.esc_tipo.blockSignals(False)
            self.esc_ancho.setValue(float(op["esc_ancho"]))
            self.esc_losa.setValue(float(op["esc_losa"]))
            self._esc_ov = json.loads(json.dumps(op.get("escaleras_ov") or {}))
            self.d_solera.setValue(float(op["esp_solera"]))
            self.o_solera.setChecked(bool(op["gen_solera"]))
            for w, k in ((self.d_libre, "altura_libre"), (self.d_camara, "camara"),
                         (self.d_canto, "canto"), (self.d_esp, "esp_falso_techo"),
                         (self.h_puerta, "dintel_puerta"), (self.h_alf, "alfeizar"),
                         (self.h_vent, "dintel_ventana"), (self.h_franja, "franja"),
                         (self.k_ancho, "marco_ancho"), (self.k_fondo, "marco_fondo"),
                         (self.k_hoja, "hoja_esp"), (self.k_frente, "frente_esp"),
                         (self.k_valto, "vierte_alto"), (self.k_vvuelo, "vierte_vuelo"),
                         (self.k_palto, "pretil_alto"), (self.k_pesp, "pretil_esp"),
                         (self.k_rot, "rotulo_alto")):
                w.setValue(float(op[k]))
            for w, k in ((self.o_forj, "gen_forjado"), (self.o_ft, "gen_falso_techo"),
                         (self.o_suelo, "gen_suelos"), (self.o_carp, "gen_carpinteria"),
                         (self.o_frente, "ocultar_frente"), (self.o_vierte, "alfeizar_ext"),
                         (self.o_azotea, "gen_azotea"), (self.o_rot, "gen_rotulos"),
                         (self.o_muebles, "gen_muebles"), (self.o_mdxf, "muebles_dxf"),
                         (self.o_rhab, "rotulos_hab")):
                w.setChecked(bool(op[k]))
            for cb, k in ((self.m_puerta, "modelo_puerta"), (self.m_ventana, "modelo_ventana")):
                cb.blockSignals(True)
                cb.setCurrentIndex(max(0, cb.findData(op.get(k, "auto"))))
                cb.blockSignals(False)
            self._ov = json.loads(json.dumps(cfg.get("huecos") or {}))
            self._hab = json.loads(json.dumps(cfg.get("habitaciones") or {}))
            for k in self.colores:
                self._pinta_color(k, str(op.get(k) or DEFAULTS[k]))
            self.encadenar.blockSignals(True)
            self.encadenar.setChecked(bool(cfg.get("encadenar", True)))
            self.encadenar.blockSignals(False)
            self.ruta.setText(cfg.get("ruta", ""))
            self.setWindowTitle(tr(titulo) if titulo else NOMBRE)
            self.b_gen.setText(tr("Actualizar" if titulo else "Generar"))
            self.leer(filas=cfg.get("filas"))

        def guardar_cfg(self):
            for k, v in self.opciones().items():
                self.cfg.setValue(k, v)
            self.cfg.setValue("ruta", self.ruta.text())

        # ---- archivo
        def examinar(self):
            ruta, _ = self.QFileDialog.getOpenFileName(
                self, "Plantas DXF", os.path.dirname(self.ruta.text()) or "", "DXF (*.dxf)")
            if ruta:
                self.ruta.setText(ruta)
                self._ov = {}
                self._hab = {}
                self.leer()

        def leer(self, *_, filas=None):
            previo = self._cargando
            self._cargando = True
            try:
                self._leer(filas)
            finally:
                self._cargando = previo

        def _leer(self, filas=None):
            ruta = self.ruta.text().strip()
            if not os.path.isfile(ruta):
                _msg(self.QMessageBox.warning, self, NOMBRE,
                                         f"No se encuentra el archivo DXF:\n{ruta}" if ruta
                                         else "Seleccione un archivo DXF.")
                return
            try:
                self.datos = leer_plantas_cache(ruta, self.opciones())
            except Exception as ex:  # noqa: BLE001
                log.exception("lectura DXF")
                _msg(self.QMessageBox.critical, self, NOMBRE, f"No se pudo leer el DXF:\n{ex}")
                return
            self.tabla.setRowCount(0)
            por_nombre = {p["nombre"]: p for p in self.datos["plantas"]}
            hechas = set()
            for f in filas or []:          # valores guardados, en su orden
                pl = por_nombre.get(f.get("nombre"))
                if pl is None or pl["nombre"] in hechas:
                    continue
                self._fila(pl, f)
                self.tabla.cellWidget(self.tabla.rowCount() - 1, 0).findChild(
                    self.QCheckBox).setChecked(bool(f.get("activa", True)))
                hechas.add(pl["nombre"])
            for pl in self.datos["plantas"]:   # PB primero (ya vienen ordenadas)
                if pl["nombre"] not in hechas:
                    self._fila(pl)
            self.recalcular()
            if not self._ov and not self._hab:
                previo = self._cfg_de_escena(ruta)
                self._ov = previo.get("huecos") or {}
                self._hab = previo.get("habitaciones") or {}
            self.llenar_huecos()
            self.llenar_habitaciones()
            self.llenar_escaleras()
            if self.datos["avisos"]:
                _msg(self.QMessageBox.information, self, NOMBRE, "\n".join(self.datos["avisos"]))

        def _fila(self, pl, valores=None):
            r = self.tabla.rowCount()
            self.tabla.insertRow(r)
            chk = self.QCheckBox()
            chk.setChecked(True)
            chk.toggled.connect(self._cambio_vivo)
            w = self.QWidget()
            hl = self.QHBoxLayout(w)
            hl.setContentsMargins(6, 0, 0, 0)
            hl.addWidget(chk)
            self.tabla.setCellWidget(r, 0, w)
            it = self.QTableWidgetItem(pl["nombre"])
            it.setFlags(it.flags() & ~self.Qt.ItemIsEditable)
            it.setToolTip(f"{len(pl['recintos'])} recintos, {len(pl['huecos'])} huecos")
            self.tabla.setItem(r, 1, it)
            v = valores or {"cota": 0.0, "altura_libre": self.d_libre.value(),
                            "camara": self.d_camara.value(), "canto": self.d_canto.value()}
            for c, k in ((2, "cota"), (3, "altura_libre"), (4, "camara"), (5, "canto")):
                s = self.spin(v[k], -50.0 if c == 2 else 0.0, 200.0)
                s.valueChanged.connect(self.recalcular)
                self.tabla.setCellWidget(r, c, s)
            hm = self.QTableWidgetItem("")
            hm.setFlags(hm.flags() & ~self.Qt.ItemIsEditable)
            self.tabla.setItem(r, 6, hm)

        def _valores(self, r):
            g = lambda c: self.tabla.cellWidget(r, c).value()  # noqa: E731
            return {"nombre": self.tabla.item(r, 1).text(), "cota": g(2),
                    "altura_libre": g(3), "camara": g(4), "canto": g(5),
                    "activa": self.tabla.cellWidget(r, 0).findChild(self.QCheckBox).isChecked()}

        def recalcular(self, *_):
            cota = None
            for r in range(self.tabla.rowCount()):
                v = self._valores(r)
                s = self.tabla.cellWidget(r, 2)
                if self.encadenar.isChecked() and cota is not None:
                    s.blockSignals(True)
                    s.setValue(cota)
                    s.blockSignals(False)
                    v["cota"] = cota
                s.setEnabled(not self.encadenar.isChecked() or r == 0)
                hm = v["altura_libre"] + v["camara"]
                self.tabla.item(r, 6).setText(f"{hm:.3f}")
                cota = v["cota"] + hm + v["canto"]
            self._cambio_vivo()

        def mover(self, d):
            r = self.tabla.currentRow()
            if r < 0 or not (0 <= r + d < self.tabla.rowCount()):
                return
            filas = [self._valores(i) for i in range(self.tabla.rowCount())]
            filas[r], filas[r + d] = filas[r + d], filas[r]
            por_nombre = {p["nombre"]: p for p in self.datos["plantas"]}
            self.tabla.setRowCount(0)
            for f in filas:
                self._fila(por_nombre[f["nombre"]], f)
                self.tabla.cellWidget(self.tabla.rowCount() - 1, 0).findChild(self.QCheckBox).setChecked(f["activa"])
            self.tabla.setCurrentCell(r + d, 1)
            self.recalcular()

        def aplicar_defecto(self):
            for r in range(self.tabla.rowCount()):
                for c, s in ((3, self.d_libre), (4, self.d_camara), (5, self.d_canto)):
                    self.tabla.cellWidget(r, c).setValue(s.value())
            self.recalcular()

        def ver_mediciones(self, *_):
            if self._medicion:
                mostrar_mediciones(self, self._medicion,
                                   os.path.splitext(os.path.basename(self.ruta.text().strip()))[0],
                                   sup=self._sup)

        def ver_superficies(self, *_):
            if self._sup:
                mostrar_superficies(self, self._sup,
                                    os.path.splitext(os.path.basename(self.ruta.text().strip()))[0],
                                    self._medicion)

        # ---- generar
        def _ejecutar_seguro(self, *_):
            """Ningún fallo del botón queda en silencio."""
            try:
                self.ejecutar()
            except Exception as ex:  # noqa: BLE001
                log.exception("Generar")
                import traceback
                _msg(self.QMessageBox.critical, self, NOMBRE,
                                          f"Error inesperado:\n{ex}\n\n{traceback.format_exc()[-1500:]}")

        def ejecutar(self, silencioso=False):
            """Genera el edificio. En tiempo real (silencioso) no muestra mensajes
            y los pasos seguidos se funden en uno de deshacer."""
            self._reloj.stop()
            if not self.datos:
                self.leer()
                if not self.datos:
                    return
            filas = [self._valores(r) for r in range(self.tabla.rowCount())]
            filas = [f for f in filas if f["activa"]]
            if not filas:
                if not silencioso:
                    _msg(self.QMessageBox.warning, self, NOMBRE, "No hay plantas marcadas.")
                return
            self.guardar_cfg()
            op = self.opciones()
            # relectura con las capas actuales (solo si cambian el archivo o las capas)
            try:
                self.datos = leer_plantas_cache(self.ruta.text().strip(), op)
            except Exception as ex:  # noqa: BLE001
                if silencioso:
                    raise
                _msg(self.QMessageBox.critical, self, NOMBRE, f"No se pudo leer el DXF:\n{ex}")
                return
            vp = self.app.viewport
            if silencioso and self._ultimo_vivo is not None and self._ultimo_vivo is _ULTIMO["cmd"]:
                deshacer_si_es_nuestro(vp, self._ultimo_vivo)
            try:
                hechos, avisos = generar(vp, self.ruta.text().strip(), filas, op, self.datos, self.config())
            except Exception as ex:  # noqa: BLE001
                log.exception("generación")
                if silencioso:
                    raise
                _msg(self.QMessageBox.critical, self, NOMBRE, f"Error al generar:\n{ex}")
                return
            self._ultimo_vivo = _ULTIMO["cmd"] if silencioso else None
            self._medicion = {f["nombre"]: i.get("medicion", []) for f, i in hechos}
            self._sup = sup_de_hechos(hechos)
            self.b_med.setEnabled(bool(self._medicion))
            self.b_sup.setEnabled(bool(self._sup))
            if silencioso:
                try:
                    vp.flash_status(tr("Edificio actualizado" + (f" · {len(avisos)} aviso(s)" if avisos else "")
                                    + "."), 2500)
                except Exception:  # noqa: BLE001
                    pass
                return
            lineas = []
            for f, i in hechos:
                lineas.append(
                    f"{f['nombre']}: cota {i['cota']:.2f} m · muros {i['altura_muros']:.2f} m · "
                    f"sup. construida {i['sup_contorno']:.2f} m² · útil {i['sup_util']:.2f} m² · "
                    f"{i['puertas']} puertas, {i['ventanas']} ventanas · vol. muros {i['vol_muros']:.2f} m³")
            if hechos:
                lineas += ["", "Todo el edificio es un bloque: se mueve, gira y escala de una vez.",
                           "Para cambiarlo: selecciónelo ▸ clic derecho ▸ "
                           f"{NOMBRE} ▸ Editar edificio…"]
            if avisos:
                lineas += ["", "Avisos:"] + [f"· {a}" for a in avisos]
            _msg(self.QMessageBox.information, self, NOMBRE,
                                         "\n".join(lineas) or "No se generó nada.")
            try:
                self.app.viewport.flash_status(tr(f"Edificio: {len(hechos)} planta(s) generada(s)."), 4000)
            except Exception:  # noqa: BLE001
                pass

    return Dialogo


_dialogo = None


def _plantas_generadas(scene):
    return [g for g in scene.groups if getattr(g, "ext", None) and KEY in g.ext]


def _contiene(g, objetivo):
    if g is objetivo:
        return True
    return any(_contiene(c, objetivo) for c in (getattr(g, "children", None) or ()))


def planta_seleccionada(scene):
    """La planta generada que está seleccionada (o la que contiene lo
    seleccionado, o la que se está editando por dentro)."""
    plantas = _plantas_generadas(scene)
    candidatos = [getattr(e, "owner", None) or e for e in (scene.selection or ())]
    eg = getattr(scene, "edit_group", None)
    if eg is not None:
        candidatos.append(eg)
    for obj in candidatos:
        for p in plantas:
            if _contiene(p, obj):
                return p
    return None


# ---------------------------------------------------------------- capas y plantas
# Panel como la barra de la vista de la página web: una casilla por capa y
# «Plantas visibles» (Todas / Hasta PB / Hasta P1…). «Hasta» pone un plano de
# corte horizontal justo encima de los muros de esa planta (sin su forjado),
# porque los muros de todo el edificio son un único sólido.
NOMBRE_CORTE = "Edificio · hasta planta"


def edificios_en(scene):
    return [g for g in getattr(scene, "groups", []) or []
            if ((getattr(g, "ext", None) or {}).get(KEY) or {}).get("edificio")]


def _z_min_falso_techo(edif, planta):
    """z más baja (coordenadas del edificio) de los falsos techos de una planta,
    p. ej. el techo bajado de un baño; None si no hay."""
    zmin = None
    for g in getattr(edif, "children", None) or []:
        for h in getattr(g, "children", None) or []:
            if getattr(h, "layer", None) != "Falsos techos" or not str(getattr(h, "name", "")).startswith(f"{planta} · "):
                continue
            m = getattr(h, "mesh", None)
            if m is None:
                continue
            xf = [x for x in (getattr(g, "xform", None), getattr(h, "xform", None)) if x is not None]
            for v in m.vertices:
                p = v.position
                for x in reversed(xf):
                    p = x.map(p)
                if zmin is None or p.z() < zmin:
                    zmin = p.z()
    return zmin


def niveles_de(edif):
    """[(planta, z local del corte)] de abajo arriba: justo por debajo del falso
    techo más bajo de la planta (por encima, el forjado y su relleno de corte, o
    el techo bajado de un baño, taparían la planta)."""
    out = []
    for n, d in ((edif.ext[KEY].get("plantas") or {}).items()):
        p = d.get("parametros") or {}
        try:
            z = float(p["cota"]) + float(p["altura_libre"]) - 0.01
        except (KeyError, TypeError, ValueError):
            continue
        try:
            zf = _z_min_falso_techo(edif, n)
            if zf is not None and float(p["cota"]) + 0.5 < zf - 0.01 < z:
                z = zf - 0.01
        except Exception:  # noqa: BLE001
            pass
        out.append((n, z))
    return sorted(out, key=lambda x: x[1])


def _clase_corte(scene):
    import sys
    for s in getattr(scene, "section_planes", None) or []:
        return type(s)
    for nombre, mod in list(sys.modules.items()):
        c = getattr(mod, "SectionPlane", None) if nombre.startswith(("core", "views", "tools")) else None
        if isinstance(c, type):
            return c
    raise RuntimeError("IngeTrazo no ofrece planos de corte")


def _nuevo_corte(cls, punto, normal):
    from PySide6.QtGui import QVector3D
    intentos = (lambda: cls(),
                lambda: cls(point=punto, normal=normal),
                lambda: cls(punto, normal),
                lambda: cls.from_dict({"name": NOMBRE_CORTE, "point": [punto.x(), punto.y(), punto.z()],
                                       "normal": [normal.x(), normal.y(), normal.z()], "active": True}))
    ultimo = None
    for f in intentos:
        try:
            sp = f()
            if sp is not None:
                return sp
        except Exception as ex:  # noqa: BLE001
            ultimo = ex
    raise RuntimeError(f"no se pudo crear el plano de corte ({ultimo})")


def poner_corte_planta(viewport, edif, z):
    """z = None quita el corte; si no, corta por encima de z (coordenadas del edificio)."""
    from PySide6.QtGui import QVector3D
    scene = viewport.scene
    sps = getattr(scene, "section_planes", None)
    if sps is None:
        raise RuntimeError("IngeTrazo no ofrece planos de corte")
    nuestros = [s for s in sps if getattr(s, "name", "") == NOMBRE_CORTE]
    if z is None:
        for s in nuestros:
            sps.remove(s)
    else:
        m = getattr(edif, "xform", None)
        punto, normal = QVector3D(0.0, 0.0, float(z)), QVector3D(0.0, 0.0, 1.0)
        if m is not None:
            punto, normal = m.map(punto), m.mapVector(normal).normalized()
        if nuestros:
            sp = nuestros[0]
        else:
            sp = _nuevo_corte(_clase_corte(scene), punto, normal)
            sp.name = NOMBRE_CORTE
            if hasattr(sp, "uid"):
                try:
                    sp.uid = max([int(getattr(s, "uid", 0) or 0) for s in sps] + [0]) + 1
                except Exception:  # noqa: BLE001
                    pass
            sps.append(sp)
        sp.point, sp.normal = punto, normal
        for k, v in (("active", True), ("hidden", False)):
            if hasattr(sp, k):
                try:
                    setattr(sp, k, v)
                except Exception:  # noqa: BLE001
                    pass
        try:
            scene.set_active_section(sp)
        except Exception:  # noqa: BLE001
            pass
    for f in ("bump_sections",):
        try:
            getattr(scene, f)()
        except Exception:  # noqa: BLE001
            pass
    _repintar(viewport)


def _repintar(viewport):
    scene = viewport.scene
    try:
        scene.version += 1
    except Exception:  # noqa: BLE001
        pass
    for f in ("notify_scene_changed", "update"):
        try:
            getattr(viewport, f)()
            break
        except Exception:  # noqa: BLE001
            continue


def _panel_clase():
    from PySide6.QtCore import QTimer
    from PySide6.QtWidgets import (QCheckBox, QComboBox, QGridLayout, QGroupBox, QLabel, QPushButton,
                                   QVBoxLayout, QWidget)

    class PanelVista(QWidget):
        """Capas y plantas visibles del edificio (como la barra de la vista web)."""

        def __init__(self, app, parent=None):
            super().__init__(parent)
            self.app = app
            try:
                from views.documents import live_viewport
                self._vp = live_viewport(app.viewport)
            except Exception:  # noqa: BLE001
                self._vp = lambda: app.viewport
            lay = QVBoxLayout(self)
            lay.setContentsMargins(6, 4, 6, 6)
            self.l_edif = QLabel()
            self.l_edif.setWordWrap(True)
            lay.addWidget(self.l_edif)
            g1 = QGroupBox("Plantas visibles")
            l1 = QVBoxLayout(g1)
            self.planta = QComboBox()
            self.planta.activated.connect(self._planta_elegida)
            l1.addWidget(self.planta)
            lay.addWidget(g1)
            g2 = QGroupBox("Capas")
            l2 = QGridLayout(g2)
            self.casillas = {}
            for i, nombre in enumerate(CAPAS_VISTA):
                c = QCheckBox(nombre)
                c.toggled.connect(lambda on, n=nombre: self._capa(n, on))
                l2.addWidget(c, i // 2, i % 2)
                self.casillas[nombre] = c
            lay.addWidget(g2)
            b = QPushButton("Actualizar")
            b.clicked.connect(self.refrescar)
            lay.addWidget(b)
            nota = QLabel("«Hasta» corta el edificio justo por debajo del falso techo más bajo de esa planta "
                          "(sin el forjado de encima) para ver su interior.")
            nota.setWordWrap(True)
            nota.setEnabled(False)
            lay.addWidget(nota)
            lay.addStretch(1)
            self._ver = None
            self._reloj = QTimer(self)
            self._reloj.setInterval(1500)
            self._reloj.timeout.connect(self._vigilar)
            self._reloj.start()
            traducir_arbol(self)
            self.refrescar()

        def _escena(self):
            vp = self._vp()
            return vp, getattr(vp, "scene", None)

        def _edificio(self, scene):
            eds = edificios_en(scene) if scene is not None else []
            sel = [g for g in eds if g in (getattr(scene, "selection", None) or set())]
            return (sel or eds or [None])[0], len(eds)

        def _vigilar(self):
            if not self.isVisible():
                return
            _vp, scene = self._escena()
            v = (id(scene), getattr(scene, "version", None))
            if v != self._ver:
                self.refrescar()

        def refrescar(self):
            vp, scene = self._escena()
            self._ver = (id(scene), getattr(scene, "version", None))
            edif, n_eds = self._edificio(scene)
            self.planta.blockSignals(True)
            self.planta.clear()
            self.planta.addItem(tr("Todas las plantas"), None)
            if edif is None:
                self.l_edif.setText(tr("No hay ningún edificio generado con esta extensión."))
            else:
                self.l_edif.setText(f"{edif.name}" + (f"  ({n_eds})" if n_eds > 1 else ""))
                actual = None
                for s in getattr(scene, "section_planes", None) or []:
                    if getattr(s, "name", "") == NOMBRE_CORTE:
                        actual = round(float(s.point.z()), 3)
                for n, z in niveles_de(edif):
                    self.planta.addItem(f"{tr('Hasta')} {n}", z)
                    m = getattr(edif, "xform", None)
                    zm = z if m is None else m.map(__import__("PySide6.QtGui", fromlist=["QVector3D"]).QVector3D(0, 0, z)).z()
                    if actual is not None and abs(round(zm, 3) - actual) < 2e-3:
                        self.planta.setCurrentIndex(self.planta.count() - 1)
            self.planta.blockSignals(False)
            capas = {ly.name: ly for ly in (getattr(scene, "layers", None) or [])}
            for nombre, c in self.casillas.items():
                ly = capas.get(nombre)
                c.blockSignals(True)
                c.setEnabled(ly is not None)
                c.setChecked(bool(ly is not None and getattr(ly, "visible", True)))
                c.blockSignals(False)

        def _planta_elegida(self, *_):
            vp, scene = self._escena()
            edif, _n = self._edificio(scene)
            if edif is None:
                return
            try:
                poner_corte_planta(vp, edif, self.planta.currentData())
            except Exception as ex:  # noqa: BLE001
                try:
                    vp.flash_status(f"{tr('No se pudo aplicar')}: {ex}", 6000)
                except Exception:  # noqa: BLE001
                    pass
            self._ver = (id(scene), getattr(scene, "version", None))

        def _capa(self, nombre, on):
            vp, scene = self._escena()
            for ly in getattr(scene, "layers", None) or []:
                if ly.name == nombre:
                    ly.visible = bool(on)
            _repintar(vp)
            self._ver = (id(scene), getattr(scene, "version", None))

    return PanelVista


def setup(app):
    def dialogo():
        global _dialogo
        if _dialogo is None:
            _dialogo = _dialogo_clase()(app)
        return _dialogo

    def mostrar(d):
        d.show()
        d.raise_()
        d.activateWindow()

    def abrir():
        d = dialogo()
        d.setWindowTitle(NOMBRE)
        d.b_gen.setText(tr("Generar"))
        mostrar(d)

    def editar():
        from PySide6.QtWidgets import QMessageBox
        p = planta_seleccionada(app.viewport.scene)
        if p is None:
            _msg(QMessageBox.information, app.window, NOMBRE,
                                    "Seleccione una planta generada con esta extensión.")
            return
        cfg = p.ext[KEY].get("config") or {}
        if not cfg:   # plantas de la versión 0.1: sin configuración guardada
            cfg = {"ruta": p.ext[KEY].get("origen", ""),
                   "filas": [dict(nombre=p.ext[KEY]["planta"], activa=True,
                                  **p.ext[KEY].get("parametros", {}))]}
        d = dialogo()
        d.cargar_config(cfg, titulo=f"Editar edificio — {os.path.basename(cfg.get('ruta', ''))}")
        mostrar(d)

    app.add_menu_action(f"{NOMBRE}…", abrir,
                        tip="Genera muros con huecos, puertas y ventanas, forjados, falsos techos y suelos a partir de plantas DXF definidas como bloques.")
    try:
        app.add_menu_action(tr("Editar edificio desde DXF…"), editar,
                            tip="Vuelve a abrir los parámetros del edificio seleccionado y lo regenera en su sitio.")
    except Exception:  # noqa: BLE001
        pass

    def mediciones():
        from PySide6.QtWidgets import QMessageBox
        scene = app.viewport.scene
        edif = planta_seleccionada(scene)
        if edif is None:
            todos = [g for g in _plantas_generadas(scene) if g.ext[KEY].get("edificio")]
            edif = todos[0] if len(todos) == 1 else None
        if edif is None or not edif.ext[KEY].get("edificio"):
            _msg(QMessageBox.information, app.window, NOMBRE,
                                    "Seleccione un edificio generado con esta extensión (versión 0.6 o posterior).")
            return
        med = mediciones_de(edif)
        if not any(med.values()):
            _msg(QMessageBox.information, app.window, NOMBRE,
                                    "Este edificio no tiene medición guardada: vuelva a generarlo.")
            return
        mostrar_mediciones(app.window, med, edif.name, sup=superficies_de(edif))

    def superficies():
        from PySide6.QtWidgets import QMessageBox
        scene = app.viewport.scene
        edif = planta_seleccionada(scene)
        if edif is None:
            todos = [g for g in _plantas_generadas(scene) if g.ext[KEY].get("edificio")]
            edif = todos[0] if len(todos) == 1 else None
        if edif is None or not edif.ext[KEY].get("edificio"):
            _msg(QMessageBox.information, app.window, NOMBRE,
                                    "Seleccione un edificio generado con esta extensión.")
            return
        mostrar_superficies(app.window, superficies_de(edif), edif.name, mediciones_de(edif))

    def edificio_activo():
        scene = app.viewport.scene
        edif = planta_seleccionada(scene)
        if edif is None:
            todos = [g for g in _plantas_generadas(scene) if g.ext[KEY].get("edificio")]
            edif = todos[0] if len(todos) == 1 else None
        return edif

    def exportar_a_hew():
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QFileDialog, QMessageBox
        edif = edificio_activo()
        if edif is None:
            _msg(QMessageBox.information, app.window, "Exportar a Hew",
                                    "Seleccione el edificio que quiere exportar.")
            return
        cfg = config_de_planta(edif)
        if not cfg.get("ruta"):
            cfg["ruta"] = edif.ext[KEY].get("origen", "")
        ajustes = QSettings("DonasIngenieros", KEY)
        carpeta = ajustes.value("carpeta_hew", os.path.dirname(cfg.get("ruta", "")), type=str)
        nombre = os.path.splitext(os.path.basename(cfg.get("ruta", "Edificio")))[0]
        filtros = ["Hew (*.hew)", "SketchUp (*.skp)", "COLLADA (*.dae)"]
        if not ruta_hew_cli():                     # sin Hew instalado solo se puede escribir .dae
            filtros = ["COLLADA (*.dae)"]
        ruta, filtro = QFileDialog.getSaveFileName(app.window, "Exportar edificio (Hew, SketchUp o COLLADA)",
                                                   os.path.join(carpeta, nombre + (".hew" if len(filtros) > 1 else ".dae")),
                                                   ";;".join(filtros))
        if not ruta:
            return
        ext_ok = (".hew", ".skp", ".dae")
        if not ruta.lower().endswith(ext_ok):
            ruta += "." + (filtro.split("*.")[-1].rstrip(")") if "*." in (filtro or "") else "dae")
        ajustes.setValue("carpeta_hew", os.path.dirname(ruta))
        try:
            app.viewport.flash_status(tr("Exportando a Hew…"), 10000)
        except Exception:  # noqa: BLE001
            pass
        try:
            n_def, avisos = exportar_hew(cfg, ruta)
        except Exception as ex:  # noqa: BLE001
            log.exception("exportar a Hew")
            _msg(QMessageBox.critical, app.window, "Exportar a Hew", f"No se pudo exportar:\n{ex}")
            return
        texto = (f"Edificio exportado:\n{ruta}\n\n{n_def} componentes distintos (puertas, ventanas y muebles "
                 "iguales comparten definición).")
        if avisos:
            texto += "\n\nAvisos:\n" + "\n".join(f"· {a}" for a in avisos)
        caja = QMessageBox(QMessageBox.Information, "Exportar a Hew", texto, parent=app.window)
        b_abrir = caja.addButton("Abrir", QMessageBox.AcceptRole)
        caja.addButton("Cerrar", QMessageBox.RejectRole)
        traducir_arbol(caja)
        caja.exec()
        if caja.clickedButton() is b_abrir:
            try:
                os.startfile(ruta)                     # noqa: S606 — abre con Hew (o SketchUp)
            except Exception as ex:  # noqa: BLE001
                _msg(QMessageBox.warning, app.window, "Exportar a Hew", f"No se pudo abrir:\n{ex}")

    def importar_web():
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import (QApplication, QDialog, QDialogButtonBox, QFileDialog, QHBoxLayout,
                                       QLabel, QLineEdit, QMessageBox, QPlainTextEdit, QPushButton, QVBoxLayout)
        dlg = QDialog(app.window)
        dlg.setWindowTitle("Importar configuración de la página web")
        dlg.resize(620, 460)
        lay = QVBoxLayout(dlg)
        lay.addWidget(QLabel("Abra el dibujo guardado en la página web («Guardar dibujo», .json) o pegue su contenido. "
                             "Se generará el mismo edificio, con sus puertas, ventanas y muebles como componentes."))
        texto = QPlainTextEdit()
        portapapeles = QApplication.clipboard().text() if QApplication.clipboard() else ""
        if '"edificio-dxf"' in (portapapeles or ""):
            texto.setPlainText(portapapeles)
        texto.setPlaceholderText('{"formato": "edificio-dxf", …}')
        lay.addWidget(texto, 1)
        b_json = QPushButton("Abrir dibujo guardado en la página (.json)…")

        def abrir_json():
            r, _ = QFileDialog.getOpenFileName(dlg, tr("Dibujo guardado en la página web"), "", "Dibujo (*.json)")
            if r:
                with open(r, encoding="utf-8") as fh:
                    texto.setPlainText(fh.read())
        b_json.clicked.connect(abrir_json)
        lay.addWidget(b_json)
        fila = QHBoxLayout()
        ajustes = QSettings("DonasIngenieros", KEY)
        ruta = QLineEdit(ajustes.value("ruta", "", type=str))
        b = QPushButton("Examinar…")

        def examinar():
            r, _ = QFileDialog.getOpenFileName(dlg, tr("DXF del edificio"), os.path.dirname(ruta.text()) or "", "DXF (*.dxf)")
            if r:
                ruta.setText(r)
        b.clicked.connect(examinar)
        fila.addWidget(QLabel("DXF (el mismo que abrió en la página):"))
        fila.addWidget(ruta, 1)
        fila.addWidget(b)
        lay.addLayout(fila)
        bot = QDialogButtonBox()
        b_ok = bot.addButton("Generar el edificio", QDialogButtonBox.AcceptRole)
        bot.addButton("Cancelar", QDialogButtonBox.RejectRole)
        lay.addWidget(bot)
        b_ok.clicked.connect(dlg.accept)
        bot.rejected.connect(dlg.reject)
        traducir_arbol(dlg)
        if dlg.exec() != QDialog.Accepted:
            return
        if not os.path.isfile(ruta.text().strip()):
            _msg(QMessageBox.warning, app.window, "Importar configuración", "Elija el archivo DXF del edificio.")
            return
        try:
            cfg, avisos = config_desde_web(texto.toPlainText(), ruta.text().strip())
            hechos, av2 = aplicar_config(app.viewport, cfg)
        except Exception as ex:  # noqa: BLE001
            log.exception("importar configuración web")
            _msg(QMessageBox.critical, app.window, "Importar configuración", f"No se pudo importar:\n{ex}")
            return
        ajustes.setValue("ruta", ruta.text().strip())
        avisos += av2
        _msg(QMessageBox.information, app.window, "Importar configuración",
                                f"Edificio generado: {len(hechos)} planta(s)."
                                + ("\n\nAvisos:\n" + "\n".join(f"· {a}" for a in avisos) if avisos else ""))

    herramienta = {"obj": None}

    def herramienta_huecos():
        """Activa la herramienta: cada clic en una puerta/ventana abre su editor."""
        if herramienta["obj"] is None:
            herramienta["obj"] = _clase_herramienta_huecos(app)()
        vp, win = app.viewport, app.window
        vp.set_active_tool(herramienta["obj"])
        for action in getattr(win, "_tool_actions", {}).values():
            action.setChecked(False)
        label = getattr(win, "_tool_label", None)
        if label is not None:
            label.setText(tr("Puertas y ventanas: clic para editar (Esc para terminar)"))

    def _texto_hueco(ud):
        d = ud.ext[KEY]
        return (f"Editar {'puerta' if d.get('tipo') == 'Puerta' else 'ventana'} "
                f"{d.get('ref', '')} ({d.get('planta', '')})…")

    def contexto(menu, selection):
        try:
            scene = app.viewport.scene
            p, ud = hueco_seleccionado(scene)
            if ud is None:                 # lo que hay bajo el ratón, aunque el edificio esté cerrado
                try:
                    p, ud = hueco_bajo_cursor(app.viewport)
                except Exception:  # noqa: BLE001
                    log.exception("buscar puerta/ventana bajo el ratón")
                    p, ud = None, None
            if ud is None and planta_seleccionada(scene) is None:
                return
        except Exception:  # noqa: BLE001
            return
        menu.addSeparator()
        if ud is not None:
            # UNA sola opción: si una extensión añade varias, IngeTrazo las mete todas en
            # un submenú con su nombre y «Editar puerta…» quedaría escondida dos niveles abajo.
            # Se abre fuera del bucle del menú (QTimer), como recomiendan las extensiones de ejemplo.
            from PySide6.QtCore import QTimer
            menu.addAction(tr(_texto_hueco(ud)),
                           lambda *_a, _p=p, _u=ud: QTimer.singleShot(0, lambda: editar_hueco(app, _p, _u)))
            return
        sub = menu.addMenu(NOMBRE)
        sub.addAction("Editar puertas y ventanas con un clic", herramienta_huecos)
        sub.addAction("Editar edificio…", editar)
        sub.addAction("Hoja de mediciones…", mediciones)
        sub.addAction("Cuadro de superficies…", superficies)
        sub.addAction("Exportar a Hew…", exportar_a_hew)

    try:
        app.add_menu_action(tr("Hoja de mediciones del edificio…"), mediciones,
                            tip="Mediciones por planta y totales; exporta a Excel o CSV.")
        app.add_menu_action(tr("Cuadro de superficies del edificio…"), superficies,
                            tip="Superficies útiles por recinto y construidas por planta.")
        app.add_menu_action(tr("Exportar edificio a Hew…"), exportar_a_hew,
                            tip="Guarda el edificio como .hew, .skp o .dae con puertas, ventanas y muebles como componentes "
                                "(.skp y .dae se abren también en Hew web, app.hew3d.com).")
        app.add_menu_action(tr("Importar configuración de la página web…"), importar_web,
                            tip="Genera el edificio con la configuración copiada en la página web.")
    except Exception:  # noqa: BLE001
        pass
    try:
        app.add_menu_action(tr("Editar puertas y ventanas con un clic"), herramienta_huecos,
                            tip="Haga clic en cualquier puerta o ventana del edificio (sin entrar en grupos) "
                                "y se abre su editor. Esc para terminar.")
    except Exception:  # noqa: BLE001
        pass
    try:
        app.add_context_menu(contexto)
    except Exception:  # noqa: BLE001
        pass
    try:
        app.add_outliner_kind(tipo_outliner)
    except Exception:  # noqa: BLE001
        pass

    # panel «Edificio» en la bandeja lateral: capas y plantas visibles
    estado = {"panel": None, "dock": None, "dlg": None}
    try:
        estado["panel"] = _panel_clase()(app)
        try:
            estado["dock"] = app.add_panel(tr("Edificio"), estado["panel"], panel="edificio_plantas_dxf", icon="panel_layers")
        except TypeError:
            estado["dock"] = app.add_panel(tr("Edificio"), estado["panel"])
    except Exception:  # noqa: BLE001
        log.exception("panel de capas y plantas")
        estado["dock"] = None

    def capas_y_plantas():
        if estado["dock"] is not None:
            try:
                app.show_panel(estado["dock"])
                estado["panel"].refrescar()
                return
            except Exception:  # noqa: BLE001
                pass
        # sin bandeja lateral: ventana suelta, no modal
        from PySide6.QtWidgets import QDialog, QVBoxLayout
        if estado["dlg"] is None:
            d = QDialog(app.window)
            d.setWindowTitle(tr("Capas y plantas"))
            QVBoxLayout(d).addWidget(_panel_clase()(app))
            d.resize(320, 380)
            estado["dlg"] = d
        estado["dlg"].show()
        estado["dlg"].raise_()

    try:
        app.add_menu_action(tr("Capas y plantas del edificio…"), capas_y_plantas,
                            tip="Muestra u oculta las capas del edificio y elige las plantas visibles "
                                "(todas, hasta PB, hasta P1…), como en la vista de la página web.")
    except Exception:  # noqa: BLE001
        pass


def tipo_outliner(g):
    d = (getattr(g, "ext", None) or {}).get(KEY)
    if not d:
        return None
    try:
        if d.get("hueco"):
            p = (d.get("info") or {}).get("params") or {}
            props = [("Tipo", etiqueta_modelo(d.get("tipo", "Puerta"), p.get("modelo", ""))),
                     ("Ancho", f"{p.get('ancho', 0):.2f} m"),
                     ("Dintel", f"{p.get('dintel', 0):.2f} m")]
            if d.get("tipo") == "Ventana":
                props.append(("Alféizar", f"{p.get('alfeizar', 0):.2f} m"))
            props.append(("Apertura", f"{p.get('apertura', 0):.0f}"))
            return {"type": f"{d.get('tipo', 'Puerta')} {d.get('ref', '')} (DXF)", "props": props}
        if d.get("edificio"):
            pl = d.get("plantas") or {}
            return {"type": "Edificio (DXF)",
                    "props": [("Plantas", ", ".join(pl)),
                              ("Puertas", str(sum(1 for p in pl.values() for h in p.get("huecos", [])
                                                  if h.get("tipo") == "Puerta"))),
                              ("Ventanas", str(sum(1 for p in pl.values() for h in p.get("huecos", [])
                                                   if h.get("tipo") == "Ventana"))),
                              ("Versión", d.get("version", ""))]}
        if "parametros" in d:
            return {"type": "Planta (DXF)",
                    "props": [("Cota", f"{d['parametros']['cota']:.2f} m"),
                              ("Altura libre", f"{d['parametros']['altura_libre']:.2f} m"),
                              ("Huecos", str(len(d.get('huecos', []))))]}
    except Exception:  # noqa: BLE001
        pass
    return None
