# AutoCAD Super MCP Server (Windows)

Servidor **Model Context Protocol (MCP)** ultra-completo para controlar AutoCAD desde asistentes de IA (Claude Desktop, Cursor, etc.) mediante Windows COM. **80+ herramientas** cubriendo prácticamente toda la API de automatización de AutoCAD.

> **Requisitos:** Windows + AutoCAD instalado + Python 3.8+

## Herramientas disponibles (80+)

### 1. Conexión y Documentos (8 tools)
| Tool | Descripción |
|------|-------------|
| `check_connection` | Verifica conexión y muestra info del documento |
| `new_drawing` | Crea un nuevo documento en blanco |
| `open_drawing` | Abre un archivo DWG |
| `save_drawing` | Guarda el dibujo (Save/SaveAs) |
| `close_drawing` | Cierra el documento activo |
| `list_open_documents` | Lista documentos abiertos |
| `activate_document` | Activa un documento por nombre |
| `export_drawing` | Exporta a DXF, BMP, WMF, SAT, etc. |

### 2. Dibujo 2D (13 tools)
| Tool | Descripción |
|------|-------------|
| `draw_line` | Línea entre dos puntos 3D |
| `draw_circle` | Círculo por centro y radio |
| `draw_arc` | Arco con ángulos en grados |
| `draw_ellipse` | Elipse con eje mayor y ratio |
| `draw_polyline` | Polilínea 2D (LightWeight) |
| `draw_polyline_3d` | Polilínea 3D |
| `draw_rectangle` | Rectángulo cerrado |
| `draw_polygon` | Polígono regular (inscrito/circunscrito) |
| `draw_spline` | Spline con tangentes |
| `draw_point` | Punto |
| `draw_ray` | Rayo semi-infinito |
| `draw_xline` | Línea de construcción infinita |

### 3. Sólidos 3D (10 tools)
| Tool | Descripción |
|------|-------------|
| `draw_3d_box` | Caja (prisma rectangular) |
| `draw_3d_cylinder` | Cilindro |
| `draw_3d_cone` | Cono |
| `draw_3d_sphere` | Esfera |
| `draw_3d_torus` | Toro |
| `draw_3d_wedge` | Cuña |
| `draw_3d_face` | Cara 3D (3 o 4 puntos) |
| `boolean_3d` | Union, intersección, sustracción |
| `slice_3d_solid` | Cortar sólido con plano |

### 4. Modificación de Entidades (14 tools)
| Tool | Descripción |
|------|-------------|
| `move_entity` | Mover por vector |
| `copy_entity` | Copiar con desplazamiento |
| `rotate_entity` | Rotar desde punto base |
| `scale_entity` | Escalar desde punto base |
| `mirror_entity` | Espejo respecto a línea |
| `offset_entity` | Offset/equidistancia |
| `erase_entity` | Eliminar entidad |
| `erase_all` | Eliminar todo |
| `explode_entity` | Explotar bloque/polilínea/hatch |
| `array_rectangular` | Patrón rectangular |
| `array_polar` | Patrón circular |
| `set_entity_property` | Cambiar cualquier propiedad |
| `change_entity_layer` | Mover a otra capa |
| `change_entity_color` | Cambiar color |

### 5. Consultas (4 tools)
| Tool | Descripción |
|------|-------------|
| `list_entities` | Listar entidades con filtros |
| `get_entity_info` | Info detallada de una entidad |
| `count_entities` | Contar entidades |
| `measure_distance` | Distancia entre dos entidades |

### 6. Capas (5 tools)
| Tool | Descripción |
|------|-------------|
| `create_layer` | Crear capa con color, linetype, peso |
| `set_active_layer` | Establecer capa activa |
| `list_layers` | Listar todas las capas |
| `set_layer_properties` | Modificar on/off, freeze, lock, etc. |
| `delete_layer` | Eliminar capa |

### 7. Bloques (5 tools)
| Tool | Descripción |
|------|-------------|
| `insert_block` | Insertar con escala XYZ independiente |
| `list_blocks` | Listar bloques definidos |
| `create_block` | Crear bloque desde entidades |
| `get_block_attributes` | Leer atributos |
| `set_block_attribute` | Modificar atributos |

### 8. Texto y Anotaciones (3 tools)
| Tool | Descripción |
|------|-------------|
| `add_text` | Texto de una línea con rotación |
| `add_mtext` | Texto multilínea con formato |
| `add_leader` | Línea de líder con flecha |

### 9. Dimensiones (6 tools)
| Tool | Descripción |
|------|-------------|
| `dim_aligned` | Cota alineada |
| `dim_rotated` | Cota horizontal/vertical |
| `dim_angular` | Cota angular |
| `dim_radial` | Cota radial |
| `dim_diametric` | Cota diámetrica |
| `dim_ordinate` | Cota ordenada (X o Y) |

### 10. Hatch / Sombreado (2 tools)
| Tool | Descripción |
|------|-------------|
| `add_hatch` | Crear sombreado con patrón |
| `add_hatch_inner_loop` | Agregar isla interior |

### 11. Tablas (3 tools)
| Tool | Descripción |
|------|-------------|
| `create_table` | Crear tabla vacía |
| `set_table_text` | Establecer texto de celda |
| `fill_table` | Rellenar tabla con datos JSON |
| `merge_table_cells` | Fusionar celdas |

### 12. Layouts y Viewports (4 tools)
| Tool | Descripción |
|------|-------------|
| `list_layouts` | Listar layouts |
| `create_layout` | Crear layout |
| `set_active_layout` | Activar layout |
| `create_viewport` | Crear viewport en Paper Space |

### 13. Vista y Zoom (6 tools)
| Tool | Descripción |
|------|-------------|
| `zoom_extents` | Ver todo el dibujo |
| `zoom_window` | Zoom a ventana |
| `zoom_center` | Zoom centrado |
| `zoom_all` | Zoom a límites |
| `zoom_previous` | Zoom anterior |
| `zoom_scale` | Zoom por factor |

### 14. Estilos (7 tools)
| Tool | Descripción |
|------|-------------|
| `create_text_style` | Crear estilo de texto |
| `set_active_text_style` | Activar estilo de texto |
| `list_text_styles` | Listar estilos de texto |
| `create_dim_style` | Crear estilo de dimensión |
| `set_active_dim_style` | Activar estilo de dimensión |
| `load_linetype` | Cargar tipo de línea |
| `list_linetypes` | Listar tipos de línea |
| `set_active_linetype` | Activar tipo de línea |

### 15. UCS (3 tools)
| Tool | Descripción |
|------|-------------|
| `create_ucs` | Crear sistema de coordenadas |
| `set_active_ucs` | Activar UCS |
| `list_ucs` | Listar UCS definidos |

### 16. Referencias Externas (5 tools)
| Tool | Descripción |
|------|-------------|
| `attach_xref` | Adjuntar referencia externa |
| `detach_xref` | Separar xref |
| `reload_xref` | Recargar xref |
| `bind_xref` | Incorporar xref al dibujo |
| `list_xrefs` | Listar todas las xrefs |

### 17. Grupos (2 tools)
| Tool | Descripción |
|------|-------------|
| `create_group` | Crear grupo de entidades |
| `list_groups` | Listar grupos |

### 18. Selección (1 tool)
| Tool | Descripción |
|------|-------------|
| `select_by_filter` | Seleccionar por capa, tipo, color |

### 19. Ploteo / Impresión (2 tools)
| Tool | Descripción |
|------|-------------|
| `plot_to_pdf` | Plotear a PDF |
| `plot_setup` | Configurar opciones de ploteo |

### 20. Variables y Comandos (4 tools)
| Tool | Descripción |
|------|-------------|
| `get_variable` | Leer variable de sistema |
| `set_variable` | Establecer variable de sistema |
| `send_command` | Enviar comando a línea de comandos |
| `run_lisp` | Ejecutar expresión AutoLISP |
| `run_script` | Ejecutar archivo .scr |

### 21. Utilidades (11 tools)
| Tool | Descripción |
|------|-------------|
| `undo` / `redo` | Deshacer/rehacer |
| `start_undo_mark` / `end_undo_mark` | Agrupar operaciones |
| `purge_all` | Purgar objetos no usados |
| `audit_drawing` | Auditar y reparar |
| `regen` | Regenerar visualización |
| `get_drawing_info` | Info completa del dibujo |
| `set_drawing_limits` | Establecer límites |
| `set_insertion_units` | Establecer unidades |
| `import_file` | Importar DXF, SAT, WMF |
| `add_raster_image` | Insertar imagen raster |
| `wblock` | Exportar entidades a DWG |
| `post_command` | Comando asíncrono |
| `get_summary_info` / `set_summary_info` | Propiedades del documento |

## Instalación

```bash
# En tu PC con Windows y AutoCAD instalado:
cd autocad-super-mcp
pip install -r requirements.txt
```

## Configuración en Claude Desktop

Edita `%APPDATA%\Claude\claude_desktop_config.json`:

```json
{
  "mcpServers": {
    "AutoCAD_Super_MCP": {
      "command": "python",
      "args": ["C:\\ruta\\hacia\\autocad-super-mcp\\server.py"]
    }
  }
}
```

## Uso

1. Abre **AutoCAD** en tu PC Windows
2. Abre un dibujo nuevo o existente
3. Usa Claude y pide lo que necesites:
   - *"Dibuja un plano de planta de 10x8 metros con 3 habitaciones, puertas y cotas"*
   - *"Crea un modelo 3D de una caja con un cilindro en el centro y resta el cilindro"*
   - *"Importa las capas del estándar AIA con colores apropiados"*
   - *"Dibuja un cuadro de rotulación con tabla de datos del proyecto"*
   - *"Plotea el layout 'Planta Baja' a PDF en formato A3"*

## Notas técnicas

- Todas las herramientas usan **COM via pywin32** (no pyautocad) para máxima compatibilidad
- Los ángulos se especifican en **grados** y se convierten internamente a radianes
- Los puntos JSON se pasan como arrays planos: `[x1,y1, x2,y2, ...]` para 2D, `[x1,y1,z1, ...]` para 3D
- Cada herramienta devuelve el **Handle** de la entidad creada, útil para modificaciones posteriores
- `send_command` y `run_lisp` permiten ejecutar cualquier operación de AutoCAD que no tenga herramienta dedicada
