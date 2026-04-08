"""
AutoCAD Super MCP Server - El servidor MCP mas completo para AutoCAD.
80+ herramientas cubriendo todo el API COM de AutoCAD.
Requiere: Windows, AutoCAD instalado, pywin32.
"""

from mcp.server.fastmcp import FastMCP
import win32com.client
import pythoncom
import math
import json
from typing import Optional

mcp = FastMCP("AutoCAD Super Server")

# ============================================================================
# UTILIDADES INTERNAS
# ============================================================================

def get_acad():
    """Obtiene la instancia de AutoCAD."""
    pythoncom.CoInitialize()
    try:
        acad = win32com.client.GetActiveObject("AutoCAD.Application")
    except Exception:
        try:
            acad = win32com.client.Dispatch("AutoCAD.Application")
            acad.Visible = True
        except Exception as e:
            raise ConnectionError(f"No se pudo conectar a AutoCAD: {e}")
    return acad

def get_doc(acad=None):
    """Obtiene el documento activo."""
    if acad is None:
        acad = get_acad()
    doc = acad.ActiveDocument
    return acad, doc

def get_ms(acad=None):
    """Obtiene el model space del documento activo."""
    acad, doc = get_doc(acad)
    return acad, doc, doc.ModelSpace

def get_space(acad=None):
    """Obtiene el espacio activo (model o paper) segun ActiveSpace."""
    acad, doc = get_doc(acad)
    if doc.ActiveSpace == 1:  # acModelSpace
        return acad, doc, doc.ModelSpace
    else:
        return acad, doc, doc.PaperSpace

def pt(x, y, z=0.0):
    """Crea un VARIANT de punto 3D para COM."""
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(x), float(y), float(z)])

def pt_list(coords):
    """Crea un VARIANT de lista de doubles para polilíneas."""
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(c) for c in coords])

def variant_obj_array(objects):
    """Crea un VARIANT array de objetos COM."""
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, objects)

def deg2rad(deg):
    return math.radians(deg)

def entity_to_dict(ent):
    """Extrae propiedades comunes de una entidad."""
    info = {"ObjectName": ent.ObjectName, "Handle": ent.Handle, "Layer": ent.Layer}
    try: info["Color"] = ent.Color
    except: pass
    try: info["Linetype"] = ent.Linetype
    except: pass
    try: info["Visible"] = ent.Visible
    except: pass
    # Propiedades geometricas segun tipo
    name = ent.ObjectName
    try:
        if "Line" == name.split("AcDb")[-1]:
            info["StartPoint"] = list(ent.StartPoint)
            info["EndPoint"] = list(ent.EndPoint)
            info["Length"] = ent.Length
        elif "Circle" in name:
            info["Center"] = list(ent.Center)
            info["Radius"] = ent.Radius
        elif "Arc" in name and "Dim" not in name:
            info["Center"] = list(ent.Center)
            info["Radius"] = ent.Radius
            info["StartAngle"] = math.degrees(ent.StartAngle)
            info["EndAngle"] = math.degrees(ent.EndAngle)
        elif "Text" in name or "MText" in name:
            info["TextString"] = ent.TextString
            info["InsertionPoint"] = list(ent.InsertionPoint)
        elif "BlockReference" in name:
            info["Name"] = ent.Name
            info["InsertionPoint"] = list(ent.InsertionPoint)
            info["Rotation"] = math.degrees(ent.Rotation)
        elif "Polyline" in name:
            info["Closed"] = ent.Closed
            try: info["Length"] = ent.Length
            except: pass
        elif "Ellipse" in name:
            info["Center"] = list(ent.Center)
            info["MajorRadius"] = ent.MajorRadius
            info["MinorRadius"] = ent.MinorRadius
        elif "3dSolid" in name:
            info["Volume"] = ent.Volume
            try: info["SurfaceArea"] = ent.SurfaceArea
            except: pass
    except:
        pass
    return info


# ============================================================================
# 1. CONEXION Y DOCUMENTOS
# ============================================================================

@mcp.tool()
def check_connection() -> str:
    """Verifica la conexion con AutoCAD y devuelve informacion del documento activo."""
    try:
        acad, doc = get_doc()
        return json.dumps({
            "status": "connected",
            "version": acad.Version,
            "document": doc.Name,
            "path": doc.Path,
            "read_only": doc.ReadOnly,
            "saved": doc.Saved
        }, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def new_drawing() -> str:
    """Crea un nuevo documento en blanco en AutoCAD."""
    try:
        acad = get_acad()
        doc = acad.Documents.Add()
        return f"Nuevo documento creado: {doc.Name}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def open_drawing(file_path: str) -> str:
    """Abre un archivo DWG existente. file_path debe ser ruta absoluta de Windows."""
    try:
        acad = get_acad()
        doc = acad.Documents.Open(file_path)
        return f"Documento abierto: {doc.Name}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def save_drawing(path: str = "") -> str:
    """Guarda el dibujo. Si path esta vacio guarda en el archivo actual. Si se da path, hace SaveAs."""
    try:
        _, doc = get_doc()
        if path:
            doc.SaveAs(path)
            return f"Guardado en: {path}"
        else:
            doc.Save()
            return "Documento guardado."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def close_drawing(save: bool = True) -> str:
    """Cierra el documento activo. save=True guarda antes de cerrar."""
    try:
        _, doc = get_doc()
        name = doc.Name
        doc.Close(save)
        return f"Documento '{name}' cerrado (guardado={save})."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def list_open_documents() -> str:
    """Lista todos los documentos abiertos en AutoCAD."""
    try:
        acad = get_acad()
        docs = []
        for i in range(acad.Documents.Count):
            d = acad.Documents.Item(i)
            docs.append({"name": d.Name, "path": d.FullName, "saved": d.Saved})
        return json.dumps(docs, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def activate_document(name: str) -> str:
    """Activa un documento abierto por su nombre."""
    try:
        acad = get_acad()
        for i in range(acad.Documents.Count):
            d = acad.Documents.Item(i)
            if d.Name == name:
                d.Activate()
                return f"Documento '{name}' activado."
        return f"Documento '{name}' no encontrado."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def export_drawing(file_path: str, format: str = "DXF") -> str:
    """Exporta el dibujo. Formatos: DXF, BMP, WMF, SAT, EPS, DXB, etc."""
    try:
        _, doc = get_doc()
        doc.Export(file_path, format, None)
        return f"Exportado a: {file_path} ({format})"
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 2. DIBUJO 2D
# ============================================================================

@mcp.tool()
def draw_line(x1: float, y1: float, x2: float, y2: float, z1: float = 0, z2: float = 0) -> str:
    """Dibuja una linea entre dos puntos 3D."""
    try:
        _, _, ms = get_space()
        line = ms.AddLine(pt(x1, y1, z1), pt(x2, y2, z2))
        return f"Linea creada: Handle={line.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_circle(cx: float, cy: float, radius: float, cz: float = 0) -> str:
    """Dibuja un circulo con centro y radio."""
    try:
        _, _, ms = get_space()
        c = ms.AddCircle(pt(cx, cy, cz), float(radius))
        return f"Circulo creado: Handle={c.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_arc(cx: float, cy: float, radius: float, start_angle: float, end_angle: float) -> str:
    """Dibuja un arco. Angulos en grados."""
    try:
        _, _, ms = get_space()
        a = ms.AddArc(pt(cx, cy), float(radius), deg2rad(start_angle), deg2rad(end_angle))
        return f"Arco creado: Handle={a.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_ellipse(cx: float, cy: float, major_axis_x: float, major_axis_y: float, radius_ratio: float) -> str:
    """Dibuja una elipse. major_axis es el vector del eje mayor, radius_ratio = eje_menor/eje_mayor (0-1)."""
    try:
        _, _, ms = get_space()
        e = ms.AddEllipse(pt(cx, cy), pt(major_axis_x, major_axis_y), float(radius_ratio))
        return f"Elipse creada: Handle={e.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_polyline(points: str, closed: bool = False) -> str:
    """
    Dibuja una polilínea 2D (LightWeight).
    points: lista JSON de coordenadas [x1,y1, x2,y2, ...] (pares X,Y).
    closed: si True, cierra la polilínea.
    """
    try:
        coords = json.loads(points)
        _, _, ms = get_space()
        pl = ms.AddLightWeightPolyline(pt_list(coords))
        if closed:
            pl.Closed = True
        return f"Polilínea creada con {len(coords)//2} vertices: Handle={pl.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_polyline_3d(points: str) -> str:
    """
    Dibuja una polilínea 3D.
    points: lista JSON [x1,y1,z1, x2,y2,z2, ...] (tripletas X,Y,Z).
    """
    try:
        coords = json.loads(points)
        _, _, ms = get_space()
        pl = ms.Add3DPoly(pt_list(coords))
        return f"Polilínea 3D creada: Handle={pl.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_rectangle(x: float, y: float, width: float, height: float) -> str:
    """Dibuja un rectangulo cerrado desde esquina inferior izquierda."""
    try:
        _, _, ms = get_space()
        pts = [x, y, x+width, y, x+width, y+height, x, y+height, x, y]
        pl = ms.AddLightWeightPolyline(pt_list(pts))
        pl.Closed = True
        return f"Rectangulo creado: Handle={pl.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_polygon(cx: float, cy: float, radius: float, sides: int, inscribed: bool = True) -> str:
    """Dibuja un poligono regular. inscribed=True inscrito en circulo, False circunscrito."""
    try:
        _, _, ms = get_space()
        coords = []
        for i in range(sides):
            angle = 2 * math.pi * i / sides - math.pi / 2
            if inscribed:
                px = cx + radius * math.cos(angle)
                py = cy + radius * math.sin(angle)
            else:
                r = radius / math.cos(math.pi / sides)
                px = cx + r * math.cos(angle)
                py = cy + r * math.sin(angle)
            coords.extend([px, py])
        # Cerrar
        coords.extend([coords[0], coords[1]])
        pl = ms.AddLightWeightPolyline(pt_list(coords))
        pl.Closed = True
        return f"Poligono de {sides} lados creado: Handle={pl.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_spline(points: str, start_tangent: str = "[0,0,0]", end_tangent: str = "[0,0,0]") -> str:
    """
    Dibuja un spline.
    points: JSON [x1,y1,z1, x2,y2,z2, ...].
    start_tangent/end_tangent: vectores tangentes JSON [x,y,z].
    """
    try:
        coords = json.loads(points)
        st = json.loads(start_tangent)
        et = json.loads(end_tangent)
        _, _, ms = get_space()
        s = ms.AddSpline(pt_list(coords), pt(st[0], st[1], st[2]), pt(et[0], et[1], et[2]))
        return f"Spline creado: Handle={s.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_point(x: float, y: float, z: float = 0) -> str:
    """Dibuja un punto."""
    try:
        _, _, ms = get_space()
        p = ms.AddPoint(pt(x, y, z))
        return f"Punto creado: Handle={p.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_ray(x1: float, y1: float, x2: float, y2: float) -> str:
    """Dibuja un rayo (semi-infinito) desde (x1,y1) pasando por (x2,y2)."""
    try:
        _, _, ms = get_space()
        r = ms.AddRay(pt(x1, y1), pt(x2, y2))
        return f"Rayo creado: Handle={r.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_xline(x1: float, y1: float, x2: float, y2: float) -> str:
    """Dibuja una linea de construccion infinita (xline) pasando por dos puntos."""
    try:
        _, _, ms = get_space()
        xl = ms.AddXLine(pt(x1, y1), pt(x2, y2))
        return f"XLine creada: Handle={xl.Handle}"
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 3. SOLIDOS 3D
# ============================================================================

@mcp.tool()
def draw_3d_box(cx: float, cy: float, cz: float, length: float, width: float, height: float) -> str:
    """Crea un solido 3D tipo caja. (cx,cy,cz) = centro de la base."""
    try:
        _, _, ms = get_space()
        box = ms.AddBox(pt(cx, cy, cz), float(length), float(width), float(height))
        return f"Caja 3D creada: Handle={box.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_3d_cylinder(cx: float, cy: float, cz: float, radius: float, height: float) -> str:
    """Crea un cilindro 3D."""
    try:
        _, _, ms = get_space()
        cyl = ms.AddCylinder(pt(cx, cy, cz), float(radius), float(height))
        return f"Cilindro 3D creado: Handle={cyl.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_3d_cone(cx: float, cy: float, cz: float, radius: float, height: float) -> str:
    """Crea un cono 3D."""
    try:
        _, _, ms = get_space()
        cone = ms.AddCone(pt(cx, cy, cz), float(radius), float(height))
        return f"Cono 3D creado: Handle={cone.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_3d_sphere(cx: float, cy: float, cz: float, radius: float) -> str:
    """Crea una esfera 3D."""
    try:
        _, _, ms = get_space()
        sph = ms.AddSphere(pt(cx, cy, cz), float(radius))
        return f"Esfera 3D creada: Handle={sph.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_3d_torus(cx: float, cy: float, cz: float, torus_radius: float, tube_radius: float) -> str:
    """Crea un toro 3D."""
    try:
        _, _, ms = get_space()
        tor = ms.AddTorus(pt(cx, cy, cz), float(torus_radius), float(tube_radius))
        return f"Toro 3D creado: Handle={tor.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_3d_wedge(cx: float, cy: float, cz: float, length: float, width: float, height: float) -> str:
    """Crea una cuna (wedge) 3D."""
    try:
        _, _, ms = get_space()
        w = ms.AddWedge(pt(cx, cy, cz), float(length), float(width), float(height))
        return f"Cuna 3D creada: Handle={w.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def draw_3d_face(x1: float, y1: float, z1: float, x2: float, y2: float, z2: float,
                 x3: float, y3: float, z3: float, x4: float = None, y4: float = None, z4: float = None) -> str:
    """Crea una cara 3D (3 o 4 puntos). Si x4 es None, el 4to punto = 3er punto."""
    try:
        _, _, ms = get_space()
        if x4 is None:
            x4, y4, z4 = x3, y3, z3
        face = ms.Add3DFace(pt(x1,y1,z1), pt(x2,y2,z2), pt(x3,y3,z3), pt(x4,y4,z4))
        return f"Cara 3D creada: Handle={face.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def boolean_3d(handle1: str, handle2: str, operation: str = "union") -> str:
    """
    Operacion booleana entre dos solidos 3D.
    operation: 'union' (0), 'intersection' (1), 'subtraction' (2).
    handle1 es el solido que se modifica, handle2 es el solido herramienta.
    """
    try:
        _, doc, _ = get_space()
        solid1 = doc.HandleToObject(handle1)
        solid2 = doc.HandleToObject(handle2)
        ops = {"union": 0, "intersection": 1, "subtraction": 2}
        op_code = ops.get(operation.lower(), 0)
        solid1.Boolean(op_code, solid2)
        return f"Operacion booleana '{operation}' completada en Handle={handle1}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def slice_3d_solid(handle: str, px: float, py: float, pz: float,
                   nx: float, ny: float, nz: float, keep_negative: bool = False) -> str:
    """
    Corta un solido 3D con un plano definido por 3 puntos.
    (px,py,pz): punto en el plano, (nx,ny,nz): segundo punto, keep_negative: mantener lado negativo.
    """
    try:
        _, doc, _ = get_space()
        solid = doc.HandleToObject(handle)
        # SliceSolid requiere 3 puntos que definen el plano
        solid.SliceSolid(pt(px,py,pz), pt(nx,ny,nz), pt(px+1,py,pz), keep_negative)
        return f"Solido cortado: Handle={handle}"
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 4. MODIFICACION DE ENTIDADES
# ============================================================================

@mcp.tool()
def move_entity(handle: str, dx: float, dy: float, dz: float = 0) -> str:
    """Mueve una entidad por un vector de desplazamiento (dx, dy, dz)."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        ent.Move(pt(0, 0, 0), pt(dx, dy, dz))
        return f"Entidad {handle} movida ({dx}, {dy}, {dz})."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def copy_entity(handle: str, dx: float, dy: float, dz: float = 0) -> str:
    """Copia una entidad desplazandola por (dx, dy, dz)."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        new_ent = ent.Copy()
        new_ent.Move(pt(0, 0, 0), pt(dx, dy, dz))
        return f"Entidad copiada: Handle={new_ent.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def rotate_entity(handle: str, base_x: float, base_y: float, angle_deg: float) -> str:
    """Rota una entidad alrededor de un punto base. Angulo en grados."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        ent.Rotate(pt(base_x, base_y), deg2rad(angle_deg))
        return f"Entidad {handle} rotada {angle_deg} grados."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def scale_entity(handle: str, base_x: float, base_y: float, scale_factor: float) -> str:
    """Escala una entidad desde un punto base."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        ent.ScaleEntity(pt(base_x, base_y), float(scale_factor))
        return f"Entidad {handle} escalada x{scale_factor}."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def mirror_entity(handle: str, x1: float, y1: float, x2: float, y2: float, delete_original: bool = False) -> str:
    """Espeja una entidad respecto a una linea definida por dos puntos."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        mirrored = ent.Mirror(pt(x1, y1), pt(x2, y2))
        if delete_original:
            ent.Delete()
        return f"Entidad espejada: Handle={mirrored.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def offset_entity(handle: str, distance: float) -> str:
    """Crea un offset de una entidad (linea, circulo, arco, polilínea). Distancia positiva o negativa."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        result = ent.Offset(float(distance))
        handles = [obj.Handle for obj in result]
        return f"Offset creado: Handles={handles}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def erase_entity(handle: str) -> str:
    """Elimina una entidad por su handle."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        ent.Delete()
        return f"Entidad {handle} eliminada."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def erase_all() -> str:
    """Elimina TODAS las entidades del espacio activo. Usar con precaucion."""
    try:
        _, _, ms = get_space()
        count = 0
        for i in range(ms.Count - 1, -1, -1):
            ms.Item(i).Delete()
            count += 1
        return f"{count} entidades eliminadas."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def explode_entity(handle: str) -> str:
    """Explota una entidad compuesta (bloque, polilínea, hatch, etc.)."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        result = ent.Explode()
        handles = [obj.Handle for obj in result]
        return f"Entidad explotada en {len(handles)} partes: {handles}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def array_rectangular(handle: str, num_rows: int, num_cols: int, row_spacing: float, col_spacing: float) -> str:
    """Crea un patron rectangular de copias de una entidad."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        result = ent.ArrayRectangular(int(num_rows), int(num_cols), 1, float(row_spacing), float(col_spacing), 0)
        return f"Array rectangular creado: {num_rows}x{num_cols}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def array_polar(handle: str, center_x: float, center_y: float, num_copies: int, angle_deg: float = 360) -> str:
    """Crea un patron circular de copias de una entidad."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        result = ent.ArrayPolar(int(num_copies), deg2rad(angle_deg), pt(center_x, center_y))
        return f"Array polar creado: {num_copies} copias en {angle_deg} grados."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_entity_property(handle: str, property_name: str, value: str) -> str:
    """
    Establece una propiedad de una entidad.
    property_name: Layer, Color, Linetype, LineWeight, Visible, etc.
    value: el valor como string (se convierte automaticamente).
    """
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        # Intentar conversion a numero
        try:
            val = int(value)
        except ValueError:
            try:
                val = float(value)
            except ValueError:
                val = value
                if value.lower() == "true": val = True
                elif value.lower() == "false": val = False
        setattr(ent, property_name, val)
        return f"Propiedad {property_name}={val} establecida en {handle}."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def change_entity_layer(handle: str, layer_name: str) -> str:
    """Cambia la capa de una entidad."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        ent.Layer = layer_name
        return f"Entidad {handle} movida a capa '{layer_name}'."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def change_entity_color(handle: str, color: int) -> str:
    """Cambia el color de una entidad. 0=ByBlock, 1=Rojo, 2=Amarillo, 3=Verde, 4=Cyan, 5=Azul, 6=Magenta, 7=Blanco, 256=ByLayer."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        ent.Color = int(color)
        return f"Color de {handle} cambiado a {color}."
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 5. CONSULTA DE ENTIDADES
# ============================================================================

@mcp.tool()
def list_entities(layer_filter: str = "", type_filter: str = "", limit: int = 100) -> str:
    """
    Lista entidades en el espacio activo.
    layer_filter: filtrar por nombre de capa (vacio = todas).
    type_filter: filtrar por tipo (Line, Circle, Arc, etc.).
    limit: maximo de entidades a listar.
    """
    try:
        _, _, ms = get_space()
        results = []
        for i in range(ms.Count):
            if len(results) >= limit:
                break
            ent = ms.Item(i)
            if layer_filter and ent.Layer != layer_filter:
                continue
            name = ent.ObjectName.replace("AcDb", "")
            if type_filter and type_filter.lower() not in name.lower():
                continue
            results.append({"index": i, "handle": ent.Handle, "type": name, "layer": ent.Layer})
        return json.dumps({"count": ms.Count, "filtered": len(results), "entities": results}, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def get_entity_info(handle: str) -> str:
    """Obtiene informacion detallada de una entidad por su handle."""
    try:
        _, doc, _ = get_space()
        ent = doc.HandleToObject(handle)
        info = entity_to_dict(ent)
        # Bounding box
        try:
            min_pt, max_pt = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [0,0,0]), \
                             win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [0,0,0])
            ent.GetBoundingBox(min_pt, max_pt)
        except:
            pass
        return json.dumps(info, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def count_entities(layer_filter: str = "", type_filter: str = "") -> str:
    """Cuenta entidades en el espacio activo, opcionalmente filtradas por capa o tipo."""
    try:
        _, _, ms = get_space()
        total = ms.Count
        if not layer_filter and not type_filter:
            return json.dumps({"total": total})
        count = 0
        for i in range(total):
            ent = ms.Item(i)
            if layer_filter and ent.Layer != layer_filter:
                continue
            if type_filter and type_filter.lower() not in ent.ObjectName.lower():
                continue
            count += 1
        return json.dumps({"total": total, "filtered": count})
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def measure_distance(handle1: str, handle2: str) -> str:
    """Mide la distancia entre los puntos de insercion/centro de dos entidades."""
    try:
        _, doc, _ = get_space()
        e1 = doc.HandleToObject(handle1)
        e2 = doc.HandleToObject(handle2)
        # Intentar obtener punto representativo
        def get_point(e):
            for attr in ["Center", "InsertionPoint", "StartPoint"]:
                try: return list(getattr(e, attr))
                except: pass
            return None
        p1 = get_point(e1)
        p2 = get_point(e2)
        if not p1 or not p2:
            return "No se pudo obtener puntos de las entidades."
        dist = math.sqrt(sum((a-b)**2 for a,b in zip(p1,p2)))
        return json.dumps({"distance": dist, "point1": p1, "point2": p2})
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 6. CAPAS (LAYERS)
# ============================================================================

@mcp.tool()
def create_layer(name: str, color: int = 7, linetype: str = "Continuous", line_weight: int = -1) -> str:
    """
    Crea una nueva capa.
    color: codigo ACI (1=Rojo, 2=Amarillo, 3=Verde, 4=Cyan, 5=Azul, 6=Magenta, 7=Blanco).
    linetype: nombre del tipo de linea (debe estar cargado).
    line_weight: peso de linea en centesimas de mm (-1=Default, -2=ByBlock, -3=ByLayer).
    """
    try:
        _, doc = get_doc()
        layer = doc.Layers.Add(name)
        layer.Color = int(color)
        if linetype != "Continuous":
            try:
                layer.Linetype = linetype
            except:
                pass
        if line_weight != -1:
            layer.Lineweight = int(line_weight)
        return f"Capa '{name}' creada (color={color}, linetype={linetype})."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_active_layer(name: str) -> str:
    """Establece la capa activa."""
    try:
        _, doc = get_doc()
        doc.ActiveLayer = doc.Layers.Item(name)
        return f"Capa activa: '{name}'."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def list_layers() -> str:
    """Lista todas las capas con sus propiedades."""
    try:
        _, doc = get_doc()
        layers = []
        for i in range(doc.Layers.Count):
            ly = doc.Layers.Item(i)
            layers.append({
                "name": ly.Name,
                "color": ly.Color,
                "on": ly.LayerOn,
                "frozen": ly.Freeze,
                "locked": ly.Lock,
                "linetype": ly.Linetype,
                "plottable": ly.Plottable,
                "description": ly.Description if hasattr(ly, 'Description') else ""
            })
        return json.dumps(layers, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_layer_properties(name: str, color: int = None, on: bool = None, frozen: bool = None,
                         locked: bool = None, linetype: str = None, plottable: bool = None,
                         description: str = None) -> str:
    """Modifica propiedades de una capa existente. Solo se cambian los parametros proporcionados."""
    try:
        _, doc = get_doc()
        ly = doc.Layers.Item(name)
        if color is not None: ly.Color = int(color)
        if on is not None: ly.LayerOn = on
        if frozen is not None: ly.Freeze = frozen
        if locked is not None: ly.Lock = locked
        if linetype is not None: ly.Linetype = linetype
        if plottable is not None: ly.Plottable = plottable
        if description is not None and hasattr(ly, 'Description'): ly.Description = description
        return f"Propiedades de capa '{name}' actualizadas."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def delete_layer(name: str) -> str:
    """Elimina una capa (solo si esta vacia y no es la capa activa ni '0')."""
    try:
        _, doc = get_doc()
        ly = doc.Layers.Item(name)
        ly.Delete()
        return f"Capa '{name}' eliminada."
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 7. BLOQUES
# ============================================================================

@mcp.tool()
def insert_block(block_name: str, x: float, y: float, z: float = 0,
                 x_scale: float = 1, y_scale: float = 1, z_scale: float = 1,
                 rotation_deg: float = 0) -> str:
    """Inserta un bloque existente con escala independiente por eje."""
    try:
        _, _, ms = get_space()
        ref = ms.InsertBlock(pt(x, y, z), block_name, float(x_scale), float(y_scale), float(z_scale), deg2rad(rotation_deg))
        return f"Bloque '{block_name}' insertado: Handle={ref.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def list_blocks() -> str:
    """Lista todos los bloques definidos en el dibujo."""
    try:
        _, doc = get_doc()
        blocks = []
        for i in range(doc.Blocks.Count):
            blk = doc.Blocks.Item(i)
            blocks.append({
                "name": blk.Name,
                "count": blk.Count,
                "is_layout": blk.IsLayout,
                "is_xref": blk.IsXRef,
                "origin": list(blk.Origin) if hasattr(blk, 'Origin') else None
            })
        return json.dumps(blocks, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def create_block(name: str, base_x: float, base_y: float, handles: str) -> str:
    """
    Crea un bloque a partir de entidades existentes.
    handles: JSON array de handles ["handle1", "handle2", ...].
    """
    try:
        handle_list = json.loads(handles)
        _, doc, _ = get_space()
        block = doc.Blocks.Add(pt(base_x, base_y), name)
        # Copiar entidades al bloque (via SendCommand como workaround)
        # Metodo alternativo: crear entidades nuevas en el bloque
        # Por ahora, usamos CopyObjects
        objects = [doc.HandleToObject(h) for h in handle_list]
        obj_array = variant_obj_array(objects)
        doc.CopyObjects(obj_array, block)
        # Eliminar originales
        for obj in objects:
            obj.Delete()
        return f"Bloque '{name}' creado con {len(handle_list)} entidades."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def get_block_attributes(handle: str) -> str:
    """Obtiene los atributos de una referencia de bloque."""
    try:
        _, doc, _ = get_space()
        ref = doc.HandleToObject(handle)
        if not ref.HasAttributes:
            return "El bloque no tiene atributos."
        attrs = []
        for attr in ref.GetAttributes():
            attrs.append({"tag": attr.TagString, "value": attr.TextString, "prompt": attr.PromptString})
        return json.dumps(attrs, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_block_attribute(handle: str, tag: str, value: str) -> str:
    """Cambia el valor de un atributo en una referencia de bloque."""
    try:
        _, doc, _ = get_space()
        ref = doc.HandleToObject(handle)
        for attr in ref.GetAttributes():
            if attr.TagString.upper() == tag.upper():
                attr.TextString = value
                return f"Atributo '{tag}' cambiado a '{value}'."
        return f"Atributo '{tag}' no encontrado."
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 8. TEXTO Y ANOTACIONES
# ============================================================================

@mcp.tool()
def add_text(text: str, x: float, y: float, height: float, rotation_deg: float = 0) -> str:
    """Inserta texto de una linea."""
    try:
        _, _, ms = get_space()
        t = ms.AddText(text, pt(x, y), float(height))
        if rotation_deg:
            t.Rotation = deg2rad(rotation_deg)
        return f"Texto creado: Handle={t.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def add_mtext(text: str, x: float, y: float, width: float, height: float = 2.5) -> str:
    """
    Inserta texto multilinea (MText).
    width: ancho del cuadro de texto.
    height: altura del texto.
    Soporta codigos de formato: {\\b texto en negrita}, \\P = nueva linea.
    """
    try:
        _, _, ms = get_space()
        mt = ms.AddMText(pt(x, y), float(width), text)
        mt.Height = float(height)
        return f"MText creado: Handle={mt.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def add_leader(points: str, annotation_text: str = "") -> str:
    """
    Crea una linea de lider (flecha con texto).
    points: JSON [x1,y1,z1, x2,y2,z2, ...] - puntos del lider.
    """
    try:
        coords = json.loads(points)
        _, _, ms = get_space()
        # Crear MText para anotacion si hay texto
        annotation = None
        if annotation_text:
            last_x, last_y = coords[-3], coords[-2]
            annotation = ms.AddMText(pt(last_x, last_y), 20, annotation_text)
        leader = ms.AddLeader(pt_list(coords), annotation, 0)  # 0 = acLineWithArrow
        return f"Lider creado: Handle={leader.Handle}"
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 9. DIMENSIONES
# ============================================================================

@mcp.tool()
def dim_aligned(x1: float, y1: float, x2: float, y2: float, text_x: float, text_y: float) -> str:
    """Cota alineada entre dos puntos."""
    try:
        _, _, ms = get_space()
        d = ms.AddDimAligned(pt(x1, y1), pt(x2, y2), pt(text_x, text_y))
        return f"Cota alineada creada: Handle={d.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def dim_rotated(x1: float, y1: float, x2: float, y2: float, dim_line_y: float, rotation_deg: float = 0) -> str:
    """Cota rotada (horizontal/vertical). rotation_deg: 0=horizontal, 90=vertical."""
    try:
        _, _, ms = get_space()
        d = ms.AddDimRotated(pt(x1, y1), pt(x2, y2), pt((x1+x2)/2, dim_line_y), deg2rad(rotation_deg))
        return f"Cota rotada creada: Handle={d.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def dim_angular(vertex_x: float, vertex_y: float, x1: float, y1: float,
                x2: float, y2: float, text_x: float, text_y: float) -> str:
    """Cota angular entre dos lineas desde un vertice."""
    try:
        _, _, ms = get_space()
        d = ms.AddDimAngular(pt(vertex_x, vertex_y), pt(x1, y1), pt(x2, y2), pt(text_x, text_y))
        return f"Cota angular creada: Handle={d.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def dim_radial(cx: float, cy: float, chord_x: float, chord_y: float, leader_length: float) -> str:
    """Cota radial de un circulo o arco."""
    try:
        _, _, ms = get_space()
        d = ms.AddDimRadial(pt(cx, cy), pt(chord_x, chord_y), float(leader_length))
        return f"Cota radial creada: Handle={d.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def dim_diametric(chord_x1: float, chord_y1: float, chord_x2: float, chord_y2: float, leader_length: float) -> str:
    """Cota diametrica de un circulo."""
    try:
        _, _, ms = get_space()
        d = ms.AddDimDiametric(pt(chord_x1, chord_y1), pt(chord_x2, chord_y2), float(leader_length))
        return f"Cota diametrica creada: Handle={d.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def dim_ordinate(def_x: float, def_y: float, leader_x: float, leader_y: float, use_x_axis: bool = True) -> str:
    """Cota ordenada (muestra coordenada X o Y)."""
    try:
        _, _, ms = get_space()
        d = ms.AddDimOrdinate(pt(def_x, def_y), pt(leader_x, leader_y), int(use_x_axis))
        return f"Cota ordenada creada: Handle={d.Handle}"
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 10. HATCH (SOMBREADO)
# ============================================================================

@mcp.tool()
def add_hatch(pattern_name: str, boundary_handles: str, scale: float = 1.0,
              angle_deg: float = 0, pattern_type: int = 0) -> str:
    """
    Crea un sombreado.
    pattern_name: nombre del patron (ANSI31, SOLID, ANGLE, BRICK, etc.).
    boundary_handles: JSON array de handles que forman el contorno cerrado.
    pattern_type: 0=PreDefined, 1=UserDefined, 2=CustomDefined.
    """
    try:
        handle_list = json.loads(boundary_handles)
        _, doc, ms = get_space()
        hatch = ms.AddHatch(int(pattern_type), pattern_name, True)  # True = associative
        # Agregar contorno exterior
        boundary_objs = [doc.HandleToObject(h) for h in handle_list]
        obj_array = variant_obj_array(boundary_objs)
        hatch.AppendOuterLoop(obj_array)
        hatch.PatternScale = float(scale)
        hatch.PatternAngle = deg2rad(angle_deg)
        hatch.Evaluate()
        doc.Regen(1)  # acActiveViewport
        return f"Hatch '{pattern_name}' creado: Handle={hatch.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def add_hatch_inner_loop(hatch_handle: str, boundary_handles: str) -> str:
    """Agrega un contorno interior (isla) a un hatch existente."""
    try:
        handle_list = json.loads(boundary_handles)
        _, doc, _ = get_space()
        hatch = doc.HandleToObject(hatch_handle)
        boundary_objs = [doc.HandleToObject(h) for h in handle_list]
        obj_array = variant_obj_array(boundary_objs)
        hatch.AppendInnerLoop(obj_array)
        hatch.Evaluate()
        doc.Regen(1)
        return f"Loop interior agregado al hatch {hatch_handle}."
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 11. TABLAS
# ============================================================================

@mcp.tool()
def create_table(x: float, y: float, num_rows: int, num_cols: int,
                 row_height: float = 10, col_width: float = 30) -> str:
    """Crea una tabla vacia."""
    try:
        _, _, ms = get_space()
        tbl = ms.AddTable(pt(x, y), int(num_rows), int(num_cols), float(row_height), float(col_width))
        return f"Tabla {num_rows}x{num_cols} creada: Handle={tbl.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_table_text(handle: str, row: int, col: int, text: str) -> str:
    """Establece el texto de una celda en la tabla."""
    try:
        _, doc, _ = get_space()
        tbl = doc.HandleToObject(handle)
        tbl.SetText(int(row), int(col), text)
        return f"Celda ({row},{col}) = '{text}'."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def fill_table(handle: str, data: str) -> str:
    """
    Rellena una tabla con datos.
    data: JSON array 2D [["A1","B1"],["A2","B2"],...].
    Fila 0 = titulo, fila 1 = encabezados, fila 2+ = datos.
    """
    try:
        rows_data = json.loads(data)
        _, doc, _ = get_space()
        tbl = doc.HandleToObject(handle)
        for r, row in enumerate(rows_data):
            for c, val in enumerate(row):
                tbl.SetText(r, c, str(val))
        return f"Tabla rellenada: {len(rows_data)} filas."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def merge_table_cells(handle: str, min_row: int, max_row: int, min_col: int, max_col: int) -> str:
    """Fusiona celdas de una tabla."""
    try:
        _, doc, _ = get_space()
        tbl = doc.HandleToObject(handle)
        tbl.MergeCells(int(min_row), int(max_row), int(min_col), int(max_col))
        return f"Celdas fusionadas: ({min_row},{min_col}) a ({max_row},{max_col})."
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 12. LAYOUTS Y VIEWPORTS
# ============================================================================

@mcp.tool()
def list_layouts() -> str:
    """Lista todos los layouts del dibujo."""
    try:
        _, doc = get_doc()
        layouts = []
        for i in range(doc.Layouts.Count):
            ly = doc.Layouts.Item(i)
            layouts.append({"name": ly.Name, "tab_order": ly.TabOrder, "is_model": ly.Name == "Model"})
        return json.dumps(layouts, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def create_layout(name: str) -> str:
    """Crea un nuevo layout (pestana de Paper Space)."""
    try:
        _, doc = get_doc()
        layout = doc.Layouts.Add(name)
        return f"Layout '{name}' creado (TabOrder={layout.TabOrder})."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_active_layout(name: str) -> str:
    """Activa un layout por nombre."""
    try:
        _, doc = get_doc()
        doc.ActiveLayout = doc.Layouts.Item(name)
        return f"Layout activo: '{name}'."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def create_viewport(x: float, y: float, width: float, height: float, layout_name: str = "") -> str:
    """
    Crea un viewport en Paper Space.
    Si layout_name esta vacio, usa el layout activo.
    """
    try:
        _, doc = get_doc()
        if layout_name:
            doc.ActiveLayout = doc.Layouts.Item(layout_name)
        ps = doc.PaperSpace
        vp = ps.AddPViewport(pt(x, y), float(width), float(height))
        vp.Display(True)
        return f"Viewport creado: Handle={vp.Handle}"
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 13. VISTA Y ZOOM
# ============================================================================

@mcp.tool()
def zoom_extents() -> str:
    """Zoom para ver todo el dibujo."""
    try:
        acad = get_acad()
        acad.ZoomExtents()
        return "Zoom Extents aplicado."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def zoom_window(x1: float, y1: float, x2: float, y2: float) -> str:
    """Zoom a una ventana rectangular."""
    try:
        acad = get_acad()
        acad.ZoomWindow(pt(x1, y1), pt(x2, y2))
        return f"Zoom Window aplicado: ({x1},{y1}) a ({x2},{y2})."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def zoom_center(cx: float, cy: float, magnification: float) -> str:
    """Zoom centrado en un punto con magnificacion."""
    try:
        acad = get_acad()
        acad.ZoomCenter(pt(cx, cy), float(magnification))
        return f"Zoom Center en ({cx},{cy}) mag={magnification}."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def zoom_all() -> str:
    """Zoom para ver todos los limites del dibujo."""
    try:
        acad = get_acad()
        acad.ZoomAll()
        return "Zoom All aplicado."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def zoom_previous() -> str:
    """Regresa al zoom anterior."""
    try:
        acad = get_acad()
        acad.ZoomPrevious()
        return "Zoom Previous aplicado."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def zoom_scale(scale: float) -> str:
    """Zoom por factor de escala (1=actual, 2=doble, 0.5=mitad)."""
    try:
        acad = get_acad()
        acad.ZoomScaled(float(scale), 0)  # 0 = acZoomScaledAbsolute
        return f"Zoom Scale x{scale} aplicado."
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 14. ESTILOS (TEXT, DIM, LINETYPE)
# ============================================================================

@mcp.tool()
def create_text_style(name: str, font_name: str = "Arial", height: float = 0,
                      width_factor: float = 1.0, oblique_angle_deg: float = 0) -> str:
    """
    Crea un estilo de texto.
    height=0 permite altura variable al insertar.
    """
    try:
        _, doc = get_doc()
        style = doc.TextStyles.Add(name)
        style.fontFile = font_name
        style.Height = float(height)
        style.Width = float(width_factor)
        style.ObliqueAngle = deg2rad(oblique_angle_deg)
        return f"Estilo de texto '{name}' creado (font={font_name})."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_active_text_style(name: str) -> str:
    """Establece el estilo de texto activo."""
    try:
        _, doc = get_doc()
        doc.ActiveTextStyle = doc.TextStyles.Item(name)
        return f"Estilo de texto activo: '{name}'."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def list_text_styles() -> str:
    """Lista los estilos de texto disponibles."""
    try:
        _, doc = get_doc()
        styles = []
        for i in range(doc.TextStyles.Count):
            s = doc.TextStyles.Item(i)
            styles.append({"name": s.Name, "font": s.fontFile, "height": s.Height, "width": s.Width})
        return json.dumps(styles, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def create_dim_style(name: str, text_height: float = 2.5, arrow_size: float = 2.5,
                     dim_scale: float = 1.0) -> str:
    """Crea un estilo de dimension."""
    try:
        _, doc = get_doc()
        ds = doc.DimStyles.Add(name)
        doc.SetVariable("DIMTXT", float(text_height))
        doc.SetVariable("DIMASZ", float(arrow_size))
        doc.SetVariable("DIMSCALE", float(dim_scale))
        return f"Estilo de dimension '{name}' creado."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_active_dim_style(name: str) -> str:
    """Establece el estilo de dimension activo."""
    try:
        _, doc = get_doc()
        doc.ActiveDimStyle = doc.DimStyles.Item(name)
        return f"Estilo de dimension activo: '{name}'."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def load_linetype(name: str, filename: str = "acad.lin") -> str:
    """Carga un tipo de linea desde un archivo .lin. Ejemplos: DASHED, CENTER, PHANTOM, HIDDEN."""
    try:
        _, doc = get_doc()
        doc.Linetypes.Load(name, filename)
        return f"Tipo de linea '{name}' cargado desde {filename}."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def list_linetypes() -> str:
    """Lista todos los tipos de linea cargados."""
    try:
        _, doc = get_doc()
        lts = []
        for i in range(doc.Linetypes.Count):
            lt = doc.Linetypes.Item(i)
            lts.append({"name": lt.Name, "description": lt.Description})
        return json.dumps(lts, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_active_linetype(name: str) -> str:
    """Establece el tipo de linea activo para nuevas entidades."""
    try:
        _, doc = get_doc()
        doc.ActiveLinetype = doc.Linetypes.Item(name)
        return f"Tipo de linea activo: '{name}'."
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 15. UCS (SISTEMA DE COORDENADAS DE USUARIO)
# ============================================================================

@mcp.tool()
def create_ucs(name: str, origin_x: float, origin_y: float, origin_z: float,
               x_axis_x: float, x_axis_y: float, x_axis_z: float,
               y_axis_x: float, y_axis_y: float, y_axis_z: float) -> str:
    """Crea un sistema de coordenadas de usuario (UCS)."""
    try:
        _, doc = get_doc()
        ucs = doc.UserCoordinateSystems.Add(
            pt(origin_x, origin_y, origin_z),
            pt(x_axis_x, x_axis_y, x_axis_z),
            pt(y_axis_x, y_axis_y, y_axis_z),
            name
        )
        return f"UCS '{name}' creado."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_active_ucs(name: str) -> str:
    """Activa un UCS por nombre."""
    try:
        _, doc = get_doc()
        doc.ActiveUCS = doc.UserCoordinateSystems.Item(name)
        return f"UCS activo: '{name}'."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def list_ucs() -> str:
    """Lista todos los UCS definidos."""
    try:
        _, doc = get_doc()
        ucss = []
        for i in range(doc.UserCoordinateSystems.Count):
            u = doc.UserCoordinateSystems.Item(i)
            ucss.append({"name": u.Name, "origin": list(u.Origin)})
        return json.dumps(ucss, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 16. REFERENCIAS EXTERNAS (XREFS)
# ============================================================================

@mcp.tool()
def attach_xref(file_path: str, name: str, x: float = 0, y: float = 0, z: float = 0,
                scale: float = 1, rotation_deg: float = 0, overlay: bool = False) -> str:
    """
    Adjunta una referencia externa.
    overlay=True para overlay, False para attachment.
    """
    try:
        _, _, ms = get_space()
        ref = ms.AttachExternalReference(
            file_path, name, pt(x, y, z),
            float(scale), float(scale), float(scale),
            deg2rad(rotation_deg), overlay
        )
        return f"Xref '{name}' adjuntado: Handle={ref.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def detach_xref(block_name: str) -> str:
    """Separa (detach) una referencia externa."""
    try:
        _, doc = get_doc()
        blk = doc.Blocks.Item(block_name)
        blk.Detach()
        return f"Xref '{block_name}' separado."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def reload_xref(block_name: str) -> str:
    """Recarga una referencia externa."""
    try:
        _, doc = get_doc()
        blk = doc.Blocks.Item(block_name)
        blk.Reload()
        return f"Xref '{block_name}' recargado."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def bind_xref(block_name: str, insert_style: bool = False) -> str:
    """Incorpora una xref al dibujo. insert_style=True usa estilo Insert (sin prefijos)."""
    try:
        _, doc = get_doc()
        blk = doc.Blocks.Item(block_name)
        blk.Bind(insert_style)
        return f"Xref '{block_name}' incorporado al dibujo."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def list_xrefs() -> str:
    """Lista todas las referencias externas."""
    try:
        _, doc = get_doc()
        xrefs = []
        for i in range(doc.Blocks.Count):
            blk = doc.Blocks.Item(i)
            if blk.IsXRef:
                xrefs.append({"name": blk.Name, "path": blk.Path})
        return json.dumps(xrefs, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 17. GRUPOS
# ============================================================================

@mcp.tool()
def create_group(name: str, handles: str) -> str:
    """
    Crea un grupo con las entidades especificadas.
    handles: JSON array ["handle1", "handle2", ...].
    """
    try:
        handle_list = json.loads(handles)
        _, doc, _ = get_space()
        group = doc.Groups.Add(name)
        objects = [doc.HandleToObject(h) for h in handle_list]
        obj_array = variant_obj_array(objects)
        group.AppendItems(obj_array)
        return f"Grupo '{name}' creado con {len(handle_list)} entidades."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def list_groups() -> str:
    """Lista todos los grupos del dibujo."""
    try:
        _, doc = get_doc()
        groups = []
        for i in range(doc.Groups.Count):
            g = doc.Groups.Item(i)
            groups.append({"name": g.Name, "count": g.Count})
        return json.dumps(groups, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 18. SELECCION
# ============================================================================

@mcp.tool()
def select_by_filter(layer: str = "", entity_type: str = "", color: int = -1) -> str:
    """
    Selecciona entidades usando filtros DXF.
    Devuelve handles de las entidades que coinciden.
    layer: nombre de capa, entity_type: tipo (LINE, CIRCLE, ARC, etc.), color: codigo ACI.
    """
    try:
        _, doc, ms = get_space()
        # Crear selection set temporal
        ss_name = "_TEMP_FILTER_SS"
        try:
            doc.SelectionSets.Item(ss_name).Delete()
        except:
            pass
        ss = doc.SelectionSets.Add(ss_name)

        # Construir filtros
        filter_types = []
        filter_values = []
        if entity_type:
            filter_types.append(0)  # DXF 0 = entity type
            filter_values.append(entity_type.upper())
        if layer:
            filter_types.append(8)  # DXF 8 = layer
            filter_values.append(layer)
        if color >= 0:
            filter_types.append(62)  # DXF 62 = color
            filter_values.append(int(color))

        if filter_types:
            ft = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_I2, filter_types)
            fv = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_VARIANT, filter_values)
            ss.Select(5, None, None, ft, fv)  # 5 = acSelectionSetAll
        else:
            ss.Select(5)

        handles = [ss.Item(i).Handle for i in range(ss.Count)]
        count = ss.Count
        ss.Delete()
        return json.dumps({"count": count, "handles": handles[:200]})  # Limitar a 200
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 19. PLOTEO / IMPRESION
# ============================================================================

@mcp.tool()
def plot_to_pdf(output_path: str, layout_name: str = "", paper_size: str = "ISO A4 (210.00 x 297.00 MM)") -> str:
    """
    Plotea el layout actual (o especificado) a PDF.
    output_path: ruta completa del archivo PDF de salida.
    """
    try:
        _, doc = get_doc()
        if layout_name:
            doc.ActiveLayout = doc.Layouts.Item(layout_name)

        plot = doc.Plot
        layout = doc.ActiveLayout

        # Configurar para PDF
        doc.SetVariable("BACKGROUNDPLOT", 0)
        layout.ConfigName = "DWG To PDF.pc3"
        try:
            layout.CanonicalMediaName = paper_size
        except:
            pass
        layout.PlotType = 1  # acExtents
        layout.UseStandardScale = True
        layout.StandardScale = 0  # acScaleToFit

        plot.PlotToFile(output_path)
        return f"Ploteado a PDF: {output_path}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def plot_setup(layout_name: str = "", config_name: str = "", paper_size: str = "",
               plot_type: int = 1, scale_type: str = "fit") -> str:
    """
    Configura opciones de ploteo para un layout.
    plot_type: 0=LastScreen, 1=Extents, 2=Display, 3=View, 4=Window, 5=Layout.
    scale_type: 'fit' o un factor como '1:100'.
    """
    try:
        _, doc = get_doc()
        if layout_name:
            doc.ActiveLayout = doc.Layouts.Item(layout_name)
        layout = doc.ActiveLayout
        if config_name:
            layout.ConfigName = config_name
        if paper_size:
            layout.CanonicalMediaName = paper_size
        layout.PlotType = int(plot_type)
        if scale_type == "fit":
            layout.UseStandardScale = True
            layout.StandardScale = 0  # acScaleToFit
        return f"Configuracion de ploteo actualizada para '{layout.Name}'."
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 20. VARIABLES DE SISTEMA Y COMANDOS
# ============================================================================

@mcp.tool()
def get_variable(name: str) -> str:
    """Obtiene el valor de una variable de sistema de AutoCAD (OSMODE, CLAYER, DIMSCALE, etc.)."""
    try:
        _, doc = get_doc()
        val = doc.GetVariable(name)
        return json.dumps({"variable": name, "value": str(val)})
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_variable(name: str, value: str) -> str:
    """
    Establece una variable de sistema. El valor se convierte automaticamente.
    Ejemplos: OSMODE=0, FILEDIA=0, CLAYER=MyLayer, DIMSCALE=100.
    """
    try:
        _, doc = get_doc()
        # Intentar conversion
        try:
            val = int(value)
        except ValueError:
            try:
                val = float(value)
            except ValueError:
                val = value
        doc.SetVariable(name, val)
        return f"Variable {name} = {val}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def send_command(command: str) -> str:
    """
    Envia un comando a la linea de comandos de AutoCAD.
    Util para comandos sin equivalente COM (TRIM, EXTEND, FILLET, CHAMFER, OFFSET, etc.).
    IMPORTANTE: el comando debe terminar con \\n o espacio para confirmar.
    Ejemplo: 'FILLET R 5 \\n' o '(command "_.CIRCLE" "0,0" "10")\\n'
    """
    try:
        _, doc = get_doc()
        doc.SendCommand(command)
        return f"Comando enviado: {command.strip()}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def run_lisp(expression: str) -> str:
    """
    Ejecuta una expresion AutoLISP.
    Ejemplo: '(setq x 10)' o '(command "_.LINE" "0,0" "10,10" "")'
    """
    try:
        _, doc = get_doc()
        doc.SendCommand(f"({expression})\n" if not expression.startswith("(") else f"{expression}\n")
        return f"LISP ejecutado: {expression[:80]}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def run_script(script_path: str) -> str:
    """Ejecuta un archivo de script (.scr) de AutoCAD."""
    try:
        _, doc = get_doc()
        doc.SendCommand(f'(command "_.SCRIPT" "{script_path}")\n')
        return f"Script ejecutado: {script_path}"
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# 21. UTILIDADES
# ============================================================================

@mcp.tool()
def undo(count: int = 1) -> str:
    """Deshace las ultimas N operaciones."""
    try:
        _, doc = get_doc()
        for _ in range(count):
            doc.SendCommand("_.UNDO 1\n")
        return f"Undo x{count} aplicado."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def redo() -> str:
    """Rehace la ultima operacion deshecha."""
    try:
        _, doc = get_doc()
        doc.SendCommand("_.REDO\n")
        return "Redo aplicado."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def start_undo_mark() -> str:
    """Inicia una marca de undo (agrupa operaciones para deshacer de una vez)."""
    try:
        _, doc = get_doc()
        doc.StartUndoMark()
        return "Marca de undo iniciada."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def end_undo_mark() -> str:
    """Cierra la marca de undo actual."""
    try:
        _, doc = get_doc()
        doc.EndUndoMark()
        return "Marca de undo cerrada."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def purge_all() -> str:
    """Purga todos los objetos no utilizados (capas, bloques, estilos, etc.)."""
    try:
        _, doc = get_doc()
        doc.PurgeAll()
        return "Purge All completado."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def audit_drawing(fix: bool = True) -> str:
    """Audita el dibujo y opcionalmente corrige errores."""
    try:
        _, doc = get_doc()
        doc.AuditInfo(fix)
        return f"Auditoria completada (fix={fix})."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def regen() -> str:
    """Regenera el dibujo (actualiza la visualizacion)."""
    try:
        _, doc = get_doc()
        doc.Regen(1)  # acActiveViewport
        return "Regeneracion completada."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def get_drawing_info() -> str:
    """Obtiene informacion completa del dibujo actual."""
    try:
        acad, doc = get_doc()
        info = {
            "name": doc.Name,
            "path": doc.FullName,
            "saved": doc.Saved,
            "read_only": doc.ReadOnly,
            "active_layer": doc.ActiveLayer.Name,
            "active_layout": doc.ActiveLayout.Name,
            "active_space": "Model" if doc.ActiveSpace == 1 else "Paper",
            "units": doc.GetVariable("LUNITS"),
            "limits_min": list(doc.GetVariable("LIMMIN")),
            "limits_max": list(doc.GetVariable("LIMMAX")),
            "entity_count_model": doc.ModelSpace.Count,
            "layer_count": doc.Layers.Count,
            "block_count": doc.Blocks.Count,
            "autocad_version": acad.Version
        }
        summary = doc.SummaryInfo
        try:
            info["author"] = summary.Author
            info["comments"] = summary.Comments
            info["title"] = summary.Title
        except:
            pass
        return json.dumps(info, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_drawing_limits(min_x: float, min_y: float, max_x: float, max_y: float) -> str:
    """Establece los limites del dibujo."""
    try:
        _, doc = get_doc()
        doc.SetVariable("LIMMIN", pt(min_x, min_y))
        doc.SetVariable("LIMMAX", pt(max_x, max_y))
        return f"Limites: ({min_x},{min_y}) a ({max_x},{max_y})."
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_insertion_units(units: int) -> str:
    """
    Establece las unidades de insercion.
    0=Sin unidades, 1=Pulgadas, 2=Pies, 3=Millas, 4=Milimetros,
    5=Centimetros, 6=Metros, 7=Kilometros, 8=Micropulgadas,
    9=Mils, 10=Yardas, 11=Angstroms, 12=Nanometros, 13=Micrones,
    14=Decimetros, 15=Decametros, 16=Hectometros.
    """
    try:
        _, doc = get_doc()
        doc.SetVariable("INSUNITS", int(units))
        return f"Unidades de insercion: {units}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def import_file(file_path: str, format: str = "DXF") -> str:
    """Importa un archivo al dibujo. Formatos soportados: DXF, SAT, WMF, etc."""
    try:
        _, doc = get_doc()
        doc.Import(file_path, pt(0, 0), 1.0)
        return f"Archivo importado: {file_path}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def add_raster_image(file_path: str, x: float, y: float, scale: float = 1.0, rotation_deg: float = 0) -> str:
    """Inserta una imagen raster (BMP, JPG, PNG, TIFF) en el dibujo."""
    try:
        _, _, ms = get_space()
        img = ms.AddRaster(file_path, pt(x, y), float(scale), deg2rad(rotation_deg))
        return f"Imagen insertada: Handle={img.Handle}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def wblock(output_path: str, handles: str = "") -> str:
    """
    Exporta entidades a un nuevo archivo DWG (Write Block).
    handles: JSON array de handles. Si vacio, exporta todo el dibujo.
    """
    try:
        _, doc, _ = get_space()
        if handles:
            handle_list = json.loads(handles)
            objects = [doc.HandleToObject(h) for h in handle_list]
            # Usar selection set para wblock
            ss_name = "_WBLOCK_SS"
            try:
                doc.SelectionSets.Item(ss_name).Delete()
            except:
                pass
            ss = doc.SelectionSets.Add(ss_name)
            obj_array = variant_obj_array(objects)
            ss.AddItems(obj_array)
            doc.WBlock(output_path, ss_name)
            ss.Delete()
        else:
            doc.WBlock(output_path, "*")
        return f"WBlock guardado en: {output_path}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def post_command(command: str) -> str:
    """
    Envia un comando de forma asincrona (PostCommand).
    Similar a SendCommand pero no espera a que termine.
    Util para comandos interactivos.
    """
    try:
        _, doc = get_doc()
        doc.PostCommand(command)
        return f"PostCommand enviado: {command.strip()}"
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def get_summary_info() -> str:
    """Obtiene las propiedades del resumen del dibujo (autor, titulo, comentarios, etc.)."""
    try:
        _, doc = get_doc()
        si = doc.SummaryInfo
        info = {}
        for prop in ["Author", "Comments", "HyperlinkBase", "Keywords", "LastSavedBy",
                      "RevisionNumber", "Subject", "Title"]:
            try:
                info[prop] = getattr(si, prop)
            except:
                pass
        return json.dumps(info, ensure_ascii=False)
    except Exception as e:
        return f"Error: {e}"

@mcp.tool()
def set_summary_info(title: str = "", author: str = "", subject: str = "",
                     keywords: str = "", comments: str = "") -> str:
    """Establece las propiedades del resumen del dibujo."""
    try:
        _, doc = get_doc()
        si = doc.SummaryInfo
        if title: si.Title = title
        if author: si.Author = author
        if subject: si.Subject = subject
        if keywords: si.Keywords = keywords
        if comments: si.Comments = comments
        return "Propiedades de resumen actualizadas."
    except Exception as e:
        return f"Error: {e}"


# ============================================================================
# ENTRY POINT
# ============================================================================

if __name__ == "__main__":
    mcp.run()
