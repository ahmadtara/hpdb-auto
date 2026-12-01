
import streamlit as st
import zipfile
import os
import tempfile
import math
from xml.etree import ElementTree as ET
import ezdxf
from pyproj import Transformer

# ============================================================
# KONFIGURASI KOORDINAT
# ============================================================

transformer = Transformer.from_crs(
    "EPSG:4326",
    "EPSG:32760",
    always_xy=True
)

TARGET_FOLDERS = {
    "FDT",
    "NEW POLE 7-4",
    "NEW POLE 9-4",
    "EXISTING POLE EMR 7-4",
    "EXISTING POLE EMR 7-3",
    "EXISTING POLE EMR 9-4",
    "CABLE",
    "JOINT CLOSURE",
    "SLACK HANGER",
    "JALAN"
}

FOLDER_LAYER = {
    "FDT": "FDT",
    "NEW POLE 7-4": "NEW POLE 7M 2.5INCH",
    "NEW POLE 9-4": "NEW POLE 9M 4INCH",
    "EXISTING POLE EMR 7-4": "EXT POLE",
    "EXISTING POLE EMR 7-3": "EXT POLE",
    "EXISTING POLE EMR 9-4": "EXT POLE",
    "CABLE": "FO 24 CORE",
    "JOINT CLOSURE": "CLOSURE",
    "SLACK HANGER": "COIL",
    "JALAN": "JALAN"
}

# DXF unit code -> meter
UNIT_TO_METRE = {
    0: None,
    1: 0.0254,
    2: 0.3048,
    3: 1609.344,
    4: 0.001,
    5: 0.01,
    6: 1.0,
    7: 1000.0,
    8: 2.54e-8,
    9: 2.54e-5,
    10: 0.9144,
    11: 1e-10,
    12: 1e-9,
    13: 1e-6,
    14: 0.1,
    15: 10.0,
    16: 100.0,
    17: 1e9,
    18: 1.495978707e11,
    19: 9.460730472e15,
    20: 3.085677581e16
}


# ============================================================
# KONVERSI SATUAN DXF
# ============================================================

def dxf_unit_factor(doc, manual_factor=None):

    if manual_factor is not None:
        return float(manual_factor)

    code = int(doc.header.get("$INSUNITS", 0) or 0)

    factor = UNIT_TO_METRE.get(code)

    if factor is None:
        raise ValueError(
            "Satuan DXF tidak terdefinisi ($INSUNITS=0). "
            "Silakan pilih satuan DXF secara manual."
        )

    return factor


# ============================================================
# MEMBACA KMZ
# ============================================================

def kmz_to_kml(kmz_file, extract_dir):

    with zipfile.ZipFile(kmz_file, "r") as zf:

        candidates = [
            n for n in zf.namelist()
            if n.lower().endswith(".kml")
        ]

        if not candidates:
            raise ValueError("KMZ tidak berisi file KML.")

        chosen = next(
            (
                n for n in candidates
                if os.path.basename(n).lower() == "doc.kml"
            ),
            candidates[0]
        )

        zf.extract(chosen, extract_dir)

        return os.path.join(extract_dir, chosen)


def parse_kml(kml_path):

    ns = {
        "kml": "http://www.opengis.net/kml/2.2"
    }

    root = ET.parse(kml_path).getroot()

    items = []

    def walk(node, inherited_folder=None):

        tag = node.tag.split("}")[-1]

        folder = inherited_folder

        if tag == "Folder":

            nm = node.find("kml:name", ns)

            if nm is not None and nm.text:
                folder = nm.text.strip().upper()

        if tag == "Placemark":

            if folder not in TARGET_FOLDERS:
                return

            nm = node.find("kml:name", ns)

            name = (
                nm.text.strip()
                if nm is not None and nm.text
                else ""
            )

            point = node.find(
                ".//kml:Point/kml:coordinates",
                ns
            )

            if point is not None and point.text:

                p = point.text.strip().split()[0].split(",")

                items.append({
                    "type": "point",
                    "name": name,
                    "latitude": float(p[1]),
                    "longitude": float(p[0]),
                    "folder": folder
                })

                return

            line = node.find(
                ".//kml:LineString/kml:coordinates",
                ns
            )

            poly = node.find(
                ".//kml:Polygon//kml:coordinates",
                ns
            )

            coord_tag = line if line is not None else poly

            if coord_tag is not None and coord_tag.text:

                coords = []

                for raw in coord_tag.text.strip().split():

                    p = raw.split(",")

                    coords.append((
                        float(p[1]),
                        float(p[0])
                    ))

                items.append({
                    "type": "path",
                    "name": name,
                    "coords": coords,
                    "folder": folder
                })

            return

        for child in list(node):
            walk(child, folder)

    walk(root)

    return items


# ============================================================
# KLASIFIKASI OBJEK KMZ
# ============================================================

def classify_items(items):

    result = {
        "FDT": [],
        "NEW_POLE_74": [],
        "NEW_POLE_94": [],
        "EXISTING_POLE": [],
        "CABLE": [],
        "CLOSURE": [],
        "COIL": [],
        "JALAN": []
    }

    for item in items:

        f = item["folder"]

        if f == "FDT":
            result["FDT"].append(item)

        elif f == "NEW POLE 7-4":
            result["NEW_POLE_74"].append(item)

        elif f == "NEW POLE 9-4":
            result["NEW_POLE_94"].append(item)

        elif f.startswith("EXISTING POLE"):
            result["EXISTING_POLE"].append(item)

        elif f == "CABLE":
            result["CABLE"].append(item)

        elif f == "JOINT CLOSURE":
            result["CLOSURE"].append(item)

        elif f == "SLACK HANGER":
            result["COIL"].append(item)

        elif f == "JALAN":
            result["JALAN"].append(item)

    return result


def latlon_xy(lat, lon):
    return transformer.transform(lon, lat)


# ============================================================
# LAYER DXF
# ============================================================

def ensure_layer(doc, name, color=7):

    if name not in doc.layers:

        doc.layers.new(
            name,
            dxfattribs={"color": color}
        )


def clear_layer_entities(doc, layer_name):

    for entity in list(doc.modelspace()):

        if entity.dxf.layer.upper() == layer_name.upper():

            doc.modelspace().delete_entity(entity)


# ============================================================
# MEMBACA TRase FO DARI DXF TEMPLATE
# ============================================================

def extract_dxf_paths(doc, layer_names):

    wanted = {
        x.strip().upper()
        for x in layer_names
        if x.strip()
    }

    paths = []

    for ent in doc.modelspace():

        if ent.dxf.layer.upper() not in wanted:
            continue

        pts = []

        if ent.dxftype() == "LWPOLYLINE":

            pts = [
                (float(p[0]), float(p[1]))
                for p in ent.get_points()
            ]

            if ent.closed and len(pts) > 2:
                pts.append(pts[0])

        elif ent.dxftype() == "POLYLINE":

            pts = [
                (
                    float(v.dxf.location.x),
                    float(v.dxf.location.y)
                )
                for v in ent.vertices
            ]

            if ent.is_closed and len(pts) > 2:
                pts.append(pts[0])

        elif ent.dxftype() == "LINE":

            pts = [
                (
                    float(ent.dxf.start.x),
                    float(ent.dxf.start.y)
                ),
                (
                    float(ent.dxf.end.x),
                    float(ent.dxf.end.y)
                )
            ]

        if len(pts) >= 2:

            paths.append({
                "type": "path",
                "name": ent.dxf.layer,
                "xy_path": pts,
                "handle": ent.dxf.handle
            })

    return paths


# ============================================================
# MEMBACA INSERT TIANG DARI TEMPLATE
# ============================================================

def extract_template_poles(doc, layer_names):

    wanted = {
        x.strip().upper()
        for x in layer_names
        if x.strip()
    }

    poles = []

    for ent in doc.modelspace().query("INSERT"):

        if ent.dxf.layer.upper() in wanted:

            poles.append({
                "type": "point",
                "name": ent.dxf.name,
                "layer": ent.dxf.layer,
                "handle": ent.dxf.handle,
                "xy": (
                    float(ent.dxf.insert.x),
                    float(ent.dxf.insert.y)
                )
            })

    return poles


# ============================================================
# GEOMETRI TRase
# ============================================================

def normalize_angle(angle):

    while angle > 180:
        angle -= 360

    while angle < -180:
        angle += 360

    if angle > 90:
        angle -= 180

    if angle < -90:
        angle += 180

    return angle


def _make_chain(points):

    clean = []

    for p in points:

        p = (
            float(p[0]),
            float(p[1])
        )

        if (
            not clean
            or math.dist(clean[-1], p) > 1e-8
        ):
            clean.append(p)

    if len(clean) < 2:
        return None

    cumulative = [0.0]

    for a, b in zip(clean, clean[1:]):

        cumulative.append(
            cumulative[-1] + math.dist(a, b)
        )

    return clean, cumulative


def _project_to_route(x, y, points, cumulative):

    best = (
        float("inf"),
        None,
        None
    )

    for i, (a, b) in enumerate(
        zip(points, points[1:])
    ):

        vx = b[0] - a[0]
        vy = b[1] - a[1]

        seg2 = vx * vx + vy * vy

        if seg2 <= 1e-12:
            continue

        t = (
            (x - a[0]) * vx
            + (y - a[1]) * vy
        ) / seg2

        t = max(0.0, min(1.0, t))

        q = (
            a[0] + t * vx,
            a[1] + t * vy
        )

        distance = math.hypot(
            x - q[0],
            y - q[1]
        )

        chainage = (
            cumulative[i]
            + t * math.sqrt(seg2)
        )

        if distance < best[0]:

            best = (
                distance,
                chainage,
                q
            )

    return best


def _point_at_chainage(points, cumulative, target):

    target = max(
        0.0,
        min(float(target), cumulative[-1])
    )

    for i, (a, b) in enumerate(
        zip(points, points[1:])
    ):

        seg = cumulative[i + 1] - cumulative[i]

        if seg <= 1e-9:
            continue

        if (
            target <= cumulative[i + 1]
            or i == len(points) - 2
        ):

            t = (
                target - cumulative[i]
            ) / seg

            t = max(0.0, min(1.0, t))

            xy = (
                a[0] + t * (b[0] - a[0]),
                a[1] + t * (b[1] - a[1])
            )

            angle = normalize_angle(
                math.degrees(
                    math.atan2(
                        b[1] - a[1],
                        b[0] - a[0]
                    )
                )
            )

            return xy, angle

    return points[-1], 0.0


# ============================================================
# HITUNG JARAK ANTARTIANG MENGIKUTI TRase FO
# ============================================================

def add_distance_labels_routewise(
    msp,
    poles,
    routes,
    layer_name="JARAK",
    height=2.0,
    offset=2.5,
    decimals=1,
    add_connector=False,
    suffix="m",
    unit_to_meter=1.0,
    max_snap_distance=30.0
):

    """
    Pengukuran berdasarkan chainage trase FO.

    Bukan jarak Euclidean antartiang.

    1. Setiap tiang diproyeksikan ke trase.
    2. Tiang dipasangkan ke entity trase terdekat.
    3. Tiang diurutkan berdasarkan chainage.
    4. Jarak dihitung dari selisih chainage.
    5. Label ditempatkan di tengah jalur.
    """

    ensure_layer(msp.doc, layer_name)

    route_data = []

    for route in routes:

        built = _make_chain(
            route.get("xy_path", [])
        )

        if built:

            pts, cumulative = built

            route_data.append({
                "points": pts,
                "cum": cumulative,
                "name": route.get("name", "FO")
            })

    if not route_data:

        return [], poles, {
            "route_count": 0,
            "unassigned": poles,
            "route_stats": []
        }

    assigned = {
        i: []
        for i in range(len(route_data))
    }

    unassigned = []

    # Pasangkan setiap tiang ke trase terdekat.
    for pole in poles:

        x, y = pole["xy"]

        candidates = []

        for ri, route in enumerate(route_data):

            dist, chain, projection = _project_to_route(
                x,
                y,
                route["points"],
                route["cum"]
            )

            if chain is not None:

                candidates.append((
                    dist,
                    ri,
                    chain,
                    projection
                ))

        if not candidates:

            unassigned.append(pole)
            continue

        dist, ri, chain, projection = min(
            candidates,
            key=lambda v: v[0]
        )

        if dist > max_snap_distance:

            unassigned.append(pole)
            continue

        assigned[ri].append({
            "chain": chain,
            "pole": pole,
            "snap": dist
        })

    labels = []
    route_stats = []

    # Proses setiap entity trase secara terpisah.
    for ri, items in assigned.items():

        items.sort(
            key=lambda v: v["chain"]
        )

        unique = []

        for item in items:

            if (
                unique
                and math.dist(
                    item["pole"]["xy"],
                    unique[-1]["pole"]["xy"]
                ) < 0.01
            ):
                continue

            unique.append(item)

        route = route_data[ri]

        made = 0

        for first, second in zip(
            unique,
            unique[1:]
        ):

            route_distance = max(
                0.0,
                second["chain"] - first["chain"]
            )

            distance_m = (
                route_distance * unit_to_meter
            )

            if distance_m < 0.05:
                continue

            midpoint_chainage = (
                first["chain"] + second["chain"]
            ) / 2.0

            (mx, my), angle = _point_at_chainage(
                route["points"],
                route["cum"],
                midpoint_chainage
            )

            # Offset tegak lurus terhadap arah trase.
            offset_drawing = (
                offset / unit_to_meter
            )

            rad = math.radians(angle + 90.0)

            tx = (
                mx
                + offset_drawing * math.cos(rad)
            )

            ty = (
                my
                + offset_drawing * math.sin(rad)
            )

            value = (
                f"{distance_m:.{decimals}f}{suffix}"
            )

            msp.add_text(
                value,
                dxfattribs={
                    "layer": layer_name,
                    "height": height / unit_to_meter,
                    "rotation": angle,
                    "insert": (tx, ty),
                    "color": 7
                }
            )

            if add_connector:

                msp.add_line(
                    (mx, my),
                    (tx, ty),
                    dxfattribs={
                        "layer": layer_name,
                        "color": 7
                    }
                )

            labels.append({
                "jalur": route["name"],
                "tiang_awal": first["pole"].get("name", ""),
                "layer_awal": first["pole"].get("layer", ""),
                "tiang_akhir": second["pole"].get("name", ""),
                "layer_akhir": second["pole"].get("layer", ""),
                "jarak_trase_m": round(distance_m, 2),
                "snap_awal_m": round(
                    first["snap"] * unit_to_meter,
                    2
                ),
                "snap_akhir_m": round(
                    second["snap"] * unit_to_meter,
                    2
                ),
                "label": value
            })

            made += 1

        route_stats.append({
            "jalur": route["name"],
            "jumlah_tiang": len(unique),
            "jumlah_label": made,
            "panjang_entity_m": round(
                route["cum"][-1] * unit_to_meter,
                2
            )
        })

    return labels, poles, {
        "route_count": len(route_data),
        "unassigned": unassigned,
        "route_stats": route_stats
    }


# ============================================================
# SUDUT TIANG MENGIKUTI JALAN
# ============================================================

def nearest_road_angle(x, y, roads):

    best_dist = float("inf")
    best_angle = 0.0

    for road in roads:

        pts = road.get("xy_path", [])

        for (x1, y1), (x2, y2) in zip(
            pts,
            pts[1:]
        ):

            vx = x2 - x1
            vy = y2 - y1

            n = vx * vx + vy * vy

            if n <= 1e-12:
                continue

            t = (
                (x - x1) * vx
                + (y - y1) * vy
            ) / n

            t = max(0.0, min(1.0, t))

            qx = x1 + t * vx
            qy = y1 + t * vy

            d = (
                (qx - x) ** 2
                + (qy - y) ** 2
            )

            if d < best_dist:

                best_dist = d

                best_angle = math.degrees(
                    math.atan2(vy, vx)
                )

    return best_angle


# ============================================================
# INSERT SIMBOL
# ============================================================

def insert_point_symbol(
    msp,
    layer,
    block_name,
    x,
    y,
    scale=1.0,
    label="",
    text_height=2.5,
    angle=0
):

    if block_name and block_name in msp.doc.blocks:

        msp.add_blockref(
            block_name,
            (x, y),
            dxfattribs={
                "layer": layer,
                "xscale": scale,
                "yscale": scale,
                "zscale": scale
            }
        )

    else:

        msp.add_circle(
            (x, y),
            radius=2,
            dxfattribs={
                "layer": layer
            }
        )

    if label:

        msp.add_text(
            label,
            dxfattribs={
                "layer": layer,
                "height": text_height,
                "insert": (x, y),
                "rotation": angle
            }
        )


# ============================================================
# IMPORT OBJEK KMZ KE DXF
# ============================================================

def draw_imported_items(
    classified,
    doc,
    shift_x=0,
    shift_y=0,
    center_import=False,
    insert_symbols=True
):

    msp = doc.modelspace()

    all_xy = []

    for group in classified.values():

        for obj in group:

            if obj["type"] == "point":

                all_xy.append(
                    latlon_xy(
                        obj["latitude"],
                        obj["longitude"]
                    )
                )

            else:

                all_xy.extend(
                    latlon_xy(lat, lon)
                    for lat, lon in obj["coords"]
                )

    if not all_xy:
        return [], []

    center_x = 0.0
    center_y = 0.0

    if center_import:

        center_x = (
            sum(p[0] for p in all_xy)
            / len(all_xy)
        )

        center_y = (
            sum(p[1] for p in all_xy)
            / len(all_xy)
        )

    # Proyeksi dan offset KMZ.
    for group in classified.values():

        for obj in group:

            if obj["type"] == "point":

                x, y = latlon_xy(
                    obj["latitude"],
                    obj["longitude"]
                )

                obj["xy"] = (
                    x - center_x + shift_x,
                    y - center_y + shift_y
                )

            else:

                obj["xy_path"] = [
                    (
                        x - center_x + shift_x,
                        y - center_y + shift_y
                    )
                    for x, y in [
                        latlon_xy(lat, lon)
                        for lat, lon in obj["coords"]
                    ]
                ]

    poles = []

    roads = classified.get("JALAN", [])

    for key, group in classified.items():

        for obj in group:

            layer = FOLDER_LAYER.get(
                obj["folder"],
                key
            )

            ensure_layer(doc, layer)

            if obj["type"] == "path":

                msp.add_lwpolyline(
                    obj["xy_path"],
                    dxfattribs={
                        "layer": layer
                    }
                )

                continue

            x, y = obj["xy"]

            block = None
            scale = 1.0

            if key == "FDT":
                block, scale = "FDT", 0.0025

            elif key == "NEW_POLE_74":
                block = "7M POLE"

            elif key == "NEW_POLE_94":
                block = "np9"

            elif key == "EXISTING_POLE":
                block = "ep"

            elif key == "CLOSURE":
                block, scale = "CLOSURE", 0.003

            elif key == "COIL":
                block, scale = "COIL", 0.003

            if insert_symbols:

                insert_point_symbol(
                    msp,
                    layer,
                    block,
                    x,
                    y,
                    scale,
                    obj.get("name", ""),
                    2.5,
                    nearest_road_angle(x, y, roads)
                )

            if key in (
                "NEW_POLE_74",
                "NEW_POLE_94",
                "EXISTING_POLE"
            ):

                poles.append(obj)

    return [], poles


# ============================================================
# APLIKASI UTAMA
# ============================================================

def run_sf():

    st.title(
        "🏗️ KMZ ➝ DXF Fiber Toolkit | Jarak Tiang Otomatis"
    )

    st.caption(
        "Pengukuran jarak mengikuti trase FO pada template DXF."
    )

    c1, c2 = st.columns(2)

    with c1:

        kmz = st.file_uploader(
            "Upload KMZ",
            type=["kmz"]
        )

    with c2:

        template = st.file_uploader(
            "Upload Template / Drawing DXF",
            type=["dxf"]
        )

    # --------------------------------------------------------
    # KOORDINAT KMZ
    # --------------------------------------------------------

    st.subheader("Pengaturan koordinat KMZ")

    a, b, c = st.columns(3)

    with a:

        center = st.checkbox(
            "Center hasil KMZ ke sekitar 0,0",
            value=False
        )

    with b:

        shift_x = st.number_input(
            "Offset X KMZ (meter)",
            value=0.0,
            step=1.0
        )

    with c:

        shift_y = st.number_input(
            "Offset Y KMZ (meter)",
            value=0.0,
            step=1.0
        )

    st.info(
        "Center dan Offset hanya memengaruhi objek KMZ. "
        "Untuk tiang dan jalur yang sudah ada di template, "
        "biarkan Center OFF dan Offset X/Y = 0."
    )

    # --------------------------------------------------------
    # PENGATURAN JARAK
    # --------------------------------------------------------

    st.subheader("Pengaturan jarak")

    enable_distance = st.checkbox(
        "Buat jarak otomatis antar tiang",
        value=True
    )

    d1, d2, d3, d4 = st.columns(4)

    with d1:

        label_layer = st.text_input(
            "Layer label jarak",
            value="JARAK"
        )

    with d2:

        text_height = st.number_input(
            "Tinggi teks (meter)",
            min_value=0.1,
            value=2.0,
            step=0.2
        )

    with d3:

        label_offset = st.number_input(
            "Offset label (meter)",
            min_value=0.0,
            value=2.5,
            step=0.5
        )

    with d4:

        decimals = st.selectbox(
            "Desimal jarak",
            [0, 1, 2],
            index=1
        )

    add_line = st.checkbox(
        "Tambahkan leader kecil",
        value=False
    )

    clear_old = st.checkbox(
        "Hapus label lama pada layer jarak",
        value=True
    )

    insert_symbols = st.checkbox(
        "Insert simbol objek KMZ ke template",
        value=True
    )

    # --------------------------------------------------------
    # SUMBER TIANG
    # --------------------------------------------------------

    distance_source = st.selectbox(
        "Sumber tiang pengukuran",
        [
            "Pole INSERT yang sudah ada di DXF template",
            "Pole dari KMZ yang di-upload"
        ],
        index=0
    )

    existing_pole_layers = st.text_input(
        "Layer pole template (pisahkan dengan koma)",
        value=(
            "NEW_POLE_7_2.5,"
            "NEW_POLE_7_3,"
            "NEW_POLE_7_4,"
            "NEW_POLE_9_4,"
            "NEW_POLE_DISTRIBUSI_7M,"
            "EXT_POLE,"
            "Existing_Pole"
        )
    )

    route_layers = st.text_input(
        "Layer jalur FO template",
        value="FO 24 CORE"
    )

    snap_tolerance = st.number_input(
        "Toleransi tiang ke garis FO (meter)",
        min_value=0.5,
        value=30.0,
        step=1.0,
        help=(
            "Tiang di luar toleransi tidak dipasangkan "
            "ke trase FO."
        )
    )

    unit_choice = st.selectbox(
        "Satuan koordinat DXF",
        [
            "Otomatis dari DXF",
            "Meter",
            "Millimeter",
            "Centimeter",
            "Feet",
            "Inch"
        ]
    )

    manual_units = {
        "Meter": 1.0,
        "Millimeter": 0.001,
        "Centimeter": 0.01,
        "Feet": 0.3048,
        "Inch": 0.0254
    }

    st.caption(
        "Jarak dihitung dari selisih chainage posisi proyeksi "
        "dua tiang pada garis FO. Label ditempatkan di tengah "
        "trase dan mengikuti arah jalur."
    )

    # --------------------------------------------------------
    # GENERATE
    # --------------------------------------------------------

    if template and st.button(
        "🚀 GENERATE DXF JARAK TIANG",
        type="primary",
        use_container_width=True
    ):

        try:

            with tempfile.TemporaryDirectory() as tmp:

                dxf_path = os.path.join(
                    tmp,
                    "template.dxf"
                )

                with open(dxf_path, "wb") as f:
                    f.write(template.getvalue())

                # Baca KMZ jika tersedia.
                items = []

                if kmz is not None:

                    kmz_path = os.path.join(
                        tmp,
                        "upload.kmz"
                    )

                    with open(kmz_path, "wb") as f:
                        f.write(kmz.getvalue())

                    kml_path = kmz_to_kml(
                        kmz_path,
                        tmp
                    )

                    items = parse_kml(kml_path)

                classified = classify_items(items)

                doc = ezdxf.readfile(dxf_path)

                # Faktor konversi satuan.
                factor_override = (
                    None
                    if unit_choice == "Otomatis dari DXF"
                    else manual_units[unit_choice]
                )

                factor = dxf_unit_factor(
                    doc,
                    factor_override
                )

                insunits = int(
                    doc.header.get("$INSUNITS", 0) or 0
                )

                # Hapus label lama jika dipilih.
                if enable_distance and clear_old:

                    clear_layer_entities(
                        doc,
                        label_layer
                    )

                # Import KMZ ke drawing.
                _, kmz_poles = draw_imported_items(
                    classified,
                    doc,
                    shift_x,
                    shift_y,
                    center,
                    insert_symbols
                )

                distance_rows = []

                diagnostic = {
                    "route_count": 0,
                    "unassigned": [],
                    "route_stats": []
                }

                source_poles = []

                if enable_distance:

                    if (
                        distance_source
                        == "Pole INSERT yang sudah ada di DXF template"
                    ):

                        # Tiang berasal dari INSERT template.
                        pole_layers = [
                            x.strip()
                            for x in existing_pole_layers.split(",")
                            if x.strip()
                        ]

                        source_poles = extract_template_poles(
                            doc,
                            pole_layers
                        )

                        # Jalur berasal dari entity template.
                        route_names = [
                            x.strip()
                            for x in route_layers.split(",")
                            if x.strip()
                        ]

                        routes = extract_dxf_paths(
                            doc,
                            route_names
                        )

                        distance_rows, _, diagnostic = (
                            add_distance_labels_routewise(
                                doc.modelspace(),
                                source_poles,
                                routes,
                                label_layer,
                                text_height,
                                label_offset,
                                decimals,
                                add_line,
                                unit_to_meter=factor,
                                max_snap_distance=(
                                    snap_tolerance / factor
                                )
                            )
                        )

                    else:

                        # Tiang dan kabel berasal dari KMZ.
                        source_poles = kmz_poles

                        routes = classified.get(
                            "CABLE",
                            []
                        )

                        distance_rows, _, diagnostic = (
                            add_distance_labels_routewise(
                                doc.modelspace(),
                                source_poles,
                                routes,
                                label_layer,
                                text_height,
                                label_offset,
                                decimals,
                                add_line,
                                unit_to_meter=1.0,
                                max_snap_distance=snap_tolerance
                            )
                        )

                # Simpan hasil.
                out = os.path.join(
                    tmp,
                    "KMZ_DXF_JARAK_TIANG.dxf"
                )

                doc.saveas(out)

                with open(out, "rb") as f:
                    output = f.read()

            # ------------------------------------------------
            # HASIL
            # ------------------------------------------------

            st.success(
                f"Selesai: {len(items)} objek KMZ, "
                f"{len(source_poles)} tiang sumber, "
                f"{len(distance_rows)} label jarak."
            )

            st.write(
                f"$INSUNITS DXF: {insunits} | "
                f"Faktor drawing unit ke meter: {factor:g}"
            )

            st.download_button(
                "⬇️ Download DXF hasil",
                data=output,
                file_name="KMZ_DXF_JARAK_TIANG.dxf",
                mime="application/dxf",
                use_container_width=True
            )

            if enable_distance:

                st.subheader(
                    "Pemeriksaan jalur dan tiang"
                )

                st.write(
                    f"Entity jalur terbaca: "
                    f"{diagnostic['route_count']} | "
                    f"Tiang di luar toleransi: "
                    f"{len(diagnostic['unassigned'])}"
                )

                if diagnostic["route_stats"]:

                    st.dataframe(
                        diagnostic["route_stats"],
                        use_container_width=True,
                        hide_index=True
                    )

                if diagnostic["unassigned"]:

                    st.warning(
                        "Sebagian tiang tidak ditemukan dekat "
                        "jalur FO dalam toleransi. Periksa layer "
                        "tiang/FO, posisi drawing, atau toleransi snap."
                    )

                if distance_rows:

                    st.subheader(
                        "Preview jarak antar tiang"
                    )

                    st.dataframe(
                        distance_rows,
                        use_container_width=True,
                        hide_index=True
                    )

                else:

                    st.warning(
                        "Tidak ada label dibuat. Pastikan layer "
                        "tiang dan layer FO benar, serta posisi "
                        "tiang berada dalam toleransi dari trase."
                    )

        except Exception as exc:

            st.exception(exc)

    elif not template:

        st.warning(
            "Upload DXF template terlebih dahulu. "
            "KMZ opsional jika sumber tiang dari template."
        )

    st.divider()

    st.markdown(
        "**Folder KMZ yang dibaca:** "
        "FDT, NEW POLE 7-4, NEW POLE 9-4, "
        "EXISTING POLE EMR 7-4/7-3/9-4, "
        "CABLE, JOINT CLOSURE, SLACK HANGER, JALAN."
    )
