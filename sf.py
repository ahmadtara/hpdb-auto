import streamlit as st
import zipfile, os, tempfile, math
from xml.etree import ElementTree as ET
import ezdxf
from pyproj import Transformer

# Coordinate conversion: WGS84 -> UTM Zone 60S (Riau/Pekanbaru)
transformer = Transformer.from_crs("EPSG:4326", "EPSG:32760", always_xy=True)

TARGET_FOLDERS = {
    'FDT', 'NEW POLE 7-4', 'NEW POLE 9-4',
    'EXISTING POLE EMR 7-4', 'EXISTING POLE EMR 7-3',
    'EXISTING POLE EMR 9-4', 'CABLE', 'JOINT CLOSURE', 'SLACK HANGER', 'JALAN'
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
    "JALAN": "JALAN",
}


def kmz_to_kml(kmz_file, extract_dir):
    with zipfile.ZipFile(kmz_file, "r") as zf:
        kml_candidates = [n for n in zf.namelist() if n.lower().endswith(".kml")]
        if not kml_candidates:
            raise ValueError("KMZ tidak berisi file KML.")
        chosen = next((n for n in kml_candidates if os.path.basename(n).lower() == "doc.kml"), kml_candidates[0])
        zf.extract(chosen, extract_dir)
        return os.path.join(extract_dir, chosen)


def parse_kml(kml_path):
    ns = {"kml": "http://www.opengis.net/kml/2.2"}
    root = ET.parse(kml_path).getroot()
    items = []
    # folder nested: folder name inherited where placemark occurs
    def walk(node, inherited_folder=None):
        tag = node.tag.split("}")[-1]
        folder_name = inherited_folder
        if tag == "Folder":
            nm = node.find("kml:name", ns)
            if nm is not None and nm.text:
                folder_name = nm.text.strip().upper()
        if tag == "Placemark":
            if folder_name not in TARGET_FOLDERS:
                return
            nm = node.find("kml:name", ns)
            name = nm.text.strip() if nm is not None and nm.text else ""
            point = node.find(".//kml:Point/kml:coordinates", ns)
            if point is not None and point.text:
                coords = point.text.strip().split()[0].split(",")
                items.append({"type":"point", "name":name, "latitude":float(coords[1]), "longitude":float(coords[0]), "folder":folder_name})
                return
            line = node.find(".//kml:LineString/kml:coordinates", ns)
            poly = node.find(".//kml:Polygon//kml:coordinates", ns)
            coord_tag = line if line is not None else poly
            if coord_tag is not None and coord_tag.text:
                coords=[]
                for raw in coord_tag.text.strip().split():
                    p=raw.split(",")
                    coords.append((float(p[1]), float(p[0])))
                items.append({"type":"path", "name":name, "coords":coords, "folder":folder_name})
            return
        for child in list(node):
            walk(child, folder_name)
    walk(root)
    return items


def classify_items(items):
    result={"FDT":[], "NEW_POLE_74":[], "NEW_POLE_94":[], "EXISTING_POLE":[], "CABLE":[], "CLOSURE":[], "COIL":[], "JALAN":[]}
    for item in items:
        f=item["folder"]
        if f == "FDT": result["FDT"].append(item)
        elif f == "NEW POLE 7-4": result["NEW_POLE_74"].append(item)
        elif f == "NEW POLE 9-4": result["NEW_POLE_94"].append(item)
        elif f.startswith("EXISTING POLE"): result["EXISTING_POLE"].append(item)
        elif f == "CABLE": result["CABLE"].append(item)
        elif f == "JOINT CLOSURE": result["CLOSURE"].append(item)
        elif f == "SLACK HANGER": result["COIL"].append(item)
        elif f == "JALAN": result["JALAN"].append(item)
    return result


def latlon_xy(lat, lon):
    return transformer.transform(lon, lat)


def nearest_road_angle(x, y, roads):
    best_dist=float("inf"); best_angle=0
    for road in roads:
        pts=road.get("xy_path", [])
        for (x1,y1),(x2,y2) in zip(pts,pts[1:]):
            vx=x2-x1; vy=y2-y1; n=vx*vx+vy*vy
            if n <= 1e-12: continue
            t=max(0,min(1,((x-x1)*vx+(y-y1)*vy)/n))
            qx=x1+t*vx; qy=y1+t*vy
            d=(qx-x)**2+(qy-y)**2
            if d<best_dist:
                best_dist=d; best_angle=math.degrees(math.atan2(vy,vx))
    return best_angle


def normalize_angle(angle):
    # readable text direction (avoid upside-down labels)
    while angle > 180: angle -= 360
    while angle < -180: angle += 360
    if angle > 90: angle -= 180
    if angle < -90: angle += 180
    return angle


def nearest_route_order(poles, cable_paths):
    """Sort poles by projection along the nearest cable polyline; fallback nearest-neighbour walk."""
    if cable_paths:
        candidates=[]
        for path in cable_paths:
            pts=path.get("xy_path", [])
            if len(pts)<2: continue
            cumulative=[0.0]
            for a,b in zip(pts,pts[1:]): cumulative.append(cumulative[-1]+math.dist(a,b))
            for pole in poles:
                x,y=pole["xy"]
                best=(float("inf"),0.0)
                for i,((x1,y1),(x2,y2)) in enumerate(zip(pts,pts[1:])):
                    vx=x2-x1; vy=y2-y1; seg=math.hypot(vx,vy)
                    if seg==0: continue
                    t=max(0,min(1,((x-x1)*vx+(y-y1)*vy)/(seg*seg)))
                    qx=x1+t*vx; qy=y1+t*vy
                    d=math.hypot(x-qx,y-qy)
                    along=cumulative[i]+t*seg
                    if d<best[0]: best=(d,along)
                candidates.append((pole,best[0],best[1]))
        # Use the closest cable path selected for each pole. This works best when one route is uploaded.
        if candidates:
            best_by_pole={}
            for pole,d,along in candidates:
                key=id(pole)
                if key not in best_by_pole or d<best_by_pole[key][0]: best_by_pole[key]=(d,along,pole)
            return [v[2] for v in sorted(best_by_pole.values(),key=lambda v:v[1])]
    # Fallback: nearest-neighbour chain from the pole with smallest X, then Y
    remaining=poles[:]
    if not remaining: return []
    start=min(remaining,key=lambda p:(p["xy"][0],p["xy"][1]))
    ordered=[start]; remaining.remove(start)
    while remaining:
        x,y=ordered[-1]["xy"]
        nxt=min(remaining,key=lambda p:math.dist((x,y),p["xy"]))
        ordered.append(nxt); remaining.remove(nxt)
    return ordered


def add_distance_labels(msp, poles, cable_paths, layer_name="Jarak Tiang", height=2.0, offset=2.5, decimals=0, add_connector=False, suffix="m"):
    if layer_name not in msp.doc.layers:
        msp.doc.layers.new(layer_name, dxfattribs={"color":7})
    ordered=nearest_route_order(poles,cable_paths)
    labels=[]
    for a,b in zip(ordered,ordered[1:]):
        (x1,y1),(x2,y2)=a["xy"],b["xy"]
        dist=math.hypot(x2-x1,y2-y1)
        if dist<0.01: continue
        angle=normalize_angle(math.degrees(math.atan2(y2-y1,x2-x1)))
        midx=(x1+x2)/2; midy=(y1+y2)/2
        # label offset perpendicular to segment; choose side with consistent positive offset
        rad=math.radians(angle+90)
        tx=midx+offset*math.cos(rad); ty=midy+offset*math.sin(rad)
        value=f"{dist:.{decimals}f}{suffix}"
        msp.add_text(value,dxfattribs={"layer":layer_name,"height":height,"rotation":angle,"insert":(tx,ty),"color":7})
        if add_connector:
            msp.add_line((midx,midy),(tx,ty),dxfattribs={"layer":layer_name,"color":7})
        labels.append({"from":a.get("name",""),"to":b.get("name",""),"distance":dist,"label":value})
    return labels,ordered


def add_distance_labels_routewise(msp, poles, routes, layer_name="JARAK", height=2.0, offset=2.5, decimals=0, add_connector=False, suffix="m"):
    """Assign poles to nearest route polyline, order along each route, and label only within that route."""
    if not routes:
        return add_distance_labels(msp,poles,[],layer_name,height,offset,decimals,add_connector,suffix)
    if layer_name not in msp.doc.layers:
        msp.doc.layers.new(layer_name,dxfattribs={"color":7})
    route_data=[]
    for route in routes:
        pts=route.get("xy_path",[])
        if len(pts)<2: continue
        cumulative=[0.0]
        for p1,p2 in zip(pts,pts[1:]): cumulative.append(cumulative[-1]+math.dist(p1,p2))
        route_data.append((pts,cumulative))
    assigned={i:[] for i in range(len(route_data))}
    for pole in poles:
        x,y=pole["xy"]
        best=(float("inf"),None,None)
        for ri,(pts,cum) in enumerate(route_data):
            along_best=float("inf"); projection=0.0
            for si,((x1,y1),(x2,y2)) in enumerate(zip(pts,pts[1:])):
                vx=x2-x1; vy=y2-y1; seg2=vx*vx+vy*vy
                if seg2<=1e-12: continue
                t=max(0,min(1,((x-x1)*vx+(y-y1)*vy)/seg2))
                qx=x1+t*vx; qy=y1+t*vy
                d=math.hypot(x-qx,y-qy)
                along=cum[si]+t*math.sqrt(seg2)
                if d<along_best: along_best=d; projection=along
            if along_best<best[0]: best=(along_best,ri,projection)
        if best[1] is not None: assigned[best[1]].append((best[2],pole))
    labels=[]
    for ri,items in assigned.items():
        ordered=[p for _,p in sorted(items,key=lambda z:z[0])]
        for a,b in zip(ordered,ordered[1:]):
            (x1,y1),(x2,y2)=a["xy"],b["xy"]
            dist=math.hypot(x2-x1,y2-y1)
            if dist<0.01: continue
            angle=normalize_angle(math.degrees(math.atan2(y2-y1,x2-x1)))
            midx=(x1+x2)/2; midy=(y1+y2)/2
            rad=math.radians(angle+90)
            tx=midx+offset*math.cos(rad); ty=midy+offset*math.sin(rad)
            value=f"{dist:.{decimals}f}{suffix}"
            msp.add_text(value,dxfattribs={"layer":layer_name,"height":height,"rotation":angle,"insert":(tx,ty),"color":7})
            if add_connector: msp.add_line((midx,midy),(tx,ty),dxfattribs={"layer":layer_name,"color":7})
            labels.append({"route":ri+1,"from":a.get("name",a.get("layer","")),"to":b.get("name",b.get("layer","")),"distance":dist,"label":value})
    return labels,poles


def ensure_layer(doc, name, color=7):
    if name not in doc.layers:
        doc.layers.new(name, dxfattribs={"color":color})

def clear_layer_entities(doc, layer_name):
    """Delete existing annotation entities from a selected layer to prevent duplicate labels."""
    msp=doc.modelspace()
    for entity in list(msp):
        if entity.dxf.layer.upper()==layer_name.upper():
            msp.delete_entity(entity)


def extract_dxf_paths(doc, layer_names):
    """Extract template route geometry from selected layers for pole sequencing."""
    wanted={x.strip().upper() for x in layer_names if x.strip()}
    paths=[]
    for ent in doc.modelspace():
        if ent.dxf.layer.upper() not in wanted:
            continue
        pts=[]
        if ent.dxftype()=="LWPOLYLINE":
            pts=[(float(p[0]),float(p[1])) for p in ent.get_points()]
        elif ent.dxftype()=="POLYLINE":
            pts=[(float(v.dxf.location.x),float(v.dxf.location.y)) for v in ent.vertices]
        elif ent.dxftype()=="LINE":
            pts=[(float(ent.dxf.start.x),float(ent.dxf.start.y)),(float(ent.dxf.end.x),float(ent.dxf.end.y))]
        if len(pts)>=2:
            paths.append({"type":"path","name":ent.dxf.layer,"xy_path":pts,"folder":ent.dxf.layer})
    return paths


def extract_template_poles(doc, layer_names):
    """Read pole INSERTs from multiple template layers; keep block and layer as pole ID."""
    wanted={x.strip().upper() for x in layer_names if x.strip()}
    poles=[]
    for ent in doc.modelspace().query("INSERT"):
        if ent.dxf.layer.upper() in wanted:
            poles.append({"type":"point","name":ent.dxf.name,"layer":ent.dxf.layer,
                         "xy":(float(ent.dxf.insert.x),float(ent.dxf.insert.y))})
    return poles


def insert_point_symbol(msp, layer, block_name, x, y, scale=1.0, label="", text_height=2.5, angle=0):
    if block_name and block_name in msp.doc.blocks:
        msp.add_blockref(block_name,(x,y),dxfattribs={"layer":layer,"xscale":scale,"yscale":scale,"zscale":scale})
    else:
        msp.add_circle((x,y),radius=2,dxfattribs={"layer":layer})
    if label:
        msp.add_text(label,dxfattribs={"layer":layer,"height":text_height,"insert":(x,y),"rotation":angle})


def draw_imported_items(classified, doc, shift_x=0, shift_y=0, center_import=False,
                        insert_symbols=True, add_distances=False, distance_layer="Jarak Tiang",
                        distance_height=2, distance_offset=2.5, distance_decimals=0, connector=False):
    msp=doc.modelspace()
    # Convert every point/path to projected coordinates first.
    all_xy=[]
    for group in classified.values():
        for obj in group:
            if obj["type"]=="point": all_xy.append(latlon_xy(obj["latitude"],obj["longitude"]))
            else: all_xy.extend(latlon_xy(lat,lon) for lat,lon in obj["coords"])
    if not all_xy: return [],[]
    center_x=center_y=0
    if center_import:
        center_x=sum(p[0] for p in all_xy)/len(all_xy)
        center_y=sum(p[1] for p in all_xy)/len(all_xy)
    # Apply the same transform to each object, preserving line/point alignment.
    for group in classified.values():
        for obj in group:
            if obj["type"]=="point":
                x,y=latlon_xy(obj["latitude"],obj["longitude"])
                obj["xy"]=(x-center_x+shift_x,y-center_y+shift_y)
            else:
                obj["xy_path"]=[(x-center_x+shift_x,y-center_y+shift_y) for x,y in [latlon_xy(lat,lon) for lat,lon in obj["coords"]]]

    poles=[]
    roads=classified.get("JALAN",[])
    cable_paths=classified.get("CABLE",[])
    for key,group in classified.items():
        for obj in group:
            layer=FOLDER_LAYER.get(obj["folder"],key)
            ensure_layer(doc,layer)
            if obj["type"]=="path":
                msp.add_lwpolyline(obj["xy_path"],dxfattribs={"layer":layer})
                continue
            x,y=obj["xy"]
            block=None; scale=1
            if key=="FDT": block="FDT"; scale=.0025
            elif key=="NEW_POLE_74": block="7M POLE"; scale=1
            elif key=="NEW_POLE_94": block="np9"; scale=1
            elif key=="EXISTING_POLE": block="ep"; scale=1
            elif key=="CLOSURE": block="CLOSURE"; scale=.003
            elif key=="COIL": block="COIL"; scale=.003
            if insert_symbols:
                insert_point_symbol(msp,layer,block,x,y,scale,obj.get("name",""),2.5,nearest_road_angle(x,y,roads))
            if key in ("NEW_POLE_74","NEW_POLE_94","EXISTING_POLE"):
                poles.append(obj)
    labels=[]
    if add_distances and len(poles)>1:
        labels,ordered=add_distance_labels(msp,poles,cable_paths,distance_layer,distance_height,distance_offset,distance_decimals,connector)
    return labels,poles


def run_sf():
    st.title("🏗️ KMZ ➝ DXF Fiber Toolkit | Jarak Tiang Otomatis")
    st.caption("Import subset folder KMZ ke template DXF, pertahankan layer/block template, dan buat label jarak antar pole otomatis.")
    col1,col2=st.columns(2)
    with col1: kmz=st.file_uploader("Upload KMZ",type=["kmz"])
    with col2: template=st.file_uploader("Upload Template / Drawing DXF",type=["dxf"])

    st.subheader("Pengaturan koordinat")
    a,b,c=st.columns(3)
    with a: center=st.checkbox("Center hasil KMZ ke sekitar 0,0",value=False,help="Aktifkan jika template kosong/local. Jika template sudah berisi peta, biasanya jangan dicentang.")
    with b: shift_x=st.number_input("Offset X",value=0.0,step=10.0)
    with c: shift_y=st.number_input("Offset Y",value=0.0,step=10.0)
    st.info("KMZ diproyeksikan ke UTM Zone 60S (EPSG:32760). Jika template DXF memakai koordinat lokal, sesuaikan Offset X/Y atau gunakan titik anchor untuk penyelarasan.")

    st.subheader("Fitur jarak antar tiang")
    enable_distance=st.checkbox("Buat jarak otomatis antar pole",value=True)
    d1,d2,d3,d4=st.columns(4)
    with d1: label_layer=st.text_input("Layer label jarak",value="JARAK")
    with d2: text_height=st.number_input("Tinggi teks",min_value=0.1,value=2.0,step=0.2)
    with d3: label_offset=st.number_input("Offset dari garis (m/unit)",min_value=0.0,value=2.5,step=0.5)
    with d4: decimals=st.selectbox("Desimal jarak",[0,1,2],index=0)
    add_line=st.checkbox("Tambahkan leader kecil dari tengah jarak ke label",value=False)
    clear_old=st.checkbox("Hapus label lama pada layer jarak sebelum generate",value=True)
    insert_symbols=st.checkbox("Insert block/simbol tiang dari template",value=True)
    distance_source=st.selectbox("Sumber pole untuk pengukuran",["Pole INSERT yang sudah ada di DXF template","Pole dari KMZ yang di-upload"],index=0)
    existing_pole_layers=st.text_input(
        "Layer pole template (pisahkan dengan koma)",
        value="NEW_POLE_7_2.5,NEW_POLE_7_3,NEW_POLE_7_4,NEW_POLE_9_4,NEW_POLE_DISTRIBUSI_7M,EXT_POLE,Existing_Pole",
        help="Default sudah disesuaikan dengan layer pole pada TEMPLATE TA.dxf. Layer yang tidak ada akan dilewati."
    )
    route_layers=st.text_input("Layer jalur kabel untuk urutan pole",value="FO 24 CORE,FO 12 CORE,FO 36 CORE,FO 48 CORE,FEEDER",help="Jalur DXF digunakan untuk menentukan urutan tiang mengikuti trase. Jika tidak ada jalur yang cocok, aplikasi menggunakan nearest-neighbour.")
    st.caption("Label jarak dibuat di titik tengah antara setiap pole berurutan, sedikit digeser tegak lurus dari garis, dan diputar mengikuti arah segmen seperti pada contoh foto.")
    if template:
        button_text="🚀 GENERATE JARAK TIANG DARI TEMPLATE" if not kmz else "🚀 PROSES KMZ + BUAT LABEL JARAK"
        if st.button(button_text,type="primary",use_container_width=True):
            try:
                with tempfile.TemporaryDirectory() as tmp:
                    kmz_path=os.path.join(tmp,"upload.kmz")
                    dxf_path=os.path.join(tmp,"template.dxf")
                    # Save the uploaded template before ezdxf.readfile() reads it.
                    with open(dxf_path,"wb") as f:
                        f.write(template.getvalue())
                    if kmz is not None:
                        with open(kmz_path,"wb") as f: f.write(kmz.getvalue())
                        kml_path=kmz_to_kml(kmz_path,tmp)
                        items=parse_kml(kml_path)
                    else:
                        items=[]
                    classified=classify_items(items)
                    doc=ezdxf.readfile(dxf_path)
                    if enable_distance and clear_old:
                        clear_layer_entities(doc,label_layer)
                    # Import KMZ objects; distance generation is handled route-wise below.
                    distance_rows,poles=draw_imported_items(classified,doc,shift_x,shift_y,center,insert_symbols,False,label_layer,text_height,label_offset,decimals,add_line)
                    if enable_distance and distance_source=="Pole INSERT yang sudah ada di DXF template":
                        pole_layers=[x.strip() for x in existing_pole_layers.split(",") if x.strip()]
                        source_poles=extract_template_poles(doc,pole_layers)
                        route_layer_names=[x.strip() for x in route_layers.split(",") if x.strip()]
                        template_routes=extract_dxf_paths(doc,route_layer_names)
                        # KMZ cable paths are preferred if included, otherwise route geometry from template.
                        kmz_routes=classified.get("CABLE",[])
                        route_paths=kmz_routes if kmz_routes else template_routes
                        distance_rows,ordered=add_distance_labels_routewise(doc.modelspace(),source_poles,route_paths,label_layer,text_height,label_offset,decimals,add_line)
                        poles=source_poles
                    elif enable_distance and distance_source=="Pole dari KMZ yang di-upload":
                        source_poles=poles
                        kmz_routes=classified.get("CABLE",[])
                        distance_rows,ordered=add_distance_labels_routewise(doc.modelspace(),source_poles,kmz_routes,label_layer,text_height,label_offset,decimals,add_line)
                        poles=source_poles
                    out=os.path.join(tmp,"KMZ_DXF_JARAK_TIANG.dxf")
                    doc.saveas(out)
                    with open(out,"rb") as f: output=f.read()
                st.success(f"Berhasil! {len(items)} objek KMZ diproses, {len(poles)} pole menjadi sumber pengukuran, {len(distance_rows)} label jarak dibuat.")
                st.download_button("⬇️ Download DXF hasil",data=output,file_name="KMZ_DXF_JARAK_TIANG.dxf",mime="application/dxf",use_container_width=True)
                if distance_rows:
                    st.subheader("Preview daftar jarak")
                    st.dataframe(distance_rows,use_container_width=True,hide_index=True)
            except Exception as exc:
                st.exception(exc)
    else:
        st.warning("Upload DXF template terlebih dahulu. KMZ bersifat opsional jika sumber pole diambil dari template.")

    st.divider()
    st.markdown("**Folder yang dibaca dari KMZ:** FDT, NEW POLE 7-4, NEW POLE 9-4, EXISTING POLE EMR 7-4/7-3/9-4, CABLE, JOINT CLOSURE, SLACK HANGER, JALAN.")

