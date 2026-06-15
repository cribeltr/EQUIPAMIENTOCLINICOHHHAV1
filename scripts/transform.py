# -*- coding: utf-8 -*-
"""Ordena los datos de Registros_GMP2026 en la estructura de GestionMP2026.
Emite datos.json (base normalizada para el HTML) y GestionMP2026_Datos.xlsx (estructura limpia)."""
import openpyxl, json, datetime as dt, os
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Rutas relativas a la raíz del repositorio (scripts/ -> ..)
RAIZ=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC=os.path.join(RAIZ,"fuentes","Registros_GMP2026_20260615.xlsx")
OUT_XLSX=os.path.join(RAIZ,"datos","GestionMP2026_Datos.xlsx")
OUT_JSON=os.path.join(RAIZ,"datos","datos.json")

wb=openpyxl.load_workbook(SRC, data_only=True)
MESES=['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']
MES_NUM={m:i+1 for i,m in enumerate(MESES)}
ULT_DIA=[31,28,31,30,31,30,31,31,30,31,30,31]

def rows_of(sheet):
    ws=wb[sheet]; hdr=[c.value for c in ws[1]]
    out=[]
    for r in ws.iter_rows(min_row=2, values_only=True):
        if all(c is None for c in r): continue
        out.append(dict(zip(hdr, r)))
    return out, hdr

def s(v):
    if v is None: return ""
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v).strip()

def clave(serie, inv, carpeta=""):
    serie=s(serie); inv=s(inv); carpeta=s(carpeta)
    if serie: return "S:"+serie
    if inv:   return "I:"+inv
    if carpeta: return "C:"+carpeta   # carpeta disponible (sin equipo físico)
    return ""

def fecha_fin_mes(mes_nombre):
    mes_nombre=s(mes_nombre).split()[0] if s(mes_nombre) else ""
    n=MES_NUM.get(mes_nombre)
    if not n: return ""
    return f"2026-{n:02d}-{ULT_DIA[n-1]:02d}"

def to_iso(v):
    """dd-mm-yyyy o dd.mm.yyyy o datetime -> yyyy-mm-dd"""
    if v in (None,""): return ""
    if isinstance(v,(dt.datetime,dt.date)): return v.strftime("%Y-%m-%d")
    txt=s(v).replace(".","-").replace("/","-")
    for fmt in ("%d-%m-%Y","%Y-%m-%d","%d-%m-%y"):
        try: return dt.datetime.strptime(txt[:10],fmt).strftime("%Y-%m-%d")
        except: pass
    return txt

# ---------- EQUIPOS + programación ----------
eq_rows,_=rows_of("Equipos")
prog_rows,_=rows_of("Programación")
# index programación por inventario y por serie
prog_by_inv={}; prog_by_ser={}
for p in prog_rows:
    meses={m:s(p.get(m)) for m in MESES}
    if s(p.get("N° Inventario")): prog_by_inv[s(p["N° Inventario"])]=meses
    if s(p.get("Serie")):         prog_by_ser[s(p["Serie"])]=meses

equipos=[]
for i,e in enumerate(eq_rows, start=1):
    inv=s(e.get("N° Inventario")); ser=s(e.get("Serie"))
    meses=prog_by_inv.get(inv) or prog_by_ser.get(ser) or {m:"" for m in MESES}
    equipos.append({
        "id": i,
        "carpeta": s(e.get("N° Carpeta")),
        "inventario": inv,
        "equipo": s(e.get("Equipo")),
        "servicio": s(e.get("Servicio")),
        "unidad": s(e.get("Unidad")),
        "ubicacion": s(e.get("Ubicación")),
        "procedencia": s(e.get("Procedencia")),
        "marca": s(e.get("Marca")),
        "modelo": s(e.get("Modelo")),
        "serie": ser,
        "anio": s(e.get("Año Instalación")),
        "vidaUtil": s(e.get("Vida Útil Residual")),
        "clasificacion": s(e.get("Clasificación")),
        "enu": s(e.get("ENU / Baja")),
        "clave": clave(ser, inv, e.get("N° Carpeta")),
        "disponible": (s(e.get("Vida Útil Residual")).lower()=="disponible" or (not ser and not inv)),
        "meses": [meses[m] for m in MESES],
    })

# ---------- MP_REGISTRO ----------
mant_rows,_=rows_of("Mantenciones")
mp=[]
for m in mant_rows:
    ser=s(m.get("Serie")); inv=s(m.get("N° Inventario"))
    mes_nombre=s(m.get("Mes"))
    origen=s(m.get("Origen")); origen="App" if origen.lower().startswith("aplica") else (origen or "Planilla")
    mp.append({
        "fecha": fecha_fin_mes(m.get("Mes / Fecha") or mes_nombre),
        "clave": clave(ser, inv),
        "equipo": s(m.get("Equipo")),
        "servicio": s(m.get("Servicio")),
        "mes": MES_NUM.get(mes_nombre, ""),
        "origen": origen,
        "programacion": s(m.get("Programa")),
        "ejecutor": s(m.get("Ejecutor")),
        "resultado": s(m.get("Resultado")),
        "observaciones": s(m.get("Observaciones")),
        "estadoEquipo": s(m.get("Estado equipo")),
        "tipoRegistro": s(m.get("Tipo registro")) or "Oficial",
        "gestionPendiente": s(m.get("Gestión pendiente")),
    })

# ---------- PENDIENTES ----------
pend_rows,_=rows_of("Pendientes")
pendientes=[]
for i,p in enumerate(pend_rows, start=1):
    ser=s(p.get("Serie")); inv=s(p.get("N° Inventario"))
    tareas=[t.strip(" []") for t in s(p.get("Tareas")).replace("[  ]","[ ]").split("\n") if t.strip()]
    pendientes.append({
        "id": f"P-{i}",
        "creado": to_iso(p.get("Creado")),
        "clave": clave(ser, inv),
        "equipo": s(p.get("Equipo")),
        "tipo": s(p.get("Tipo de pendiente")),
        "descripcion": s(p.get("Descripción")),
        "compromiso": to_iso(p.get("Fecha compromiso")),
        "respAdm": s(p.get("Responsable Administrativo")),
        "respEje": s(p.get("Responsable Ejecutivo")),
        "tareas": tareas,
        "gestiones": s(p.get("Gestión asociada")),
        "esperaDe": s(p.get("En espera de")),
        "estado": s(p.get("Estado")) or "Abierto",
        "completado": to_iso(p.get("Fecha completado")),
    })

# ---------- CORRECTIVOS + AVANCES ----------
corr_rows,_=rows_of("Correctivos")
correctivos=[]; avances=[]
nOT=0; nRS=0
for c in corr_rows:
    ser=s(c.get("Serie")); inv=s(c.get("N° Inventario")); cl=clave(ser,inv)
    tipo=s(c.get("Tipo de evento"))
    if tipo.lower().startswith("reporte"):
        nRS+=1; idc=f"RS-{nRS}"
    else:
        nOT+=1; idc=f"OT-{nOT}"
    folio=s(c.get("Folio Solicitud SIGEM"))
    correctivos.append({
        "id": idc,
        "clave": cl,
        "equipo": s(c.get("Equipo")),
        "servicio": s(c.get("Servicio")),
        "tipoEvento": tipo,
        "folio": folio,
        "fechaDoc": to_iso(c.get("Fecha documento")),
        "requerimiento": s(c.get("Requerimiento")),
        "tecnico": s(c.get("Técnico asignado")),
        "estadoEquipo": s(c.get("Estado del equipo")),
        "tipoCompra": s(c.get("Tipo de compra")),
        "informeNum": s(c.get("N° informe técnico")),
        "informeFecha": to_iso(c.get("Fecha informe técnico")),
        "informeResp": s(c.get("Responsable informe técnico")),
        "empresa": s(c.get("Empresa")),
        "ocNum": s(c.get("N° orden de compra")),
        "ocFecha": to_iso(c.get("Fecha orden de compra")),
        "ocDesc": s(c.get("Descripción orden de compra")),
        "estadoEvento": s(c.get("Estado evento")) or "Abierto",
        "fechaCierre": to_iso(c.get("Fecha cierre")),
        "tipoRegistro": s(c.get("Tipo registro")) or "Oficial",
        "creado": to_iso(c.get("Creado")),
    })
    # Bitácora -> avances
    bit=s(c.get("Bitácora de avances"))
    for ln in bit.split("\n"):
        ln=ln.strip()
        if not ln: continue
        f=""; tipoAv=ln; det=""
        if "—" in ln:
            izq,der=ln.split("—",1)
            f=to_iso(izq.strip()); resto=der.strip()
            if ":" in resto:
                tipoAv,det=resto.split(":",1); tipoAv=tipoAv.strip(); det=det.strip()
            else:
                tipoAv=resto
        avances.append({"folio":folio,"clave":cl,"fecha":f,"tipo":tipoAv,"detalle":det,
                        "fechaRegistro": to_iso(c.get("Creado"))})

# ---------- LISTAS (catálogos) ----------
listas={
 "ejecutores":["Carlos Bahamondes Seguel","Cristián Beltrán Oviedo","Cristina Rozas Urrutia","Daniel Díaz Neira","Ignacio Berner Bergara","Macarena Toledo","Marco Ulloa","Matías Soazo Garrido","Ricardo Matus Aroca","Tito Millapán Riquelme","Personal Externo"],
 "resultados":["Si","C1","C2","C3","C4","C5","C6","C7","C8","Si-RA","FS","No","NU","Baja"],
 "causales30":["C1","C5","C6","C7","C8"],
 "causalesReintegro":["C2","C3","C4"],
 "codigosProg":["X","R","RA","PM"],
 "tiposPendiente":["Reprogramación Mantención Preventiva","Protocolo Interno de Mantenimiento","Protocolo Externo de Mantenimiento","Pauta de Monitoreo Diario","Imprimir Documento","Otro"],
 "tiposEvento":["Orden de Trabajo","Reporte de Servicio"],
 "tiposCompra":["Trato Directo","Compra Ágil"],
 "estadosEquipo":["Operativo","No Operativo","Servicio Técnico"],
 "estadosEvento":["Abierto","Cerrado"],
 "origen":["Planilla","App"],
 "empresas":["PENTAFARMA S.A.","DRAGER CHILE","MEDTRONIC CHILE","GE HEALTHCARE"],
 "tiposAvance":["Cotización solicitada","Cotización recibida","Informe técnico emitido","OC emitida","OC enviada a proveedor","Envío a Servicio Técnico","Retorno de Servicio Técnico","Visita / Ejecución realizada","Cierre del expediente","Otro avance"],
}

datos={"generado":"2026-06-15","equipos":equipos,"mp":mp,"pendientes":pendientes,
       "correctivos":correctivos,"avances":avances,"listas":listas}

import os
os.makedirs(os.path.dirname(OUT_JSON), exist_ok=True)
with open(OUT_JSON,"w",encoding="utf-8") as f:
    json.dump(datos,f,ensure_ascii=False,separators=(",",":"))

print("Equipos:",len(equipos)," MP:",len(mp)," Pendientes:",len(pendientes),
      " Correctivos:",len(correctivos)," Avances:",len(avances))
print("JSON:",OUT_JSON, os.path.getsize(OUT_JSON),"bytes")

# ======== EXCEL LIMPIO con estructura GestionMP2026 ========
out=openpyxl.Workbook(); out.remove(out.active)
HEAD=Font(bold=True,color="FFFFFF",size=10); FILL=PatternFill("solid",fgColor="1F4E78")
TXT=Font(size=10)
def hoja(nombre, headers, filas, text_cols=()):
    ws=out.create_sheet(nombre)
    for j,h in enumerate(headers,1):
        c=ws.cell(1,j,h); c.font=HEAD; c.fill=FILL; c.alignment=Alignment(vertical="center",wrap_text=True)
    for i,fila in enumerate(filas,2):
        for j,v in enumerate(fila,1):
            c=ws.cell(i,j,v); c.font=TXT
            if j-1 in text_cols: c.number_format="@"
    ws.freeze_panes="A2"
    for j,h in enumerate(headers,1):
        w=max(len(str(h)), *(len(str(f[j-1])) for f in filas)) if filas else len(str(h))
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width=min(max(w+2,9),40)
    return ws

# Equipos
EQH=["ID","N° Carpeta","N° Inventario","Equipo","Servicio","Unidad","Ubicación","Procedencia","Marca","Modelo","Serie","Año","Vida Útil","Clasificación","ENU/Baja","Clave"]+MESES
hoja("Equipos",EQH,[[e["id"],e["carpeta"],e["inventario"],e["equipo"],e["servicio"],e["unidad"],e["ubicacion"],e["procedencia"],e["marca"],e["modelo"],e["serie"],e["anio"],e["vidaUtil"],e["clasificacion"],e["enu"],e["clave"]]+e["meses"] for e in equipos], text_cols=(2,10))
# MP_Registro
MPH=["Fecha","Clave Equipo","Equipo","Servicio","Mes","Origen","Programación","Ejecutor","Resultado","Observaciones","Estado Equipo","Tipo Registro"]
hoja("MP_Registro",MPH,[[r["fecha"],r["clave"],r["equipo"],r["servicio"],r["mes"],r["origen"],r["programacion"],r["ejecutor"],r["resultado"],r["observaciones"],r["estadoEquipo"],r["tipoRegistro"]] for r in mp])
# Pendientes
PEH=["ID","Creado","Clave Equipo","Equipo","Tipo","Descripción","Compromiso","Resp. Administrativo","Resp. Ejecutivo","Tareas","Gestiones","En Espera De","Estado","Fecha Completado"]
hoja("Pendientes",PEH,[[p["id"],p["creado"],p["clave"],p["equipo"],p["tipo"],p["descripcion"],p["compromiso"],p["respAdm"],p["respEje"],"\n".join(p["tareas"]),p["gestiones"],p["esperaDe"],p["estado"],p["completado"]] for p in pendientes])
# Correctivos
COH=["ID","Clave Equipo","Equipo","Servicio","Tipo Evento","Folio SIGEM","Fecha Doc.","Requerimiento","Técnico","Estado Equipo","Tipo Compra","Informe Téc. N°","Informe Fecha","Informe Resp.","Empresa","OC N°","OC Fecha","OC Descripción","Estado Evento","Fecha Cierre"]
hoja("Correctivos",COH,[[c["id"],c["clave"],c["equipo"],c["servicio"],c["tipoEvento"],c["folio"],c["fechaDoc"],c["requerimiento"],c["tecnico"],c["estadoEquipo"],c["tipoCompra"],c["informeNum"],c["informeFecha"],c["informeResp"],c["empresa"],c["ocNum"],c["ocFecha"],c["ocDesc"],c["estadoEvento"],c["fechaCierre"]] for c in correctivos])
# Avances
AVH=["Folio SIGEM","Clave Equipo","Fecha","Tipo de Avance","Detalle","Fecha Registro"]
hoja("Avances",AVH,[[a["folio"],a["clave"],a["fecha"],a["tipo"],a["detalle"],a["fechaRegistro"]] for a in avances])

out.save(OUT_XLSX)
print("XLSX:",OUT_XLSX, os.path.getsize(OUT_XLSX),"bytes")
