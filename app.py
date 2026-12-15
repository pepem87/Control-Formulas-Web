import io, re, math, hashlib
from datetime import datetime
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
import streamlit as st
import pandas as pd
import fitz
import pytesseract
from PIL import Image
import xlsxwriter

import ast
import hmac
import time

# La contraseña y los datos de referencia se configuran exclusivamente en
# los secretos del servidor. Ante configuración ausente, bloquear el acceso.
st.set_page_config(page_title="Control Fórmulas", layout="wide")

def require_access():
    try:
        cfg = st.secrets["control"]
        secret = cfg["access_password"]
        if not isinstance(secret, str) or len(secret) < 20 or secret.startswith("REEMPLAZAR"):
            raise ValueError("Invalid configuration")
    except Exception:
        st.title("Control Fórmulas")
        st.warning("El acceso aún no está configurado. Contactá al administrador.")
        st.stop()
    marker = hashlib.sha256(("control-formulas:" + secret).encode("utf-8")).hexdigest()
    if hmac.compare_digest(str(st.session_state.get("_access_marker", "")), marker):
        if st.sidebar.button("Cerrar sesión", key="_logout"):
            st.session_state.clear()
            st.rerun()
        return cfg
    st.title("Control Fórmulas")
    st.caption("Acceso restringido al equipo autorizado.")
    now = time.monotonic()
    if now < float(st.session_state.get("_blocked_until", 0)):
        st.warning("Demasiados intentos. Volvé a intentar en un minuto.")
        st.stop()
    with st.form("_login", clear_on_submit=True):
        entered = st.text_input("Contraseña de acceso", type="password")
        submitted = st.form_submit_button("Ingresar", type="primary")
    if submitted:
        if hmac.compare_digest(entered.encode("utf-8"), secret.encode("utf-8")):
            st.session_state["_access_marker"] = marker
            st.session_state.pop("_failures", None)
            st.session_state.pop("_blocked_until", None)
            st.rerun()
        fails = int(st.session_state.get("_failures", 0)) + 1
        st.session_state["_failures"] = fails
        if fails >= 5:
            st.session_state["_blocked_until"] = now + 60
            st.session_state["_failures"] = 0
        st.error("Acceso no autorizado.")
    st.stop()

CFG = require_access()
try:
    RAW = str(CFG["base_rows"]).strip()
    DESC = ast.literal_eval(str(CFG["descriptions"]))
    PACKS = dict(CFG.get("pack_overrides", {}))
    CONVENIO = str(CFG["convenio"])
    PROCESO = str(CFG["proceso"])
    FUENTE = str(CFG["fuente"])
    B = defaultdict(list)
    for line in RAW.splitlines():
        r,p,u,c,m,n,price,src = line.split("|")
        row = (p,u,int(c),int(m),int(n),float(price),int(src))
        if u not in ("g","ml") or min(int(c),int(m),int(n)) <= 0 or not math.isfinite(float(price)) or float(price) < 0:
            raise ValueError("Invalid data")
        if any(o[0] == p for o in B[int(r)]):
            raise ValueError("Duplicate")
        B[int(r)].append(row)
    if not B or not isinstance(DESC, dict) or not all(r in DESC for r in B):
        raise ValueError("Missing data")
    for r, rows in B.items():
        for o in rows:
            if int(PACKS.get(str(r)+"|"+o[0],o[2])) <= 0:
                raise ValueError("Invalid pack")
except Exception:
    st.error("La base de equivalencias no está configurada correctamente. Contactá al administrador.")
    st.stop()

def pack_size(r,o):
    return int(PACKS.get(str(r)+"|"+o[0],o[2]))

PROVIDERS = ["Sin identificar"] + sorted({o[0] for rows in B.values() for o in rows})

def desc(r): return DESC.get(r,"Renglón sin adjudicación en base")
def num(x):
    x=str(x).strip().replace(" ","").replace("$","")
    if "," in x: x=x.replace(".","").replace(",",".")
    elif re.fullmatch(r"\d{1,3}(?:\.\d{3})+",x): x=x.replace(".","")
    return float(x)
def cash(x): return float(Decimal(str(x)).quantize(Decimal(".01"),rounding=ROUND_HALF_UP))
def provider(r,p):
    opts=B.get(r,[])
    if len(opts)==1: return opts[0][0]
    hit=[o[0] for o in opts if abs(o[5]-p)<1e-6]
    return hit[0] if len(hit)==1 else "Sin identificar"
def option(r,p): return next((o for o in B.get(r,[]) if o[0]==p),None)
def pages(f):
    data=f.getvalue()
    if f.name.lower().endswith(".pdf"):
        with fitz.open(stream=data,filetype="pdf") as doc:
            return [(p.get_text(sort=True),Image.frombytes("RGB",(pix.width,pix.height),pix.samples)) for p in doc for pix in [p.get_pixmap(matrix=fitz.Matrix(3,3),alpha=False)]]
    return [("",Image.open(io.BytesIO(data)).convert("RGB"))]
def crop(im,box):
    w,h=im.size
    return im.crop(tuple(int(v*(w if i%2==0 else h)) for i,v in enumerate(box)))
def ocr(im,numeric=False):
    cfg="--psm 6 -c preserve_interword_spaces=1"
    if numeric: cfg+=" -c tessedit_char_whitelist=0123456789.,"
    return pytesseract.image_to_string(im,lang="eng",config=cfg)
def read_dec(ps):
    rows=[]; hospital=""
    for t,im in ps:
        if "Hoja Adicional de Firmas" in t: continue
        t=t if len(t)>150 else ocr(im)
        m=re.search(r"HOSPITAL\s*:\s*([^\n]+)",t,re.I)
        if m: hospital=m[1].strip()
        for line in t.splitlines():
            if re.fullmatch(r"\s*\d{1,2}\s+\d[\d.,]*\s+\d[\d.,]*\s+\d[\d.,]*\s*",line):
                r,s,u,q=map(num,line.split()); rows.append([int(r),u,s,q])
    return rows,hospital
def read_anexo(ps,d):
    rows=[]; ini=fin=total=None
    for t,im in ps:
        if "Hoja Adicional de Firmas" in t: continue
        dates=re.findall(r"\d{1,2}/\d{1,2}/\d{4}",t)
        if len(dates)<2: dates=re.findall(r"\d{1,2}/\d{1,2}/\d{4}",ocr(crop(im,(.18,.21,.88,.245))))
        if len(dates)>=2 and ini is None:
            try: ini,fin=[datetime.strptime(x,"%d/%m/%Y").date() for x in dates[:2]]
            except ValueError: pass
        if len(t)>150:
            for line in t.splitlines():
                m=re.match(r"^\s*(\d{1,2})\s+\S+\s+\S+\s+([\d.,]+)\s+.*?\s+\$?\s*([\d.,]+)\s+\$?\s*([\d.,]+)\s*$",line)
                if m:
                    try:
                        r=int(m[1]); q,p,v=map(num,m.groups()[1:]); rows.append([r,q,p,v,provider(r,p)])
                    except ValueError: pass
            m=re.search(r"Importe Total del Requerimiento[^\n]*?\$\s*([\d.,]+)",t,re.I)
            if m: total=num(m[1])
        else:
            # Extracción asistida para el formato aportado; cualquier lectura debe revisarse.
            cols=[]
            for box in [(.02,.35,.102,.526),(.391,.35,.457,.526),(.783,.35,.847,.526),(.85,.35,.99,.552)]:
                z=ocr(crop(im,box),True)
                vals=[]
                for l in z.splitlines():
                    l=l.strip().rstrip(".,")
                    if re.fullmatch(r"\d[\d.,]*",l):
                        try: vals.append(num(l))
                        except ValueError: pass
                cols.append(vals)
            rr,qq,pp,tt=cols
            if len(tt)==len(qq)+1: total=tt.pop()
            # No completar renglones ausentes como si fueran extraídos.
            # Si coincide el número de filas, usar orden de declaración como sugerencia editable.
            if len(rr)!=len(qq): rr=[x[0] for x in d] if len(d)==len(qq) else []
            if len(rr)==len(qq)==len(pp)==len(tt):
                for r,q,p,v in zip(rr,qq,pp,tt): rows.append([int(r),q,p,v,provider(int(r),p)])
    return rows,ini,fin,total
def evaluate(d,a,refs,days,base):
    dm={int(x[0]):x for x in d}
    results=[]
    for r in sorted(set(dm)|{int(x[0]) for x in a}):
        _,u,stock,decl=dm.get(r,[r,0,0,0]); ref=refs.get(r,0)
        rows=[x for x in a if int(x[0])==r]; opts=[option(r,x[4]) for x in rows]
        need=max(0,u*days/base-stock)
        known=r in dm and bool(rows) and ref>0 and all(opts) and len({o[1] for o in B.get(r,[])})==1
        norm=sum(x[1]*o[4]/o[3] for x,o in zip(rows,opts)) if known else None
        pack=known and all(abs(x[1]*o[4]/o[3]/pack_size(r,o)-round(x[1]*o[4]/o[3]/pack_size(r,o)))<1e-6 for x,o in zip(rows,opts))
        state="SIN EQUIVALENCIA" if not known else ("COINCIDE" if abs(need-decl)<1e-6 and abs(norm-need*ref)<1e-6 and pack else "NO COINCIDE")
        results.append((r,need,decl,ref,norm,state))
    return results
def make_excel(d,a,refs,ini,fin,base,total,hospital,names):
    days=(fin-ini).days+1; results=evaluate(d,a,refs,days,base)
    f=io.BytesIO(); w=xlsxwriter.Workbook(f,{"in_memory":True,"strings_to_formulas":False,"strings_to_urls":False})
    s=w.add_worksheet("Resultados de control"); t=w.add_worksheet("Detalle")
    def fmt(**kw): return w.add_format({"font_name":"Calibri","font_size":11,"valign":"vcenter",**kw})
    title=fmt(bold=True,font_size=16,font_color="white",bg_color="#17364B")
    green=fmt(bold=True,font_color="white",bg_color="#216D65",text_wrap=True)
    blue=fmt(bold=True,font_color="white",bg_color="#24688F",text_wrap=True)
    ochre=fmt(bold=True,font_color="white",bg_color="#89643D",text_wrap=True)
    txt=fmt(text_wrap=True,bottom=1,bottom_color="#DFE6EB")
    n=fmt(num_format="#,##0.00",bottom=1,bottom_color="#DFE6EB")
    moneyfmt=fmt(num_format='"$" #,##0.00',bottom=1,bottom_color="#DFE6EB")
    inp=fmt(font_color="#24688F",num_format="#,##0.00")
    bn=fmt(font_color="#89643D",num_format="#,##0.00")
    status=fmt(bold=True,align="center",text_wrap=True)
    df=fmt(num_format="dd/mm/yyyy",font_color="#24688F")
    for sh in (s,t):
        sh.hide_gridlines(2); sh.set_column("A:A",12); sh.set_column("B:B",45); sh.set_column("C:J",20); sh.set_landscape(); sh.fit_to_pages(1,0)
    s.freeze_panes(3,0); s.set_row(0,30)
    s.merge_range("A1:G1","RESULTADOS DE CONTROL | FÓRMULAS NUTRICIONALES",title)
    s.merge_range("A2:G2",hospital+" · "+CONVENIO+" · "+PROCESO,txt)
    s.merge_range("A3:G3","",txt)
    s.write_formula("A3",'="Período: "&TEXT(Detalle!B4,"dd/mm/yyyy")&" al "&TEXT(Detalle!D4,"dd/mm/yyyy")&" | "&Detalle!F4&" días"',txt,f"Período: {ini:%d/%m/%Y} al {fin:%d/%m/%Y} | {days} días")
    t.merge_range("A1:J1","DETALLE | DOCUMENTACIÓN Y FÓRMULAS",title)
    t.merge_range("A2:J2","Azul: hospital · Ocre: base interna · Verde: cálculos propios",txt)
    t.write_row("A3",["Inicio","Fecha","Fin","Fecha","Días","Días","Base","Días","Proporción","Factor"],blue)
    t.write_datetime("B4",datetime.combine(ini,datetime.min.time()),df); t.write_datetime("D4",datetime.combine(fin,datetime.min.time()),df)
    t.write_formula("F4","=D4-B4+1",n,days); t.write("H4",base,inp); t.write_formula("J4","=F4/H4",n,days/base)
    t.write("A5","Total Anexo",blue); t.write("B5",total,inp)
    t.merge_range("A6:J6","DECLARACIÓN DE USO · "+names[0],blue)
    t.write_row("A7",["Renglón","Descripción","Uso trimestral","Stock","Declarado","Referencia g/ml","Unidad","Necesidad neta","Necesidad g/ml","Declarado g/ml"],blue)
    dm={int(x[0]):x for x in d}; dr={}
    for j,(r,need,decl,ref,norm,state) in enumerate(results,8):
        _,u,stock,q=dm.get(r,[r,0,0,0]); dr[r]=j
        t.write_row(j-1,0,[r,desc(r),u,stock,q,ref,B[r][0][1] if B.get(r) else "?"],inp)
        t.write(j-1,5,ref,bn)
        t.write_formula(j-1,7,f"=MAX(0,C{j}*$J$4-D{j})",n,need)
        t.write_formula(j-1,8,f'=IF(F{j}>0,H{j}*F{j},"")',n,need*ref if ref else "")
        t.write_formula(j-1,9,f'=IF(F{j}>0,E{j}*F{j},"")',n,decl*ref if ref else "")
    h=len(results)+10
    t.merge_range(h-1,0,h-1,9,"ANEXO I · "+names[1],blue)
    t.write_row(h,0,["Renglón","Proveedor (confirmar)","Cantidad","Precio","Total informado","Factor N/M","Cantidad g/ml","Total calculado","Diferencia","Control"],blue)
    ar=h+2; arend=ar+len(a)-1; br={}; bh=arend+4
    t.merge_range(bh-2,0,bh-2,9,"BASE INTERNA · "+FUENTE,ochre)
    t.write_row(bh-1,0,["Renglón","Proveedor","Presentación","Unidad","Cantidad M","Cantidad N","Factor N/M","Precio histórico","Fila análisis","Múltiplo"],ochre)
    for r in dr:
        for o in B.get(r,[]):
            p,u,c,m,nn,price,source=o; j=bh+1+len(br); br[(r,p)]=j
            t.write_row(j-1,0,[r,p,c,u,m,nn],bn); t.write_formula(j-1,6,f"=F{j}/E{j}",bn,nn/m)
            t.write_row(j-1,7,[price,source,pack_size(r,o)],bn)
    for j,(r,q,p,v,prov) in enumerate(a,ar):
        r=int(r); o=option(r,prov); k=br.get((r,prov)); factor=o[4]/o[3] if o else 0; calc=cash(q*p); diff=cash(calc-v)
        t.write_row(j-1,0,[r,prov,q,p,v],inp)
        t.write_formula(j-1,5,f"=G{k}" if k else "=0",n,factor)
        t.write_formula(j-1,6,f'=IF(F{j}>0,C{j}*F{j},"")',n,q*factor if factor else "")
        t.write_formula(j-1,7,f"=ROUND(C{j}*D{j},2)",moneyfmt,calc)
        t.write_formula(j-1,8,f"=H{j}-E{j}",moneyfmt,diff)
        t.write_formula(j-1,9,f'=IF(ABS(I{j})<0.005,"COINCIDE","NO COINCIDE")',status,"COINCIDE" if abs(diff)<.005 else "NO COINCIDE")
    s.merge_range("A5:G5","01 | COMPARATIVA DE CANTIDADES",green)
    s.write_row("A6",["Renglón","Descripción del renglón","Necesidad calculada","Declaración (convertida)","Anexo I (convertido)","Diferencia","Resultado"],green); s.set_row(5,35)
    for i,(r,need,decl,ref,norm,state) in enumerate(results,7):
        j=dr[r]; s.write_number(i-1,0,r,txt); s.write(i-1,1,desc(r)+" ("+(B[r][0][1] if B.get(r) else "?")+")",txt); s.set_row(i-1,42)
        for col,src,val in [(2,"I",need*ref),(3,"J",decl*ref)]:
            s.write_formula(i-1,col,f'=IF(ISNUMBER(Detalle!{src}{j}),Detalle!{src}{j},"")',n,val if ref else "")
        match=[(k,x) for k,x in enumerate(a,ar) if int(x[0])==r]
        cond=",".join(f"Detalle!F{k}<=0" for k,x in match); terms="+".join(f"Detalle!G{k}" for k,x in match)
        formula=f'=IF(OR(Detalle!F{j}<=0,{cond}),"",{terms})' if match and r in dm and B.get(r) else '=""'
        s.write_formula(i-1,4,formula,n,norm if norm is not None else "")
        s.write_formula(i-1,5,f'=IF(AND(ISNUMBER(C{i}),ISNUMBER(E{i})),E{i}-C{i},"")',n,norm-need*ref if norm is not None else "")
        pcs=[]
        for k,x in match:
            b=br.get((r,x[4]))
            if b: pcs.append(f"ABS(Detalle!G{k}/Detalle!J{b}-ROUND(Detalle!G{k}/Detalle!J{b},0))<0.000001")
        extra=","+",".join(pcs) if pcs else ""
        s.write_formula(i-1,6,f'=IF(NOT(ISNUMBER(F{i})),"SIN EQUIVALENCIA",IF(AND(ABS(F{i})<0.000001,ABS(C{i}-D{i})<0.000001{extra}),"COINCIDE","NO COINCIDE"))',status,state)
    ph=len(results)+9
    s.merge_range(ph-1,0,ph-1,6,"02 | COMPARATIVA DE PRECIOS E IMPORTES",green)
    s.write_row(ph,0,["Renglón","Descripción del renglón","Precio unitario Anexo I","Importe Anexo I","Importe calculado","Diferencia","Resultado"],green); s.set_row(ph,35)
    for i,(r,q,p,v,prov) in enumerate(a,ph+2):
        j=ar+i-ph-2; r=int(r); calc=cash(q*p); diff=cash(calc-v)
        s.write_number(i-1,0,r,txt); s.write(i-1,1,desc(r)+" · "+str(prov),txt); s.set_row(i-1,42)
        for col,src,val in [(2,"D",p),(3,"E",v),(4,"H",calc),(5,"I",diff)]:
            s.write_formula(i-1,col,f"=Detalle!{src}{j}",moneyfmt,val)
        s.write_formula(i-1,6,f"=Detalle!J{j}",status,"COINCIDE" if abs(diff)<.005 else "NO COINCIDE")
    last=ph+2+len(a); ct=sum(cash(x[1]*x[2]) for x in a); delta=cash(ct-total)
    s.merge_range(last-1,0,last-1,2,"TOTAL GENERAL",green)
    s.write_formula(last-1,3,"=Detalle!B5",moneyfmt,total)
    s.write_formula(last-1,4,f"=SUM(E{ph+2}:E{last-1})",moneyfmt,ct)
    s.write_formula(last-1,5,f"=E{last}-D{last}",moneyfmt,delta)
    good=abs(delta)<.005 and abs(sum(x[3] for x in a)-total)<.005 and all(abs(cash(x[1]*x[2])-x[3])<.005 for x in a)
    s.write_formula(last-1,6,f'=IF(AND(ABS(F{last})<0.005,ABS(SUM(D{ph+2}:D{last-1})-D{last})<0.005,COUNTIF(G{ph+2}:G{last-1},"NO COINCIDE")=0),"COINCIDE","NO COINCIDE")',status,"COINCIDE" if good else "NO COINCIDE")
    s.merge_range(last+1,0,last+1,6,"Cantidades en g/ml equivalentes. Precios del Anexo: control aritmético, no de vigencia. Consultar Detalle.",txt)
    for sh,rg,col,first in [(s,f"G7:G{len(results)+6}","G",7),(s,f"G{ph+2}:G{last}","G",ph+2),(t,f"J{ar}:J{arend}","J",ar)]:
        for label,fg,bg in [("COINCIDE","#166534","#DCFCE7"),("NO COINCIDE","#991B1B","#FEE2E2"),("SIN EQUIVALENCIA","#92400E","#FEF3C7")]:
            sh.conditional_format(rg,{"type":"formula","criteria":'=$'+col+str(first)+'="'+label+'"',"format":fmt(bold=True,font_color=fg,bg_color=bg)})
    w.close(); return f.getvalue()

st.title("Control de requerimientos · Fórmulas nutricionales")
st.caption(CONVENIO+" · "+PROCESO+" | Piloto · "+str(sum(len(x) for x in B.values()))+" adjudicaciones")
st.info("Subí ambos documentos. Confirmá las lecturas y las equivalencias antes de descargar. El precio informado por el hospital se usa para recalcular importes.")
c1,c2=st.columns(2)
f1=c1.file_uploader("Declaración de Uso",type=["pdf","png","jpg","jpeg","tif","tiff"],key="fn_dec")
f2=c2.file_uploader("Anexo I de Requerimiento",type=["pdf","png","jpg","jpeg","tif","tiff"],key="fn_req")
if not f1 or not f2: st.stop()
key=hashlib.sha256(f1.getvalue()+f2.getvalue()).hexdigest()
if st.button("Leer documentación",type="primary"):
    try:
        with st.spinner("Leyendo documentos…"):
            d,h=read_dec(pages(f1)); a,ini,fin,total=read_anexo(pages(f2),d)
            st.session_state["fn_loaded"]=(key,d,a,h,ini,fin,total)
            st.session_state["fn_revision"]=st.session_state.get("fn_revision",0)+1
    except Exception as e: st.error("No se pudo leer la documentación. Verificá el formato e intentá nuevamente.")
if "fn_loaded" not in st.session_state or st.session_state["fn_loaded"][0]!=key: st.stop()
_,d,a,h,ini,fin,total=st.session_state["fn_loaded"]; k=key+str(st.session_state["fn_revision"])
st.warning("Revisá las filas y números contra los originales. En escaneos la lectura es asistida y puede omitir filas; si el OCR no leyó el renglón, se sugiere el orden de la Declaración cuando coincide la cantidad de filas. Agregá o corregí lo que falte.")
with st.expander("Ver documentos originales"):
    for file in (f1,f2):
        st.write(file.name)
        for _,im in pages(file)[:3]: st.image(im,use_container_width=True)
hospital=st.text_input("Hospital (verificar coincidencia en ambos documentos)",h,key=k+"h")
c=st.columns(3)
ini=c[0].date_input("Inicio",ini,format="DD/MM/YYYY",key=k+"ini")
fin=c[1].date_input("Fin",fin,format="DD/MM/YYYY",key=k+"fin")
base=c[2].number_input("Base trimestral (días)",min_value=1,value=90,key=k+"base")
st.subheader("Declaración de Uso")
dc=["Renglón","Uso trimestral","Stock","Cantidad declarada"]
ac=["Renglón","Cantidad","Precio unitario","Total informado","Proveedor"]
d=st.data_editor(pd.DataFrame(d,columns=dc).astype(float),num_rows="dynamic",key=k+"d",use_container_width=True).values.tolist()
st.subheader("Anexo I")
a=st.data_editor(pd.DataFrame(a,columns=ac).astype({x:float for x in ac[:4]}),num_rows="dynamic",key=k+"a",use_container_width=True,column_config={"Proveedor":st.column_config.SelectboxColumn(options=PROVIDERS)}).values.tolist()
total=st.number_input("Importe total impreso en Anexo I",min_value=0.0,value=float(total) if total is not None else None,step=.01,format="%.2f",key=k+"t")
if not d or not a: st.info("Completá las filas de ambos documentos."); st.stop()
def valid(x): return isinstance(x,(int,float)) and math.isfinite(x) and x>=0
if any(not all(valid(v) for v in x[:4]) or x[0]!=int(x[0]) or x[0]<1 for x in d+a): st.error("Hay datos faltantes, negativos o renglones inválidos."); st.stop()
if len({x[0] for x in d})!=len(d): st.error("Renglones duplicados en Declaración: revisar."); st.stop()
if not hospital.strip() or ini is None or fin is None or fin<ini or total is None: st.error("Completá hospital, fechas válidas e importe total documental."); st.stop()
refs={}
for r in sorted({int(x[0]) for x in d+a}):
    opts=B.get(r,[]); contents=sorted({o[2] for o in opts})
    if not contents: refs[r]=0; st.warning(f"Renglón {r}: sin adjudicación."); continue
    if len(contents)==1: refs[r]=contents[0]
    else: refs[r]=st.selectbox(f"Renglón {r}: confirmar referencia de consumo ({opts[0][1]})",[0]+contents,format_func=lambda x:str(x) if x else "Sin definir",key=k+str(r))
days=(fin-ini).days+1; res=evaluate(d,a,refs,days,base)
st.caption(f"Período: {days} días / {base} = {days/base:.2%}")
def paint(v):
    return {"COINCIDE":"background-color:#DCFCE7;color:#166534","NO COINCIDE":"background-color:#FEE2E2;color:#991B1B","SIN EQUIVALENCIA":"background-color:#FEF3C7;color:#92400E"}.get(v,"")
st.subheader("01 | Comparativa de cantidades")
qd=pd.DataFrame([[r,desc(r),need*ref if ref else None,decl*ref if ref else None,norm,None if norm is None else norm-need*ref,state] for r,need,decl,ref,norm,state in res],columns=["Renglón","Descripción","Necesidad g/ml","Declaración g/ml","Anexo g/ml","Diferencia","Resultado"])
st.dataframe(qd.style.map(paint,subset=["Resultado"]).format(precision=2,na_rep="—"),hide_index=True,use_container_width=True)
st.subheader("02 | Comparativa de precios e importes")
pd2=pd.DataFrame([[int(r),desc(int(r)),p,v,cash(q*p),cash(q*p-v),"COINCIDE" if abs(cash(q*p)-v)<.005 else "NO COINCIDE"] for r,q,p,v,prov in a],columns=["Renglón","Descripción","Precio unitario","Total informado","Total calculado","Diferencia","Resultado"])
st.dataframe(pd2.style.map(paint,subset=["Resultado"]).format(precision=2),hide_index=True,use_container_width=True)
rec=sum(cash(x[1]*x[2]) for x in a); c=st.columns(3)
for col,label,val in zip(c,["Total documental","Total recalculado","Diferencia"],[total,rec,rec-total]): col.metric(label,f"$ {val:,.2f}")
if abs(sum(x[3] for x in a)-total)>=.005: st.error("La suma de importes informados no coincide con el total impreso.")
if st.checkbox("Verifiqué todos los datos, hospital, fechas, cantidades y proveedores contra ambos documentos.",key=k+"ok"):
    st.download_button("Descargar Excel de control",make_excel(d,a,refs,ini,fin,base,total,hospital,(f1.name,f2.name)),"Control_Convenio_Formulas.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",type="primary")
