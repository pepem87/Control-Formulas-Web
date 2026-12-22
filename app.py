import io, re, math, hashlib
from datetime import datetime
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
import streamlit as st
import pandas as pd
import fitz
import pytesseract
from PIL import Image, ImageOps
import xlsxwriter

import ast

# Aplicación de acceso libre. La base de referencia se mantiene en los
# secretos del servidor y no se incorpora al repositorio público.
st.set_page_config(page_title="Control Fórmulas", layout="wide")

try:
    CFG = st.secrets["control"]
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
    return pytesseract.image_to_string(im,lang="eng",config=cfg,timeout=30)
import numpy as np

def lines(v,limit):
    z=np.flatnonzero(v>limit)
    return [int(round(g.mean())) for g in np.split(z,np.where(np.diff(z)>4)[0]+1) if g.size]
def straighten(im):
    small=im.resize((im.width//2,im.height//2))
    def score(a):
        v=(np.asarray(small.rotate(a,fillcolor=255))<130).sum(1)
        return (np.sort(v)[-14:]**2).sum()
    angle=max(range(-25,26),key=lambda i:score(i/10))/10
    return im.rotate(angle,fillcolor=255)
def borders(a):
    thick=a.copy()
    for k in range(1,5):
        thick[k:] |= a[:-k]
        thick[:-k] |= a[k:]
    return lines(thick.sum(1),a.shape[1]*.6)
def panel(im,xs,ys,indices,pad):
    out=Image.new("L",(sum(xs[i+1]-xs[i]+35 for i in indices),60*(len(ys)-1)),255)
    for k,(top,bot) in enumerate(zip(ys,ys[1:])):
        pos=12
        for i in indices:
            middle=(top+bot)//2
            part=im.crop((xs[i]+pad,max(top+4,middle-21),xs[i+1]-pad,min(bot-4,middle+21)))
            out.paste(part,(pos,60*k+30-part.height//2))
            pos+=part.width+35
    return out.resize((out.width*2,out.height*2))

def scanned_usage(im):
    for rotation in (270,0,90,180):
        img=straighten(im.convert('L').rotate(rotation,expand=True,fillcolor=255))
        a=np.asarray(img)<140
        ys=lines(a.sum(1),img.width*.21)
        if len(ys)<3 or len(ys)>200: continue
        # Require a four-column grid and the hospital header.
        xs=borders(a[ys[0]:ys[-1]].T)
        if len(xs)!=5 or min(np.diff(ys))<13: continue
        header=ocr(img.crop((max(0,xs[0]-20),max(0,ys[0]-5*(ys[1]-ys[0])),min(img.width,xs[-1]+20),ys[0]-5)))
        m=re.search(r'HOSPITAL\s*:?\s*([^\n]+)',header,re.I)
        if not m: continue
        data=ocr(panel(img,xs,ys[1:],range(4),4))
        parsed=[]; sizes={}
        for line in data.splitlines():
            # Strip pack sizes before extracting the four quantities.
            sizes_in_row=re.findall(r'(\d+)\s*(ml|gr?|cc)\b',line,re.I)
            clean=re.sub(r'\d+\s*(?:ml|gr?|cc)\b',' ',line,flags=re.I)
            values=re.findall(r'\d+(?:[.,]\d+)?',clean)
            if not values: continue
            if len(values)!=4: raise ValueError('Declaración ambigua')
            r=int(values[0]); stock,usage,requested=[float(v.replace(',','.')) for v in values[1:]]
            parsed.append([r,usage,stock,requested])
            if sizes_in_row:
                sizes[r]=int(sizes_in_row[0][0]) if len(set(sizes_in_row))==1 and sizes_in_row[0][1].lower() in ("ml","cc") else 0
        if len(parsed)!=len(ys)-2: raise ValueError('Declaración incompleta')
        return parsed,m[1].strip(),sizes

def scanned_order(im):
    img=straighten(im.convert('L'))
    a=np.asarray(img)<140
    ys=borders(a)
    if len(ys)>200: return None
    for j in range(1,len(ys)-2):
        if ys[j+1]-ys[j]<35: continue
        xs=borders(a[ys[j]+5:ys[j+1]-5].T)
        if len(xs)!=8 or np.argmax(np.diff(xs))!=4: continue
        # Follow the seven columns until the merged total line.
        start=j
        def divisions(i):
            z=borders(a[ys[i]+4:ys[i+1]-4].T)
            return sum(any(abs(k-x)<10 for k in z) for x in xs)
        while start>0 and ys[start]-ys[start-1]>25 and divisions(start-1)>=7: start-=1
        end=j+1
        while end<len(ys)-1 and divisions(end)>=7: end+=1
        if end>=len(ys)-1 or end-start<2: continue
        top=ys[start]; bottom=ys[end]
        xs=borders(a[top+3:bottom-3].T)
        if len(xs)!=8: continue
        head=img.crop((xs[0]+15,max(0,ys[0]-10),xs[-1]-15,top-5))
        dates=re.findall(r'\d{1,2}/\d{1,2}/\d{4}',ocr(head.resize((int(head.width*1.5),int(head.height*1.5)))))
        if len(dates)<2: continue
        ini,fin=[datetime.strptime(v,'%d/%m/%Y').date() for v in dates[:2]]
        detail=ocr(panel(img,xs,ys[start+1:end+1],[0,3,5,6],4))
        foot=img.crop((xs[6]+9,bottom+7,xs[7]-4,ys[end+1]-10))
        amount=ocr(foot.resize((foot.width*2,foot.height*2)))
        rows=[]
        for line in detail.splitlines():
            if not line.strip(): continue
            parts=line.replace('$',' ').split()
            if len(parts)!=4: raise ValueError('Columnas incompletas')
            r=int(parts[0]); q,p,v=map(num,parts[1:])
            rows.append([r,q,p,v,provider(r,p)])
        if len(rows)!=end-start-1: raise ValueError('Anexo incompleto')
        return rows,ini,fin,num(amount.strip()),[]


def read_dec(ps,sizes=None):
    rows=[]; hospital=""
    for t,im in ps:
        if "Hoja Adicional de Firmas" in t: continue
        if len(t.strip())<=150:
            scan=scanned_usage(im)
            if scan:
                detail,hospital,units=scan
                rows.extend(detail)
                if sizes is not None: sizes.update(units)
                continue
        t=t if len(t)>150 else ocr(im)
        m=re.search(r"HOSPITAL\s*:\s*([^\n]+)",t,re.I)
        if m: hospital=m[1].strip()
        for line in t.splitlines():
            if re.fullmatch(r"\s*\d{1,2}\s+\d[\d.,]*\s+\d[\d.,]*\s+\d[\d.,]*\s*",line):
                r,s,u,q=map(num,line.split()); rows.append([int(r),u,s,q])
    return rows,hospital
def read_anexo(ps,d):
    rows=[]; ini=fin=total=None; issues=[]
    for t,im in ps:
        if "Hoja Adicional de Firmas" in t: continue
        if len(t.strip())<=150:
            scan=scanned_order(im)
            if scan:
                detail,first,last,printed,_=scan
                if ini is not None and (ini,fin)!=(first,last):
                    issues.append("Períodos distintos en el Anexo.")
                rows.extend(detail)
                ini,fin,total=first,last,printed
                continue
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
            for ci,box in enumerate([(.035,.354,.09,.525),(.391,.35,.457,.526),(.783,.35,.847,.526),(.85,.35,.99,.552)]):
                section=crop(im,box)
                if ci==0:
                    section=ImageOps.autocontrast(section.convert("L"))
                    section=section.resize((section.width*3,section.height*3))
                z=ocr(section,True)
                vals=[]
                for l in z.splitlines():
                    l=l.strip().rstrip(".,")
                    if re.fullmatch(r"\d[\d.,]*",l):
                        try: vals.append(num(l))
                        except ValueError: pass
                cols.append(vals)
            rr,qq,pp,tt=cols
            if len(tt)==len(qq)+1: total=tt.pop()
            # No reconstruir renglones desde la Declaración: podría ocultar omisiones.
            if rr and len(rr)==len(qq)==len(pp)==len(tt) and all(x==int(x) and x>0 for x in rr):
                for r,q,p,v in zip(rr,qq,pp,tt): rows.append([int(r),q,p,v,provider(int(r),p)])
            else:
                issues.append("Anexo escaneado: no se pudieron alinear las columnas de renglón, cantidad, precio y total.")
    return rows,ini,fin,total,issues
def evaluate(d,a,refs,days,base):
    dm={int(x[0]):x for x in d}
    results=[]
    for r in sorted(set(dm)|{int(x[0]) for x in a}):
        _,u,stock,decl=dm.get(r,[r,0,0,0]); ref=refs.get(r,0)
        rows=[x for x in a if int(x[0])==r]; opts=[option(r,x[4]) for x in rows]
        need=max(0,u*days/base-stock)
        known=r in dm and bool(rows) and ref>0 and all(opts) and len({o[1] for o in B.get(r,[])})==1
        norm=sum(x[1]*o[4]/o[3] for x,o in zip(rows,opts)) if known else None

        state=("FALTA EN ANEXO" if not rows else "FALTA DECLARACIÓN" if r not in dm else
               "SIN EQUIVALENCIA" if not known else
               "COINCIDE" if abs(norm-decl*ref)<1e-6 else "NO COINCIDE")
        results.append((r,need,decl,ref,norm,state))
    return results
def presentation(r,a,norm):
    if norm is None: return "SIN DATOS"
    for k,q,_,_,prov in a:
        if int(k)!=r: continue
        o=option(r,prov)
        packs=q*o[4]/o[3]/pack_size(r,o)
        if abs(packs-round(packs))>=1e-6: return "REVISAR"
    return "ENTERA"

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
    t.merge_range("A6:J6","ESTADÍSTICA DE USO · "+names[0],blue)
    t.write_row("A7",["RENGLON","Descripción","TASA DE USO TRIMESTRAL","STOCK ACTUAL","CANTIDADES SOLICITADAS","Referencia g/ml","Unidad","Necesidad neta","Necesidad g/ml","Declarado g/ml"],blue)
    t.set_row(6,46)
    dm={int(x[0]):x for x in d}; dr={}
    for j,(r,need,decl,ref,norm,state) in enumerate(results,8):
        _,u,stock,q=dm.get(r,[r,0,0,0]); dr[r]=j
        if r not in dm:
            t.write_row(j-1,0,[r,desc(r)+" · Falta declaración"],txt)
            continue
        t.write_row(j-1,0,[r,desc(r),u,stock,q,ref,B[r][0][1] if B.get(r) else "?"],inp)
        t.write(j-1,5,ref,bn)
        t.write_formula(j-1,7,f"=MAX(0,C{j}*$J$4-D{j})",n,need)
        t.write_formula(j-1,8,f'=IF(F{j}>0,H{j}*F{j},"")',n,need*ref if ref else "")
        t.write_formula(j-1,9,f'=IF(F{j}>0,E{j}*F{j},"")',n,decl*ref if ref else "")
    h=len(results)+10
    t.merge_range(h-1,0,h-1,9,"ANEXO I · REQUERIMIENTO · "+names[1],blue)
    t.write_row(h,0,["N° Renglón","Proveedor identificado / inferido","Cantidad en Unidades","Precio Unitario ($)","Precio Total ($)","Factor N/M","Cantidad g/ml","Total calculado","Diferencia","Control"],blue)
    t.set_row(h,45)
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
    s.set_column("B:B",34)
    s.set_column("C:I",22)
    s.merge_range("A5:B5","01 | CANTIDADES ENTRE DOCUMENTOS",green)
    s.write("C5","ESTADÍSTICA DE USO",blue)
    s.write("D5","ANEXO I",blue)
    s.merge_range("E5:H5","CONTROL · ¿Coinciden las cantidades al pasarlas a la misma unidad?",green)
    s.write("I5","Control de envases",ochre)
    s.set_row(4,38)
    s.write_row("A6",["N° Renglón","Descripción","CANTIDADES SOLICITADAS","Cantidad en Unidades","Estadística de uso en g o ml","Anexo I en g o ml","Anexo I menos Estadística de uso (F − E)","¿Coinciden E y F?","¿Envases enteros?"],green)
    s.set_row(5,52)
    for i,(r,need,decl,ref,norm,state) in enumerate(results,7):
        j=dr[r]; s.write_number(i-1,0,r,txt); s.write(i-1,1,desc(r)+" ("+(B[r][0][1] if B.get(r) else "?")+")",txt); s.set_row(i-1,42)
        if r in dm:
            s.write_formula(i-1,2,f"=Detalle!E{j}",n,decl)
        for col,src,val in [(4,"J",decl*ref)]:
            s.write_formula(i-1,col,f'=IF(ISNUMBER(Detalle!{src}{j}),Detalle!{src}{j},"")',n,val if ref and r in dm else "")
        match=[(k,x) for k,x in enumerate(a,ar) if int(x[0])==r]
        if len(match)==1:
            k,row=match[0]
            s.write_formula(i-1,3,f"=Detalle!C{k}",n,row[1])
        elif match:
            s.write(i-1,3,"Ver Detalle · varias filas",txt)
        cond=",".join(f"Detalle!F{k}<=0" for k,x in match); terms="+".join(f"Detalle!G{k}" for k,x in match)
        formula=f'=IF(OR(Detalle!F{j}<=0,{cond}),"",{terms})' if match and r in dm and len({o[1] for o in B.get(r,[])})==1 else '=""'
        s.write_formula(i-1,5,formula,n,norm if norm is not None else "")
        s.write_formula(i-1,6,f'=IF(AND(ISNUMBER(E{i}),ISNUMBER(F{i})),F{i}-E{i},"")',n,norm-decl*ref if norm is not None else "")
        pcs=[]
        for k,x in match:
            b=br.get((r,x[4]))
            if b: pcs.append(f"ABS(Detalle!G{k}/Detalle!J{b}-ROUND(Detalle!G{k}/Detalle!J{b},0))<0.000001")
        if pcs:
            s.write_formula(i-1,8,f'=IF(ISNUMBER(G{i}),IF(AND({",".join(pcs)}),"ENTERA","REVISAR"),"SIN DATOS")',status,presentation(r,a,norm))
        else:
            s.write(i-1,8,"SIN DATOS",status)
        if not match or r not in dm:
            s.write(i-1,7,state,status)
        else:
            s.write_formula(i-1,7,f'=IF(NOT(ISNUMBER(G{i})),"SIN EQUIVALENCIA",IF(ABS(G{i})<0.000001,"COINCIDE","NO COINCIDE"))',status,state)
    nh=len(results)+9
    s.merge_range(nh-1,0,nh-1,6,"02 | ESTADÍSTICA DE USO · Necesidad = tasa trimestral × días / 90 menos stock (mínimo cero)",green)
    s.write_row(nh,0,["RENGLON","STOCK ACTUAL","TASA DE USO TRIMESTRAL","Necesidad calculada del período","CANTIDADES SOLICITADAS","Solicitado menos necesidad (E − D)","¿Coinciden D y E?"],green)
    s.set_row(nh,52)
    units=fmt(num_format="#,##0.000")
    for i,(r,need,decl,ref,norm,state) in enumerate(results,nh+2):
        s.write(i-1,0,r)
        s.set_row(i-1,32)
        if r not in dm:
            s.write(i-1,6,"FALTA DECLARACIÓN",status)
            continue
        j=dr[r]
        for col,src,val in [(1,"D",dm[r][2]),(2,"C",dm[r][1]),(3,"H",need),(4,"E",decl)]:
            s.write_formula(i-1,col,f"=Detalle!{src}{j}",units,val)
        s.write_formula(i-1,5,f"=E{i}-D{i}",units,decl-need)
        s.write_formula(i-1,6,f'=IF(ABS(F{i})<0.000001,"COINCIDE","NO COINCIDE")',status,"COINCIDE" if abs(decl-need)<1e-6 else "NO COINCIDE")
    ph=nh+len(results)+3
    s.merge_range(ph-1,0,ph-1,6,"03 | ANEXO I · REQUERIMIENTO · ¿Cantidad en Unidades × Precio Unitario ($) coincide con Precio Total ($)?",green)
    s.write_row(ph,0,["N° Renglón","Cantidad en Unidades","Precio Unitario ($)","Precio Total ($)","Total calculado (B × C)","Calculado menos informado (E − D)","¿Coinciden D y E?","Descripción","Proveedor inferido"],green); s.set_row(ph,50)
    for i,(r,q,p,v,prov) in enumerate(a,ph+2):
        j=ar+i-ph-2; r=int(r); calc=cash(q*p); diff=cash(calc-v)
        s.write_number(i-1,0,r,txt); s.write_formula(i-1,1,f"=Detalle!C{j}",n,q); s.write(i-1,7,desc(r),txt); s.write(i-1,8,str(prov),txt); s.set_row(i-1,67)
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
    for sh,rg,col,first in [(s,f"G{nh+2}:G{ph-2}","G",nh+2),(s,f"I7:I{len(results)+6}","I",7),(s,f"H7:H{len(results)+6}","H",7),(s,f"G{ph+2}:G{last}","G",ph+2),(t,f"J{ar}:J{arend}","J",ar)]:
        for label,fg,bg in [(x,"#92400E","#FEF3C7") for x in ("REVISAR","FALTA EN ANEXO","FALTA DECLARACIÓN")]+[("COINCIDE","#166534","#DCFCE7"),("NO COINCIDE","#991B1B","#FEE2E2"),("SIN EQUIVALENCIA","#92400E","#FEF3C7")]:
            sh.conditional_format(rg,{"type":"formula","criteria":'=$'+col+str(first)+'="'+label+'"',"format":fmt(bold=True,font_color=fg,bg_color=bg)})
    w.close(); return f.getvalue()

def partial_excel(d,a,ini,fin,total,hospital,names,issues):
    # Reporte explícitamente incompleto: no transformar datos ausentes en ceros.
    f=io.BytesIO(); w=xlsxwriter.Workbook(f,{"in_memory":True,"strings_to_formulas":False,"strings_to_urls":False})
    s=w.add_worksheet("Resultados de control"); t=w.add_worksheet("Detalle")
    head=w.add_format({"bold":True,"font_color":"white","bg_color":"#216D65","text_wrap":True,"valign":"vcenter"})
    title=w.add_format({"bold":True,"font_size":16,"font_color":"white","bg_color":"#17364B"})
    blue=w.add_format({"bold":True,"font_color":"white","bg_color":"#24688F","text_wrap":True})
    warn=w.add_format({"bold":True,"font_color":"#92400E","bg_color":"#FEF3C7","text_wrap":True,"valign":"vcenter"})
    numfmt=w.add_format({"num_format":"#,##0.00"})
    txt=w.add_format({"text_wrap":True,"valign":"vcenter"})
    for sh in (s,t):
        sh.hide_gridlines(2); sh.set_column("A:A",13); sh.set_column("B:B",45); sh.set_column("C:G",21); sh.set_landscape(); sh.fit_to_pages(1,0)
    s.freeze_panes(3,0)
    s.merge_range("A1:G1","RESULTADOS DE CONTROL | LECTURA INCOMPLETA",title)
    s.merge_range("A2:G2",(hospital or "Hospital no identificado")+" · "+CONVENIO,txt)
    s.merge_range("A3:G3","Período: "+(str(ini) if ini else "No leído")+" al "+(str(fin) if fin else "No leído"),txt)
    s.merge_range("A5:G5","01 | COMPARATIVA DE CANTIDADES",head)
    s.merge_range("A6:G6","NO EVALUABLE: faltan datos fiables para el control completo. Consultar Detalle.",warn); s.set_row(5,34)
    s.merge_range("A8:G8","02 | COMPARATIVA DE PRECIOS E IMPORTES",head)
    s.write_row("A9",["N° Renglón","Descripción","Precio Unitario ($)","Precio Total ($)","Total calculado","Diferencia","Resultado"],head); s.set_row(8,32)
    t.merge_range("A1:G1","DETALLE | DOCUMENTOS Y OBSERVACIONES",title)
    t.merge_range("A2:G2","ESTADÍSTICA DE USO · "+names[0],blue)
    t.write_row("A3",["RENGLON","Descripción","TASA DE USO TRIMESTRAL","STOCK ACTUAL","CANTIDADES SOLICITADAS"],blue)
    t.set_row(2,45)
    for i,(r,u,stock,q) in enumerate(d,4): t.write_row(i-1,0,[int(r),desc(int(r)),u,stock,q],numfmt)
    h=len(d)+6
    t.merge_range(h-1,0,h-1,6,"ANEXO I · REQUERIMIENTO · "+names[1],blue)
    t.write_row(h,0,["N° Renglón","Proveedor inferido","Cantidad en Unidades","Precio Unitario ($)","Precio Total ($)"],blue)
    t.set_row(h,42)
    for i,(r,q,p,v,prov) in enumerate(a,10):
        j=h+2+i-10; calc=cash(q*p); delta=cash(calc-v)
        t.write_row(j-1,0,[int(r),prov,q,p,v],numfmt)
        s.write(i-1,0,int(r)); s.write(i-1,1,desc(int(r)),txt); s.set_row(i-1,38)
        s.write_formula(i-1,2,f"=Detalle!D{j}",numfmt,p)
        s.write_formula(i-1,3,f"=Detalle!E{j}",numfmt,v)
        s.write_formula(i-1,4,f"=ROUND(Detalle!C{j}*C{i},2)",numfmt,calc)
        s.write_formula(i-1,5,f"=E{i}-D{i}",numfmt,delta)
        s.write_formula(i-1,6,f'=IF(ABS(F{i})<0.005,"COINCIDE PARCIAL","NO COINCIDE")',warn,"COINCIDE PARCIAL" if abs(delta)<.005 else "NO COINCIDE")
    k=10+len(a)
    s.merge_range(k-1,0,k-1,6,"TOTAL GENERAL NO VALIDADO · Control parcial de las filas leídas",warn); s.set_row(k-1,34)
    t.write(h+len(a)+2,0,"Total Anexo",blue)
    if total is not None: t.write(h+len(a)+2,1,total,numfmt)
    else: t.write(h+len(a)+2,1,"No leído",warn)
    t.merge_range(h+len(a)+4,0,h+len(a)+4,6,"OBSERVACIONES DE LECTURA",head)
    for i,msg in enumerate(issues,h+len(a)+5):
        t.merge_range(i,0,i,6,msg,warn); t.set_row(i,35)
    w.close(); return f.getvalue()

def single_control(file, is_order):
    # Un documento ausente no es un error de OCR ni una cantidad igual a cero.
    kind = "Anexo I · Requerimiento" if is_order else "Estadística de uso"
    pending = ("Falta la Declaración de Uso. Queda pendiente comparar las cantidades con el consumo y el stock."
               if is_order else "Falta el Anexo I. Quedan pendientes el período real, las cantidades requeridas y los importes.")
    issues = []
    period = "Referencia trimestral de 90 días"
    total = None
    hospital = ""
    try:
        if is_order:
            rows, start, end, total, notes = read_anexo(pages(file), [])
            issues.extend(notes)
            if start and end and start <= end:
                period = f"{start:%d/%m/%Y} al {end:%d/%m/%Y} · {(end-start).days+1} días"
            else:
                period = "Período sin verificar"
                issues.append("Revisar las fechas del Anexo I.")
            if total is None or not math.isfinite(total) or total < 0:
                total = None
                issues.append("No se pudo verificar el total impreso.")
        else:
            rows, hospital = read_dec(pages(file))
            if len({r[0] for r in rows}) != len(rows):
                issues.append("Hay renglones repetidos. Revisar cada registro por separado.")
            if any(r[1] != int(r[1]) for r in rows):
                issues.append("Verificar el separador decimal de las tasas de uso.")
    except Exception:
        return None, [], [], ["No se pudo leer el documento. Verificá el archivo y el campo de carga."], ""
    if not rows or any(r[0]<1 or any(not math.isfinite(v) or v<0 for v in r[:4]) for r in rows):
        return None, [], [], ["No se identificaron filas válidas. Revisá el tipo de documento y la calidad del escaneo."], ""
    stream = io.BytesIO()
    book = xlsxwriter.Workbook(stream, {"in_memory":True,"strings_to_formulas":False,"strings_to_urls":False})
    sheet = book.add_worksheet("Resultados de control")
    detail = book.add_worksheet("Detalle")
    def fmt(**kw):
        return book.add_format(dict(valign="vcenter", **kw))
    title = fmt(bg_color="#17364B",font_color="white",bold=True)
    header = fmt(bg_color="#216D65",font_color="white",bold=True,text_wrap=True)
    warning = fmt(bg_color="#FEF3C7",font_color="#92400E",text_wrap=True)
    red = fmt(bg_color="#FEE2E2",font_color="#991B1B")
    green = fmt(bg_color="#DCFCE7",font_color="#166534")
    wrap = fmt(text_wrap=True)
    qty = fmt(num_format="#,##0.###")
    money = fmt(num_format='"$" #,##0.00')
    description = " · ".join(x for x in (hospital,CONVENIO,period) if x)
    for sh in (sheet,detail):
        sh.hide_gridlines(2)
        sh.freeze_panes(3,0)
        sh.set_landscape()
        sh.fit_to_pages(1,0)
        sh.set_column("A:A",11)
        sh.set_column("B:B",40)
        sh.set_column("C:I",18)
        sh.set_column("H:I",23)
        sh.set_row(0,28)
        sh.set_row(1,31)
        sh.set_row(2,32)
        sh.set_row(3,52)
    sheet.merge_range("A1:I1","CONTROL PARCIAL · "+kind.upper(),title)
    sheet.merge_range("A2:I2",description,wrap)
    sheet.merge_range("A3:I3",pending,warning)
    detail.merge_range("A1:I1","DETALLE · "+kind.upper(),title)
    detail.merge_range("A2:I2",file.name,wrap)
    detail.merge_range("A3:I3",description,wrap)
    if is_order:
        cols=["N° Renglón","Descripción","Cantidad en Unidades","Precio Unitario ($)","Precio Total ($)","Total calculado","Diferencia","Aritmética","Precio en base"]
        raw=["N° Renglón","Proveedor según precio","Cantidad en Unidades","Precio Unitario ($)","Precio Total ($)"]
    else:
        cols=["RENGLON","Descripción","TASA DE USO TRIMESTRAL","STOCK ACTUAL","CANTIDADES SOLICITADAS","Necesidad a 90 días","Diferencia","Comparación a 90 días"]
        raw=["RENGLON","Descripción","TASA DE USO TRIMESTRAL","STOCK ACTUAL","CANTIDADES SOLICITADAS"]
    detail.write_row("A4",raw,header)
    sheet.write_row("A4",cols,header)
    results=[]
    for i,row in enumerate(rows,5):
        r=int(row[0])
        sheet.set_row(i-1,48)
        detail.set_row(i-1,48)
        sheet.write(i-1,0,r)
        sheet.write(i-1,1,desc(r),wrap)
        detail.write(i-1,0,r)
        if is_order:
            _,q,p,v,_=row
            opts=[o[0] for o in B.get(r,[]) if abs(o[5]-p)<1e-6]
            match="COINCIDE" if opts else ("REVISAR" if B.get(r) else "SIN REFERENCIA")
            detail.write(i-1,1,", ".join(opts) or "Sin identificar",wrap)
            calc=cash(q*p)
            delta=cash(calc-v)
            extra=[match]
            sheet.write(i-1,8,match,green if opts else warning)
            formula=f"=ROUND(C{i}*D{i},2)"
            diff=f"=ROUND(F{i}-E{i},2)"
        else:
            _,u,stock,q=row
            detail.write(i-1,1,desc(r),wrap)
            calc=max(0,u-stock)
            delta=round(q-calc,6)
            extra=[]
            formula=f"=MAX(0,C{i}-D{i})"
            diff=f"=ROUND(E{i}-F{i},6)"
        for j,value in enumerate(row[1:4],2):
            style=money if is_order and j>2 else qty
            detail.write(i-1,j,value,style)
            sheet.write_formula(i-1,j,f"=Detalle!{chr(65+j)}{i}",style,value)
        style=money if is_order else qty
        state="COINCIDE" if delta==0 else "DIFERENCIA"
        sheet.write_formula(i-1,5,formula,style,calc)
        sheet.write_formula(i-1,6,diff,style,delta)
        sheet.write_formula(i-1,7,f'=IF(G{i}=0,"COINCIDE","DIFERENCIA")',wrap,state)
        results.append([r,desc(r),*row[1:4],calc,delta,state,*extra])
    last=4+len(rows)
    sheet.autofilter(3,0,last-1,len(cols)-1)
    for state,color in (("COINCIDE",green),("DIFERENCIA",red)):
        sheet.conditional_format(f"H5:H{last}",{"type":"cell","criteria":"==","value":'"'+state+'"',"format":color})
    if is_order:
        rec=cash(sum(x[5] for x in results))
        reported=cash(sum(x[4] for x in results))
        sheet.merge_range(last,0,last,3,"Suma de renglones leídos",header)
        for c,value in (("E",reported),("F",rec)):
            sheet.write_formula(f"{c}{last+1}",f"=ROUND(SUM({c}5:{c}{last}),2)",money,value)
        if total is not None:
            sheet.merge_range(last+1,0,last+1,3,"Total impreso del Anexo I",header)
            sheet.write(last+1,4,total,money)
            sheet.merge_range(last+2,0,last+2,3,"Total calculado menos total impreso",header)
            sheet.write_formula(last+2,4,f"=ROUND(F{last+1}-E{last+2},2)",money,cash(rec-total))
            if cash(rec-total) or cash(reported-total):
                issues.append("El total del anexo difiere de la suma de los renglones. Revisar posibles omisiones.")
        summary=f"{len(rows)} renglones · Total recalculado $ {rec:,.2f}"
        if total is not None:
            summary+=f" · Diferencia con el total impreso $ {cash(rec-total):,.2f}"
        summary=summary.translate(str.maketrans(',.','.,'))
        if any(x[-1]!="COINCIDE" for x in results):
            issues.append("Hay precios sin coincidencia exacta en la base. Verificá proveedor y presentación.")
    else:
        summary=f"{len(rows)} registros · Necesidad orientativa = uso trimestral menos stock, con mínimo cero. Diferencia = solicitado menos necesidad."
    if any(x[6]!=0 for x in results):
        issues.append("Se detectaron diferencias en la comparación de los renglones leídos.")
    for k,msg in enumerate([summary]+issues,last+4):
        sheet.merge_range(k,0,k,8,msg,warning if k>last+4 else wrap)
        sheet.set_row(k,32)
    book.close()
    return stream.getvalue(),cols,results,issues,description+" · "+summary

st.title("Control de requerimientos · Fórmulas nutricionales")
st.caption(CONVENIO+" · "+PROCESO+" | "+str(sum(len(x) for x in B.values()))+" adjudicaciones")
st.info("Cargá uno o ambos documentos. Con uno se genera un control parcial. Al agregar el segundo, se cruzan automáticamente los datos.")
c1,c2=st.columns(2)
f1=c1.file_uploader("Declaración de Uso",type=["pdf","png","jpg","jpeg","tif","tiff"],key="fn_dec")
f2=c2.file_uploader("Anexo I de Requerimiento",type=["pdf","png","jpg","jpeg","tif","tiff"],key="fn_req")
if not f1 and not f2:
    st.session_state.pop("fn_auto",None)
    st.session_state.pop("fn_single",None)
    st.stop()
if not f1 or not f2:
    st.session_state.pop("fn_auto",None)
    file=f2 or f1
    is_order=bool(f2)
    key=("single-headers-v2",is_order,file.name,hashlib.sha256(file.getvalue()).digest())
    if st.session_state.get("fn_single",(None,))[0]!=key:
        with st.spinner("Leyendo el documento y preparando el control parcial…"):
            st.session_state["fn_single"]=(key,single_control(file,is_order))
    data,cols,results,issues,summary=st.session_state["fn_single"][1]
    if data:
        st.info("Control parcial · "+("Falta la Declaración de Uso para comparar cantidades." if is_order else "Falta el Anexo I para verificar el período, las cantidades y los importes."))
        st.download_button("Descargar Excel de control parcial",data,"Control_"+("Anexo_I" if is_order else "Declaracion_de_Uso")+".xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",type="primary")
        st.caption(summary)
    for msg in issues:
        st.warning(msg)
    if data:
        st.dataframe(pd.DataFrame(results,columns=cols),hide_index=True,use_container_width=True)
    st.stop()
st.session_state.pop("fn_single",None)
key="headers-v3-"+hashlib.sha256(hashlib.sha256(f1.getvalue()).digest()+hashlib.sha256(f2.getvalue()).digest()).hexdigest()
if "fn_auto" not in st.session_state or st.session_state["fn_auto"][0]!=key:
    with st.spinner("Procesando ambos documentos y generando el control…"):
        d=[]; a=[]; h=""; ini=fin=total=None; issues=[]
        try:
            sizes={}
            d,h=read_dec(pages(f1),sizes)
        except Exception:
            issues.append("No se pudo leer la Declaración de Uso.")
        try:
            a,ini,fin,total,notes=read_anexo(pages(f2),d)
            issues.extend(notes)
        except Exception:
            issues.append("No se pudo leer el Anexo I.")
        def valid(x): return isinstance(x,(int,float)) and math.isfinite(x) and x>=0
        def valid_row(row): return all(valid(x) for x in row[:4]) and row[0]==int(row[0]) and row[0]>=1
        if any(not valid_row(x) for x in d+a): issues.append("Se detectaron filas inválidas o números no reconocidos.")
        d=[x for x in d if valid_row(x)]; a=[x for x in a if valid_row(x)]
        if not d: issues.append("No se extrajeron renglones de la Declaración de Uso.")
        if not a: issues.append("No se extrajeron renglones del Anexo I.")
        if len({x[0] for x in d})!=len(d): issues.append("Renglones duplicados en la Declaración; no se puede determinar la tasa de uso.")
        if not h.strip(): issues.append("No se identificó el hospital en la Declaración.")
        if ini is None or fin is None or fin<ini: issues.append("No se pudo identificar un período de consumo válido.")
        if total is None or not valid(total):
            issues.append("No se pudo leer el importe total impreso del Anexo.")
            total=None
        base=90; refs={}
        for row in d+a:
            r=int(row[0]); contents={o[2] for o in B.get(r,[])}
            refs[r]=next(iter(contents)) if len(contents)==1 else 0
        refs.update(sizes)
        names=(f1.name,f2.name)
        if issues:
            data=partial_excel(d,a,ini,fin,total,h,names,issues)
            res=[]
        else:
            days=(fin-ini).days+1
            res=evaluate(d,a,refs,days,base)
            data=make_excel(d,a,refs,ini,fin,base,total,h,names)
        st.session_state["fn_auto"]=(key,data,res,issues,d,a,ini,fin,total,h)
_,data,res,issues,d,a,ini,fin,total,h=st.session_state["fn_auto"]
st.download_button("Descargar Excel de control",data,"Control_Convenio_Formulas.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",type="primary")
if issues:
    st.warning("Control incompleto. El Excel descargable indica los datos que no se pudieron leer, sin darlos por correctos.")
    with st.expander("Observaciones de lectura"):
        for msg in issues: st.write(msg)
else:
    rec=sum(cash(x[1]*x[2]) for x in a)
    good_money=abs(rec-total)<.005 and abs(sum(x[3] for x in a)-total)<.005 and all(abs(cash(x[1]*x[2])-x[3])<.005 for x in a)
    qty_ok=sum(x[-1]=="COINCIDE" for x in res)
    dm={int(x[0]):x for x in d}
    use_ok=sum(r in dm and abs(need-decl)<1e-6 for r,need,decl,ref,norm,state in res)
    packs={r:presentation(r,a,norm) for r,_,_,_,norm,_ in res}
    c=st.columns(4)
    c[0].metric("Entre documentos",f"{qty_ok}/{len(res)}")
    c[1].metric("Según uso y stock",f"{use_ok}/{len(d)}")
    c[2].metric("Importe recalculado",f"$ {rec:,.2f}")
    c[3].metric("Diferencia total",f"$ {rec-total:,.2f}")
    if qty_ok==len(res) and use_ok==len(d) and good_money and "REVISAR" not in packs.values():
        st.success("Coinciden documentos, necesidad calculada e importes.")
    else:
        st.warning("Hay diferencias o datos por revisar. Consultá cada control por separado.")
    missing=sorted({r[0] for r in d}-{r[0] for r in a})
    if missing:
        st.warning("Renglones de la declaración ausentes en el Anexo I: "+", ".join(map(str,missing)))
    if any(not float(row[1]).is_integer() for row in d):
        st.warning("Se detectaron tasas de uso con decimales. Revisá la unidad y el separador decimal en la hoja Detalle.")
    with st.expander("Ver resultados del control"):
        st.caption(f"{h} · {(fin-ini).days+1} días de consumo · base trimestral 90 días")
        def paint(v): return {"COINCIDE":"background-color:#DCFCE7;color:#166534","NO COINCIDE":"background-color:#FEE2E2;color:#991B1B","SIN EQUIVALENCIA":"background-color:#FEF3C7;color:#92400E"}.get(v,"")
        st.subheader("01 · Cantidades entre documentos")
        raw={r:[x[1] for x in a if int(x[0])==r] for r in dm.keys()|{int(x[0]) for x in a}}
        st.caption("Las cantidades originales se comparan después de convertirlas a gramos o mililitros. El control de envases es independiente.")
        qd=pd.DataFrame([[r,desc(r)," + ".join(f"{q:g}" for q in raw[r]) or "—",decl if r in dm else None,packs[r],decl*ref if ref and r in dm else None,norm,None if norm is None else norm-decl*ref,state] for r,need,decl,ref,norm,state in res],columns=["N° Renglón","Descripción","Cantidad en Unidades","CANTIDADES SOLICITADAS","Presentación","Estadística de uso g/ml","Anexo g/ml","Anexo menos declaración","Resultado"])
        st.dataframe(qd.style.map(paint,subset=["Resultado"]).format(precision=2,na_rep="—"),hide_index=True,use_container_width=True)
        st.subheader("02 · Necesidad según consumo y stock")
        st.caption("Unidades de la declaración. Necesidad = uso trimestral × días / 90 menos stock, con mínimo cero.")
        usage=pd.DataFrame([[r,dm[r][2],dm[r][1],need,decl,decl-need,"COINCIDE" if abs(decl-need)<1e-6 else "NO COINCIDE"] for r,need,decl,ref,norm,state in res if r in dm],columns=["RENGLON","STOCK ACTUAL","TASA DE USO TRIMESTRAL","Necesidad","CANTIDADES SOLICITADAS","Solicitado menos necesidad","Resultado"])
        st.dataframe(usage.style.map(paint,subset=["Resultado"]).format(precision=3),hide_index=True,use_container_width=True)
        st.subheader("03 · Precios e importes")
        pd2=pd.DataFrame([[int(r),desc(int(r)),q,p,v,cash(q*p),cash(q*p-v),"COINCIDE" if abs(cash(q*p)-v)<.005 else "NO COINCIDE"] for r,q,p,v,prov in a],columns=["N° Renglón","Descripción","Cantidad en Unidades","Precio Unitario ($)","Precio Total ($)","Total calculado","Diferencia","Resultado"])
        st.dataframe(pd2.style.map(paint,subset=["Resultado"]).format(precision=2),hide_index=True,use_container_width=True)
