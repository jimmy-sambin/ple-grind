import os, pymupdf, openpyxl, docx, json
out={}
for root,dirs,files in os.walk('.'):
    if './work' in root: continue
    for fn in files:
        p=os.path.join(root,fn)
        txt=None
        try:
            if fn.lower().endswith('.pdf'):
                d=pymupdf.open(p); txt="\n".join(pg.get_text() for pg in d)
            elif fn.lower().endswith('.xlsx'):
                wb=openpyxl.load_workbook(p,data_only=True)
                parts=[]
                for ws in wb:
                    parts.append(f"[sheet {ws.title}]")
                    for row in ws.iter_rows(values_only=True):
                        if any(c is not None for c in row):
                            parts.append(" | ".join("" if c is None else str(c) for c in row))
                txt="\n".join(parts)
            elif fn.lower().endswith('.docx'):
                d=docx.Document(p)
                parts=[para.text for para in d.paragraphs]
                for t in d.tables:
                    for r in t.rows:
                        parts.append(" | ".join(c.text for c in r.cells))
                txt="\n".join(parts)
            elif fn.lower().endswith('.eml'):
                txt=open(p,encoding='utf-8',errors='replace').read()
        except Exception as e:
            txt=f"ERR {e}"
        if txt is not None:
            out.setdefault(p, txt)
os.makedirs('work/txt',exist_ok=True)
for p,t in out.items():
    name=p.replace('./','').replace('/','__')+'.txt'
    open('work/txt/'+name,'w').write(t)
print(len(out),"files")
