import os, pymupdf, openpyxl, docx, email, sys
ROOT='/filesystem/Birchwood'
OUT='/filesystem/work/txt'
def safe(p): return os.path.basename(p).replace('/','_')
for dp,dn,fn in os.walk(ROOT):
    for f in fn:
        p=os.path.join(dp,f)
        base=safe(p)
        try:
            if f.lower().endswith('.pdf'):
                doc=pymupdf.open(p)
                with open(os.path.join(OUT,base+'.txt'),'w') as o:
                    for i,pg in enumerate(doc):
                        o.write(f'\n===== PAGE {i+1} =====\n')
                        o.write(pg.get_text())
            elif f.lower().endswith('.xlsx'):
                wb=openpyxl.load_workbook(p,data_only=True)
                with open(os.path.join(OUT,base+'.txt'),'w') as o:
                    for ws in wb.worksheets:
                        o.write(f'\n===== SHEET {ws.title} ({ws.max_row}x{ws.max_column}) =====\n')
                        for r in ws.iter_rows(values_only=True):
                            if any(c is not None and str(c).strip()!='' for c in r):
                                o.write(' | '.join('' if c is None else str(c) for c in r)+'\n')
            elif f.lower().endswith('.docx'):
                d=docx.Document(p)
                with open(os.path.join(OUT,base+'.txt'),'w') as o:
                    for para in d.paragraphs:
                        o.write(para.text+'\n')
                    for t in d.tables:
                        o.write('\n--TABLE--\n')
                        for r in t.rows:
                            o.write(' | '.join(c.text.replace('\n',' / ') for c in r.cells)+'\n')
            elif f.lower().endswith('.eml'):
                msg=email.message_from_file(open(p))
                with open(os.path.join(OUT,base+'.txt'),'w') as o:
                    for k,v in msg.items(): o.write(f'{k}: {v}\n')
                    o.write('\n')
                    for part in msg.walk():
                        if part.get_content_type()=='text/plain':
                            o.write(part.get_payload(decode=True).decode('utf8','replace'))
        except Exception as e:
            print('ERR',p,e)
print('done')
