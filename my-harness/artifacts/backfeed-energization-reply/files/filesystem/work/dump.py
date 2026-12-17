import pymupdf, sys
p=sys.argv[1]
d=pymupdf.open(p)
for i,page in enumerate(d):
    print(f"=== PAGE {i+1}/{len(d)} ===")
    print(page.get_text())
