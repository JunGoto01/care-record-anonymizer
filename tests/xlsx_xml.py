"""Local ZIP/XML inspection; all callers supply fabricated fixtures only."""
import sys, io, zipfile, json, xml.etree.ElementTree as ET
data=sys.stdin.buffer.read()
with zipfile.ZipFile(io.BytesIO(data)) as z:
    if sys.argv[1]=='inspect':
        needles=sys.argv[2:]
        hits={n:[p for p in z.namelist() if n in z.read(p).decode('utf-8',errors='replace')] for n in needles}
        print(json.dumps(hits,ensure_ascii=True))
    elif sys.argv[1]=='rich':
        dest=io.BytesIO()
        ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        with zipfile.ZipFile(dest,'w',zipfile.ZIP_DEFLATED) as out:
            for p in z.namelist():
                b=z.read(p)
                if p=='xl/sharedStrings.xml':
                    tree=ET.fromstring(b)
                    for si in tree:
                        t=si.find(ns+'t')
                        if t is not None:
                            si.remove(t)
                            r=ET.SubElement(si,ns+'r')
                            pr=ET.SubElement(r,ns+'rPr')
                            ET.SubElement(pr,ns+'b')
                            r.append(t)
                    b=ET.tostring(tree,encoding='utf-8',xml_declaration=True)
                out.writestr(p,b)
        sys.stdout.buffer.write(dest.getvalue())
