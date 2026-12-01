"""Recalcula um .xlsx no LibreOffice (headless) e salva com valores em cache; opcionalmente exporta PDF.
Uso: python3 recalc.py entrada.xlsx saida.xlsx [saida.pdf]"""
import os, subprocess, sys, time, uno
from com.sun.star.beans import PropertyValue

def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p

src, dst = map(os.path.abspath, sys.argv[1:3]); pdf = os.path.abspath(sys.argv[3]) if len(sys.argv) > 3 else None
proc = subprocess.Popen(["soffice", "--headless", "--invisible", "--norestore",
    "--accept=socket,host=127.0.0.1,port=2002;urp;"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
ctx = uno.getComponentContext()
res = ctx.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", ctx)
for _ in range(60):
    try: rc = res.resolve("uno:socket,host=127.0.0.1,port=2002;urp;StarOffice.ComponentContext"); break
    except Exception: time.sleep(0.5)
desk = rc.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", rc)
doc = desk.loadComponentFromURL(uno.systemPathToFileUrl(src), "_blank", 0, (pv("Hidden", True),))
doc.calculateAll()
doc.storeToURL(uno.systemPathToFileUrl(dst), (pv("FilterName", "Calc MS Excel 2007 XML"),))
if pdf:
    doc.storeToURL(uno.systemPathToFileUrl(pdf), (pv("FilterName", "calc_pdf_Export"),))
doc.close(True)
try: desk.terminate()
except Exception: pass
proc.wait(timeout=30); print("recalc ok:", dst, pdf or "")
