# -*- coding: utf-8 -*-
"""Inyecta datos/datos.json dentro de app/_template.html y genera el
programa final autocontenido SistemaGestionMP2026.html."""
import os
RAIZ=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
tpl=open(os.path.join(RAIZ,"app","_template.html"),encoding="utf-8").read()
datos=open(os.path.join(RAIZ,"datos","datos.json"),encoding="utf-8").read()
out=tpl.replace("/*__DATOS__*/{}", datos, 1)
assert "/*__DATOS__*/" not in out, "No se reemplazó el marcador de datos"
dest=os.path.join(RAIZ,"SistemaGestionMP2026.html")
open(dest,"w",encoding="utf-8").write(out)
print("Generado:", dest, len(out), "bytes")
