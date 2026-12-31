"""Genera data/products.json del catálogo Cadenas de Farmacias y Droguerías.

Uso: python3 herramientas/generar.py "/ruta/Base Precios DDMMAAAA.xlsx" [ruta catálogo Bienestar]

Toma textos y fotos del catálogo Bienestar (por defecto ~/nutresa-bienestar-catalogo),
le suma herramientas/productos_extra.json y aplica los precios del canal. Copia las fotos usadas.

Precio para cadenas de droguerías (hoja BD), del más específico al más general:
  1. Descr.Gr.1 = "Drog AU de Cadenas" / "Drog Mostrad. Caden"
  2. Descr.GClt = "Cadenas de Farmacias"
  3. Descr.CDis = "Grandes Cadenas" (las cadenas de droguerías están en este canal)
  4. Precio general (sin canal, grupo ni segmento)
  5. Droguerías / Farmacias independientes (se marca con la nota "Solo droguerías")
Si hay varias filas en el mismo nivel, se toma la de "Válido de" más reciente.
PV = columna PV; PSP = PSP o PSP1, redondeado a la centena.
Los productos sin precio en ningún nivel quedan fuera y se listan en pantalla.
"""
import datetime as dt, json, sys, pathlib, shutil, openpyxl

RAIZ = pathlib.Path(__file__).resolve().parent.parent
base = sys.argv[1]
BIENESTAR = pathlib.Path(sys.argv[2] if len(sys.argv) > 2 else pathlib.Path.home() / "nutresa-bienestar-catalogo")
rows = list(openpyxl.load_workbook(base, read_only=True, data_only=True)["BD"].iter_rows(values_only=True))[1:]
cat = json.loads((BIENESTAR / "data/products.json").read_text())
codigos = {p["codigo"] for p in cat}
for e in json.loads((RAIZ / "herramientas/productos_extra.json").read_text()):
    if e["codigo"] not in codigos:
        cat.append({"imagen": "images/placeholder.svg", "imagen_miniatura": "images/placeholder.svg",
                    "imagen_tabla_nutricional": "", "ingredientes": "", "por_que_recomendarlo": "", **e})

def fecha(s):
    d, m, a = s.split(".")
    return dt.date(min(int(a), 9999), int(m), int(d))

def num(x):
    try: return float(x)
    except (TypeError, ValueError): return None

hoy = dt.date.today()
por_codigo = {}
for r in rows:
    if r[4]: continue  # precios por oficina de ventas: no aplican
    if not (fecha(r[13]) <= hoy <= fecha(r[14])): continue
    if not num(r[24]): continue  # filas con PV vacío o en 0 no cuentan
    por_codigo.setdefault(r[2], []).append(r)

NIVELES = [
    lambda r: r[11] in ("Drog AU de Cadenas", "Drog Mostrad. Caden"),
    lambda r: r[9] == "Cadenas de Farmacias" and not r[11],
    lambda r: r[7] == "Grandes Cadenas" and not r[9] and not r[11],
    lambda r: not any(r[i] for i in (6, 8, 10, 11)),
    # Último recurso: precio solo para droguerías / farmacias independientes
    lambda r: r[9] in ("Droguerías", "Farmacias Indepen AU", "Farmacias Indepen TR", "Droguerías de Retail") and not r[11],
]

salida, sin_precio = [], []
for p in cat:
    fila = None
    for n_nivel, nivel in enumerate(NIVELES):
        m = [r for r in por_codigo.get(p["codigo"], []) if nivel(r)]
        if m:
            fila = max(m, key=lambda r: fecha(r[13]))
            break
    if not fila:
        sin_precio.append(f'{p["codigo"]} {p["nombre"]}')
        continue
    q = dict(p)
    if n_nivel == len(NIVELES) - 1:
        q["nota"] = "Solo droguerías"
    q["precio_empresa_cliente"] = round(num(fila[24]))
    psp = num(fila[26]) or num(fila[27])
    q["precio_sugerido_publico"] = int(round(psp / 100) * 100) if psp else None
    salida.append(q)

for q in salida:
    for k in ("imagen", "imagen_miniatura", "imagen_tabla_nutricional"):
        src = q.get(k) or ""
        if src.startswith("images/productos/") and (BIENESTAR / src).exists():
            (RAIZ / src).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(BIENESTAR / src, RAIZ / src)
(RAIZ / "data/products.json").write_text(json.dumps(salida, ensure_ascii=False, indent=2) + "\n")
print(f"{len(salida)} productos con precio para cadenas de droguerías")
for s in sin_precio: print("SIN PRECIO (excluido):", s)
