# Genera comercios.js a partir del Excel de comercios adheridos.
# Uso:  python build_data.py "ruta/al/Listado comercios adheridos ok.xlsx"
import sys, json, re, openpyxl

SRC = sys.argv[1] if len(sys.argv) > 1 else r"C:/Users/casia/Desktop/Listado comercios adheridos ok.xlsx"

# Categorías: primera regla que coincida (sobre el nombre en minúsculas)
CATS = [
    ("alimentacion", "Alimentación", ["carne", "carnic", "charcut", "xarcut", "frutas", "peixat", "pescat", "poller", "huevos", "horno", "bona miga", "pastisseria", "helados", "mar sal", "pa pernis", "bodega", "les espigues", "piñonero"]),
    ("hosteleria", "Hostelería", ["bar ", "hamburgues", "meson", "caf", "ca ximo", "chicken", "italian oven"]),
    ("belleza", "Belleza y estética", ["peluq", "belleza", "hair", "studio by", "perfum", "tisores", "selenis", "sublime", "iluminata", "zen sen", "elvira", "sombra aqu"]),
    ("salud", "Salud y bienestar", ["clinic", "clínic", "dental", "noudent", "farmac", "farmaorto", "fisio", "osteopat", "optic", "óptic", "afflelou", "herborist", "pilates", "salud activa", "vittal", "cbd", "nutri club"]),
    ("moda", "Moda y complementos", ["calzados", "joyer", "lencer", "ropa", "indigo", "composturas"]),
    ("hogar", "Hogar y decoración", ["mueble", "mobiliario", "colchon", "somniar", "textil", "lampar", "flor", "flors", "euronics"]),
    ("ocio", "Ocio, regalos y cultura", ["loteria", "lotería", "music", "ludoteca", "pandilla", "voz de marta", "papeler", "pigmento", "copies", "hipperoffice", "viatges", "art music"]),
    ("servicios", "Servicios y otros", ["canina", "talleres", "seguros", "chemauto"]),
]

def cat_of(name):
    n = " " + name.lower() + " "
    for key, _, words in CATS:
        if any(w in n for w in words):
            return key
    if "canina" in n or "mimos" in n:
        return "servicios"
    return "servicios"

FIX = {
    "TRFALGAR": "Trafalgar", "Trafalfar": "Trafalgar", "JONOT": "Joanot",
    "FVERRER": "Ferrer", "SENACIONES": "SENSACIONES", "REPACION": "REPARACIÓN",
}
ADDR_FIX = [("Mercado Municipal de", "Mercado Municipal"), ("Pio Xii", "Pío XII"), ("n • 2", "nº 2"),
    ("Carrer 1°maig", "Carrer 1º de Maig"), ("C/ trafalgar n 37", "C/ Trafalgar nº 37"),
    ("Abat Guillem D´agullo", "Abat Guillem d'Agulló"), ("la Torreta ,11", "la Torreta, 11"),
    ("L'estació", "l'Estació"), ("C/ mare", "C/ Mare"), ("Villalba de Lugo,6", "Villalba de Lugo, 6"),
    ("Pizarro,54", "Pizarro, 54"), ("Mayo,12", "Mayo, 12"), ("Mayo,19", "Mayo, 19"),
    ("Avenida Sant Onofre n56", "Avenida Sant Onofre nº 56"), ("Avenida San Onofre n 35", "Avenida San Onofre nº 35"),
    ("Blasco Ibañez n6", "Blasco Ibáñez nº 6"), ("Mayo n30", "Mayo nº 30"), ("Solferit n2", "Solferit nº 2"),
    ("Cajal n1", "Cajal nº 1"), ("Número", "nº"), ("Jesus Morante Borras, 32-b-izq.", "Jesús Morante Borrás, 32-B izq.")]
SMALL = {"de", "del", "la", "las", "el", "los", "y", "i", "s/n", "n", "d'", "l'"}

def nice_addr(a):
    a = re.sub(r"\s+", " ", a or "").strip().strip(",")
    for k, v in FIX.items():
        a = a.replace(k, v)
    a = re.sub(r"\s*quart de poblet\s*$", "", a, flags=re.I).strip().rstrip(",")
    words = []
    for i, w in enumerate(a.split(" ")):
        lw = w.lower()
        if i and lw in SMALL:
            words.append(lw)
        elif re.match(r"^[\dºª⁰n°\-/.,]+[a-z]?$", lw) or lw in ("bj", "bajo", "dcha.", "izq.", "s/n"):
            words.append(lw if not re.match(r"^\d", lw) else w.upper() if len(w) <= 4 else w)
        else:
            words.append(w[:1].upper() + w[1:].lower())
    out = " ".join(words)
    out = re.sub(r"\bAvda\.?", "Avda.", out, flags=re.I)
    out = re.sub(r"\bAv\.?(?=\s)", "Av.", out)
    out = re.sub(r"\bC/\.?\s*", "C/ ", out, flags=re.I)
    out = re.sub(r"D'o", "d'O", out).replace("D´o", "d'O").replace("d´o", "d'O")
    out = out.replace("n⁰", "nº").replace("N⁰", "nº")
    for k, v in ADDR_FIX:
        out = out.replace(k, v)
    return out

def nice_name(n):
    n = re.sub(r"\s+", " ", n).strip()
    for k, v in FIX.items():
        n = n.replace(k, v)
    n = n.replace("9 D'OCTU", "9 D'OCTUBRE") if n.endswith("D'OCTU") else n
    return n

wb = openpyxl.load_workbook(SRC)
ws = wb.active
items = []
for row in ws.iter_rows(min_row=2, values_only=True):
    name, addr = (row + (None, None))[:2]
    if not name or not str(name).strip():
        continue
    name = nice_name(str(name))
    items.append({"n": name, "a": nice_addr(str(addr or "")), "c": cat_of(name)})

items.sort(key=lambda x: x["n"].lower())
cats = [{"id": k, "label": l} for k, l, _ in CATS]
with open("comercios.js", "w", encoding="utf-8") as f:
    f.write("// Generado con build_data.py — no editar a mano.\n")
    f.write("window.CATEGORIAS = " + json.dumps(cats, ensure_ascii=False) + ";\n")
    f.write("window.COMERCIOS = " + json.dumps(items, ensure_ascii=False, indent=0) + ";\n")

from collections import Counter
print(len(items), Counter(i["c"] for i in items))
for i in items:
    print(f'{i["c"]:13} | {i["n"]} | {i["a"]}')
