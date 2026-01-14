import os, re, base64, requests, pandas as pd
from dotenv import load_dotenv
from unidecode import unidecode  # normaliza tildes y mayúsculas
from xlsxwriter.utility import xl_rowcol_to_cell

# =========================
# CONFIGURACIÓN
# =========================
load_dotenv()
ORG         = "grupobancolombia"
PROJECT     = "Vicepresidencia Servicios de Tecnología"
TEAM_NAME   = "APONSD004 - DISPONIBILIDAD"
SPRINT_NAME = "Sprint 233"
PAT         = os.getenv("AZURE_PAT")
OUTFILE     = f"output/sprint_{SPRINT_NAME.replace(' ', '_')}.xlsx"

AUTH = base64.b64encode(f":{PAT}".encode()).decode()
HEADERS = {
    "Accept": "application/json",
    "Authorization": f"Basic {AUTH}",
    "Content-Type": "application/json"
}
base = f"https://dev.azure.com/{ORG}/{PROJECT}/{TEAM_NAME}/_apis"

# =========================
# FUNCIONES DE AZURE
# =========================
def get_team_area_root():
    url = f"{base}/work/teamsettings/teamfieldvalues?api-version=7.1-preview.1"
    r = requests.get(url, headers=HEADERS)
    r.raise_for_status()
    return r.json()["values"][0]["value"]

def get_iteration_path_by_name(name):
    url = f"{base}/work/teamsettings/iterations?api-version=7.1-preview.1"
    r = requests.get(url, headers=HEADERS)
    r.raise_for_status()
    for it in r.json()["value"]:
        if it["name"] == name:
            return it["path"]
    raise RuntimeError(f"No se encontró el sprint '{name}'")

def run_wiql(area_root, sprint_path):
    wiql_url = f"https://dev.azure.com/{ORG}/{PROJECT}/_apis/wit/wiql?api-version=7.1-preview.2"
    wiql = {
        "query": (
            "SELECT [System.Id], [System.Title], [System.WorkItemType], [System.State] "
            "FROM WorkItemLinks "
            f"WHERE ([Source].[System.AreaPath] UNDER '{area_root}') "
            f"AND ([Source].[System.IterationPath] UNDER '{sprint_path}') "
            "AND [System.Links.LinkType] = 'System.LinkTypes.Hierarchy-Forward' "
            "MODE (Recursive)"
        )
    }
    r = requests.post(wiql_url, json=wiql, headers=HEADERS)
    r.raise_for_status()
    links = r.json().get("workItemRelations", [])
    return list({l["target"]["id"] for l in links if "target" in l})

def fetch_items(ids):
    rows = []
    for i in range(0, len(ids), 180):
        batch = ids[i:i+180]
        url = (
            f"https://dev.azure.com/{ORG}/{PROJECT}/_apis/wit/workitems"
            f"?ids={','.join(map(str,batch))}"
            f"&fields=System.Id,System.Title,System.AssignedTo,System.Tags,System.Parent"
            f"&api-version=7.1-preview.3"
        )
        r = requests.get(url, headers=HEADERS)
        r.raise_for_status()
        for it in r.json()["value"]:
            f = it["fields"]
            assigned = f.get("System.AssignedTo", {})
            rows.append({
                "ID": it["id"],
                "Título": f.get("System.Title", ""),
                "Asignado a": assigned.get("displayName", "No Asignado"),
                "TagsList": (f.get("System.Tags", "") or "").split(";")
            })
    return rows

# =========================
# FUNCIONES AUXILIARES
# =========================
def extraer_horas(tags):
    total = 0
    for t in tags:
        m = re.match(r"(\d+(?:\.\d+)?)h", t.strip().lower().replace(" ", ""))
        if m:
            total += float(m.group(1))
    return total

# =========================
# MAIN
# =========================
def main():
    os.makedirs("output", exist_ok=True)

    area_root = get_team_area_root()
    sprint_path = get_iteration_path_by_name(SPRINT_NAME)
    ids = run_wiql(area_root, sprint_path)
    rows = fetch_items(ids)

    df = pd.DataFrame(rows)
    if df.empty:
        print("⚠️ Sin work items encontrados.")
        return

    df["Horas"] = df["TagsList"].apply(extraer_horas)
    df["Asignado a"] = df["Asignado a"].apply(lambda x: unidecode(x.strip().lower()))

    # =========================
    # CAPACIDADES (ORIGINAL)
    # =========================
    capacidades = {
        "jhon edison quintero ocampo": 62,
        "didier robinson giraldo giraldo": 62,
        "carlos alberto castellanos rodriguez": 62,
        "edward mauricio pinzon urrego": 62,
        "geovanny andres bastidas cadavid": 62,
        "jonathan ferney alvarez munoz": 62,
        "juan sebastian pena villamizar": 62,
        "lina marcela galeano ramirez": 35,
        "maricel jimenez gomez": 62,
        "juan david castro agudelo": 62,
        "deiby josher rendon hoyos": 62,
        "adrian enrique quintero monterrosa": 35,
        "no asignado": 62
    }

    # ======================================================
    # <<< MODIFICACIÓN >>>
    # SOLO LEE CAPACIDAD DESDE EL EXCEL SI EXISTE
    # ======================================================
    if os.path.exists(OUTFILE):
        try:
            cap_excel = pd.read_excel(
                OUTFILE,
                sheet_name="Sprint_Detalle",
                usecols=["Asignado a", "Capacidad"]
            )
            cap_excel["Asignado a"] = cap_excel["Asignado a"].apply(
                lambda x: unidecode(str(x).strip().lower())
            )

            for _, row in cap_excel.iterrows():
                if row["Asignado a"] in capacidades:
                    capacidades[row["Asignado a"]] = row["Capacidad"]

            print("✔ Capacidad actualizada desde Excel")
        except Exception:
            print("⚠ No se pudo leer Capacidad del Excel, se usan valores del código")

    # =========================
    # CÁLCULOS (IGUAL)
    # =========================
    horas_agr = df.groupby("Asignado a", dropna=False)["Horas"].sum().reset_index()
    historias_agr = df.groupby("Asignado a", dropna=False)["ID"].count().reset_index(name="Total de Historias")

    cap_df = pd.DataFrame([{"Asignado a": n, "Capacidad": c} for n, c in capacidades.items()])
    resumen = cap_df.merge(horas_agr, on="Asignado a", how="left").merge(historias_agr, on="Asignado a", how="left")

    resumen["Horas"] = resumen["Horas"].fillna(0)
    resumen["Total de Historias"] = resumen["Total de Historias"].fillna(0).astype(int)
    resumen["Disponible"] = resumen["Capacidad"] - resumen["Horas"]
    resumen["Uso %"] = (resumen["Horas"] / resumen["Capacidad"]).where(resumen["Capacidad"] > 0, 0) * 100

    resumen = resumen[["Asignado a", "Capacidad", "Horas", "Disponible", "Uso %", "Total de Historias"]]

    # =========================
    # CREAR EXCEL (IGUAL)
    # =========================
    with pd.ExcelWriter(OUTFILE, engine="xlsxwriter") as writer:
        wb = writer.book
        ws = wb.add_worksheet("Sprint_Detalle")
        writer.sheets["Sprint_Detalle"] = ws

        fmt_title = wb.add_format({"bold": True, "align": "center", "bg_color": "#002060", "font_color": "white", "border": 1})
        fmt_head = wb.add_format({"bold": True, "align": "center", "bg_color": "#305496", "font_color": "white", "border": 1})
        fmt_center = wb.add_format({"align": "center", "border": 1})

        ws.merge_range("A1:F1", f"TOTAL GENERAL - EQUIPO SOLUCIONADOR | {SPRINT_NAME}", fmt_title)
        ws.write_row("A3", ["Asignado a", "Capacidad", "Horas Usadas", "Disponible", "% Uso", "Total de Historias"], fmt_head)

        for idx, (_, row) in enumerate(resumen.iterrows(), start=3):
            ws.write_row(idx, 0, row.values, fmt_center)

        ws.set_column("A:A", 40)
        ws.set_column("B:F", 15)

    print(f"\n✅ Reporte actualizado correctamente: {OUTFILE}")

if __name__ == "__main__":
    main()
