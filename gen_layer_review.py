"""Generate a static HTML page for manual layer review.

Reads all source DXFs collected by merge_master_lines.collect_files(), groups
entities by layer, and writes a single self-contained HTML file with:

- One <details> section per source file
- A Plotly chart per file (lazy-init on open) with one trace per layer
- A table of layers with: entity count, type breakdown, current theme,
  and two dropdowns (Category / Discipline + Status) per layer
- localStorage persistence + Download/Upload JSON buttons
"""
import json
import os
import sys
import unicodedata

import ezdxf

sys.stdout.reconfigure(encoding="utf-8")

# Reuse the canonical file list and theme rules
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import merge_master_lines as mml

SRC_DIR = (
    r"C:/Users/edkjo/DC/ACCDocs/Skiplum AS/Skiplum Backup/Project Files/"
    r"10016 - Kistefos/03_Ut/08_Tegninger/DXF_NTM/Global"
)
OUT_HTML = os.path.join(os.path.dirname(os.path.abspath(__file__)), "layer_review.html")

CATEGORIES = [
    "",
    "Architecture",
    "Landscape",
    "Roads/Infrastructure",
    "Water/Sewer",
    "Survey",
    "Municipal/Kartdata",
    "Markers/Helpers",
    "Text/Annotations",
    "Other/Unclear",
]
DISCIPLINES = ["", "ARK", "LARK", "RIVeg", "RIVA", "Survey", "Municipality", "INT"]
STATUSES = ["", "New", "Existing", "N/A"]

# Round coords to 3 decimals (mm) to keep JSON compact
RND = 3


def extract_layer_geometry(msp):
    """Group entities by layer, returning per-layer Plotly-ready traces.

    Returns: {layer_name: {"x": [...], "y": [...], "types": {type: count}}}
    For polylines/lines, vertices are concatenated with None separators so a
    single trace can render multiple segments.
    """
    layers = {}

    def get(name):
        if name not in layers:
            layers[name] = {"x": [], "y": [], "types": {}}
        return layers[name]

    for e in msp:
        t = e.dxftype()
        layer = unicodedata.normalize("NFC", e.dxf.layer)
        bucket = get(layer)
        bucket["types"][t] = bucket["types"].get(t, 0) + 1

        if t == "LINE":
            s = e.dxf.start
            f = e.dxf.end
            bucket["x"] += [round(s.x, RND), round(f.x, RND), None]
            bucket["y"] += [round(s.y, RND), round(f.y, RND), None]
        elif t == "LWPOLYLINE":
            pts = list(e.get_points("xy"))
            if not pts:
                continue
            for x, y in pts:
                bucket["x"].append(round(x, RND))
                bucket["y"].append(round(y, RND))
            if e.closed and pts:
                bucket["x"].append(round(pts[0][0], RND))
                bucket["y"].append(round(pts[0][1], RND))
            bucket["x"].append(None)
            bucket["y"].append(None)
        elif t == "POLYLINE":
            try:
                pts = [(p[0], p[1]) for p in e.points()]
            except Exception:
                continue
            if not pts:
                continue
            for x, y in pts:
                bucket["x"].append(round(x, RND))
                bucket["y"].append(round(y, RND))
            bucket["x"].append(None)
            bucket["y"].append(None)
        elif t == "POINT":
            p = e.dxf.location
            bucket["x"].append(round(p.x, RND))
            bucket["y"].append(round(p.y, RND))
            bucket["x"].append(None)
            bucket["y"].append(None)
        elif t in ("TEXT", "MTEXT"):
            try:
                p = e.dxf.insert
            except Exception:
                continue
            bucket["x"].append(round(p.x, RND))
            bucket["y"].append(round(p.y, RND))
            bucket["x"].append(None)
            bucket["y"].append(None)
        elif t == "CIRCLE":
            c = e.dxf.center
            r = e.dxf.radius
            import math
            steps = 24
            for i in range(steps + 1):
                a = 2 * math.pi * i / steps
                bucket["x"].append(round(c.x + r * math.cos(a), RND))
                bucket["y"].append(round(c.y + r * math.sin(a), RND))
            bucket["x"].append(None)
            bucket["y"].append(None)
        elif t == "ARC":
            import math
            c = e.dxf.center
            r = e.dxf.radius
            a0 = math.radians(e.dxf.start_angle)
            a1 = math.radians(e.dxf.end_angle)
            if a1 < a0:
                a1 += 2 * math.pi
            steps = max(8, int((a1 - a0) / (math.pi / 12)))
            for i in range(steps + 1):
                a = a0 + (a1 - a0) * i / steps
                bucket["x"].append(round(c.x + r * math.cos(a), RND))
                bucket["y"].append(round(c.y + r * math.sin(a), RND))
            bucket["x"].append(None)
            bucket["y"].append(None)

    return layers


def assign_theme(layer_name, source_short):
    return mml.layer_to_theme(layer_name, source_short)


def build_file_data(path, fname, short):
    print(f"  reading {fname}", flush=True)
    doc = ezdxf.readfile(path)
    msp = doc.modelspace()
    layers = extract_layer_geometry(msp)

    rows = []
    for name, data in sorted(layers.items(), key=lambda kv: -sum(kv[1]["types"].values())):
        total = sum(data["types"].values())
        rows.append({
            "layer": name,
            "entities": total,
            "types": data["types"],
            "theme": assign_theme(name, short),
            "x": data["x"],
            "y": data["y"],
        })
    return {"file": fname, "short": short, "layers": rows}


HTML_TEMPLATE = r"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>KNM Layer Review</title>
<script src="https://cdn.plot.ly/plotly-2.35.2.min.js"></script>
<style>
  body { font-family: -apple-system, system-ui, sans-serif; max-width: 1400px; margin: 1rem auto; padding: 0 1rem; }
  h1 { margin: 0 0 .25rem; }
  .toolbar { position: sticky; top: 0; background: #fff; padding: .5rem 0; border-bottom: 1px solid #ddd; z-index: 10; display: flex; gap: .5rem; align-items: center; }
  .toolbar button { padding: .4rem .8rem; cursor: pointer; }
  .toolbar input[type=file] { font-size: .85rem; }
  details { border: 1px solid #ccc; margin: .5rem 0; border-radius: 4px; }
  summary { padding: .6rem 1rem; cursor: pointer; background: #f4f4f4; font-weight: 600; }
  summary .meta { font-weight: normal; color: #666; margin-left: .5rem; font-size: .9rem; }
  .file-body { padding: .75rem 1rem; }
  .plot { width: 100%; height: 500px; margin: .5rem 0 1rem; border: 1px solid #eee; }
  table { width: 100%; border-collapse: collapse; font-size: .85rem; }
  th, td { padding: .35rem .5rem; border-bottom: 1px solid #eee; text-align: left; vertical-align: top; }
  th { background: #fafafa; position: sticky; top: 2.6rem; }
  td.num { text-align: right; font-variant-numeric: tabular-nums; }
  td.types { color: #666; font-size: .78rem; }
  td.theme { color: #057; font-family: monospace; font-size: .78rem; }
  select { font-size: .8rem; padding: .15rem; max-width: 12rem; }
  .layer-name { font-family: monospace; font-size: .8rem; max-width: 22rem; overflow-wrap: anywhere; }
  .progress { color: #666; font-size: .85rem; }
</style>
</head>
<body>
<h1>KNM Layer Review</h1>
<div class="progress" id="progress"></div>
<div class="toolbar">
  <button id="save">Download JSON</button>
  <label>Load JSON: <input type="file" id="load" accept=".json"></label>
  <span id="status" class="progress"></span>
</div>
<div id="files"></div>

<script>
const DATA = __DATA__;
const CATEGORIES = __CATEGORIES__;
const DISCIPLINES = __DISCIPLINES__;
const STATUSES = __STATUSES__;
const STORAGE_KEY = "knm_layer_review_v1";

function loadState() {
  try { return JSON.parse(localStorage.getItem(STORAGE_KEY) || "{}"); }
  catch(e) { return {}; }
}
function saveState(s) { localStorage.setItem(STORAGE_KEY, JSON.stringify(s)); }
let state = loadState();

function key(file, layer) { return file + "::" + layer; }
function getRow(file, layer) {
  const k = key(file, layer);
  if (!state[k]) state[k] = { category: "", discipline: "", status: "" };
  return state[k];
}

function makeSelect(options, value, onChange) {
  const s = document.createElement("select");
  for (const o of options) {
    const opt = document.createElement("option");
    opt.value = o; opt.textContent = o || "—";
    if (o === value) opt.selected = true;
    s.appendChild(opt);
  }
  s.addEventListener("change", () => onChange(s.value));
  return s;
}

function totalCount(types) {
  let n = 0; for (const k in types) n += types[k]; return n;
}
function typesLabel(types) {
  return Object.entries(types).map(([t,n]) => t+":"+n).join(" ");
}

function renderFile(fileData, idx) {
  const det = document.createElement("details");
  const sum = document.createElement("summary");
  const layerCount = fileData.layers.length;
  const entCount = fileData.layers.reduce((a,l) => a + l.entities, 0);
  sum.innerHTML = fileData.file + ' <span class="meta">' + layerCount + " layers · " + entCount.toLocaleString() + " entities</span>";
  det.appendChild(sum);

  const body = document.createElement("div");
  body.className = "file-body";

  const plotDiv = document.createElement("div");
  plotDiv.className = "plot";
  plotDiv.id = "plot-" + idx;
  body.appendChild(plotDiv);

  const tbl = document.createElement("table");
  tbl.innerHTML = "<thead><tr><th>Layer</th><th>Entities</th><th>Types</th><th>Current theme</th><th>Category</th><th>Discipline</th><th>Status</th></tr></thead>";
  const tb = document.createElement("tbody");
  for (const layer of fileData.layers) {
    const tr = document.createElement("tr");
    const tdName = document.createElement("td"); tdName.className = "layer-name"; tdName.textContent = layer.layer;
    const tdEnt = document.createElement("td"); tdEnt.className = "num"; tdEnt.textContent = layer.entities.toLocaleString();
    const tdTypes = document.createElement("td"); tdTypes.className = "types"; tdTypes.textContent = typesLabel(layer.types);
    const tdTheme = document.createElement("td"); tdTheme.className = "theme"; tdTheme.textContent = layer.theme;
    const r = getRow(fileData.file, layer.layer);
    const tdCat = document.createElement("td"); tdCat.appendChild(makeSelect(CATEGORIES, r.category, v => { r.category = v; saveState(state); }));
    const tdDis = document.createElement("td"); tdDis.appendChild(makeSelect(DISCIPLINES, r.discipline, v => { r.discipline = v; saveState(state); }));
    const tdSta = document.createElement("td"); tdSta.appendChild(makeSelect(STATUSES, r.status, v => { r.status = v; saveState(state); }));
    tr.append(tdName, tdEnt, tdTypes, tdTheme, tdCat, tdDis, tdSta);
    tb.appendChild(tr);
  }
  tbl.appendChild(tb);
  body.appendChild(tbl);
  det.appendChild(body);

  let plotted = false;
  det.addEventListener("toggle", () => {
    if (det.open && !plotted) {
      plotted = true;
      const traces = fileData.layers.map(l => ({
        name: l.layer,
        x: l.x, y: l.y,
        mode: l.types.TEXT || l.types.MTEXT || l.types.POINT ? "markers" : "lines",
        type: "scattergl",
        line: { width: 1 },
        marker: { size: 3 },
      }));
      Plotly.newPlot(plotDiv.id, traces, {
        margin: { t: 20, l: 40, r: 20, b: 30 },
        xaxis: { scaleanchor: "y", scaleratio: 1 },
        showlegend: true,
        legend: { font: { size: 10 } },
      }, { responsive: true });
    }
  });

  return det;
}

const filesEl = document.getElementById("files");
DATA.forEach((f, i) => filesEl.appendChild(renderFile(f, i)));
document.getElementById("progress").textContent = DATA.length + " source files · " + DATA.reduce((a,f) => a + f.layers.length, 0) + " layers total";

document.getElementById("save").addEventListener("click", () => {
  const blob = new Blob([JSON.stringify(state, null, 2)], { type: "application/json" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "knm_layer_review.json";
  a.click();
});
document.getElementById("load").addEventListener("change", e => {
  const f = e.target.files[0]; if (!f) return;
  const r = new FileReader();
  r.onload = () => {
    try {
      state = JSON.parse(r.result);
      saveState(state);
      document.getElementById("status").textContent = "Loaded. Reload page to see values.";
    } catch(err) { alert("Invalid JSON: " + err); }
  };
  r.readAsText(f);
});
</script>
</body>
</html>
"""


def main():
    files = mml.collect_files(SRC_DIR)
    print(f"Found {len(files)} source files")
    file_data = []
    for path, fname, short in files:
        try:
            file_data.append(build_file_data(path, fname, short))
        except Exception as e:
            print(f"  ERROR reading {fname}: {e}")

    html = (
        HTML_TEMPLATE
        .replace("__DATA__", json.dumps(file_data, ensure_ascii=False))
        .replace("__CATEGORIES__", json.dumps(CATEGORIES))
        .replace("__DISCIPLINES__", json.dumps(DISCIPLINES))
        .replace("__STATUSES__", json.dumps(STATUSES))
    )
    with open(OUT_HTML, "w", encoding="utf-8") as f:
        f.write(html)
    size_mb = os.path.getsize(OUT_HTML) / 1e6
    print(f"\nWrote: {OUT_HTML}  ({size_mb:.1f} MB)")


if __name__ == "__main__":
    main()
