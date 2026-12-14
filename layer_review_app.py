"""Streamlit dashboard for KNM layer review and master DXF generation.

Run locally:
    streamlit run layer_review_app.py

Features:
- One page, all source files as expandable cards
- Embedded Plotly chart per source (layer toggles via legend)
- Editable table per source: reassign theme, status, scope per layer
- Live metrics at the top: classified vs unclassified, new vs existing
- Download / upload overrides JSON
- Generate master DXF from current overrides (no ODA required)
"""
from __future__ import annotations

import io
import json
import os
import sys
import unicodedata
import shutil
import tempfile
from pathlib import Path

import ezdxf
import streamlit as st

# Reuse merge pipeline + gen_layer_review geometry extraction
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import merge_master_lines as mml
import gen_layer_review as glr


# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------

SRC_DIR = glr.SRC_DIR
OUT_DIR = os.path.dirname(SRC_DIR).replace('DXF_NTM', 'DXF_NTM')  # same parent
DEFAULT_OVERRIDES = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    'layer_overrides.json',
)
OUTPUT_DXF_NAME = 'KNM_BIMK_MASTER_DATA_NTM10_GLOBAL_METERS_CUSTOM.dxf'
OUTPUT_PATH = os.path.join(tempfile.gettempdir(), OUTPUT_DXF_NAME)

THEME_OPTIONS = ['(default)'] + list(mml.THEMES.keys())
STATUS_OPTIONS = ['(auto)', 'New', 'Existing', '(clear)']
SCOPE_OPTIONS = ['(default)', 'KNM', 'BS', 'TT', 'Site']


# ---------------------------------------------------------------------------
# Data loading (cached)
# ---------------------------------------------------------------------------

@st.cache_data(show_spinner='Reading source DXFs…')
def load_source_data():
    """Read all source DXFs and return a list of per-file dicts.

    Each file dict: {file, short, layers: [{layer, entities, types, theme, x, y}]}.
    This is the same shape gen_layer_review.py produces for the static HTML.
    """
    files = mml.collect_files(SRC_DIR)
    data = []
    for path, fname, short in files:
        try:
            data.append(glr.build_file_data(path, fname, short))
        except Exception as e:
            st.warning(f'Failed to read {fname}: {e}')
    return data


# ---------------------------------------------------------------------------
# Overrides state
# ---------------------------------------------------------------------------

def _okey(src: str, layer: str) -> str:
    return f'{src}::{layer}'


def init_overrides():
    if 'overrides' not in st.session_state:
        if os.path.exists(DEFAULT_OVERRIDES):
            with open(DEFAULT_OVERRIDES, 'r', encoding='utf-8') as f:
                st.session_state.overrides = json.load(f)
        else:
            st.session_state.overrides = {}


def save_overrides_to_disk():
    with open(DEFAULT_OVERRIDES, 'w', encoding='utf-8') as f:
        json.dump(st.session_state.overrides, f, indent=2, ensure_ascii=False)


def get_override(src: str, layer: str) -> dict:
    return st.session_state.overrides.get(_okey(src, layer), {})


def set_override(src: str, layer: str, theme=None, status=None, scope=None):
    k = _okey(src, layer)
    entry = st.session_state.overrides.get(k, {})
    if theme is not None:
        entry['theme'] = theme
    if status is not None:
        entry['status'] = status
    if scope is not None:
        entry['scope'] = scope
    # Clean empty keys
    entry = {kk: vv for kk, vv in entry.items() if vv not in (None, '', '(default)', '(auto)', '(clear)')}
    if entry:
        st.session_state.overrides[k] = entry
    elif k in st.session_state.overrides:
        del st.session_state.overrides[k]


# ---------------------------------------------------------------------------
# Effective resolution (apply overrides to default inference)
# ---------------------------------------------------------------------------

def resolved_theme(src: str, layer: str, default_theme: str) -> str:
    ov = get_override(src, layer)
    return ov.get('theme', default_theme)


def resolved_status(src: str, layer: str, theme: str) -> str:
    ov = get_override(src, layer)
    if 'status' in ov:
        return ov['status']
    return mml.infer_status(layer, theme, src)


def resolved_scope(src: str) -> str:
    """Scope is per-source unless overridden on any of its layers."""
    # Find first scope override for this source (if any)
    for k, v in st.session_state.overrides.items():
        if k.startswith(src + '::') and 'scope' in v:
            return v['scope']
    return mml.scope_for(src)


# ---------------------------------------------------------------------------
# Master generation (simplified, DXF-only)
# ---------------------------------------------------------------------------

def build_master_dxf(data, output_path: str) -> dict:
    """Build a master DXF from current overrides. Returns stats dict.

    Mirrors merge_master_lines.merge_files structure but consults
    st.session_state.overrides before falling back to default rules.
    Tracks per-source attribution via slicing modelspace after each Importer run.
    """
    from ezdxf.addons import Importer
    merged = ezdxf.new('R2018', setup=True)
    merged.header['$INSUNITS'] = 6  # meters

    for theme, (color, _) in mml.THEMES.items():
        if theme not in merged.layers:
            merged.layers.add(theme, color=color)

    files = mml.collect_files(SRC_DIR)
    sources_present = {short for _, _, short in files}

    # Source priority: only the top-priority source actually present contributes
    theme_winner: dict[str, str] = {}
    for theme, prio in mml.SOURCE_PRIORITY.items():
        for s in prio:
            if s in sources_present:
                theme_winner[theme] = s
                break

    msp_out = merged.modelspace()
    theme_counts: dict[str, int] = {}
    layer_counts: dict[str, int] = {}
    dropped_dedup = 0
    dropped_type = 0
    total_imported = 0

    for path, fname, short in files:
        src = ezdxf.readfile(path)
        is_mm = '_mm.' in fname or '_mm_' in fname
        importer = Importer(src, merged)
        importer.import_modelspace()
        importer.finalize()

        all_entities = list(msp_out)
        new_entities = all_entities[total_imported:]
        to_remove = []

        for e in new_entities:
            t = e.dxftype()
            if t not in mml.KEEP_TYPES:
                to_remove.append(e)
                dropped_type += 1
                continue

            orig_layer = unicodedata.normalize('NFC', e.dxf.layer)
            orig_norm = mml.normalize_layer(orig_layer)

            # Per-source layer skip rules
            skip = False
            for src_sub, pat in mml.LAYER_SKIP_COMPILED:
                if src_sub in short and pat.search(orig_norm):
                    skip = True
                    break
            if skip:
                to_remove.append(e)
                dropped_dedup += 1
                continue

            # Theme: override first, then default rule
            ov = get_override(short, orig_layer)
            theme_override = ov.get('theme')
            if theme_override and theme_override in mml.THEMES:
                theme = theme_override
            else:
                theme = mml.layer_to_theme(orig_layer, short)

            # Source priority dedup
            winner = theme_winner.get(theme)
            if winner and winner != short:
                to_remove.append(e)
                dropped_dedup += 1
                continue

            if is_mm:
                mml.scale_entity(e, 0.001)

            # Status: override first, then default inference
            status_override = ov.get('status')
            if status_override in ('New', 'Existing'):
                status = status_override
            elif status_override == '(clear)':
                status = ''
            else:
                status = mml.infer_status(orig_layer, theme, short)

            output_layer = f'{theme}_{status}' if status else theme
            if output_layer not in merged.layers:
                color = mml.THEMES[theme][0]
                merged.layers.add(output_layer, color=color)
            e.dxf.layer = output_layer

            theme_counts[theme] = theme_counts.get(theme, 0) + 1
            layer_counts[output_layer] = layer_counts.get(output_layer, 0) + 1

        for e in to_remove:
            msp_out.delete_entity(e)

        total_imported = len(list(msp_out))

    mml.purge_unused_layers(merged)
    merged.saveas(output_path)

    return {
        'path': output_path,
        'theme_counts': theme_counts,
        'layer_counts': layer_counts,
        'dropped_type': dropped_type,
        'dropped_dedup': dropped_dedup,
        'total_entities': sum(layer_counts.values()),
    }


# ---------------------------------------------------------------------------
# UI
# ---------------------------------------------------------------------------

def render_plot(file_data, theme_filter: set[str] | None):
    """Render a Plotly chart for one source file with layer-level toggles."""
    import plotly.graph_objects as go
    fig = go.Figure()
    for l in file_data['layers']:
        default_theme = l['theme']
        theme = resolved_theme(file_data['short'], l['layer'], default_theme)
        if theme_filter and theme not in theme_filter:
            continue
        mode = 'markers' if (l['types'].get('TEXT', 0) or l['types'].get('MTEXT', 0) or l['types'].get('POINT', 0)) else 'lines'
        fig.add_trace(go.Scattergl(
            x=l['x'], y=l['y'],
            name=l['layer'],
            mode=mode,
            line=dict(width=1.2),
            marker=dict(size=3),
            hoverinfo='name',
        ))
    fig.update_layout(
        template='plotly_dark',
        height=520,
        margin=dict(t=10, l=30, r=10, b=20),
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(17,20,28,0.4)',
        xaxis=dict(scaleanchor='y', scaleratio=1, gridcolor='rgba(255,255,255,0.06)', zerolinecolor='rgba(255,255,255,0.1)'),
        yaxis=dict(gridcolor='rgba(255,255,255,0.06)', zerolinecolor='rgba(255,255,255,0.1)'),
        showlegend=True,
        legend=dict(font=dict(size=10, color='#c7cbd1'), bgcolor='rgba(0,0,0,0)'),
        font=dict(family='Inter, -apple-system, system-ui, sans-serif', color='#c7cbd1'),
    )
    st.plotly_chart(fig, use_container_width=True)


def render_layer_table(file_data):
    """Render an editable table of layers for one source file."""
    import pandas as pd
    short = file_data['short']
    rows = []
    for l in file_data['layers']:
        default_theme = l['theme']
        ov = get_override(short, l['layer'])
        types_str = ' '.join(f'{t}:{n}' for t, n in l['types'].items())
        rows.append({
            'Layer': l['layer'],
            'Entities': l['entities'],
            'Types': types_str,
            'Default theme': default_theme,
            'Override theme': ov.get('theme', '(default)'),
            'Status': ov.get('status', '(auto)'),
            'Scope': ov.get('scope', '(default)'),
        })
    df = pd.DataFrame(rows)
    edited = st.data_editor(
        df,
        use_container_width=True,
        hide_index=True,
        column_config={
            'Layer': st.column_config.TextColumn(disabled=True, width='large'),
            'Entities': st.column_config.NumberColumn(disabled=True, width='small'),
            'Types': st.column_config.TextColumn(disabled=True, width='medium'),
            'Default theme': st.column_config.TextColumn(disabled=True, width='medium'),
            'Override theme': st.column_config.SelectboxColumn(options=THEME_OPTIONS, width='medium'),
            'Status': st.column_config.SelectboxColumn(options=STATUS_OPTIONS, width='small'),
            'Scope': st.column_config.SelectboxColumn(options=SCOPE_OPTIONS, width='small'),
        },
        key=f'editor_{short}',
    )
    # Detect changes and push into session state
    for i, row in edited.iterrows():
        set_override(
            short, row['Layer'],
            theme=row['Override theme'],
            status=row['Status'],
            scope=row['Scope'],
        )


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def inject_css():
    """Custom CSS — muted dark palette, tight spacing, modern type."""
    st.markdown(
        """
<style>
/* Hide Streamlit chrome */
#MainMenu {visibility: hidden;}
footer {visibility: hidden;}
header[data-testid="stHeader"] {background: transparent;}

/* Global type */
html, body, [class*="css"] {
    font-family: 'Inter', -apple-system, system-ui, 'Segoe UI', sans-serif;
    font-feature-settings: 'tnum' 1, 'ss01' 1;
}

/* Tighten main container padding */
.block-container {
    padding-top: 1.2rem;
    padding-bottom: 2rem;
    max-width: 1600px;
}

/* Title */
h1 {
    font-weight: 600 !important;
    font-size: 1.6rem !important;
    letter-spacing: -0.02em;
    margin-bottom: 0.2rem !important;
    color: #e6e8ec;
}
.app-tagline {
    color: #8b9199;
    font-size: 0.85rem;
    margin-bottom: 1.2rem;
    letter-spacing: 0.01em;
}

/* Metrics */
[data-testid="stMetric"] {
    background: rgba(255,255,255,0.02);
    border: 1px solid rgba(255,255,255,0.06);
    border-radius: 8px;
    padding: 0.8rem 1rem;
}
[data-testid="stMetricLabel"] {
    color: #7d838b !important;
    font-size: 0.72rem !important;
    letter-spacing: 0.08em;
    text-transform: uppercase;
    font-weight: 500 !important;
}
[data-testid="stMetricValue"] {
    color: #f0f2f5 !important;
    font-weight: 500 !important;
    font-size: 1.55rem !important;
    font-variant-numeric: tabular-nums;
}

/* Expanders as cards */
[data-testid="stExpander"] {
    border: 1px solid rgba(255,255,255,0.07) !important;
    border-radius: 8px !important;
    margin-bottom: 0.6rem !important;
    background: rgba(255,255,255,0.015);
}
[data-testid="stExpander"] summary {
    padding: 0.7rem 1rem !important;
    font-weight: 500 !important;
    color: #d4d7dc !important;
    font-size: 0.88rem;
}
[data-testid="stExpander"] summary:hover {
    background: rgba(255,255,255,0.03);
    border-radius: 8px 8px 0 0;
}

/* Sidebar */
[data-testid="stSidebar"] {
    background: rgba(255,255,255,0.015);
    border-right: 1px solid rgba(255,255,255,0.05);
}
[data-testid="stSidebar"] h2 {
    font-size: 0.7rem !important;
    text-transform: uppercase;
    letter-spacing: 0.1em;
    color: #7d838b !important;
    font-weight: 600 !important;
    margin-top: 1rem !important;
}

/* Buttons — subtle, not loud */
.stButton > button, .stDownloadButton > button {
    background: rgba(255,255,255,0.04) !important;
    border: 1px solid rgba(255,255,255,0.1) !important;
    color: #d4d7dc !important;
    font-weight: 500 !important;
    font-size: 0.82rem !important;
    border-radius: 6px !important;
    transition: all 0.15s ease;
}
.stButton > button:hover, .stDownloadButton > button:hover {
    background: rgba(255,255,255,0.07) !important;
    border-color: rgba(255,255,255,0.18) !important;
}
.stButton > button[kind="primary"] {
    background: #4a8cf7 !important;
    border-color: #4a8cf7 !important;
    color: #0d1117 !important;
    font-weight: 600 !important;
}
.stButton > button[kind="primary"]:hover {
    background: #5f9bff !important;
    border-color: #5f9bff !important;
}

/* DataFrame / editor */
[data-testid="stDataFrame"], [data-testid="stDataEditor"] {
    border-radius: 6px;
    overflow: hidden;
    font-size: 0.82rem;
}

/* Dividers */
hr {
    border-color: rgba(255,255,255,0.06) !important;
    margin: 0.8rem 0 !important;
}
</style>
        """,
        unsafe_allow_html=True,
    )


def main():
    st.set_page_config(page_title='KNM Layer Review', page_icon='◢', layout='wide')
    inject_css()
    init_overrides()
    data = load_source_data()

    # ---------- header ----------
    total_files = len(data)
    total_layers = sum(len(f['layers']) for f in data)
    total_entities = sum(l['entities'] for f in data for l in f['layers'])
    overridden_layers = len(st.session_state.overrides)

    st.markdown('# KNM  ·  Layer Review')
    st.markdown(
        '<div class="app-tagline">NS 3451 theme mapping · review, reassign, build master DXF</div>',
        unsafe_allow_html=True,
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric('Source files', total_files)
    c2.metric('Layers', f'{total_layers:,}')
    c3.metric('Entities', f'{total_entities:,}')
    c4.metric('Overrides', overridden_layers)

    # ---------- sidebar ----------
    with st.sidebar:
        st.header('Filters')
        all_themes = list(mml.THEMES.keys())
        theme_filter = st.multiselect('Show only these themes', all_themes, default=[])
        theme_filter_set = set(theme_filter) if theme_filter else None

        st.divider()
        st.header('Overrides')

        col_a, col_b = st.columns(2)
        if col_a.button('Save to disk', use_container_width=True):
            save_overrides_to_disk()
            st.success(f'Saved {len(st.session_state.overrides)} overrides to {DEFAULT_OVERRIDES}')
        if col_b.button('Clear all', use_container_width=True):
            st.session_state.overrides = {}
            st.rerun()

        download_data = json.dumps(st.session_state.overrides, indent=2, ensure_ascii=False)
        st.download_button(
            'Download JSON',
            data=download_data,
            file_name='layer_overrides.json',
            mime='application/json',
            use_container_width=True,
        )
        uploaded = st.file_uploader('Upload JSON', type=['json'])
        if uploaded is not None:
            try:
                st.session_state.overrides = json.loads(uploaded.read().decode('utf-8'))
                st.success(f'Loaded {len(st.session_state.overrides)} overrides')
            except Exception as e:
                st.error(f'Invalid JSON: {e}')

        st.divider()
        st.header('Build')
        if st.button('Generate master DXF', use_container_width=True, type='primary'):
            with st.spinner('Building master DXF…'):
                try:
                    stats = build_master_dxf(data, OUTPUT_PATH)
                    st.session_state.last_build = stats
                    st.success(
                        f'Wrote {stats["total_entities"]:,} entities '
                        f'across {len(stats["layer_counts"])} output layers'
                    )
                except Exception as e:
                    st.error(f'Build failed: {e}')

        if 'last_build' in st.session_state:
            with open(st.session_state.last_build['path'], 'rb') as f:
                st.download_button(
                    'Download master DXF',
                    data=f.read(),
                    file_name=OUTPUT_DXF_NAME,
                    mime='application/octet-stream',
                    use_container_width=True,
                )

    # ---------- main body: one expander per source file ----------
    for fd in data:
        n_layers = len(fd['layers'])
        n_ent = sum(l['entities'] for l in fd['layers'])
        scope = resolved_scope(fd['short'])
        header = f'[{scope}] {fd["file"]} — {n_layers} layers · {n_ent:,} entities'
        with st.expander(header, expanded=False):
            render_plot(fd, theme_filter_set)
            render_layer_table(fd)


if __name__ == '__main__':
    main()
