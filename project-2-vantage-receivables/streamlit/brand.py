"""
================================================================================
BLUSHEDFOREST brand layer for the portfolio's Streamlit apps
Module:  streamlit/brand.py  (identical in projects 2, 3, 4 and 5)
Purpose: One visual identity across every deliverable: the Dashboard-on-Forest
         category of the BLUSHEDFOREST design system.

WHAT IT DOES

    apply_brand() injects one <style> block, called once right after
    st.set_page_config. It changes presentation only: no element is added,
    removed or reworded, so every validate_app.py reads the same page.

    - Atmosphere: rose, green and cream light over green-deep -> green-night.
    - Level 2 glass (translucent green-deep, 1px cream .14 edge, inner
      highlight, 10px blur) on metric cards, alerts, expanders, charts and
      table frames; the sidebar is Forest glass.
    - Source Serif 4 for everything that is read; JetBrains Mono, uppercase
      and tracked, for labels: metric labels, widget labels, navigation.
    - Navigation (the sidebar radio) and tabs are pills; the current screen
      is the solid cream pill. Rose is spent on the attention status, the
      focal chart series and the one primary button a view may carry.

    The repository-root .streamlit/config.toml sets what CSS cannot reach:
    the data-grid and chart canvases, fonts, widget defaults. This module
    holds the identity even when that file is not picked up.

METRIC CARDS AND STATUS

    Each app's metric_card() writes the same HTML it always has -- the
    validators read the red/amber/green/grey hex in it as the card's status --
    inside a <div class="bf-kpi" data-rag="...">. The CSS below redraws the
    card from that wrapper, mapping the status onto the palette (the hue is
    never the only carrier: the dot changes shape too). The same colour enters
    softly from the card's left edge, the way the Excel workbooks mark status:

        Red   -> rose dot, rose figure          (attention)
        Amber -> olive dot, cream-2 figure      (watch)
        Green -> sage dot, sage figure          (on track)
        Grey  -> olive ring, cream figure       (no status)

CHART COLOURS

    series() returns colours in the system's series order:
    pink for the focal series, then cream, sage, pink-deep, olive.

ASCII only, like the apps.
================================================================================
"""

import streamlit as st

# The palette. Nothing else is drawn.
GREEN_NIGHT = "#1a2e18"
GREEN_DEEP = "#243a21"
GREEN = "#2e4a2a"
GREEN_LITE = "#3a5a36"
SAGE = "#c8d4b8"
OLIVE = "#8a9a7c"
CREAM = "#efe7d4"
CREAM_2 = "#e6dcc4"
INK = "#1a1a17"
PINK = "#e89cb1"
PINK_DEEP = "#d27e96"

# Data series order. Never more than five on one chart; a
# chart whose data brings more (a filter cleared) repeats the five at 55%.
SERIES = (PINK, CREAM, SAGE, PINK_DEEP, OLIVE)


def series(columns, focal=None) -> list[str]:
    """One colour per chart column, in series order.

    `columns` is a count or the column labels; `focal` names the column that
    takes pink (series 1). Without one, the first column is focal.
    """
    labels = list(range(columns)) if isinstance(columns, int) else list(columns)
    rest = iter([c for c in SERIES if c != PINK] + [c + "8c" for c in SERIES] * 4)
    if focal is None or focal not in labels:
        focal = labels[0] if labels else None
    return [PINK if label == focal else next(rest) for label in labels]


_FONTS = (
    "https://fonts.googleapis.com/css2?family=Source+Serif+4:opsz,wght@8..60,400;"
    "8..60,500;8..60,600&family=JetBrains+Mono:wght@500;700&display=swap"
)

_CSS = """
@import url("__FONTS__");

:root {
  --bf-green-night: #1a2e18; --bf-green-deep: #243a21; --bf-green: #2e4a2a;
  --bf-sage: #c8d4b8; --bf-olive: #8a9a7c; --bf-cream: #efe7d4; --bf-cream-2: #e6dcc4;
  --bf-pink: #e89cb1; --bf-pink-deep: #d27e96; --bf-panel-solid: #284225;
  --bf-serif: "Source Serif 4", "Source Serif Pro", Georgia, serif;
  --bf-mono: "JetBrains Mono", ui-monospace, Menlo, Consolas, monospace;
  --bf-line: rgba(239, 231, 212, .14);
  --bf-line-strong: rgba(239, 231, 212, .26);
  --bf-edge-hover: rgba(239, 231, 212, .40);
  --bf-hover: rgba(239, 231, 212, .08);
  --bf-glass-panel: rgba(36, 58, 33, .72);
  --bf-glass-control: rgba(36, 58, 33, .80);
  --bf-glass-bar: rgba(26, 46, 24, .86);
  --bf-glass-tint: linear-gradient(130deg, rgba(239, 231, 212, .04), rgba(232, 156, 177, .06), rgba(46, 74, 42, .06));
  --bf-glass-strip: linear-gradient(110deg, rgba(46, 74, 42, .20), rgba(232, 156, 177, .12) 45%, rgba(239, 231, 212, .08));
  --bf-highlight: inset 0 1px 0 rgba(239, 231, 212, .07);
  --bf-shadow-raise: 0 12px 28px rgba(26, 26, 23, .25);
  --bf-glow-accent: 0 0 24px rgba(232, 156, 177, .22);
  --bf-ease: cubic-bezier(.2, .8, .2, 1);
}

/* ---- Layer 0: the atmosphere ------------------------------------------- */
.stApp {
  background:
    radial-gradient(840px 460px at 88% -20%, rgba(232, 156, 177, .18), transparent 65%),
    radial-gradient(950px 520px at 10% -8%, rgba(58, 90, 54, .30), transparent 68%),
    radial-gradient(620px 420px at 50% 110%, rgba(239, 231, 212, .07), transparent 72%),
    linear-gradient(180deg, var(--bf-green-deep), var(--bf-green-night)) !important;
  background-attachment: fixed !important;
  color: var(--bf-cream);
}
[data-testid="stAppViewContainer"], [data-testid="stMain"], [data-testid="stBottom"] > div {
  background: transparent !important;
}
[data-testid="stDecoration"] { display: none !important; }

/* The top bar: Forest bar glass, 1px rule below. */
[data-testid="stHeader"] {
  background: var(--bf-glass-bar) !important;
  -webkit-backdrop-filter: blur(8px); backdrop-filter: blur(8px);
  box-shadow: var(--bf-highlight);
  border-bottom: 1px solid var(--bf-line);
}
[data-testid="stToolbar"] button, [data-testid="stToolbar"] a { color: var(--bf-sage) !important; }
[data-testid="stToolbar"] button:hover { color: var(--bf-cream) !important; background: var(--bf-hover) !important; }

/* ---- The sidebar: Forest glass ----------------------------------------- */
[data-testid="stSidebar"] {
  background: var(--bf-glass-panel) !important;
  -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px);
  border-right: 1px solid var(--bf-line) !important;
  box-shadow: var(--bf-highlight);
}
[data-testid="stSidebarContent"], [data-testid="stSidebarHeader"] { background: transparent !important; }
/* The company name: the lockup's mono wordmark. */
[data-testid="stSidebar"] h1 {
  font-family: var(--bf-mono) !important; font-weight: 500 !important;
  font-size: 13px !important; line-height: 1.4 !important; letter-spacing: .12em !important;
  text-transform: uppercase; color: var(--bf-cream) !important; padding: 0 0 4px !important;
}
[data-testid="stSidebar"] [data-testid="stCaptionContainer"],
[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p {
  font-size: 14px !important; line-height: 1.5 !important;
}
@media (max-width: 767px) {
  /* Over content, the drawer is near-opaque so its text never depends on what is behind. */
  [data-testid="stSidebar"] { background: rgba(36, 58, 33, .96) !important; }
}

/* ---- Type: serif reads, mono labels ------------------------------------ */
.stApp, .stApp p, .stApp li, .stApp td, .stApp th, .stApp label,
.stApp [data-testid="stMarkdownContainer"], .stApp [data-testid="stCaptionContainer"],
.stApp [data-baseweb="select"], .stApp input, .stApp textarea {
  font-family: var(--bf-serif);
}
.stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6 {
  font-family: var(--bf-serif) !important; color: var(--bf-cream);
}
/* Page title: the Dashboard "title" with the page's one text sheen. */
[data-testid="stMain"] h1 {
  font-size: clamp(32px, 3.4vw, 48px) !important; font-weight: 600 !important;
  line-height: 1.04 !important; letter-spacing: -.02em !important;
  width: fit-content; max-width: 100%; padding: 0 0 12px !important;
}
@supports ((-webkit-background-clip: text) or (background-clip: text)) {
  [data-testid="stMain"] h1 {
    background: linear-gradient(92deg, var(--bf-cream) 0%, var(--bf-pink) 50%, var(--bf-cream) 100%);
    -webkit-background-clip: text; background-clip: text;
    -webkit-text-fill-color: transparent; color: transparent;
  }
}
@media (forced-colors: active) {
  [data-testid="stMain"] h1 { background: none; -webkit-text-fill-color: CanvasText; color: CanvasText; }
}
[data-testid="stMain"] h2 {
  font-size: 28px !important; font-weight: 500 !important; line-height: 1.12 !important;
  letter-spacing: -.01em !important;
}
/* Section heads (st.subheader): "heading", 24px serif. */
[data-testid="stMain"] h3 {
  font-size: 24px !important; font-weight: 500 !important; line-height: 1.15 !important;
  letter-spacing: -.01em !important; padding: 16px 0 4px !important;
}
[data-testid="stHeaderActionElements"] { display: none !important; }

/* Body copy: 17px serif at a reading measure; bold is 600, never 700. */
[data-testid="stMain"] [data-testid="stMarkdownContainer"] > p,
[data-testid="stMain"] [data-testid="stMarkdownContainer"] > ul,
[data-testid="stMain"] [data-testid="stMarkdownContainer"] > ol {
  font-size: 17px; line-height: 1.55; max-width: 72ch;
}
.stApp [data-testid="stMarkdownContainer"] strong { font-weight: 600; color: var(--bf-cream); }
.stApp [data-testid="stMarkdownContainer"] a {
  color: var(--bf-cream); text-decoration: underline; text-decoration-thickness: 1px;
  text-decoration-color: var(--bf-line-strong); text-underline-offset: .2em;
}
.stApp [data-testid="stMarkdownContainer"] a:hover { text-decoration-color: var(--bf-cream); }
/* Captions: body-s in sage (secondary text). */
/* Streamlit fades captions to 60%, which drops them below readable contrast on Forest. */
.stApp [data-testid="stCaptionContainer"] { opacity: 1 !important; }
.stApp [data-testid="stCaptionContainer"], .stApp [data-testid="stCaptionContainer"] p {
  font-size: 15px; line-height: 1.5; color: var(--bf-sage) !important;
}
[data-testid="stMain"] [data-testid="stCaptionContainer"] { max-width: 92ch; }
/* Inline code: mono, normal case, on a control-glass chip. */
.stApp [data-testid="stMarkdownContainer"] code, .stApp [data-testid="stCaptionContainer"] code {
  font-family: var(--bf-mono) !important; font-weight: 500; font-size: .8em;
  color: var(--bf-cream) !important; background: rgba(239, 231, 212, .06) !important;
  border: 1px solid var(--bf-line); border-radius: 3px; padding: .08em .38em;
}
.stApp hr { border: 0 !important; border-top: 1px solid var(--bf-line) !important; background: none !important; }

/* Markdown tables: the data-table spec -- mono headers over a strong rule,
   serif cells, horizontal rules only, no outer box. */
.stApp [data-testid="stMarkdownContainer"] table { border-collapse: collapse; border: 0; margin: 8px 0 16px; }
.stApp [data-testid="stMarkdownContainer"] th {
  font-family: var(--bf-mono) !important; font-weight: 500; font-size: 11px; letter-spacing: .12em;
  text-transform: uppercase; color: var(--bf-sage); text-align: left; background: none !important;
  border: 0 !important; border-bottom: 1px solid var(--bf-line-strong) !important; padding: 8px 12px 8px 0;
}
.stApp [data-testid="stMarkdownContainer"] td {
  font-size: 14px; line-height: 1.4; color: var(--bf-cream); background: none !important;
  border: 0 !important; border-bottom: 1px solid var(--bf-line) !important; padding: 12px 12px 12px 0;
}

/* ---- Level 2 glass: metric cards ---------------------------------------- */
.bf-kpi { --bf-dot: transparent; --bf-ring: var(--bf-olive); --bf-figure: var(--bf-cream); --bf-wash: rgba(138, 154, 124, .05); --bf-edge: rgba(138, 154, 124, .35); }
.bf-kpi[data-rag="Red"] { --bf-dot: var(--bf-pink); --bf-ring: var(--bf-pink); --bf-figure: var(--bf-pink); --bf-wash: rgba(232, 156, 177, .17); --bf-edge: rgba(232, 156, 177, .85); }
.bf-kpi[data-rag="Amber"] { --bf-dot: var(--bf-olive); --bf-ring: var(--bf-olive); --bf-figure: var(--bf-cream-2); --bf-wash: rgba(230, 220, 196, .10); --bf-edge: rgba(230, 220, 196, .60); }
.bf-kpi[data-rag="Green"] { --bf-dot: var(--bf-sage); --bf-ring: var(--bf-sage); --bf-figure: var(--bf-sage); --bf-wash: rgba(200, 212, 184, .13); --bf-edge: rgba(200, 212, 184, .70); }
/* Streamlit pulls every markdown block up by 16px, which would cut into a card's own padding. */
.stApp [data-testid="stMarkdownContainer"]:has(> .bf-kpi) { margin-bottom: 0 !important; }
/* A row of cards shares one height: each card fills its column. */
[data-testid="stColumn"]:has(.bf-kpi) > [data-testid="stVerticalBlock"],
[data-testid="stColumn"] [data-testid="stElementContainer"]:has(.bf-kpi),
[data-testid="stColumn"] [data-testid="stMarkdown"]:has(.bf-kpi),
[data-testid="stColumn"] [data-testid="stMarkdown"]:has(.bf-kpi) > div,
[data-testid="stColumn"] [data-testid="stMarkdownContainer"]:has(> .bf-kpi),
[data-testid="stColumn"] .bf-kpi { height: 100%; }
.bf-kpi > div {
  box-sizing: border-box; height: 100%; container-type: inline-size;
  border: 1px solid var(--bf-line) !important; border-radius: 8px;
  padding: 16px !important; margin: 0 !important;
  /* The status: a light that enters at the left edge and fades, as on the workbooks. */
  background: linear-gradient(90deg, var(--bf-wash), transparent 62%), var(--bf-glass-tint), var(--bf-glass-panel);
  -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px);
  box-shadow: inset 2px 0 0 var(--bf-edge), var(--bf-highlight);
}
.bf-kpi > div > div:nth-child(1) {
  font-family: var(--bf-mono) !important; font-weight: 500; font-size: 11px !important;
  line-height: 1.45; letter-spacing: .12em !important; text-transform: uppercase;
  color: var(--bf-sage) !important;
}
.bf-kpi > div > div:nth-child(1)::before {
  content: ""; display: inline-block; width: 8px; height: 8px; margin: 0 8px 1px 0;
  border-radius: 50%; background: var(--bf-dot); box-shadow: inset 0 0 0 1px var(--bf-ring);
  vertical-align: middle;
}
.bf-kpi > div > div:nth-child(2) {
  margin-top: 8px; font-family: var(--bf-serif); font-weight: 500 !important;
  font-size: clamp(22px, 15cqi, 44px) !important; line-height: 1.02 !important;
  letter-spacing: -.02em; font-variant-numeric: lining-nums tabular-nums;
  color: var(--bf-figure) !important; overflow-wrap: anywhere;
}
.bf-kpi > div > div:nth-child(3) {
  margin-top: 8px; font-family: var(--bf-serif); font-size: 15px !important;
  line-height: 1.45; color: var(--bf-sage) !important;
}
.bf-kpi > div > div:nth-child(3):empty { display: none; }
@media (max-width: 767px) {
  .bf-kpi > div > div:nth-child(2) { font-size: clamp(22px, 15cqi, 36px) !important; }
}

/* ---- Level 2 glass: callouts and decisions ------------------------------ */
.stApp [data-testid="stAlertContainer"] {
  background: var(--bf-glass-strip), var(--bf-glass-panel) !important;
  -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px);
  border: 1px solid var(--bf-line) !important; border-radius: 8px !important;
  box-shadow: var(--bf-highlight); color: var(--bf-cream) !important; padding: 20px !important;
}
.stApp [data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]) {
  background: var(--bf-glass-tint), var(--bf-glass-panel) !important;
}
.stApp [data-testid="stAlertContainer"] [data-testid="stMarkdownContainer"],
.stApp [data-testid="stAlertContainer"] p { color: var(--bf-cream) !important; font-size: 17px; line-height: 1.55; }

/* ---- Level 2 glass: expanders ------------------------------------------- */
.stApp [data-testid="stExpander"] details {
  background: var(--bf-glass-panel) !important;
  -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px);
  border: 1px solid var(--bf-line) !important; border-radius: 8px !important;
  box-shadow: var(--bf-highlight);
}
.stApp [data-testid="stExpander"] summary {
  font-family: var(--bf-mono); font-weight: 500; font-size: 12px; letter-spacing: .12em;
  text-transform: uppercase; color: var(--bf-sage) !important; border-radius: 8px;
}
.stApp [data-testid="stExpander"] summary p { font-family: var(--bf-mono) !important; font-size: 12px !important; }
.stApp [data-testid="stExpander"] summary:hover { color: var(--bf-cream) !important; background: var(--bf-hover); }
.stApp [data-testid="stExpander"] summary:hover p { color: var(--bf-cream) !important; }

/* ---- Level 2 glass: charts and table frames ----------------------------- */
.stApp [data-testid="stFullScreenFrame"]:has([data-testid="stVegaLiteChart"]) {
  background: var(--bf-glass-panel);
  -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px);
  border: 1px solid var(--bf-line); border-radius: 8px; box-shadow: var(--bf-highlight);
  padding: 16px 12px 8px;
}
.stApp [data-testid="stDataFrame"] {
  border: 1px solid var(--bf-line); border-radius: 8px; overflow: hidden;
  box-shadow: var(--bf-highlight);
}
/* Level 2 never sits inside Level 2: a table in an expander loses its frame. */
.stApp [data-testid="stExpander"] [data-testid="stDataFrame"] { border-color: transparent; box-shadow: none; }

/* ---- Labels: mono, uppercase, tracked ----------------------------------- */
.stApp [data-testid="stWidgetLabel"], .stApp [data-testid="stWidgetLabel"] p {
  font-family: var(--bf-mono) !important; font-weight: 500 !important; font-size: 11px !important;
  letter-spacing: .12em; text-transform: uppercase; color: var(--bf-sage) !important;
}

/* ---- Navigation: the screen radio as nav pills (Level 3) ---------------- */
.stApp [data-testid="stRadioGroup"] { gap: 6px; }
.stApp [data-testid="stRadioOption"] {
  display: flex; align-items: center; width: 100%; min-height: 36px; margin: 0 !important;
  padding: 7px 16px; border: 1px solid var(--bf-line-strong); border-radius: 999px;
  background: var(--bf-glass-control); box-shadow: var(--bf-highlight); cursor: pointer;
  -webkit-backdrop-filter: blur(8px); backdrop-filter: blur(8px);
  transition: transform 160ms var(--bf-ease), border-color 160ms var(--bf-ease), background-color 160ms var(--bf-ease);
}
.stApp [data-testid="stRadioOption"] > div > div:not([data-testid]) { display: none; }
.stApp [data-testid="stRadioOption"] p {
  font-family: var(--bf-mono) !important; font-weight: 500; font-size: 12px !important;
  line-height: 1.35; letter-spacing: .08em; text-transform: uppercase; color: var(--bf-sage) !important;
}
.stApp [data-testid="stRadioOption"]:hover { transform: translateY(-1px); border-color: var(--bf-edge-hover); }
.stApp [data-testid="stRadioOption"]:hover p { color: var(--bf-cream) !important; }
.stApp [data-testid="stRadioOption"][data-selected="true"] {
  background: var(--bf-cream); border-color: var(--bf-cream); transform: none;
}
.stApp [data-testid="stRadioOption"][data-selected="true"] p { color: var(--bf-green-deep) !important; }
.stApp [data-testid="stRadioOption"][data-focus-visible="true"] { outline: 2px solid var(--bf-pink); outline-offset: 2px; }
@media (max-width: 767px) { .stApp [data-testid="stRadioOption"] { min-height: 44px; } }

/* Tabs and segmented controls: pills too. */
.stApp [data-baseweb="tab-list"] { gap: 6px; }
.stApp [data-baseweb="tab-highlight"], .stApp [data-baseweb="tab-border"] { display: none; }
.stApp button[data-baseweb="tab"] {
  height: 36px; padding: 0 16px; border: 1px solid var(--bf-line-strong) !important; border-radius: 999px;
  background: var(--bf-glass-control); box-shadow: var(--bf-highlight);
}
.stApp button[data-baseweb="tab"] p {
  font-family: var(--bf-mono); font-weight: 500; font-size: 12px; letter-spacing: .12em;
  text-transform: uppercase; color: var(--bf-sage);
}
.stApp button[data-baseweb="tab"][aria-selected="true"] { background: var(--bf-cream); border-color: var(--bf-cream) !important; }
.stApp button[data-baseweb="tab"][aria-selected="true"] p { color: var(--bf-green-deep); }

/* ---- Level 3 controls --------------------------------------------------- */
/* Buttons: mono labels; secondary is glass; primary is the one solid rose. */
.stApp button[kind^="secondary"], .stApp button[kind^="primary"], .stApp button[kind="pills"],
.stApp button[kind="pillsActive"], .stApp button[kind^="segmented_control"] {
  font-family: var(--bf-mono); font-weight: 500; letter-spacing: .12em; text-transform: uppercase;
}
.stApp button[kind^="secondary"] {
  background: var(--bf-glass-control); color: var(--bf-cream); border: 1px solid var(--bf-line-strong);
  box-shadow: var(--bf-highlight);
}
.stApp button[kind^="secondary"]:hover { border-color: var(--bf-edge-hover); color: var(--bf-cream); transform: translateY(-1px); }
.stApp button[kind^="primary"] { background: var(--bf-pink); border-color: var(--bf-pink); color: var(--bf-green-night); }
.stApp button[kind^="primary"]:hover { background: var(--bf-pink-deep); border-color: var(--bf-pink-deep); color: var(--bf-green-night); box-shadow: var(--bf-glow-accent); }
.stApp button[kind^="primary"] p, .stApp button[kind^="secondary"] p { font-family: var(--bf-mono); font-size: 12px; }

/* Fields: control glass, a 1px olive edge, sage on hover. Inputs never lift. */
.stApp [data-baseweb="select"] > div, .stApp [data-baseweb="input"], .stApp [data-baseweb="base-input"] {
  background: var(--bf-glass-control) !important; border-color: var(--bf-olive) !important;
  border-radius: 6px !important;
}
.stApp [data-baseweb="select"] > div:hover, .stApp [data-baseweb="input"]:hover { border-color: var(--bf-sage) !important; }
.stApp [data-baseweb="select"] > div:focus-within { border-color: var(--bf-pink) !important; }
.stApp [data-baseweb="select"] span, .stApp [data-baseweb="select"] input { color: var(--bf-cream); font-size: 15px; }
/* Selected chips in a multiselect: the selected-pill colours. */
.stApp [data-baseweb="tag"] {
  background: var(--bf-cream) !important; border-radius: 999px !important; border: 0 !important;
}
.stApp [data-baseweb="tag"] span, .stApp [data-baseweb="tag"] span[title] {
  font-family: var(--bf-mono) !important; font-weight: 500; font-size: 11px !important;
  letter-spacing: .08em; text-transform: uppercase; color: var(--bf-green-deep) !important;
}
.stApp [data-baseweb="tag"] svg { color: var(--bf-green-deep) !important; fill: var(--bf-green-deep) !important; }
/* Open menus are opaque, like the tooltip: they sit over bright marks. */
[data-baseweb="popover"] ul, [data-baseweb="popover"] [role="listbox"], [data-baseweb="menu"] {
  background: var(--bf-panel-solid) !important; border: 1px solid var(--bf-line-strong);
  border-radius: 6px; box-shadow: var(--bf-highlight), var(--bf-shadow-raise);
}
[data-baseweb="popover"] li, [data-baseweb="popover"] [role="option"] {
  font-family: var(--bf-serif) !important; font-size: 15px; color: var(--bf-cream) !important;
}
[data-baseweb="popover"] li:hover, [data-baseweb="popover"] [role="option"][aria-selected="true"] { background: var(--bf-hover) !important; }

/* Checkboxes: a 3px-radius box, olive edge; checked is the cream fill. */
.stApp [data-testid="stCheckbox"] label span:first-child {
  border-radius: 3px !important; border-color: var(--bf-olive) !important;
}
.stApp [data-testid="stCheckbox"] label:has(input:checked) span:first-child {
  background-color: var(--bf-cream) !important; border-color: var(--bf-cream) !important;
  background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'%3E%3Cpath d='M3.5 8.5l3 3 6-7' fill='none' stroke='%23243a21' stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E") !important;
  background-size: 100% 100% !important;
}
.stApp [data-testid="stCheckbox"] p { font-size: 15px; color: var(--bf-cream); }

/* Sliders: rose track and thumb (the focal fill); the value reads in cream. */
.stApp [data-testid="stSlider"] [role="slider"] {
  background: var(--bf-pink) !important; box-shadow: 0 0 0 3px var(--bf-green-deep) !important;
}
.stApp [data-testid="stSliderThumbValue"], .stApp [data-testid="stSliderThumbValue"] * {
  font-family: var(--bf-mono) !important; font-size: 12px; color: var(--bf-cream) !important;
}
.stApp [data-testid="stSliderTickBar"], .stApp [data-testid="stSliderTickBar"] * {
  font-family: var(--bf-mono) !important; font-size: 10px; color: var(--bf-sage) !important;
}

/* Focus: 2px rose ring on everything focusable. */
.stApp :focus-visible { outline: 2px solid var(--bf-pink) !important; outline-offset: 2px; }

/* Spinner and toasts. */
.stApp [data-testid="stSpinner"], .stApp [data-testid="stSpinner"] p { color: var(--bf-sage); }

/* ---- Fallbacks ---------------------------------------------------------- */
@supports not ((backdrop-filter: blur(1px)) or (-webkit-backdrop-filter: blur(1px))) {
  [data-testid="stSidebar"], [data-testid="stHeader"] { background: var(--bf-green-night) !important; }
  .bf-kpi > div, .stApp [data-testid="stAlertContainer"], .stApp [data-testid="stExpander"] details,
  .stApp [data-testid="stFullScreenFrame"]:has([data-testid="stVegaLiteChart"]) {
    background: var(--bf-panel-solid) !important;
  }
}
@media (prefers-reduced-motion: reduce) {
  .stApp *, .stApp *::before, .stApp *::after { transition-duration: .001s !important; animation-duration: .001s !important; }
  .stApp [data-testid="stRadioOption"]:hover, .stApp button:hover { transform: none !important; }
}
""".replace("__FONTS__", _FONTS)


def apply_brand() -> None:
    """Inject the BLUSHEDFOREST stylesheet. Call once, after st.set_page_config.

    A style-only st.html is applied to the page without adding a visible
    element (and without adding a markdown element the validators read).
    """
    st.html(f"<style>{_CSS}</style>")
