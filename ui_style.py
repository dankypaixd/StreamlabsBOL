"""Aspecto de la pagina: tarjetas redondeadas, pasos numerados, pestanas tipo pildora y un acento verde azulado.

Los colores salen de ``light-dark()``: Streamlit marca su contenedor con ``color-scheme: light`` o ``dark`` segun
el tema activo (el del dispositivo o el que se elija en Settings), asi la pagina cambia sola y nunca queda texto
claro sobre fondo claro. Si un navegador viejo no entiende ``light-dark()``, se queda con tonos neutros que
heredan el color del texto del tema. Los colores base de Streamlit (fondo, texto, widgets) estan en
``.streamlit/config.toml``.
"""
from __future__ import annotations

import html
import re

import streamlit as st

STYLE = """
<style>
/* ---------- paleta (neutra por defecto; con light-dark() cambia con el tema) ---------- */
.stApp {
  --sx-accent: #0F766E;
  --sx-accent-text: currentColor;
  --sx-accent-soft: color-mix(in srgb, #0F766E 12%, transparent);
  --sx-card: transparent;
  --sx-card-nested: color-mix(in srgb, currentColor 4%, transparent);
  --sx-line: color-mix(in srgb, currentColor 16%, transparent);
  --sx-muted: color-mix(in srgb, currentColor 62%, transparent);
  --sx-track: color-mix(in srgb, currentColor 8%, transparent);
  --sx-shadow-c: rgba(15, 30, 40, .45);
  --sx-shadow: 0 1px 2px rgba(0, 0, 0, .07), 0 14px 32px -22px var(--sx-shadow-c);
  --sx-radius: 18px;
}
@supports (color: light-dark(#000, #fff)) {
  .stApp {
    --sx-accent: light-dark(#0F766E, #2DD4BF);
    --sx-accent-text: light-dark(#0F766E, #5EEAD4);
    --sx-accent-soft: light-dark(#E2F3F0, #12332F);
    --sx-card: light-dark(#FFFFFF, #151B23);
    --sx-card-nested: light-dark(#F4F8F8, #1B232D);
    --sx-line: light-dark(#DCE5E7, #28333F);
    --sx-muted: light-dark(#5A6B75, #98A7B3);
    --sx-track: light-dark(#E5ECEE, #1B232D);
    --sx-shadow-c: light-dark(rgba(15, 30, 40, .45), rgba(0, 0, 0, .75));
  }
}

/* ---------- pagina ---------- */
.block-container { max-width: 1240px; padding-top: 1.4rem; padding-bottom: 4rem; }
[data-testid="stHeader"] { background: transparent; }
h3 { font-size: 1.35rem !important; letter-spacing: -0.01em; font-weight: 700 !important; margin-top: .4rem; }
h5 { font-size: .98rem !important; font-weight: 700 !important; letter-spacing: .01em; margin-top: 1.1rem; }
[data-testid="stCaptionContainer"] { color: var(--sx-muted); }
hr { border-color: var(--sx-line) !important; }

/* ---------- cabecera ---------- */
.sx-brand { display: flex; align-items: center; gap: 1rem; padding: .35rem 0 1.1rem; }
.sx-logo {
  flex: none; width: 54px; height: 54px; border-radius: 16px; display: grid; place-items: center; color: #fff;
  background: linear-gradient(135deg, #0F766E 0%, #14A6A0 55%, #2E7DD7 120%);
  box-shadow: 0 10px 24px -12px rgba(15, 118, 110, .9), inset 0 1px 0 rgba(255, 255, 255, .35);
}
.sx-logo svg { width: 28px; height: 28px; }
.sx-brand h1 { font-size: 1.65rem !important; line-height: 1.15; margin: 0; padding: 0; letter-spacing: -0.02em; font-weight: 750 !important; }
.sx-brand-sub { display: flex; flex-wrap: wrap; align-items: center; gap: .5rem; margin-top: .3rem; color: var(--sx-muted); font-size: .88rem; }
.sx-pill {
  display: inline-flex; align-items: center; gap: .3rem; padding: .12rem .6rem; border-radius: 999px; font-size: .76rem;
  font-weight: 650; color: var(--sx-accent-text); background: var(--sx-accent-soft);
}

/* ---------- pestanas tipo pildora ---------- */
[role="tablist"] {
  gap: 4px; padding: 5px; width: fit-content; max-width: 100%; border: 0 !important; border-radius: 16px;
  background: var(--sx-track); overflow-x: auto; margin-bottom: .6rem;
}
[role="tablist"]::before, [role="tablist"]::after { display: none !important; }
[data-testid="stTab"] {
  height: auto; padding: .5rem 1.15rem; border-radius: 12px; border: 0 !important; color: var(--sx-muted);
  transition: background .15s, color .15s, box-shadow .15s;
}
[data-testid="stTab"]::before, [data-testid="stTab"]::after, [data-testid="stTab"] .react-aria-SelectionIndicator { display: none !important; }
[data-testid="stTab"] p { font-weight: 650; font-size: .95rem; white-space: nowrap; }
[data-testid="stTab"]:hover { color: inherit; }
[data-testid="stTab"][aria-selected="true"] { background: var(--sx-card); color: var(--sx-accent-text); box-shadow: var(--sx-shadow); }

/* ---------- tarjetas (los contenedores con borde) ---------- */
div[data-testid="stVerticalBlock"][data-test-wrap], div[data-testid="stVerticalBlockBorderWrapper"] {
  background: var(--sx-card); border: 1px solid var(--sx-line) !important; border-radius: var(--sx-radius) !important;
  box-shadow: var(--sx-shadow); padding: 1.15rem 1.3rem 1.2rem;
}
div[data-testid="stVerticalBlockBorderWrapper"] > div[data-testid="stVerticalBlock"] { padding: 0; }
div[data-testid="stVerticalBlock"][data-test-wrap] div[data-testid="stVerticalBlock"][data-test-wrap],
div[data-testid="stVerticalBlockBorderWrapper"] div[data-testid="stVerticalBlockBorderWrapper"] {
  background: var(--sx-card-nested); box-shadow: none; border-radius: 14px !important; padding: .9rem 1rem 1rem;
}

/* ---------- encabezado de cada paso ---------- */
.sx-step { display: flex; align-items: center; gap: .7rem; margin: .05rem 0 .55rem; }
.sx-step-n {
  flex: none; width: 1.9rem; height: 1.9rem; border-radius: 999px; display: grid; place-items: center; color: #fff;
  font-weight: 750; font-size: .92rem; background: linear-gradient(135deg, #0F766E, #14A6A0);
  box-shadow: 0 6px 14px -8px rgba(15, 118, 110, .95);
}
.sx-step-t { font-size: 1.08rem; font-weight: 700; letter-spacing: -0.01em; }

/* ---------- botones ---------- */
button[data-testid^="stBaseButton-"], [data-testid="stDownloadButton"] button { border-radius: 12px; font-weight: 600; transition: transform .12s, box-shadow .15s, filter .15s; }
button[data-testid="stBaseButton-secondary"], button[data-testid="stBaseButton-secondaryFormSubmit"] {
  background: var(--sx-card); border: 1px solid var(--sx-line); color: inherit;
}
button[data-testid="stBaseButton-secondary"]:hover { border-color: var(--sx-accent); color: var(--sx-accent-text); }
button[data-testid="stBaseButton-primary"], button[data-testid="stBaseButton-primaryFormSubmit"] {
  background: linear-gradient(135deg, #0F766E 0%, #0E8F89 100%); border: 0; color: #fff;
  box-shadow: 0 10px 22px -14px rgba(15, 118, 110, .95);
}
button[data-testid="stBaseButton-primary"]:hover { filter: brightness(1.08); transform: translateY(-1px); }
button[data-testid="stBaseButton-primary"]:active { transform: none; }
button[data-testid="stBaseButton-primary"] p, button[data-testid="stBaseButton-primary"] span { color: #fff; }

/* ---------- campos, carga de archivos y tablas ---------- */
[data-testid="stFileUploaderDropzone"] {
  border: 1.5px dashed color-mix(in srgb, var(--sx-accent) 55%, transparent); border-radius: 16px;
  background: var(--sx-accent-soft); transition: border-color .15s, background .15s;
}
[data-testid="stFileUploaderDropzone"]:hover { border-color: var(--sx-accent); }
[data-baseweb="input"], [data-baseweb="select"] > div, [data-baseweb="textarea"] { border-radius: 12px !important; }
[data-testid="stDataFrame"] { border-radius: 14px; overflow: hidden; border: 1px solid var(--sx-line); }
[data-testid="stExpander"] details { border-radius: 14px; border-color: var(--sx-line); }
[data-testid="stAlert"] { border-radius: 14px; }
[data-testid="stCode"] { border-radius: 12px; }

/* ---------- metricas ---------- */
[data-testid="stMetric"] {
  background: var(--sx-card-nested); border: 1px solid var(--sx-line); border-radius: 16px; padding: .8rem 1rem;
}
[data-testid="stMetricLabel"] { color: var(--sx-muted); font-weight: 600; }
[data-testid="stMetricValue"] { font-weight: 750; letter-spacing: -0.02em; }

/* ---------- pantallas angostas ---------- */
@media (max-width: 720px) {
  .block-container { padding-left: .9rem; padding-right: .9rem; }
  .sx-brand h1 { font-size: 1.3rem !important; }
  .sx-logo { width: 44px; height: 44px; border-radius: 13px; }
  div[data-testid="stVerticalBlock"][data-test-wrap] { padding: .9rem .9rem 1rem; }
}
</style>
"""

LOGO = (
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" '
    'stroke-linejoin="round" aria-hidden="true"><path d="M21 8.2 12 3 3 8.2v7.6L12 21l9-5.2z"/>'
    '<path d="M3.3 8.4 12 13.5l8.7-5.1M12 13.5V21"/><path d="m7.5 5.6 8.8 5"/></svg>'
)


def apply_style() -> None:
    st.markdown(STYLE, unsafe_allow_html=True)


def brand(title: str, version: str, subtitle: str = "") -> None:
    """Logo, titulo (h1) y una etiqueta con la version."""
    extra = f"<span>{html.escape(subtitle)}</span>" if subtitle else ""
    st.markdown(
        f'<div class="sx-brand"><div class="sx-logo">{LOGO}</div><div>'
        f"<h1>{html.escape(title)}</h1>"
        f'<div class="sx-brand-sub"><span class="sx-pill">{html.escape(version)}</span>{extra}</div></div></div>',
        unsafe_allow_html=True,
    )


_STEP = re.compile(r"^\s*(\d+)\s*[·.\-)]\s*(.+)$")


def step(text: str) -> None:
    """Encabezado de paso: "3 · Descarga" se dibuja con el numero en un circulo."""
    match = _STEP.match(text)
    if not match:
        st.markdown(f"#### {text}")
        return
    number, title = match.groups()
    st.markdown(
        f'<div class="sx-step"><span class="sx-step-n">{number}</span><span class="sx-step-t">{html.escape(title)}</span></div>',
        unsafe_allow_html=True,
    )
