# =============================================================================
# ESTILO iOS (Apple Human Interface Guidelines) PARA STREAMLIT
# =============================================================================
# Cómo usarlo: pega este bloque en app.py EN LUGAR de la variable APP_CSS y de la
# línea st.markdown(f"<style>...") que la inyecta, y llama a aplicar_estilos_ios()
# justo después de st.set_page_config(...).
#
# Para ajustar el look, cambia solo las VARIABLES de la sección 1 (colores, radios,
# sombras, velocidad de la animación). Todo lo demás las usa.
#
# Recomendado (complementa al CSS, ver .streamlit/config.toml): el tema de Streamlit
# pinta cosas que el CSS no alcanza, como las celdas de las tablas editables.
# =============================================================================
import streamlit as st

CSS_IOS = r"""
/* ==========================================================================
   0. FUENTE
   --------------------------------------------------------------------------
   En iPhone/Mac se usa San Francisco (nativa). En Windows/Android no existe,
   así que se carga "Inter", que es la más parecida. Si no quieres cargar nada
   de internet, borra la línea @import: la app usará la fuente del sistema.
   ========================================================================== */
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

/* ==========================================================================
   1. VARIABLES  (aquí ajustas colores, tamaños y animaciones)
   ========================================================================== */
:root {
  /* Tipografía */
  --ios-font: -apple-system, BlinkMacSystemFont, "SF Pro Display", "SF Pro Text", "Inter", "Segoe UI", sans-serif;

  /* Fondos */
  --ios-bg: #F2F2F7;                        /* fondo general (gris sistema) */
  --ios-card: #FFFFFF;                      /* tarjetas y contenedores */
  --ios-fill: rgba(118, 118, 128, 0.12);    /* relleno de inputs y controles */
  --ios-fill-hover: rgba(118, 118, 128, 0.18);

  /* Texto */
  --ios-label: #1C1C1E;                     /* texto principal */
  --ios-label-2: #6E6E73;                   /* texto secundario */
  --ios-label-3: #8E8E93;                   /* texto terciario / placeholders */

  /* Líneas */
  --ios-hairline: rgba(0, 0, 0, 0.04);      /* borde casi invisible de tarjetas */
  --ios-separator: rgba(60, 60, 67, 0.12);  /* separadores de listas */

  /* Colores de sistema */
  --ios-blue: #007AFF;
  --ios-blue-hover: #0A84FF;
  --ios-blue-press: #0062CC;
  --ios-blue-tint: rgba(0, 122, 255, 0.10); /* fondo azul suave */
  --ios-blue-ring: rgba(0, 122, 255, 0.22); /* aro de foco */
  --ios-green: #34C759;
  --ios-orange: #FF9500;
  --ios-red: #FF3B30;

  /* Formas */
  --r-card: 20px;                           /* tarjetas, hero, contenedores */
  --r-box: 16px;                            /* expanders, formularios, métricas */
  --r-ctl: 12px;                            /* inputs, selectores y botones */

  /* Sombras suaves */
  --shadow-card: 0 2px 10px rgba(0, 0, 0, 0.04), 0 1px 2px rgba(0, 0, 0, 0.02);
  --shadow-lift: 0 8px 24px rgba(0, 0, 0, 0.08), 0 2px 6px rgba(0, 0, 0, 0.04);

  /* Vidrio esmerilado */
  --glass-bg: rgba(255, 255, 255, 0.78);
  --glass-blur: blur(20px) saturate(180%);
  --glass-line: rgba(0, 0, 0, 0.06);

  /* Animación tipo resorte */
  --spring: cubic-bezier(0.22, 1, 0.36, 1);
  --dur: 0.25s;

  color-scheme: light;
}

/* ==========================================================================
   2. BASE: fondo, fuente y textos
   ========================================================================== */
html, body, .stApp {
  font-family: var(--ios-font);
  -webkit-font-smoothing: antialiased;
  -moz-osx-font-smoothing: grayscale;
}
.stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {
  background: var(--ios-bg);
  color: var(--ios-label);
}
.block-container, [data-testid="stMainBlockContainer"] {
  max-width: 1500px;
  padding-top: 2.2rem;
  padding-bottom: 4rem;
}

/* La fuente se aplica a todo MENOS a los iconos de Streamlit y al código */
.stApp *:not([data-testid="stIconMaterial"]):not(.material-icons):not([class*="material-symbols"]):not(code):not(code *):not(pre):not(pre *):not(kbd) {
  font-family: var(--ios-font);
}
/* Seguro: los iconos conservan su fuente (si no, se verían como texto) */
[data-testid="stIconMaterial"], .material-icons, span[class*="material-symbols"] {
  font-family: "Material Symbols Rounded", "Material Symbols Outlined", "Material Icons" !important;
}

h1, h2, h3, h4, h5, h6, [data-testid="stHeading"] * {
  color: var(--ios-label) !important;
  letter-spacing: -0.02em;
  font-weight: 700;
}
h1 { font-weight: 700 !important; letter-spacing: -0.03em; }
p, li { color: var(--ios-label); }
label, [data-testid="stWidgetLabel"] p {
  color: var(--ios-label-2);
  font-size: 0.84rem;
  font-weight: 500;
  letter-spacing: -0.005em;
}
[data-testid="stCaptionContainer"], .stCaption, small { color: var(--ios-label-2) !important; }
[data-testid="stMarkdownContainer"] a { color: var(--ios-blue); text-decoration: none; }
[data-testid="stMarkdownContainer"] a:hover { text-decoration: underline; }
hr { border: none !important; height: 1px; background: var(--ios-separator) !important; margin: 1.2rem 0; }
::selection { background: rgba(0, 122, 255, 0.25); }

/* ==========================================================================
   3. LIMPIEZA: oculta lo innecesario de Streamlit
   NO se oculta el botón de abrir/cerrar el menú lateral (ver sección 5).
   ========================================================================== */
footer, [data-testid="stFooter"] { display: none !important; }              /* "Made with Streamlit" */
[data-testid="stDecoration"] { display: none !important; }                  /* franja de color superior */
[data-testid="stAppDeployButton"], .stDeployButton { display: none !important; }
[data-testid="stToolbarActions"] { display: none !important; }              /* Fork / GitHub de Streamlit Cloud */
[data-testid="stStatusWidget"] { opacity: 0.55; }                           /* indicador "Running" discreto */
/* Para ocultar también el menú ⋮ (Rerun, Settings...), quita los comentarios:
#MainMenu, [data-testid="stMainMenu"] { display: none !important; } */
[data-testid="InputInstructions"] { color: var(--ios-label-3) !important; }

/* ==========================================================================
   4. ENCABEZADO SUPERIOR (vidrio esmerilado)
   ========================================================================== */
[data-testid="stHeader"] {
  background: var(--glass-bg) !important;
  -webkit-backdrop-filter: var(--glass-blur);
  backdrop-filter: var(--glass-blur);
  border-bottom: 1px solid var(--glass-line);
}

/* ==========================================================================
   5. BARRA LATERAL (vidrio esmerilado) y su botón de abrir/cerrar
   ========================================================================== */
[data-testid="stSidebar"] {
  background: var(--glass-bg) !important;
  -webkit-backdrop-filter: var(--glass-blur);
  backdrop-filter: var(--glass-blur);
  border-right: 1px solid var(--glass-line);
}
[data-testid="stSidebar"] > div:first-child, [data-testid="stSidebarContent"] { background: transparent !important; }
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p { color: var(--ios-label-2); }

/* Botones de abrir/cerrar la barra lateral: se estilizan, nunca se ocultan */
[data-testid="stSidebarCollapseButton"] button,
[data-testid="stExpandSidebarButton"],
[data-testid="stSidebarCollapsedControl"] button,
[data-testid="stBaseButton-headerNoPadding"] {
  border-radius: 10px !important;
  transition: all var(--dur) var(--spring);
}
[data-testid="stSidebarCollapseButton"] button:hover,
[data-testid="stExpandSidebarButton"]:hover,
[data-testid="stSidebarCollapsedControl"] button:hover,
[data-testid="stBaseButton-headerNoPadding"]:hover { background: var(--ios-blue-tint) !important; color: var(--ios-blue) !important; }

/* Marca (logo + nombre) de la barra lateral */
.brand-lockup { display: flex; align-items: center; gap: 12px; margin: 0 0 1.5rem 0; }
.brand-name { font-weight: 700; font-size: 1.02rem; color: var(--ios-label); letter-spacing: -0.02em; }
.brand-sub { font-size: 0.76rem; color: var(--ios-label-2); }

/* ==========================================================================
   6. TARJETAS DE SECCIÓN (Inset Grouped)
   Son los contenedores con key="...-card" de la app.
   ========================================================================== */
[class*="st-key-"][class*="-card"] {
  background: var(--ios-card) !important;
  border: 1px solid var(--ios-hairline) !important;
  border-radius: var(--r-card) !important;
  box-shadow: var(--shadow-card);
  transition: all var(--dur) var(--spring);
}
/* Si Streamlit envuelve la tarjeta con su propio borde, se neutraliza para no duplicarlo */
[data-testid="stVerticalBlockBorderWrapper"]:has([class*="st-key-"][class*="-card"]) {
  border-color: transparent !important;
  box-shadow: none !important;
  background: transparent !important;
}

/* ==========================================================================
   7. CABECERA DE PÁGINA (hero), TÍTULOS DE SECCIÓN Y PROGRESO
   ========================================================================== */
.hero-shell {
  background: var(--ios-card);
  border: 1px solid var(--ios-hairline);
  border-radius: var(--r-card);
  padding: 26px 28px;
  margin-bottom: 22px;
  box-shadow: var(--shadow-card);
}
.hero-row { display: flex; align-items: flex-start; gap: 18px; }

/* Icono tipo app de iOS */
.hero-mark, .brand-mark {
  display: flex; align-items: center; justify-content: center; flex-shrink: 0;
  color: #FFFFFF; font-weight: 700;
  background: linear-gradient(180deg, #5AB0FF 0%, #007AFF 100%);
  border-radius: 22%;
  box-shadow: 0 6px 16px rgba(0, 122, 255, 0.28), inset 0 1px 0 rgba(255, 255, 255, 0.35);
}
.hero-mark  { width: 58px; height: 58px; font-size: 28px; }
.brand-mark { width: 44px; height: 44px; font-size: 21px; }

.eyebrow {
  text-transform: uppercase; letter-spacing: 0.12em;
  font-size: 0.70rem; font-weight: 600;
  color: var(--ios-blue); margin-bottom: 6px;
}
.hero-title {
  color: var(--ios-label);
  font-size: clamp(1.9rem, 3.2vw, 2.5rem);
  font-weight: 700; line-height: 1.1; letter-spacing: -0.02em;
}
.hero-copy { color: var(--ios-label-2); font-size: 1rem; line-height: 1.5; margin-top: 8px; max-width: 850px; }

/* Etiqueta de rol (cápsula azul suave) */
.role-pill {
  display: inline-block; background: var(--ios-blue-tint); color: var(--ios-blue);
  border: none; border-radius: 999px; padding: 5px 12px;
  font-size: 0.75rem; font-weight: 600; letter-spacing: 0.01em;
}

/* Título de sección con número (como un icono de Ajustes) */
.section-heading { display: flex; align-items: flex-start; gap: 13px; padding: 2px 0 8px 0; margin-bottom: 8px; }
.section-number {
  min-width: 34px; height: 34px; display: flex; align-items: center; justify-content: center;
  border-radius: 10px; background: var(--ios-blue); color: #FFFFFF;
  font-size: 0.8rem; font-weight: 700;
  box-shadow: 0 3px 8px rgba(0, 122, 255, 0.25);
}
.section-title { color: var(--ios-label); font-size: 1.3rem; font-weight: 700; letter-spacing: -0.02em; margin-top: 1px; }
.section-copy { color: var(--ios-label-2); margin-top: 3px; font-size: 0.92rem; line-height: 1.45; }

/* Progreso de 4 pasos */
.workflow { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 10px; margin: 0 0 24px 0; }
.workflow-step {
  display: flex; align-items: center; gap: 10px; min-height: 62px; padding: 12px 14px;
  background: var(--ios-card); border: 1px solid var(--ios-hairline); border-radius: var(--r-box);
  box-shadow: var(--shadow-card); transition: all var(--dur) var(--spring);
}
.workflow-step:hover { transform: translateY(-2px); box-shadow: var(--shadow-lift); }
.workflow-dot {
  width: 30px; height: 30px; flex-shrink: 0; border-radius: 50%;
  display: flex; align-items: center; justify-content: center;
  background: #E9E9EE; color: var(--ios-label-3); font-size: 0.76rem; font-weight: 700;
  transition: all var(--dur) var(--spring);
}
.workflow-label { color: var(--ios-label-2); font-size: 0.83rem; font-weight: 600; line-height: 1.25; }
.workflow-step.done .workflow-dot { background: var(--ios-green); color: #FFFFFF; }
.workflow-step.done .workflow-label { color: #248A3D; }
.workflow-step.current { border-color: rgba(0, 122, 255, 0.35); box-shadow: 0 0 0 3px var(--ios-blue-tint), var(--shadow-card); }
.workflow-step.current .workflow-dot { background: var(--ios-blue); color: #FFFFFF; }
.workflow-step.current .workflow-label { color: var(--ios-label); }

/* ==========================================================================
   8. BOTONES
   - Principal: azul sólido.  - Secundario: azul suave ("tinted").
   Incluye el botón de formularios, descarga y enlace.
   ========================================================================== */
.stButton > button,
[data-testid="stBaseButton-secondary"],
[data-testid="stBaseButton-secondaryFormSubmit"],
[data-testid="stDownloadButton"] button,
[data-testid="stBaseLinkButton-secondary"] {
  background: var(--ios-blue-tint);
  color: var(--ios-blue);
  border: none;
  border-radius: var(--r-ctl);
  min-height: 2.75rem;
  padding: 0.45rem 1.1rem;
  font-weight: 600;
  letter-spacing: -0.01em;
  box-shadow: none;
  transition: all var(--dur) var(--spring);
}
.stButton > button p, [data-testid="stBaseButton-secondary"] p,
[data-testid="stBaseButton-secondaryFormSubmit"] p, [data-testid="stDownloadButton"] button p,
[data-testid="stBaseLinkButton-secondary"] p { color: var(--ios-blue); font-weight: 600; }

.stButton > button:hover,
[data-testid="stBaseButton-secondary"]:hover,
[data-testid="stBaseButton-secondaryFormSubmit"]:hover,
[data-testid="stDownloadButton"] button:hover,
[data-testid="stBaseLinkButton-secondary"]:hover {
  background: rgba(0, 122, 255, 0.16);
  color: var(--ios-blue);
  transform: translateY(-1px);
  box-shadow: 0 4px 14px rgba(0, 122, 255, 0.16);
}

/* Principal (azul sólido). Incluye el botón "Guardar" de los formularios */
button[kind="primary"], button[kind="primaryFormSubmit"],
[data-testid="stBaseButton-primary"], [data-testid="stBaseButton-primaryFormSubmit"] {
  background: var(--ios-blue) !important;
  color: #FFFFFF !important;
  border: none !important;
  border-radius: var(--r-ctl) !important;
  min-height: 2.75rem;
  font-weight: 600;
  box-shadow: 0 4px 14px rgba(0, 122, 255, 0.30) !important;
  transition: all var(--dur) var(--spring);
}
button[kind="primary"] p, button[kind="primaryFormSubmit"] p,
[data-testid="stBaseButton-primary"] p, [data-testid="stBaseButton-primaryFormSubmit"] p { color: #FFFFFF !important; font-weight: 600; }
button[kind="primary"]:hover, button[kind="primaryFormSubmit"]:hover,
[data-testid="stBaseButton-primary"]:hover, [data-testid="stBaseButton-primaryFormSubmit"]:hover {
  background: var(--ios-blue-hover) !important;
  transform: translateY(-1px);
  box-shadow: 0 8px 20px rgba(0, 122, 255, 0.34) !important;
}

/* Efecto táctil al presionar (va después del hover para que gane) */
.stButton > button:active, [data-testid="stBaseButton-secondary"]:active,
[data-testid="stBaseButton-secondaryFormSubmit"]:active, [data-testid="stDownloadButton"] button:active,
[data-testid="stBaseLinkButton-secondary"]:active,
button[kind="primary"]:active, button[kind="primaryFormSubmit"]:active,
[data-testid="stBaseButton-primary"]:active, [data-testid="stBaseButton-primaryFormSubmit"]:active {
  transform: scale(0.96) !important;
  transition-duration: 0.12s;
}
button[kind="primary"]:active, button[kind="primaryFormSubmit"]:active,
[data-testid="stBaseButton-primary"]:active, [data-testid="stBaseButton-primaryFormSubmit"]:active { background: var(--ios-blue-press) !important; }

.stButton > button:disabled, button[kind="primary"]:disabled, button[kind="primaryFormSubmit"]:disabled,
[data-testid="stBaseButton-primary"]:disabled, [data-testid="stBaseButton-secondary"]:disabled {
  opacity: 0.4; transform: none !important; box-shadow: none !important; cursor: not-allowed;
}
.stButton > button:focus-visible, [data-testid="stBaseButton-primary"]:focus-visible,
[data-testid="stBaseButton-primaryFormSubmit"]:focus-visible, [data-testid="stBaseButton-secondary"]:focus-visible {
  outline: none !important; box-shadow: 0 0 0 4px var(--ios-blue-ring) !important;
}

/* ==========================================================================
   9. CAMPOS: texto, número, selector, hora, fecha, área de texto
   Fondo gris suave, sin borde; al enfocar se vuelven blancos con aro azul.
   ========================================================================== */
[data-baseweb="input"], [data-baseweb="textarea"], [data-baseweb="select"] > div {
  background: var(--ios-fill) !important;
  border: 1px solid transparent !important;
  border-radius: var(--r-ctl) !important;
  transition: all var(--dur) var(--spring);
}
[data-baseweb="input"] > div, [data-baseweb="base-input"] { background: transparent !important; border-radius: var(--r-ctl) !important; }
[data-baseweb="input"]:hover, [data-baseweb="textarea"]:hover, [data-baseweb="select"] > div:hover { background: var(--ios-fill-hover) !important; }
[data-baseweb="input"]:focus-within, [data-baseweb="textarea"]:focus-within, [data-baseweb="select"] > div:focus-within {
  background: #FFFFFF !important;
  border-color: var(--ios-blue) !important;
  box-shadow: 0 0 0 4px var(--ios-blue-ring);
}
input, textarea { color: var(--ios-label) !important; caret-color: var(--ios-blue); }
input::placeholder, textarea::placeholder { color: var(--ios-label-3) !important; opacity: 1; }
[data-baseweb="select"] svg { color: var(--ios-label-3); }

/* Botones + y − del campo numérico */
[data-testid="stNumberInput"] button { background: transparent !important; border: none !important; color: var(--ios-label-2); border-radius: 10px; transition: all var(--dur) var(--spring); }
[data-testid="stNumberInput"] button:hover { background: var(--ios-blue-tint) !important; color: var(--ios-blue); }

/* Lista desplegable de los selectores (vidrio) */
[data-baseweb="popover"] > div, [data-baseweb="menu"], ul[role="listbox"] {
  background: rgba(255, 255, 255, 0.92) !important;
  -webkit-backdrop-filter: var(--glass-blur);
  backdrop-filter: var(--glass-blur);
  border: 1px solid var(--ios-hairline) !important;
  border-radius: 14px !important;
  box-shadow: 0 10px 30px rgba(0, 0, 0, 0.12), 0 2px 6px rgba(0, 0, 0, 0.06) !important;
  overflow: hidden;
}
li[role="option"] { border-radius: 10px; margin: 2px 6px; transition: all 0.15s var(--spring); }
li[role="option"]:hover { background: var(--ios-blue-tint) !important; }
li[role="option"][aria-selected="true"] { background: var(--ios-blue-tint) !important; color: var(--ios-blue); font-weight: 600; }

/* Etiquetas seleccionadas en listas múltiples */
[data-baseweb="tag"] {
  background: var(--ios-blue-tint) !important; color: var(--ios-blue) !important;
  border-radius: 8px !important; font-weight: 600;
}
[data-baseweb="tag"] span, [data-baseweb="tag"] svg { color: var(--ios-blue) !important; }

/* ==========================================================================
   10. INTERRUPTORES (st.toggle) - verde como en iOS
   Si en tu versión de Streamlit el interruptor se ve azul, es normal: usa el
   color primario del tema (.streamlit/config.toml). Estas reglas lo pintan verde.
   ========================================================================== */
label[data-baseweb="checkbox"] > :is(div, span):not(:has([data-testid="stMarkdownContainer"])):not([data-testid="stWidgetLabel"]) {
  background-color: #E5E5EA !important;
  transition: all var(--dur) var(--spring);
}
label[data-baseweb="checkbox"]:has(input:checked) > :is(div, span):not(:has([data-testid="stMarkdownContainer"])):not([data-testid="stWidgetLabel"]) {
  background-color: var(--ios-green) !important;
}
label[data-baseweb="checkbox"] p { color: var(--ios-label); font-size: 0.95rem; font-weight: 500; }

/* ==========================================================================
   11. BOTONES DE RADIO
   - En la barra lateral: lista tipo iOS (filas con ✓ en la opción activa).
   - En el área principal: control segmentado (Sumar | Restar).
   ========================================================================== */
[data-testid="stRadio"] label[data-baseweb="radio"] > div:not(:has([data-testid="stMarkdownContainer"])) { display: none !important; } /* oculta el circulito */
[data-testid="stRadio"] label[data-baseweb="radio"] p { color: var(--ios-label); font-weight: 500; font-size: 0.96rem; margin: 0; }
[data-testid="stRadio"] label[data-baseweb="radio"] { transition: all var(--dur) var(--spring); cursor: pointer; margin: 0; }

/* Lista (barra lateral) */
[data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] { gap: 2px; }
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"] {
  display: flex; align-items: center; justify-content: space-between;
  padding: 11px 14px; border-radius: var(--r-ctl);
}
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:hover { background: var(--ios-fill); }
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:active { transform: scale(0.98); }
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked) { background: var(--ios-blue-tint); }
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked) p { color: var(--ios-blue); font-weight: 600; }
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked)::after { content: "✓"; color: var(--ios-blue); font-weight: 700; }

/* Control segmentado (área principal) */
[data-testid="stMain"] [data-testid="stRadio"] [role="radiogroup"] {
  display: inline-flex; gap: 2px; padding: 3px; background: var(--ios-fill); border-radius: 10px;
}
[data-testid="stMain"] [data-testid="stRadio"] label[data-baseweb="radio"] { padding: 6px 18px; border-radius: 8px; }
[data-testid="stMain"] [data-testid="stRadio"] label[data-baseweb="radio"]:active { transform: scale(0.96); }
[data-testid="stMain"] [data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked) {
  background: #FFFFFF; box-shadow: 0 2px 6px rgba(0, 0, 0, 0.12), 0 1px 1px rgba(0, 0, 0, 0.06);
}
[data-testid="stMain"] [data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked) p { font-weight: 600; }

/* ==========================================================================
   12. EXPANDERS Y FORMULARIOS
   ========================================================================== */
[data-testid="stExpander"] { background: transparent; border: none; box-shadow: none; }
[data-testid="stExpander"] details {
  background: var(--ios-card); border: 1px solid var(--ios-hairline) !important;
  border-radius: var(--r-box); box-shadow: var(--shadow-card); overflow: hidden;
  transition: all var(--dur) var(--spring);
}
[data-testid="stExpander"] details:hover { box-shadow: var(--shadow-lift); }
[data-testid="stExpander"] summary { padding: 0.8rem 1rem; font-weight: 600; transition: background var(--dur) var(--spring); }
[data-testid="stExpander"] summary:hover { background: rgba(0, 0, 0, 0.025); }
[data-testid="stExpander"] summary p { color: var(--ios-label); font-weight: 600; }
[data-testid="stExpander"] details[open] > summary { border-bottom: 1px solid var(--ios-separator); }

[data-testid="stForm"] {
  background: #FAFAFC; border: 1px solid var(--ios-hairline) !important;
  border-radius: var(--r-box) !important; padding: 1rem;
}

/* ==========================================================================
   13. MÉTRICAS (como widgets de iOS)
   ========================================================================== */
[data-testid="stMetric"] {
  background: var(--ios-card); border: 1px solid var(--ios-hairline); border-radius: var(--r-box);
  padding: 16px 18px; box-shadow: var(--shadow-card); transition: all var(--dur) var(--spring);
}
[data-testid="stMetric"]:hover { transform: translateY(-2px); box-shadow: var(--shadow-lift); }
[data-testid="stMetricLabel"] p { color: var(--ios-label-2) !important; font-size: 0.82rem; font-weight: 500; }
[data-testid="stMetricValue"] { color: var(--ios-label) !important; font-weight: 700; letter-spacing: -0.02em; }

/* ==========================================================================
   14. AVISOS (success / info / warning / error) con colores de sistema
   ========================================================================== */
[data-testid="stAlert"], [data-testid="stAlertContainer"] { border-radius: 14px !important; border: none !important; }
[data-testid="stAlert"] { background: var(--ios-blue-tint); }
[data-testid="stAlert"]:has([data-testid="stAlertContentSuccess"]) { background: rgba(52, 199, 89, 0.13); }
[data-testid="stAlert"]:has([data-testid="stAlertContentWarning"]) { background: rgba(255, 149, 0, 0.14); }
[data-testid="stAlert"]:has([data-testid="stAlertContentError"])   { background: rgba(255, 59, 48, 0.11); }
[data-testid="stAlert"] p { color: var(--ios-label); }

/* ==========================================================================
   15. CARGADOR DE ARCHIVOS
   ========================================================================== */
[data-testid="stFileUploaderDropzone"] {
  background: rgba(0, 122, 255, 0.04);
  border: 1.5px dashed rgba(0, 122, 255, 0.35);
  border-radius: var(--r-box);
  transition: all var(--dur) var(--spring);
}
[data-testid="stFileUploaderDropzone"]:hover { background: rgba(0, 122, 255, 0.08); border-color: var(--ios-blue); }
[data-testid="stFileUploaderDropzone"] small { color: var(--ios-label-3) !important; }
[data-testid="stFileUploaderFile"] { border-radius: var(--r-ctl); }

/* ==========================================================================
   16. TABLAS (st.dataframe / st.data_editor)
   El CSS solo estiliza el marco. Las celdas se dibujan en un canvas y toman
   su color del tema (.streamlit/config.toml).
   ========================================================================== */
[data-testid="stDataFrame"], [data-testid="stDataFrameResizable"] {
  border: 1px solid var(--ios-hairline); border-radius: 14px; overflow: hidden; box-shadow: var(--shadow-card);
}
[data-testid="stCode"], pre { border-radius: 14px !important; background: #F7F7FA !important; }

/* ==========================================================================
   17. DETALLES: barras de desplazamiento, ayudas y animaciones
   ========================================================================== */
* { scrollbar-width: thin; scrollbar-color: rgba(0, 0, 0, 0.22) transparent; }
::-webkit-scrollbar { width: 8px; height: 8px; }
::-webkit-scrollbar-thumb { background: rgba(0, 0, 0, 0.22); border-radius: 999px; }
::-webkit-scrollbar-track { background: transparent; }
[data-testid="stTooltipIcon"] svg { color: var(--ios-label-3); }
[data-testid="stSpinner"] { color: var(--ios-label-2); }

/* ==========================================================================
   18. PANTALLAS PEQUEÑAS (iPhone)
   ========================================================================== */
@media (max-width: 820px) {
  .workflow { grid-template-columns: repeat(2, minmax(0, 1fr)); }
  .hero-shell { padding: 20px; }
  .block-container, [data-testid="stMainBlockContainer"] { padding-top: 1.2rem; }
}
@media (max-width: 480px) {
  .hero-mark { width: 46px; height: 46px; font-size: 22px; }
  .section-title { font-size: 1.15rem; }
}

/* Respeta a quien desactiva las animaciones en su dispositivo */
@media (prefers-reduced-motion: reduce) {
  *, *::before, *::after { transition: none !important; animation: none !important; }
  .stButton > button:hover, .workflow-step:hover, [data-testid="stMetric"]:hover { transform: none !important; }
}
"""


def aplicar_estilos_ios():
    """Inyecta el estilo iOS. Llamar una vez, justo después de st.set_page_config()."""
    st.markdown("<style>\n" + CSS_IOS + "\n</style>", unsafe_allow_html=True)
