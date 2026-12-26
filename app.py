"""
Filtrado y Cálculo de Propinas - con login por sucursal y Panel de Control de Acceso
====================================================================================
Versión autocontenida: TODO está en este archivo (lectura del Excel y estilos incluidos).
Solo necesitas app.py y requirements.txt en el repositorio.

requirements.txt
----------------
    streamlit>=1.50
    pandas>=2.0
    openpyxl>=3.1
    xlrd>=2.0.1        # solo si subes archivos .xls antiguos

.streamlit/config.toml  (recomendado: evita que el modo oscuro del navegador rompa los colores)
----------------------------------------------------------------------------------------------
    [theme]
    base = "light"

.streamlit/secrets.toml  (local)  /  Settings > Secrets  (Streamlit Cloud)
--------------------------------------------------------------------------
    [admin]
    username = "admin"
    name     = "Administrador"
    password_hash = "pbkdf2_sha256$600000$..."  # recomendado; password en texto plano solo por compatibilidad

    # Opcional: sucursales iniciales. También se pueden crear desde el panel.
    [users.centro]
    name          = "Local Centro"
    password_hash = "pbkdf2_sha256$600000$..."   # o: password = "clave-inicial"
    active        = true
    pct_atencion  = 70                         # opcional: % de reparto de la sucursal (deben sumar 100)
    pct_barra     = 10
    pct_cocina    = 20
    bachero_atencion = 500                     # opcional: aporte del bachero por asistencia (lunes a sábado)
    bachero_barra    = 100
    bachero_cocina   = 100                     # (también se acepta el nombre antiguo alfredo_*)

Envío de resumen por correo (opcional)
--------------------------------------
Sin configuración, el botón del resumen semanal SIMULA el envío.
Para enviar de verdad, agrega en Secrets:

    [smtp]
    host       = "smtp.gmail.com"
    port       = 587                       # 587 con STARTTLS; usa 465 con use_ssl = true
    username   = "propinas@tulocal.cl"
    password   = "clave-de-aplicacion"
    from_email = "propinas@tulocal.cl"     # opcional
    use_ssl    = false

Con SMTP configurado, solo se puede enviar al correo cargado en la tabla de trabajadores
(no a direcciones libres) y hay un límite de envíos por hora.

Correos permanentes SIN servicios externos: Secrets
---------------------------------------------------
Streamlit Cloud no tiene disco permanente. Lo permanente son los Secrets. Los correos de cada sucursal
se pueden dejar ahí (el panel de administración y el botón de cada sucursal generan el bloque):

    [users.centro.emails]
    "ANA PEREZ"  = "ana@correo.cl"
    "LUIS SOTO"  = "luis@correo.cl"

Se cargan solos cuando esa sucursal inicia sesión. Los cambios hechos desde la app se superponen a lo de Secrets.
Si tu hosting SÍ tiene disco permanente (Render con disk, VPS, etc.), apunta USERS_DB_PATH a ese disco
y el archivo JSON ya es permanente sin nada más.

Almacenamiento permanente automático (opcional): Supabase
-------------------------------------------------
Sin esto, usuarios, porcentajes, montos de Bachero y correos se guardan en un archivo que
Streamlit Cloud borra al reiniciar. Con Supabase quedan guardados por sucursal.

1) En Supabase > SQL Editor ejecuta el contenido del archivo supabase_setup.sql (crea la tabla propinas_users,
   protegida: solo entra la clave de servicio).

2) En Settings > Secrets agrega (usa la clave "service_role", es SECRETA: nunca la subas a GitHub):

    [supabase]
    url   = "https://TU-PROYECTO.supabase.co"
    key   = "clave-service-role"    # o la clave secreta nueva (sb_secret_...)
    table = "propinas_users"        # opcional

Cada sucursal guarda su propio registro: contraseña (hash), estado, porcentajes, montos de Bachero
y correos de sus colaboradores. Nada se comparte entre sucursales.

Cómo se guardan los accesos
---------------------------
* st.secrets es de SOLO LECTURA mientras la app corre. El administrador y las sucursales
  "semilla" viven en st.secrets. Los cambios hechos desde el panel se guardan en users_db.json
  (solo hashes, nunca contraseñas en texto plano).
* En Streamlit Cloud el disco es EFÍMERO: users_db.json se pierde al reiniciar o redesplegar.
  Usa en el panel el botón "Generar configuración para st.secrets" y pega el resultado en
  Settings > Secrets para hacerlo permanente.
* No subas users_db.json ni secrets.toml a GitHub (agrégalos a .gitignore).

Turnos que cruzan medianoche
----------------------------
Una marca de madrugada (antes de las 05:00) se asigna al día anterior si ese día quedó con una
marca abierta (cantidad impar). Así, entrar a las 20:00 y salir a las 01:00 cuenta como un solo
turno del día de entrada.
"""
from __future__ import annotations

import copy
import hashlib
import html
import hmac
import io
import json
import math
import os
import re
import secrets as pysecrets
import smtplib
import ssl
import threading
import time
import unicodedata
import urllib.error
import urllib.request
from collections import defaultdict
from datetime import date, datetime, time as dtime, timedelta
from email.message import EmailMessage
from pathlib import Path
from urllib.parse import quote

import numpy as np
import pandas as pd
import streamlit as st

# ============================================================================
# CONFIGURACIÓN
# ============================================================================
st.set_page_config(
    page_title="Propinas | Gestión semanal",
    page_icon="💠",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---- Estilo visual iOS (ver estilos_ios.py) ----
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


aplicar_estilos_ios()

DB_PATH = Path(os.environ.get("USERS_DB_PATH", "users_db.json"))
_DB_LOCK = threading.Lock()

PBKDF2_ITERATIONS = 600_000
MAX_FAILED_ATTEMPTS = 5
LOCKOUT_SECONDS = 120
FAIL_WINDOW_SECONDS = 900
MIN_PASSWORD_LEN = 8
USERNAME_RE = re.compile(r"^[a-z0-9_-]{3,32}$")
LOGIN_ERROR = "Acceso no autorizado o usuario desactivado"

DAYS = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
AREAS = ["atencion", "barra", "cocina", "Omitir"]
DEFAULT_PCTS = {"atencion": 70.0, "barra": 10.0, "cocina": 20.0}
PCT_AREAS = [("atencion", "Atención / Garzones"), ("barra", "Barra"), ("cocina", "Cocina")]
AREA_ORDER = ["atencion", "cocina", "barra"]
TURNO_ORDER = {"Día": 0, "Noche": 1, "Único": 2, "Día completo": 3}

DEFAULT_BACHERO = {"atencion": 500, "barra": 100, "cocina": 100}
BACHERO_AREAS = [("atencion", "Garzón / Garzona"), ("barra", "Barra"), ("cocina", "Cocina")]
BACHERO_WEEKDAYS = range(0, 6)  # 0 = Lunes ... 5 = Sábado

REPLACEMENT_AREAS = ["atencion", "barra", "cocina"]
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
MAX_EMAILS_PER_USER_HOUR = 20
MAX_EMAILS_GLOBAL_HOUR = 60

MAX_SAVED_EMAILS = 500
MAX_EMAIL_LEN = 120
TABLE_RE = re.compile(r"^[a-z_][a-z0-9_]{0,62}$")
REMOTE_TIMEOUT = 8
REMOTE_CACHE_TTL = 5

DAY_SECONDS = 86400
EARLY_CUTOFF = 5 * 3600  # marcas antes de las 05:00 pueden ser la salida de un turno de la noche anterior
MAX_SHIFT_SECONDS = 16 * 3600


# ============================================================================
# LECTURA DEL EXCEL DE ASISTENCIA (antes en attendance_import.py)
# ============================================================================
def norm(s) -> str:
    """Minúsculas, sin tildes y sin espacios sobrantes (para buscar y comparar)."""
    s = "" if s is None else str(s)
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    return " ".join(s.casefold().split())


def parse_time(v):
    """Convierte hora (time, datetime, fracción de día de Excel o texto 'HH:MM') a segundos desde medianoche."""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, np.datetime64):
        v = pd.Timestamp(v)
    if isinstance(v, datetime):
        return v.hour * 3600 + v.minute * 60 + v.second
    if isinstance(v, dtime):
        return v.hour * 3600 + v.minute * 60 + v.second
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float, np.integer, np.floating)):
        v = float(v)
        if 0 <= v < 1:
            sec = int(round(v * DAY_SECONDS))
        elif 1 <= v < 80000 and v - int(v) > 0:
            sec = int(round((v - int(v)) * DAY_SECONDS))
        else:
            return None
        return sec % DAY_SECONDS
    s = str(v).strip()
    if not s:
        return None
    m = re.match(r"^(\d{1,2})\s*[:.hH]\s*(\d{2})(?:\s*[:.]\s*(\d{2}))?\s*([aApP]\.?[mM]\.?)?$", s)
    if not m and re.fullmatch(r"\d{3,4}", s):  # 2330 -> 23:30
        m = re.match(r"^(\d{1,2})(\d{2})()()$", s)
    if not m:  # texto con fecha y hora (p. ej. 1970-01-01T18:00:00): se toma la hora
        m = re.search(r"[T\s](\d{1,2}):(\d{2})(?::(\d{2}))?", s)
    if not m:
        return None
    hh, mm, ss = int(m.group(1)), int(m.group(2)), int(m.group(3) or 0)
    ampm = ((m.group(4) if m.re.groups >= 4 else "") or "").lower().replace(".", "")
    if ampm == "pm" and hh < 12:
        hh += 12
    if ampm == "am" and hh == 12:
        hh = 0
    if hh > 23 or mm > 59 or ss > 59:
        return None
    return hh * 3600 + mm * 60 + ss


def parse_date(v):
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        if 30000 < v < 80000:
            return date(1899, 12, 30) + timedelta(days=int(v))
        return None
    s = str(v).strip().split(" ")[0] if str(v).strip() else ""
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%y", "%d/%m/%y", "%d.%m.%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def read_marks(file_bytes: bytes):
    """
    Lee el Excel (columnas Nombre, Fecha, Hora; una fila por marca).
    Devuelve (marks, empties, skipped, sheet):
      marks   = [(nombre, fecha, segundos)]
      empties = [(nombre, fecha)]  filas con hora vacía
      skipped = filas ignoradas por nombre o fecha inválidos
      sheet   = nombre de la hoja usada
    """
    sheets = pd.read_excel(io.BytesIO(file_bytes), sheet_name=None, header=None, dtype=object)
    wanted = {"nombre", "fecha", "hora"}
    for sheet_name, raw in sheets.items():
        header_row, cols = None, {}
        for i in range(min(15, len(raw))):
            found = {norm(v): j for j, v in enumerate(raw.iloc[i].tolist()) if not is_missing(v)}
            if wanted <= set(found):
                header_row, cols = i, found
                break
        if header_row is None:
            continue
        marks, empties, skipped = [], [], 0
        canonical = {}
        for rec in raw.iloc[header_row + 1:].itertuples(index=False):
            name_raw, date_raw, time_raw = rec[cols["nombre"]], rec[cols["fecha"]], rec[cols["hora"]]
            if all(is_missing(x) or str(x).strip() == "" for x in (name_raw, date_raw, time_raw)):
                continue  # fila completamente vacía
            name = " ".join(str(name_raw).split()) if not is_missing(name_raw) else ""
            d = parse_date(date_raw)
            if not name or d is None:
                skipped += 1
                continue
            name = canonical.setdefault(name.casefold(), name)  # "ANA" y "Ana" son la misma persona
            sec = parse_time(time_raw)
            if sec is None:
                empties.append((name, d))
            else:
                marks.append((name, d, sec))
        return marks, empties, skipped, str(sheet_name)
    raise ValueError("No encontré las columnas Nombre, Fecha y Hora en ninguna hoja del archivo.")


# ============================================================================
# SEGURIDAD: HASH Y VERIFICACIÓN DE CONTRASEÑAS
# ============================================================================
def hash_password(password: str) -> str:
    salt = pysecrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, PBKDF2_ITERATIONS)
    return f"pbkdf2_sha256${PBKDF2_ITERATIONS}${salt.hex()}${dk.hex()}"


def _verify_hash(password: str, stored: str) -> bool:
    try:
        algo, iters_raw, salt_hex, hash_hex = stored.split("$")
        if algo != "pbkdf2_sha256":
            return False
        iters = int(iters_raw)
        if not 100_000 <= iters <= 1_000_000:
            return False
        salt = bytes.fromhex(salt_hex)
        expected = bytes.fromhex(hash_hex)
        if len(salt) < 16 or len(expected) != 32:
            return False
        dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, iters)
        return hmac.compare_digest(dk, expected)
    except (ValueError, TypeError):
        return False


def verify_password(record: dict, password: str) -> bool:
    if record.get("password_hash"):
        return _verify_hash(password, str(record["password_hash"]))
    if record.get("password") is not None:
        return hmac.compare_digest(str(record["password"]).encode("utf-8"), password.encode("utf-8"))
    return False


@st.cache_resource
def _dummy_hash() -> str:
    """Hash de relleno para igualar tiempos cuando el usuario no existe (se calcula una sola vez)."""
    return hash_password("dummy-password")


# ============================================================================
# LÍMITES EN EL SERVIDOR (intentos de login y correos): sobreviven a refrescar la página
# ============================================================================
@st.cache_resource
def _guard_store() -> dict:
    return {"lock": threading.Lock(), "fails": {}, "emails": []}


def _fail_key(username: str) -> str:
    return username.strip().lower()[:64]


def lock_remaining(username: str) -> int:
    store = _guard_store()
    with store["lock"]:
        rec = store["fails"].get(_fail_key(username))
        if not rec:
            return 0
        return max(0, math.ceil(rec["until"] - time.time()))


def register_failure(username: str) -> None:
    store, now = _guard_store(), time.time()
    with store["lock"]:
        fails = store["fails"]
        if len(fails) > 5000:  # evita que crezca sin límite
            for k in [k for k, v in fails.items() if now - v["last"] > FAIL_WINDOW_SECONDS and v["until"] < now]:
                fails.pop(k, None)
        key = _fail_key(username)
        rec = fails.get(key)
        if not rec or now - rec["last"] > FAIL_WINDOW_SECONDS:
            rec = {"n": 0, "until": 0.0, "last": now}
        rec["n"] += 1
        rec["last"] = now
        if rec["n"] >= MAX_FAILED_ATTEMPTS:
            rec["until"] = now + LOCKOUT_SECONDS
            rec["n"] = 0
        fails[key] = rec


def clear_failures(username: str) -> None:
    store = _guard_store()
    with store["lock"]:
        store["fails"].pop(_fail_key(username), None)


def email_quota_ok(user: str) -> bool:
    store, now = _guard_store(), time.time()
    with store["lock"]:
        store["emails"] = [(t, u) for t, u in store["emails"] if now - t < 3600]
        mine = sum(1 for _t, u in store["emails"] if u == user)
        return mine < MAX_EMAILS_PER_USER_HOUR and len(store["emails"]) < MAX_EMAILS_GLOBAL_HOUR


def register_email(user: str) -> None:
    store = _guard_store()
    with store["lock"]:
        store["emails"].append((time.time(), user))


# ============================================================================
# ALMACENAMIENTO DE USUARIOS (st.secrets + archivo JSON superpuesto)
# ============================================================================
def _secrets_section(name, default=None):
    try:
        return st.secrets.get(name, default)
    except Exception:  # no existe secrets.toml
        return default


def get_admin():
    cfg = _secrets_section("admin")
    if not cfg:
        return None
    cfg = dict(cfg)
    if not cfg.get("username") or not (cfg.get("password") or cfg.get("password_hash")):
        return None
    return {
        "username": str(cfg["username"]).strip().lower(),
        "name": str(cfg.get("name", "Administrador")),
        "password": cfg.get("password"),
        "password_hash": cfg.get("password_hash"),
    }


def _valid_pcts(p) -> bool:
    try:
        vals = [float(p[a]) for a, _ in PCT_AREAS]
    except (KeyError, TypeError, ValueError):
        return False
    return all(0 <= v <= 100 for v in vals) and round(sum(vals), 6) == 100.0


def _bachero_clean(r):
    """Montos {área: pesos}. Las áreas que falten usan el valor por defecto (compatibilidad con datos
    guardados antes de que cocina aportara). Devuelve None si algún monto no es válido."""
    if not isinstance(r, dict):
        return None
    out = {}
    for a, _ in BACHERO_AREAS:
        v = r.get(a)
        v = DEFAULT_BACHERO[a] if v is None else v
        try:
            v = float(v)
        except (TypeError, ValueError):
            return None
        if not 0 <= v <= 100000:
            return None
        out[a] = int(v)
    return out


def _valid_bachero(r) -> bool:
    return _bachero_clean(r) is not None


def _bachero_from_cfg(cfg: dict):
    """Montos del bachero definidos en st.secrets: bachero_atencion, bachero_barra, bachero_cocina (opcionales).
    También se lee el nombre antiguo alfredo_* para no perder configuraciones ya guardadas."""
    r = {}
    for a, _ in BACHERO_AREAS:
        v = cfg.get(f"bachero_{a}")
        r[a] = cfg.get(f"alfredo_{a}") if v is None else v
    if all(v is None for v in r.values()):
        return None
    return _bachero_clean(r)


def branch_bachero(rec) -> dict:
    return _bachero_clean((rec or {}).get("bachero")) or dict(DEFAULT_BACHERO)


def _pcts_from_cfg(cfg: dict):
    p = {a: cfg.get(f"pct_{a}") for a, _ in PCT_AREAS}
    return {a: float(v) for a, v in p.items()} if _valid_pcts(p) else None


def branch_pcts(rec) -> dict:
    p = (rec or {}).get("pcts")
    return {a: float(p[a]) for a, _ in PCT_AREAS} if _valid_pcts(p) else dict(DEFAULT_PCTS)


def _emails_from_cfg(cfg: dict) -> dict:
    """Correos definidos en st.secrets: sección [users.<sucursal>.emails] con "NOMBRE" = "correo"."""
    raw, out = cfg.get("emails"), {}
    if not raw:
        return out
    try:
        items = dict(raw).items()
    except (TypeError, ValueError):
        return out
    for name, mail in items:
        mail = str(mail).strip()
        if EMAIL_RE.match(mail) and len(mail) <= MAX_EMAIL_LEN:
            out[email_key(name)] = {"name": str(name)[:80], "email": mail}
    return out


def _secret_users() -> dict:
    users = {}
    section = _secrets_section("users", {}) or {}
    for uname, cfg in section.items():
        cfg = dict(cfg)
        users[str(uname).lower()] = {
            "name": str(cfg.get("name", uname)),
            "password": cfg.get("password"),
            "password_hash": cfg.get("password_hash"),
            "active": bool(cfg.get("active", True)),
            "pcts": _pcts_from_cfg(cfg),
            "bachero": _bachero_from_cfg(cfg),
            "emails": _emails_from_cfg(cfg),
        }
    return users


def _read_file_overlay() -> dict:
    try:
        with open(DB_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def _write_file_overlay(data: dict) -> None:
    tmp = DB_PATH.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, DB_PATH)


def _remote_cfg():
    """[supabase] en Secrets (url, key, table). Si falta, se usa el archivo JSON (temporal en Streamlit Cloud)."""
    cfg = _secrets_section("supabase")
    if not cfg:
        return None
    cfg = dict(cfg)
    url = str(cfg.get("url", "")).strip().rstrip("/")
    if url.endswith("/rest/v1"):  # por si se pegó la URL completa de la API
        url = url[: -len("/rest/v1")]
    key = str(cfg.get("key", "")).strip()
    table = str(cfg.get("table", "propinas_users")).strip()
    local = url.startswith(("http://127.0.0.1", "http://localhost"))
    if not url or not key or not TABLE_RE.match(table) or not (url.startswith("https://") or local):
        return None
    return {"url": url, "key": key, "table": table}


def storage_mode() -> str:
    return "supabase" if _remote_cfg() else "archivo"


@st.cache_resource
def _db_cache() -> dict:
    return {"lock": threading.Lock(), "data": None, "ts": 0.0, "fail_ts": 0.0, "error": None}


def _remote_request(cfg: dict, method: str, query: str = "", body=None, prefer: str | None = None):
    headers = {"apikey": cfg["key"], "Accept": "application/json"}
    if not cfg["key"].startswith("sb_"):  # las claves nuevas (sb_secret_...) no son JWT: solo van en "apikey"
        headers["Authorization"] = f"Bearer {cfg['key']}"
    data = None
    if body is not None:
        data = json.dumps(body, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json"
    if prefer:
        headers["Prefer"] = prefer
    req = urllib.request.Request(f"{cfg['url']}/rest/v1/{cfg['table']}{query}", data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=REMOTE_TIMEOUT) as resp:
            raw = resp.read()
    except urllib.error.HTTPError as e:
        raise OSError(f"La base de datos respondió con el código {e.code}") from e
    if not raw:
        return None
    try:
        return json.loads(raw)
    except ValueError as e:
        raise OSError("Respuesta inválida de la base de datos") from e


def _read_overlay() -> dict:
    """Datos por sucursal (clave = usuario).
    Con Supabase configurado, SIEMPRE manda Supabase: nunca se lee el archivo local (podría tener datos viejos,
    como contraseñas antiguas). Si Supabase no responde se usa la última lectura buena; si no hay ninguna,
    se devuelve vacío y storage_ready() es False (los accesos de sucursal se bloquean en vez de usar datos viejos)."""
    cfg = _remote_cfg()
    if cfg is None:
        return _read_file_overlay()
    cache, now = _db_cache(), time.time()
    with cache["lock"]:
        if cache["data"] is not None and now - cache["ts"] < REMOTE_CACHE_TTL:
            return copy.deepcopy(cache["data"])
        if cache["data"] is None and now - cache["fail_ts"] < REMOTE_CACHE_TTL:
            return {}  # falló hace instantes: no reintentar en cada clic
    try:
        rows = _remote_request(cfg, "GET", "?select=username,data") or []
        data = {str(r["username"]).lower(): r["data"] for r in rows
                if isinstance(r.get("data"), dict) and not str(r["username"]).startswith("__")}
    except (OSError, KeyError, TypeError, AttributeError) as e:
        with cache["lock"]:
            cache["error"], cache["fail_ts"] = str(e), now
            stale = cache["data"]
            if stale is not None:
                cache["ts"] = now
                return copy.deepcopy(stale)
        return {}
    with cache["lock"]:
        cache["data"], cache["ts"], cache["fail_ts"], cache["error"] = data, now, 0.0, None
    return copy.deepcopy(data)


def storage_ready() -> bool:
    """False si Supabase está configurado pero todavía no se pudo leer ni una vez."""
    if _remote_cfg() is None:
        return True
    _read_overlay()
    return _db_cache()["data"] is not None


def storage_error() -> str | None:
    return _db_cache()["error"] if _remote_cfg() else None


def _update_overlay(uname: str, fields: dict | None = None, fn=None) -> None:
    """Actualiza SOLO el registro de una sucursal. fn(registro_actual) -> campos a cambiar (evita pisar cambios)."""
    with _DB_LOCK:
        cfg = _remote_cfg()
        if cfg is None:
            data = _read_file_overlay()
            rec = data.setdefault(uname, {})
            rec.update(fn(rec) if fn else fields)
            _write_file_overlay(data)
            return
        rows = _remote_request(cfg, "GET", f"?username=eq.{quote(uname, safe='')}&select=data") or []
        rec = dict(rows[0]["data"]) if rows and isinstance(rows[0].get("data"), dict) else {}
        rec.update(fn(rec) if fn else fields)
        saved = _remote_request(cfg, "POST", "?on_conflict=username", [{"username": uname, "data": rec}],
                                prefer="resolution=merge-duplicates,return=representation")
        if not saved:  # Supabase no devolvió la fila guardada: no se puede asegurar que quedó escrita
            raise OSError("Supabase no confirmó el guardado")
        cache = _db_cache()
        with cache["lock"]:
            cache["ts"] = 0.0  # fuerza releer en la próxima consulta


def remote_health() -> str | None:
    """None si la conexión funciona; si no, el mensaje de error."""
    cfg = _remote_cfg()
    if cfg is None:
        return "Supabase no está configurado."
    try:
        _remote_request(cfg, "GET", "?select=username&limit=1")
        return None
    except OSError as e:
        return str(e)


def remote_selftest() -> list:
    """Prueba paso a paso la conexión: leer, escribir, releer y borrar un registro de prueba.
    Devuelve [(ok, mensaje)]. No toca los datos de ninguna sucursal."""
    cfg = _remote_cfg()
    if cfg is None:
        return [(False, "Falta la sección [supabase] en Secrets, o la URL/clave/tabla no son válidas.")]
    steps = []
    marker = f"__prueba_{pysecrets.token_hex(4)}"
    stamp = datetime.now().isoformat(timespec="seconds")
    try:
        _remote_request(cfg, "GET", "?select=username&limit=1")
        steps.append((True, "Lectura: la tabla responde."))
    except OSError as e:
        return steps + [(False, f"Lectura falló: {e}. Revisa la URL, la clave y que la tabla '{cfg['table']}' exista.")]
    try:
        _remote_request(cfg, "POST", "?on_conflict=username", [{"username": marker, "data": {"t": stamp}}],
                        prefer="resolution=merge-duplicates,return=representation")
        steps.append((True, "Escritura: se guardó un registro de prueba."))
    except OSError as e:
        return steps + [(False, f"Escritura falló: {e}. Usa la clave de servicio (service_role / sb_secret), no la pública.")]
    try:
        back = _remote_request(cfg, "GET", f"?username=eq.{marker}&select=data")
        ok = bool(back) and back[0]["data"].get("t") == stamp
        steps.append((ok, "Relectura: el dato guardado coincide." if ok else "Relectura: el dato guardado NO coincide."))
    except (OSError, KeyError, TypeError, AttributeError) as e:
        steps.append((False, f"Relectura falló: {e}"))
    finally:
        try:
            _remote_request(cfg, "DELETE", f"?username=eq.{marker}", prefer="return=minimal")
            steps.append((True, "Limpieza: el registro de prueba se borró."))
        except OSError as e:
            steps.append((False, f"No se pudo borrar el registro de prueba '{marker}': {e}"))
    return steps


def migrate_file_to_remote() -> tuple:
    """Copia a Supabase las sucursales que existan SOLO en el archivo local. Nunca pisa lo que ya está en Supabase."""
    cfg = _remote_cfg()
    if cfg is None:
        return "Supabase no está configurado.", 0
    local = _read_file_overlay()
    try:
        rows = _remote_request(cfg, "GET", "?select=username") or []
        existing = {str(r["username"]).lower() for r in rows}
        new = [{"username": u, "data": rec} for u, rec in local.items()
               if isinstance(rec, dict) and u not in existing and not str(u).startswith("__")]
        if new:
            _remote_request(cfg, "POST", "?on_conflict=username", new, prefer="resolution=merge-duplicates,return=minimal")
    except (OSError, KeyError, TypeError) as e:
        return f"No se pudo copiar: {e}", 0
    cache = _db_cache()
    with cache["lock"]:
        cache["ts"] = 0.0
    return None, len(new)


def load_users() -> dict:
    """Usuarios SUCURSAL: base de st.secrets + cambios guardados desde el panel."""
    secret_users = _secret_users()
    users = dict(secret_users)
    overlay = _read_overlay()
    for uname, ov in overlay.items():
        rec = dict(users.get(uname, {"name": uname, "password": None, "password_hash": None, "active": True}))
        rec.update({k: v for k, v in ov.items() if k in ("name", "password_hash", "active", "pcts", "bachero")})
        if "bachero" not in ov and isinstance(ov.get("alfredo"), dict):  # nombre antiguo de la clave
            rec["bachero"] = ov["alfredo"]
        if "password_hash" in ov:
            rec["password"] = None
        users[uname] = rec
    secret_names = set(secret_users)
    overlay_names = set(overlay)
    for uname, rec in users.items():
        if uname in secret_names and uname in overlay_names:
            rec["source"] = "secrets + panel"
        elif uname in secret_names:
            rec["source"] = "secrets"
        else:
            rec["source"] = "panel"
    return users


def create_branch(username: str, name: str, password: str) -> str | None:
    """Devuelve un mensaje de error, o None si se creó bien."""
    uname = username.strip().lower()
    admin = get_admin()
    if not USERNAME_RE.match(uname):
        return "El usuario debe tener 3 a 32 caracteres: letras minúsculas, números, guion o guion bajo."
    if not name.strip():
        return "Escribe el nombre del local o sucursal."
    if len(password) < MIN_PASSWORD_LEN:
        return f"La contraseña debe tener al menos {MIN_PASSWORD_LEN} caracteres."
    if (admin and uname == admin["username"]) or uname in load_users():
        return "Ese nombre de usuario ya existe."
    try:
        _update_overlay(uname, {"name": name.strip(), "password_hash": hash_password(password), "active": True})
    except OSError as e:
        return f"No se pudo guardar: {e}"
    return None


def get_branch_pcts(username: str) -> dict:
    return branch_pcts(load_users().get(username))


def set_pcts(uname: str, pcts: dict) -> str | None:
    if not _valid_pcts(pcts):
        return "Los porcentajes deben estar entre 0 y 100 y sumar exactamente 100%."
    try:
        _update_overlay(uname, {"pcts": {a: float(pcts[a]) for a, _ in PCT_AREAS}})
    except OSError as e:
        return f"No se pudo guardar: {e}"
    return None


def get_branch_bachero(username: str) -> dict:
    return branch_bachero(load_users().get(username))


def set_bachero(uname: str, rates: dict) -> str | None:
    if not _valid_bachero(rates):
        return "Los montos deben ser números entre 0 y 100.000."
    try:
        _update_overlay(uname, {"bachero": _bachero_clean(rates)})
    except OSError as e:
        return f"No se pudo guardar: {e}"
    return None


def email_key(name) -> str:
    return norm(name)


def get_branch_email_entries(owner: str) -> dict:
    """{clave: {"name", "email"}} de la sucursal: lo definido en Secrets (permanente) + lo guardado desde la app."""
    entries = dict((load_users().get(owner) or {}).get("emails") or {})
    saved = (_read_overlay().get(owner) or {}).get("emails")
    if isinstance(saved, dict):
        for k, v in saved.items():
            if not isinstance(v, dict):
                continue
            mail = str(v.get("email", ""))
            if mail == "":  # correo borrado desde la app (también oculta el de Secrets)
                entries.pop(str(k), None)
            elif EMAIL_RE.match(mail):
                entries[str(k)] = {"name": str(v.get("name", k)), "email": mail}
    return entries


def get_branch_emails(owner: str) -> dict:
    """{nombre normalizado: correo} de esa sucursal (nunca mezcla con otros locales)."""
    return {k: v["email"] for k, v in get_branch_email_entries(owner).items()}


def set_branch_emails(owner: str, entries: dict, remove) -> str | None:
    """Guarda/actualiza correos (entries = {nombre: correo}) y borra los de `remove` (lista de nombres)."""
    users = load_users()
    if owner not in users:
        return "La sucursal no existe."
    for name, mail in entries.items():
        if not EMAIL_RE.match(mail) or len(mail) > MAX_EMAIL_LEN:
            return f"El correo de {name} no es válido."
    secret_keys = set(users[owner].get("emails") or {})

    def change(rec: dict) -> dict:
        current = dict(rec.get("emails") or {})
        for name in remove:
            k = email_key(name)
            if k in secret_keys:
                current[k] = {"name": str(name)[:80], "email": ""}  # borra también el de Secrets
            else:
                current.pop(k, None)
        for name, mail in entries.items():
            current[email_key(name)] = {"name": name[:80], "email": mail}
        if len(current) > MAX_SAVED_EMAILS:
            raise ValueError(f"Máximo {MAX_SAVED_EMAILS} correos guardados por sucursal.")
        return {"emails": current}

    try:
        _update_overlay(owner, fn=change)
    except ValueError as e:
        return str(e)
    except OSError as e:
        return f"No se pudo guardar: {e}"
    return None


def emails_backup_json(owner: str) -> str:
    """Copia de seguridad de los correos de UNA sucursal (para restaurarla después de un reinicio)."""
    data = {
        "version": 1,
        "sucursal": owner,
        "correos": [{"nombre": v["name"], "correo": v["email"]}
                    for _k, v in sorted(get_branch_email_entries(owner).items())],
    }
    return json.dumps(data, ensure_ascii=False, indent=2)


def restore_emails_from_bytes(owner: str, raw: bytes) -> tuple[str | None, int]:
    """Restaura una copia de seguridad. Devuelve (error | None, cantidad restaurada)."""
    if len(raw) > 300_000:
        return "El archivo es demasiado grande.", 0
    try:
        data = json.loads(raw.decode("utf-8"))
        items = data["correos"]
        if not isinstance(items, list):
            raise TypeError
    except (ValueError, KeyError, TypeError, UnicodeDecodeError):
        return "El archivo no es una copia de seguridad de correos válida.", 0
    if data.get("sucursal") != owner:
        return "Esta copia pertenece a otra sucursal; no se restauró para no mezclar correos.", 0
    entries = {}
    for it in items[:MAX_SAVED_EMAILS + 1]:
        try:
            name, mail = " ".join(str(it["nombre"]).split()), str(it["correo"]).strip()
        except (KeyError, TypeError):
            return "La copia tiene filas con formato incorrecto.", 0
        if not name or not EMAIL_RE.match(mail) or len(mail) > MAX_EMAIL_LEN:
            return f"La copia tiene un correo no válido ({name or 'sin nombre'}).", 0
        entries[name] = mail
    err = set_branch_emails(owner, entries, [])
    return err, 0 if err else len(entries)


def build_emails_toml(owner: str) -> str:
    """Bloque para pegar en Settings > Secrets: deja los correos de la sucursal permanentes."""
    entries = get_branch_email_entries(owner)
    lines = [f"[users.{owner}.emails]"]
    lines += [f'"{_toml_str(v["name"])}" = "{_toml_str(v["email"])}"' for _k, v in sorted(entries.items())]
    return "\n".join(lines) + "\n"


def set_active(uname: str, active: bool) -> str | None:
    try:
        _update_overlay(uname, {"active": bool(active)})
    except OSError as e:
        return f"No se pudo guardar: {e}"
    return None


def set_password(uname: str, password: str) -> str | None:
    if len(password) < MIN_PASSWORD_LEN:
        return f"La contraseña debe tener al menos {MIN_PASSWORD_LEN} caracteres."
    try:
        _update_overlay(uname, {"password_hash": hash_password(password)})
    except OSError as e:
        return f"No se pudo guardar: {e}"
    return None


def _toml_str(s: str) -> str:
    return str(s).replace("\\", "\\\\").replace('"', '\\"').replace("\n", " ").replace("\r", " ")


def build_secrets_toml(users: dict) -> str:
    lines = ["# Pega este bloque en Settings > Secrets (junto a la sección [admin]).", ""]
    for uname in sorted(users):
        rec = users[uname]
        if rec.get("password_hash"):
            pw_hash = rec["password_hash"]
        elif rec.get("password"):
            pw_hash = hash_password(str(rec["password"]))
        else:  # sin contraseña: no se exporta (evitaría dejar una cuenta con clave vacía)
            lines += [f"# Se omitió '{uname}': no tiene contraseña definida.", ""]
            continue
        lines += [
            f"[users.{uname}]",
            f'name = "{_toml_str(rec["name"])}"',
            f'password_hash = "{pw_hash}"',
            f'active = {"true" if rec["active"] else "false"}',
        ]
        if rec.get("pcts"):
            lines += [f"pct_{a} = {float(rec['pcts'][a])}" for a, _ in PCT_AREAS]
        if rec.get("bachero"):
            lines += [f"bachero_{a} = {int(rec['bachero'][a])}" for a, _ in BACHERO_AREAS]
        email_entries = get_branch_email_entries(uname)
        if email_entries:
            lines += ["", f"[users.{uname}.emails]"]
            lines += [f'"{_toml_str(v["name"])}" = "{_toml_str(v["email"])}"' for _k, v in sorted(email_entries.items())]
        lines.append("")
    return "\n".join(lines)


def render_hero(eyebrow: str, title: str, subtitle: str, role: str | None = None):
    role_html = f'<div style="margin-top:12px"><span class="role-pill">{html.escape(role)}</span></div>' if role else ""
    st.markdown(
        f"""
        <div class="hero-shell">
          <div class="hero-row">
            <div class="hero-mark">✦</div>
            <div>
              <div class="eyebrow">{html.escape(eyebrow)}</div>
              <div class="hero-title">{html.escape(title)}</div>
              <div class="hero-copy">{html.escape(subtitle)}</div>
              {role_html}
            </div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_section_heading(number: str, title: str, subtitle: str = ""):
    desc = f'<div class="section-copy">{html.escape(subtitle)}</div>' if subtitle else ""
    st.markdown(
        f'<div class="section-heading"><div class="section-number">{html.escape(number)}</div>'
        f'<div><div class="section-title">{html.escape(title)}</div>{desc}</div></div>',
        unsafe_allow_html=True,
    )


def render_workflow_progress():
    has_file = st.session_state.get("attendance") is not None
    has_workers = st.session_state.get("workers_df") is not None
    tip_keys = [f"tip_{mode}_{i}" for mode in "udn" for i in range(7)]
    has_tips = any(int(st.session_state.get(k, 0) or 0) > 0 for k in tip_keys)
    has_result = st.session_state.get("result") is not None
    states = [has_file, has_workers, has_tips, has_result]
    labels = ["Cargar asistencia", "Configurar equipo", "Ingresar propinas", "Revisar resultados"]
    current = next((i for i, done in enumerate(states) if not done), 3)
    bits = []
    for i, (label, done) in enumerate(zip(labels, states)):
        cls = "done" if done else ("current" if i == current else "")
        mark = "✓" if done else f"{i + 1:02d}"
        bits.append(
            f'<div class="workflow-step {cls}"><div class="workflow-dot">{mark}</div>'
            f'<div class="workflow-label">{html.escape(label)}</div></div>'
        )
    st.markdown('<div class="workflow">' + "".join(bits) + '</div>', unsafe_allow_html=True)


# ============================================================================
# AUTENTICACIÓN Y SESIÓN
# ============================================================================
def authenticate(username: str, password: str):
    uname = username.strip().lower()
    admin = get_admin()
    if admin and hmac.compare_digest(uname.encode(), admin["username"].encode()):
        if verify_password(admin, password):
            return {"username": admin["username"], "name": admin["name"], "role": "admin"}
        return None
    rec = load_users().get(uname)
    if rec is None:
        _verify_hash(password, _dummy_hash())
        return None
    if verify_password(rec, password) and rec["active"]:
        return {"username": uname, "name": rec["name"], "role": "sucursal"}
    return None


def current_user():
    """Sesión activa, revalidada en cada interacción: si la sucursal fue desactivada, se cierra."""
    auth = st.session_state.get("auth")
    if not auth:
        return None
    if auth["role"] == "admin":
        admin = get_admin()
        if admin and admin["username"] == auth["username"]:
            return auth
    else:
        rec = load_users().get(auth["username"])
        if rec and rec["active"]:
            auth["name"] = rec["name"]
            return auth
    st.session_state.clear()
    st.session_state["login_error"] = True
    return None


def logout():
    st.session_state.clear()
    st.rerun()


def render_login():
    _, col, _ = st.columns([1, 1.15, 1])
    with col:
        st.markdown(
            '<div style="padding: 7vh 0 8px 0; text-align:center">'
            '<div class="brand-mark" style="margin:0 auto 18px auto;width:62px;height:62px;font-size:28px">✦</div>'
            '<div class="eyebrow">GESTIÓN OPERATIVA</div>'
            '<div class="hero-title" style="font-size:2rem">Control de propinas</div>'
            '<div class="hero-copy" style="margin:10px auto 25px auto;text-align:center">'
            'Una vista clara del equipo, los turnos y la distribución semanal.</div></div>',
            unsafe_allow_html=True,
        )

        if get_admin() is None:
            st.error(
                "Falta configurar el administrador. Agrega una sección [admin] con username y "
                "password (o password_hash) en .streamlit/secrets.toml o en Settings > Secrets."
            )
            st.stop()

        if st.session_state.pop("login_error", False):
            st.error(LOGIN_ERROR)

        with st.form("login_form"):
            username = st.text_input("Nombre de Usuario / Sucursal", autocomplete="username")
            password = st.text_input("Contraseña", type="password", autocomplete="current-password")
            submitted = st.form_submit_button("Iniciar Sesión")

        if submitted:
            admin_cfg = get_admin()
            if not storage_ready() and not (admin_cfg and username.strip().lower() == admin_cfg["username"]):
                st.error("No se puede verificar tu acceso porque la base de datos no responde. "
                         "Intenta de nuevo en unos minutos o avisa al administrador.")
                return
            wait = lock_remaining(username)
            if wait > 0:
                st.error(f"Demasiados intentos fallidos. Espera {wait} segundos.")
                return
            user = authenticate(username, password)
            if user:
                clear_failures(username)
                st.session_state.clear()
                st.session_state["auth"] = user
                st.rerun()
            register_failure(username)
            st.error(LOGIN_ERROR)


# ============================================================================
# HERRAMIENTA: ASISTENCIA CON 4 MARCAS FIJAS POR DÍA Y REVISIÓN DE EXCEPCIONES
# ============================================================================
SLOTS = ["Entrada 1", "Salida 1", "Entrada 2", "Salida 2"]
ATT_COLS = ["Nombre", "Fecha"] + SLOTS + ["Marcas originales", "Nota"]


def is_missing(v) -> bool:
    return v is None or (not isinstance(v, str) and bool(pd.isna(v)))


def sec_to_time(sec):
    if is_missing(sec):
        return None
    sec = int(sec) % DAY_SECONDS
    return dtime(sec // 3600, (sec % 3600) // 60, sec % 60)


def to_date(v):
    """Normaliza a datetime.date (acepta date, datetime, Timestamp, datetime64 y texto)."""
    if isinstance(v, np.datetime64):
        v = pd.Timestamp(v)
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    return parse_date(v) or v


def hhmm(sec: int) -> str:
    base = f"{(sec % DAY_SECONDS) // 3600:02d}:{(sec % 3600) // 60:02d}"
    return base + " (+1 día)" if sec >= DAY_SECONDS else base


def slot_text(sec) -> str:
    """Hora como texto HH:MM para la tabla de correcciones ('' si no hay)."""
    if is_missing(sec):
        return ""
    sec = int(sec) % DAY_SECONDS
    return f"{sec // 3600:02d}:{(sec % 3600) // 60:02d}"


def normalize_slots(vals: list) -> list:
    """Si una marca es menor o igual a la anterior pero razonable al día siguiente, se entiende que cruzó medianoche."""
    out, prev = [], None
    for v in vals:
        if v is None:
            out.append(None)
            continue
        v = int(v)
        if prev is not None and v <= prev and v + DAY_SECONDS - prev <= MAX_SHIFT_SECONDS:
            v += DAY_SECONDS
        out.append(v)
        prev = v
    return out


def slot_problems(vals) -> list:
    """Valida un día con el esquema [Entrada 1, Salida 1, Entrada 2, Salida 2]."""
    e1, s1, e2, s2 = [None if is_missing(v) else int(v) for v in vals]
    if e1 is None and s1 is None and e2 is None and s2 is None:
        return ["Sin marcas"]
    out = []
    if e1 is None and s1 is None:
        out.append("Falta la jornada 1 (Entrada 1 y Salida 1)")
    else:
        if e1 is None:
            out.append("Falta Entrada 1")
        if s1 is None:
            out.append("Falta Salida 1")
    if e2 is None and s2 is not None:
        out.append("Falta Entrada 2")
    if s2 is None and e2 is not None:
        out.append("Falta Salida 2")
    filled = [v for v in (e1, s1, e2, s2) if v is not None]
    if any(b <= a for a, b in zip(filled, filled[1:])):
        out.append("Horas fuera de orden (cada marca debe ser posterior a la anterior)")
    return out


def needs_review(rec: dict) -> bool:
    return bool(slot_problems([rec[c] for c in SLOTS])) or bool(rec.get("Nota"))


def problem_text(rec: dict) -> str:
    parts = slot_problems([rec[c] for c in SLOTS])
    if rec.get("Nota"):
        parts.append(rec["Nota"])
    return "; ".join(parts)


def assign_marks_to_days(marks) -> dict:
    """
    Agrupa las marcas por (nombre, fecha). Una marca de madrugada (antes de las 05:00) se asigna al
    día anterior si ese día quedó con una marca abierta (cantidad impar): es la salida de un turno nocturno.
    Los segundos de esas marcas se guardan sumando 24 h (ej.: 01:00 -> 25:00).
    """
    times_by = defaultdict(set)
    for name, d, sec in marks:
        times_by[(name, d)].add(sec)
    final = {}
    for name, d in sorted(times_by, key=lambda k: (k[0].casefold(), k[1])):
        ts = sorted(times_by[(name, d)])
        prev = final.get((name, d - timedelta(days=1)))
        if prev is not None and len(prev) % 2 == 1 and ts and ts[0] < EARLY_CUTOFF:
            prev.append(ts.pop(0) + DAY_SECONDS)
            prev.sort()
        final[(name, d)] = ts
    return final


def build_attendance(marks, empties) -> pd.DataFrame:
    """
    DataFrame principal: UNA fila por trabajador y fecha, con 4 columnas fijas de tiempo
    (Entrada 1, Salida 1, Entrada 2, Salida 2) en segundos desde medianoche (pueden pasar de 86400
    si la salida fue de madrugada). Si hay más de 4 marcas se usan las 4 primeras y se deja una Nota.
    """
    valid = assign_marks_to_days(marks)
    blank = defaultdict(int)
    for name, d in empties:
        blank[(name, d)] += 1

    keys = {k for k, v in valid.items() if v} | set(blank)
    rows = []
    for (name, d) in sorted(keys, key=lambda k: (k[1], k[0].casefold())):
        times = sorted(valid.get((name, d), ()))
        n_blank = blank.get((name, d), 0)
        slots = (times[:4] + [None] * 4)[:4]

        notes = []
        if len(times) > 4:
            notes.append(f"Hay {len(times)} marcas en el archivo; solo se cargaron las 4 primeras")
        if n_blank:
            notes.append(f"{n_blank} fila(s) con la hora vacía en el archivo")

        original = ", ".join(hhmm(t) for t in times) if times else "(ninguna)"
        if n_blank:
            original += f" (+{n_blank} sin hora)"

        rows.append({
            "Nombre": name, "Fecha": d,
            **dict(zip(SLOTS, slots)),
            "Marcas originales": original,
            "Nota": "; ".join(notes),
        })
    return pd.DataFrame(rows, columns=ATT_COLS, dtype=object)


def short_day_hours(rec: dict):
    """Horas de un día con EXACTAMENTE 2 marcas válidas (Entrada 1 y Salida 1) y nada más; None si no es ese caso."""
    if rec.get("Nota"):
        return None
    e1, s1, e2, s2 = [None if is_missing(rec[c]) else int(rec[c]) for c in SLOTS]
    if e1 is None or s1 is None or e2 is not None or s2 is not None or s1 <= e1:
        return None
    return (s1 - e1) / 3600


def is_suspicious(rec: dict, two_hours) -> bool:
    """Día con solo 2 marcas que conviene revisar.
    two_hours: None = no revisar; 0 = todos los días con 2 marcas; >0 = solo los que duran menos de esas horas."""
    if two_hours is None:
        return False
    h = short_day_hours(rec)
    return h is not None and (two_hours <= 0 or h < two_hours)


def marked_hours(rec: dict):
    """Horas que suman las marcas del día (None si el día tiene problemas)."""
    vals = [rec[c] for c in SLOTS]
    if slot_problems(vals) or rec.get("Nota"):
        return None
    e1, s1, e2, s2 = [None if is_missing(v) else int(v) for v in vals]
    return (s1 - e1 + ((s2 - e2) if e2 is not None else 0)) / 3600


def review_two_hours():
    """Ajuste de la interfaz: None si está apagado el chequeo de días con 2 marcas; si no, las horas mínimas."""
    ss = st.session_state
    return float(ss.get("rev_min_h", 3.0) or 0.0) if ss.get("rev_two", True) else None


def review_mask(df: pd.DataFrame, two_hours=None) -> pd.Series:
    return pd.Series([needs_review(r) or is_suspicious(r, two_hours) for r in df.to_dict("records")],
                     index=df.index, dtype=bool)


def apply_corrections(main: pd.DataFrame, fixes: dict) -> pd.DataFrame:
    """Integra las correcciones guardadas: cambian las marcas de CUALQUIER día (con problemas o completo),
    descartan días, o agregan días que no tenían marcas."""
    out, seen = [], set()
    for rec in main.to_dict("records"):
        key = (rec["Nombre"], rec["Fecha"])
        seen.add(key)
        fx = fixes.get(key)
        if fx:
            if fx["drop"]:
                continue
            rec = {**rec, **dict(zip(SLOTS, fx["s"])), "Nota": ""}
        out.append(rec)
    for (name, d), fx in fixes.items():  # días que no existían en el archivo y se agregaron a mano
        if (name, d) in seen or fx["drop"] or all(v is None for v in fx["s"]):
            continue
        out.append({"Nombre": name, "Fecha": d, **dict(zip(SLOTS, fx["s"])),
                    "Marcas originales": "(agregado a mano)", "Nota": ""})
    return pd.DataFrame(out, columns=ATT_COLS, dtype=object)


def resolve_pairs(final: pd.DataFrame):
    """Convierte cada día en intervalos [Entrada 1 -> Salida 1] y [Entrada 2 -> Salida 2]."""
    pairs, pending = [], []
    for rec in final.to_dict("records"):
        vals = [rec[c] for c in SLOTS]
        if slot_problems(vals) or rec.get("Nota"):
            pending.append(rec)
            continue
        e1, s1, e2, s2 = vals
        pairs.append((rec["Nombre"], rec["Fecha"], int(e1), int(s1)))
        if not is_missing(e2):
            pairs.append((rec["Nombre"], rec["Fecha"], int(e2), int(s2)))
    return pairs, pending


def add_review_day():
    """Callback: agrega un colaborador/fecha a la tabla de corrección (aunque tenga las 4 marcas o ninguna)."""
    ss = st.session_state
    name, d = ss.get("rev_name"), ss.get("rev_date")
    if not name or d is None:
        ss["rev_msg"] = ("error", "Elige un colaborador y una fecha.")
        return
    extra = ss.setdefault("review_extra", [])
    if (name, d) in extra:
        ss["rev_msg"] = ("ok", "Ese día ya está en la tabla de corrección.")
        return
    extra.append((name, d))
    ss["rev_msg"] = ("ok", f"Se agregó {name} · {DAYS[d.weekday()]} {fmt_date(d)} a la tabla. "
                           "Al agregar un día, las ediciones que no habías guardado se reinician: guarda antes de agregar más.")


def clear_review_extra():
    """Callback: quita de la tabla los días agregados a mano y descarta sus correcciones guardadas."""
    ss = st.session_state
    att = ss.get("attendance")
    two_hours = review_two_hours()
    flagged = set()
    if att is not None:
        flagged = {(r["Nombre"], r["Fecha"]) for r in att.to_dict("records") if needs_review(r) or is_suspicious(r, two_hours)}
    fixes = ss.get("fixes")
    for k in ss.get("review_extra", []):
        if k not in flagged and fixes:
            fixes.pop(k, None)
    ss["review_extra"] = []


def render_missing_marks():
    """Sección 01: días con marcas faltantes, días con solo 2 marcas sospechosas y buscador para corregir cualquier día."""
    ss = st.session_state
    att = ss.get("attendance")
    if att is None or att.empty:
        return

    # ---- Opciones de revisión
    st.markdown("**Revisión de marcas**")
    o1, o2 = st.columns([2, 1])
    with o1:
        st.toggle("Revisar también los días con solo 2 marcas", value=True, key="rev_two",
                  help="Un día con una sola entrada y una sola salida se acepta como válido, pero puede ser un error "
                       "(por ejemplo 1,43 h trabajadas). Actívalo para verlos en la tabla y corregirlos.")
    with o2:
        st.number_input("Marcar si duran menos de (horas)", min_value=0.0, max_value=24.0, step=0.5, value=3.0,
                        key="rev_min_h", disabled=not ss.get("rev_two", True),
                        help="Pon 0 para ver TODOS los días que tienen solo 2 marcas.")
    two_hours = review_two_hours()

    att_map = {(r["Nombre"], r["Fecha"]): r for r in att.to_dict("records")}
    problem_keys = [k for k, r in att_map.items() if needs_review(r)]
    short_keys = [k for k, r in att_map.items() if not needs_review(r) and is_suspicious(r, two_hours)]
    fixes = ss.get("fixes")
    extra = list(ss.get("review_extra", []))
    keys = sorted(set(problem_keys) | set(short_keys) | set(extra) | set((fixes or {}).keys()),
                  key=lambda k: (k[1], k[0].casefold()))

    # ---- Buscador: corregir cualquier día
    with st.expander("Buscar y corregir cualquier día o colaborador", expanded=bool(extra)):
        st.caption(
            "Elige a un colaborador y una fecha para cargarlo en la tabla de corrección, aunque tenga sus 4 marcas completas "
            "(o ninguna ese día). Luego cambia las horas o marca Descartar y presiona Guardar correcciones."
        )
        names = sorted(att["Nombre"].unique(), key=str.casefold)
        s1, s2 = st.columns(2)
        with s1:
            st.selectbox("Colaborador (escribe para buscar)", names, index=None, placeholder="Buscar colaborador…", key="rev_name")
        with s2:
            st.selectbox("Fecha", file_dates(att), format_func=lambda d: f"{DAYS[d.weekday()]} {fmt_date(d)}", key="rev_date")
        sel_name, sel_date = ss.get("rev_name"), ss.get("rev_date")
        if sel_name and sel_date is not None:
            r = att_map.get((sel_name, sel_date))
            st.caption(f"Marcas originales: {r['Marcas originales']}" if r
                       else "Esa persona no tiene marcas ese día: puedes agregarlas a mano.")
        b1, b2 = st.columns(2)
        with b1:
            st.button("Cargar en la tabla de corrección", on_click=add_review_day)
        with b2:
            if extra:
                st.button("Quitar los días agregados a mano", on_click=clear_review_extra,
                          help="Los quita de la tabla y descarta lo que hayas guardado para ellos.")
        msg = ss.pop("rev_msg", None)
        if msg:
            (st.success if msg[0] == "ok" else st.error)(msg[1])

    if not keys:
        st.success("Todas las marcas están completas: no hay registros por corregir. "
                   "Si quieres revisar o editar un día igualmente, búscalo arriba.")
        return

    parts = []
    if problem_keys:
        parts.append(f"{len(problem_keys)} con marcas faltantes o por revisar")
    if short_keys:
        parts.append(f"{len(short_keys)} con solo 2 marcas")
    if extra:
        parts.append(f"{len(extra)} agregados a mano")
    st.markdown("**Registros por corregir**")
    st.caption(
        f"En la tabla: {join_es(parts) if parts else 'días corregidos a mano'} (de {len(att)} días en el archivo). "
        "Cada día admite hasta 4 marcas: Entrada 1, Salida 1, Entrada 2 y Salida 2. "
        "La columna Marcas originales muestra las horas que venían en el archivo, ya cargadas en las columnas de la derecha. "
        "Escribe las horas como HH:MM (ej. 23:30). Completa lo que falte; si no hubo segunda jornada, deja Entrada 2 y Salida 2 vacías. "
        "Si una salida fue después de medianoche, escribe la hora normal (ej. 01:00): se entiende como del día siguiente. "
        "Marca Descartar para ignorar todo ese día. Los días con solo 2 marcas no son obligatorios: si los dejas como están, se calculan igual."
    )

    # ---- Tabla base: se congela mientras no cambien las filas (así no se pierden ediciones al guardar)
    sig = (tuple(keys), two_hours)
    if ss.get("review_sig") != sig:
        def blank_rec(k):
            return {"Nombre": k[0], "Fecha": k[1], **{c: None for c in SLOTS}, "Marcas originales": "(sin marcas ese día)", "Nota": ""}

        def reason(k, r):
            if k not in att_map:
                return "Sin marcas ese día (agregado a mano)"
            if needs_review(r):
                return problem_text(r)
            if is_suspicious(r, two_hours):
                return f"Solo 2 marcas y {hours_fmt(short_day_hours(r))} h trabajadas: ¿falta una jornada o se marcó por error?"
            return "Agregado a mano para corregir" if k in extra else "Corregido a mano"

        recs = [att_map.get(k) or blank_rec(k) for k in keys]
        fx_all = fixes or {}
        shown = [fx_all[k]["s"] if k in fx_all else [r[c] for c in SLOTS] for k, r in zip(keys, recs)]
        ss["review_base"] = pd.DataFrame({
            "Nombre": [r["Nombre"] for r in recs],
            "Fecha": [r["Fecha"] for r in recs],
            "Marcas originales": [r["Marcas originales"] for r in recs],
            "Horas marcadas": [("" if marked_hours(r) is None else hours_fmt(marked_hours(r))) for r in recs],
            "Problema": [reason(k, r) for k, r in zip(keys, recs)],
            **{c: pd.Series([slot_text(v[n]) for v in shown], dtype=object) for n, c in enumerate(SLOTS)},
            "Descartar": [bool(fx_all.get(k, {}).get("drop", False)) for k in keys],
        })
        ss["review_keys"] = list(keys)
        ss["review_sig"] = sig
        ss["review_ver"] = ss.get("review_ver", 0) + 1
    base, row_keys = ss["review_base"], ss["review_keys"]

    status_box = st.container()  # el estado (pendientes) se muestra ARRIBA de la tabla, donde se ve sin desplazarse
    # Texto HH:MM (no TimeColumn): una columna de hora totalmente vacía no tiene tipo y Streamlit pierde lo que se escribe.
    time_cfg = {
        c: st.column_config.TextColumn(
            c, max_chars=5, help="Escribe la hora como HH:MM, por ejemplo 23:30. Déjala vacía si no hubo.",
            validate=r"^(([01]?\d|2[0-3])[:.][0-5]\d)?$",
        )
        for c in SLOTS
    }
    with st.form("fix_form"):
        edited = st.data_editor(
            base,
            key=f"fix_editor_{ss['review_ver']}",  # clave nueva cada vez que cambian las filas: nunca mezcla ediciones
            hide_index=True,
            num_rows="fixed",
            width="stretch",
            disabled=["Nombre", "Fecha", "Marcas originales", "Horas marcadas", "Problema"],
            column_config={
                "Fecha": st.column_config.DateColumn("Fecha", format="DD-MM-YYYY"),
                "Marcas originales": st.column_config.TextColumn("Marcas originales", help="Horas que venían en el archivo."),
                "Horas marcadas": st.column_config.TextColumn("Horas marcadas", help="Horas que suman las marcas originales del día."),
                "Problema": st.column_config.TextColumn("Motivo de revisión"),
                **time_cfg,
                "Descartar": st.column_config.CheckboxColumn("Descartar", help="Ignora todo ese día en el cálculo."),
            },
        )
        saved = st.form_submit_button("Guardar correcciones", type="primary")

    if saved:
        # La clave sale de la fila ORIGINAL (misma posición), no de lo que devuelva el editor.
        new_fixes, invalid = {}, []
        for pos, (_idx, row) in enumerate(edited.iterrows()):
            name, d = row_keys[pos]
            parsed = []
            for c in SLOTS:
                raw = row[c]
                val = parse_time(raw)
                if val is None and not is_missing(raw) and str(raw).strip():
                    invalid.append(f"{name} ({c}: «{raw}»)")
                parsed.append(val)
            new_fixes[(name, to_date(d))] = {
                "s": normalize_slots(parsed),
                "drop": bool(row["Descartar"]),
            }
        ss["fixes"] = new_fixes
        ss["fix_invalid"] = invalid

    fixes = ss.get("fixes")
    with status_box:
        if ss.get("fix_invalid"):
            st.error("No pude leer estas horas (usa el formato HH:MM, por ejemplo 23:30): "
                     + "; ".join(ss["fix_invalid"][:10]))
        if fixes is None:
            if problem_keys:
                st.info("Aún no guardas correcciones. Completa las horas en la tabla y presiona Guardar correcciones.")
            else:
                st.info("No hay marcas faltantes. Los días de la tabla son opcionales: si los dejas como están, "
                        "se calculan tal como vienen del archivo.")
        else:
            _, pending = resolve_pairs(apply_corrections(att, fixes))
            if pending:
                st.warning(
                    f"Quedan {len(pending)} días sin resolver de {len(row_keys)}. "
                    "Complétalos en la tabla de abajo (o márcalos como Descartar) y vuelve a guardar. "
                    "Esta es la lista de lo que falta:"
                )

                def read_slots(r):
                    return " | ".join("—" if is_missing(r[c]) else hhmm(int(r[c])) for c in SLOTS)

                st.dataframe(
                    pd.DataFrame([
                        {"Nombre": r["Nombre"], "Fecha": fmt_date(to_date(r["Fecha"])),
                         "Qué falta": problem_text(r), "Lo que el sistema tiene (E1 | S1 | E2 | S2)": read_slots(r)}
                        for r in pending
                    ]),
                    hide_index=True, width="stretch",
                )
            else:
                st.success("Todos los registros fueron resueltos y se integraron a los datos. Ya puedes calcular.")


# ============================================================================
# HERRAMIENTA: CÁLCULO
# ============================================================================
def join_es(items: list) -> str:
    """['a', 'b', 'c'] -> 'a, b y c'"""
    return items[0] if len(items) == 1 else ", ".join(items[:-1]) + " y " + items[-1]


def money(n) -> str:
    return "$" + f"{int(round(n)):,}".replace(",", ".")


def hours_fmt(h) -> str:
    return f"{h:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_date(d: date) -> str:
    return d.strftime("%d-%m-%Y")


def compute(pairs, areas: dict, modes: list, cut_sec: int, tips: dict, pcts: dict, bachero_rates: dict,
            adjustments=None, extra_hours=None) -> dict:
    """
    modes[i] = True  -> el día i (0 = Lunes) está en Modo Pozo Único.
    modes[i] = False -> el día i está en Modo Turnos (Día / Noche según la hora de corte).

    areas = {nombre: [área_lunes, ..., área_domingo]}; "Omitir" excluye ese día del reparto.

    Reglas: atención y barra por turno (o por día entero en Pozo Único); cocina SIEMPRE por día entero.
    Las propinas se reparten en pesos enteros con el método del mayor residuo: la suma de cada grupo
    coincide exactamente con su pozo (sin diferencias de redondeo).

    Aporte del bachero: por cada día de asistencia de lunes a sábado se descuenta el monto configurado según el área
    que la persona tuvo ese día (por defecto: atención $500, barra $100 y cocina $100). Se cuenta una vez por día.
    """
    missing_pct = [a for a in AREA_ORDER if a not in pcts]
    if missing_pct or any(v < 0 for v in pcts.values()) or abs(sum(pcts.values()) - 1) > 1e-9:
        raise ValueError("Los porcentajes de reparto deben sumar exactamente 100%.")

    if any(a not in bachero_rates or bachero_rates[a] < 0 for a, _ in BACHERO_AREAS):
        raise ValueError("Los montos de Bachero deben ser números mayores o iguales a 0.")

    def area_of(name: str, d: date) -> str:
        week = areas.get(name)
        return week[d.weekday()] if week else "Omitir"

    if not pairs and not adjustments and not extra_hours:
        raise ValueError("No hay tramos completos (entrada y salida) para calcular.")
    if all(a == "Omitir" for week in areas.values() for a in week):
        raise ValueError('Todos los trabajadores están en "Omitir". Asigna un área al menos a uno.')

    # Una sola semana: dos fechas del mismo día de la semana duplicarían el pozo
    wd_dates = defaultdict(set)
    for d in ({p[1] for p in pairs} | {e["date"] for e in extra_hours or []} | {a["date"] for a in adjustments or []}):
        wd_dates[d.weekday()].add(d)
    repeated = [f"{DAYS[wd]} ({', '.join(fmt_date(x) for x in sorted(ds))})"
                for wd, ds in sorted(wd_dates.items()) if len(ds) > 1]
    if repeated:
        raise ValueError(
            "El archivo contiene más de una semana: " + "; ".join(repeated) + ". "
            "Carga una sola semana (7 días) para no duplicar los pozos de propinas."
        )

    def day_total(wd: int) -> float:
        return tips["unico"][wd] if modes[wd] else tips["dia"][wd] + tips["noche"][wd]

    def pool_of(d: date, turno: str) -> float:
        wd = d.weekday()
        if turno == "Único":
            return tips["unico"][wd]
        return tips["dia"][wd] if turno == "Día" else tips["noche"][wd]

    warnings = []

    # 1) y 2) Cada tramo completo se reparte según el modo de su día (las salidas pasadas de medianoche cuentan en el turno Noche)
    hours = defaultdict(float)  # (fecha, turno, nombre) -> horas
    for name, d, ent, sal in pairs:
        if area_of(name, d) == "Omitir":
            continue
        if modes[d.weekday()]:
            hours[(d, "Único", name)] += (sal - ent) / 3600
        else:
            if min(sal, cut_sec) - ent > 0:
                hours[(d, "Día", name)] += (min(sal, cut_sec) - ent) / 3600
            if sal - max(ent, cut_sec) > 0:
                hours[(d, "Noche", name)] += (sal - max(ent, cut_sec)) / 3600

    # 2a) Reemplazos / personal sin marcaje
    for e in extra_hours or []:
        d, name = e["date"], e["name"]
        if area_of(name, d) == "Omitir":
            continue
        turno = "Único" if modes[d.weekday()] else (e["turno"] if e["turno"] in ("Día", "Noche") else "Día")
        hours[(d, turno, name)] += e["hours"]

    # 2b) Ajustes manuales
    adj_applied = defaultdict(float)
    cocina_adj = defaultdict(float)
    n_adj = 0
    for adj in adjustments or []:
        name, d, delta = adj["name"], adj["date"], adj["minutes"] / 60
        area = area_of(name, d)
        label = f"{name} ({DAYS[d.weekday()]} {fmt_date(d)})"
        if area == "Omitir":
            warnings.append(f"Ajuste ignorado: {label} no tiene un área asignada ese día.")
            continue
        n_adj += 1
        adj_applied[name] += delta
        if area == "cocina":
            cocina_adj[(d, name)] += delta
            continue
        turno = "Único" if modes[d.weekday()] else (adj["turno"] if adj["turno"] in ("Día", "Noche") else "Día")
        new = hours.get((d, turno, name), 0.0) + delta
        if new > 1e-9:
            hours[(d, turno, name)] = new
        else:
            hours.pop((d, turno, name), None)
            if new < -1e-9:
                warnings.append(f"Ajuste de {label}: restaba más horas de las trabajadas en ese turno; quedó en 0.")
    if not hours and not cocina_adj:
        raise ValueError("No se pudieron calcular horas. Revisa que haya tramos completos de personas con un área asignada.")

    # 3) Horas por (fecha, turno, área) para atención y barra; horas por día para cocina
    area_hours = defaultdict(lambda: {"atencion": 0.0, "barra": 0.0})
    cocina_day = defaultdict(float)
    for (d, turno, name), h in hours.items():
        area = area_of(name, d)
        if area == "cocina":
            cocina_day[(d, name)] += h
        else:
            area_hours[(d, turno)][area] += h
    for key, delta in cocina_adj.items():
        new = cocina_day.get(key, 0.0) + delta
        if new > 1e-9:
            cocina_day[key] = new
        else:
            cocina_day.pop(key, None)
            if new < -1e-9:
                warnings.append(f"Ajuste de {key[1]} ({DAYS[key[0].weekday()]} {fmt_date(key[0])}): restaba más horas de las trabajadas; quedó en 0.")
    cocina_total = defaultdict(float)
    for (d, _name), h in cocina_day.items():
        cocina_total[d] += h

    # 4) Reparto proporcional
    rows = []
    for (d, turno, name), h in hours.items():
        area = area_of(name, d)
        if area == "cocina":
            continue
        total_area = area_hours[(d, turno)][area]
        tip = (h / total_area) * (pool_of(d, turno) * pcts[area]) if total_area > 0 else 0.0
        rows.append({"date": d, "turno": turno, "name": name, "area": area, "hours": h, "tip": tip})
    for (d, name), h in cocina_day.items():
        pool = day_total(d.weekday()) * pcts["cocina"]
        tip = (h / cocina_total[d]) * pool if cocina_total[d] > 0 else 0.0
        rows.append({"date": d, "turno": "Día completo", "name": name, "area": "cocina", "hours": h, "tip": tip})

    # 4c) Redondeo exacto (mayor residuo): cada grupo suma lo mismo que su pozo, en pesos enteros
    groups = defaultdict(list)
    for i, r in enumerate(rows):
        groups[(r["date"], r["turno"], r["area"])].append(i)
    for idxs in groups.values():
        target = int(math.floor(sum(rows[i]["tip"] for i in idxs) + 0.5 + 1e-9))
        floors = [int(math.floor(rows[i]["tip"] + 1e-9)) for i in idxs]
        remainder = target - sum(floors)
        order = sorted(range(len(idxs)),
                       key=lambda k: (-(rows[idxs[k]]["tip"] - floors[k]), rows[idxs[k]]["name"].casefold()))
        for k, i in enumerate(idxs):
            rows[i]["tip"] = floors[k]
        for k in order[:max(remainder, 0)]:
            rows[idxs[k]]["tip"] += 1

    rows.sort(key=lambda r: (r["date"], TURNO_ORDER[r["turno"]], AREA_ORDER.index(r["area"]), r["name"].casefold()))

    # 5) Avisos por dinero sin repartir
    unassigned = 0.0
    dates_present = sorted({d for (d, _t, _n) in hours} | {d for (d, _n) in cocina_day})
    for d in dates_present:
        wd = d.weekday()
        label = f"{DAYS[wd]} {fmt_date(d)}"
        for turno in (["Único"] if modes[wd] else ["Día", "Noche"]):
            pool = pool_of(d, turno)
            for area in ("atencion", "barra"):
                share = pool * pcts[area]
                if share > 0 and area_hours[(d, turno)][area] == 0:
                    unassigned += share
                    where = "ese día" if turno == "Único" else f"el turno {turno}"
                    warnings.append(f"{label}: nadie de {area} trabajó {where}, quedan {money(share)} sin repartir.")
        share = day_total(wd) * pcts["cocina"]
        if share > 0 and cocina_total[d] == 0:
            unassigned += share
            warnings.append(f"{label}: nadie de cocina trabajó ese día, quedan {money(share)} sin repartir.")

    present_wd = {d.weekday() for d in dates_present}
    for wd in range(7):
        total = day_total(wd)
        if total > 0 and wd not in present_wd:
            unassigned += total
            warnings.append(f"{DAYS[wd]}: ingresaste {money(total)} pero no hay horas registradas. Quedan sin repartir.")

    # 6) Descuento Bachero y resumen por colaborador
    bachero_dates = defaultdict(set)
    for r in rows:
        if r["area"] in bachero_rates and r["date"].weekday() in BACHERO_WEEKDAYS:
            bachero_dates[(r["name"], r["area"])].add(r["date"])

    people = {}
    for r in rows:
        p = people.setdefault(r["name"], {"areas": set(), "hours": 0.0, "tip": 0})
        p["areas"].add(r["area"])
        p["hours"] += r["hours"]
        p["tip"] += r["tip"]

    repl_names = {e["name"] for e in extra_hours or []}
    summary = []
    for name, p in people.items():
        days = sum(len(v) for (n, _a), v in bachero_dates.items() if n == name)
        bachero = sum(bachero_rates[a] * len(v) for (n, a), v in bachero_dates.items() if n == name)
        tip = int(p["tip"])
        areas_sorted = sorted(p["areas"], key=AREA_ORDER.index)
        summary.append({
            "name": name, "area": " / ".join(areas_sorted), "_order": AREA_ORDER.index(areas_sorted[0]),
            "hours": p["hours"], "adj_hours": adj_applied.get(name, 0.0), "tip": tip,
            "bachero_days": days, "bachero": bachero, "total": tip - bachero,
            "replacement": name in repl_names,
        })
    summary.sort(key=lambda x: (x["_order"], x["name"].casefold()))

    if repl_names:
        warnings.insert(0, f"Se incluyeron {len(repl_names)} reemplazo{'s' if len(repl_names) != 1 else ''} sin marcaje: "
                           + ", ".join(sorted(repl_names, key=str.casefold)) + ".")
    if n_adj:
        net_txt = f"{sum(adj_applied.values()):+.2f}".replace(".", ",")
        warnings.insert(0, f"Se aplicaron {n_adj} ajuste{'s' if n_adj != 1 else ''} manual{'es' if n_adj != 1 else ''} de horas ({net_txt} h netas).")

    return {
        "bachero_rates": dict(bachero_rates),
        "summary": summary,
        "bachero_total": sum(x["bachero"] for x in summary),
        "rows": rows,
        "warnings": warnings,
        "unassigned": unassigned,
        "collected": sum(day_total(wd) for wd in range(7)),
        "distributed": sum(r["tip"] for r in rows),
        "total_hours": sum(r["hours"] for r in rows),
        "people": len({r["name"] for r in rows}),
    }


def results_dataframe(result: dict) -> pd.DataFrame:
    return pd.DataFrame(
        [
            {
                "Área": r["area"],
                "Día": f"{DAYS[r['date'].weekday()]} {fmt_date(r['date'])}",
                "Turno": r["turno"],
                "Nombre": r["name"],
                "Horas Trabajadas": round(r["hours"], 2),
                "Propina ($)": int(round(r["tip"])),
            }
            for r in result["rows"]
        ]
    )


SUMMARY_COLS = ["Nombre", "Área", "Horas Trabajadas", "Ajuste manual (h)", "Propina ($)",
                "Asistencias (L-S)", "Bachero", "Total menos bachero"]


def summary_dataframe(result: dict) -> pd.DataFrame:
    return pd.DataFrame(
        [
            {
                "Nombre": s["name"],
                "Área": s["area"],
                "Horas Trabajadas": round(s["hours"], 2),
                "Ajuste manual (h)": round(s["adj_hours"], 2),
                "Propina ($)": s["tip"],
                "Asistencias (L-S)": s["bachero_days"],
                "Bachero": s["bachero"],
                "Total menos bachero": s["total"],
            }
            for s in result["summary"]
        ],
        columns=SUMMARY_COLS,
    )


WEEK_COLS = ["Día", "Área", "Horas Trabajadas", "Propina ($)", "Bachero", "Neto del día ($)"]


def person_week_dataframe(result: dict, name: str) -> pd.DataFrame:
    by_date = {}
    for r in result["rows"]:
        if r["name"] != name:
            continue
        b = by_date.setdefault(r["date"], {"area": r["area"], "hours": 0.0, "tip": 0})
        b["hours"] += r["hours"]
        b["tip"] += r["tip"]
    out = []
    for d in sorted(by_date):
        b = by_date[d]
        bachero = result["bachero_rates"].get(b["area"], 0) if d.weekday() in BACHERO_WEEKDAYS else 0
        tip = int(round(b["tip"]))
        out.append({
            "Día": f"{DAYS[d.weekday()]} {fmt_date(d)}", "Área": b["area"],
            "Horas Trabajadas": round(b["hours"], 2), "Propina ($)": tip,
            "Bachero": bachero, "Neto del día ($)": tip - bachero,
        })
    return pd.DataFrame(out, columns=WEEK_COLS)


def signed_hours(v) -> str:
    return "-" if not v else f"{v:+.2f}".replace(".", ",")


def _neutralize_formulas(ws) -> None:
    """Evita inyección de fórmulas: un texto que empieza con = + - @ se guarda como texto, no como fórmula."""
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value[:1] in ("=", "+", "-", "@"):
                c.data_type = "s"


def to_excel_bytes(df: pd.DataFrame, summary_df: pd.DataFrame) -> bytes:
    total = pd.DataFrame(
        [{"Área": "Total", "Día": "", "Turno": "", "Nombre": "",
          "Horas Trabajadas": round(df["Horas Trabajadas"].sum(), 2), "Propina ($)": int(df["Propina ($)"].sum())}]
    )
    s_total = pd.DataFrame(
        [{"Nombre": "Total", "Área": "",
          "Horas Trabajadas": round(summary_df["Horas Trabajadas"].sum(), 2),
          "Ajuste manual (h)": round(summary_df["Ajuste manual (h)"].sum(), 2),
          "Propina ($)": int(summary_df["Propina ($)"].sum()),
          "Asistencias (L-S)": int(summary_df["Asistencias (L-S)"].sum()),
          "Bachero": int(summary_df["Bachero"].sum()),
          "Total menos bachero": int(summary_df["Total menos bachero"].sum())}]
    )
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        pd.concat([summary_df, s_total], ignore_index=True).to_excel(writer, index=False, sheet_name="Resumen")
        for col, width in zip("ABCDEFGH", [26, 16, 18, 18, 14, 18, 10, 20]):
            writer.sheets["Resumen"].column_dimensions[col].width = width
        pd.concat([df, total], ignore_index=True).to_excel(writer, index=False, sheet_name="Distribución")
        for col, width in zip("ABCDEF", [10, 20, 14, 26, 18, 14]):
            writer.sheets["Distribución"].column_dimensions[col].width = width
        for ws in writer.sheets.values():
            _neutralize_formulas(ws)
    return out.getvalue()


# ============================================================================
# ENVÍO DEL RESUMEN SEMANAL POR CORREO
# ============================================================================
def get_smtp_config():
    cfg = _secrets_section("smtp")
    if not cfg:
        return None
    cfg = dict(cfg)
    if not (cfg.get("host") and cfg.get("username") and cfg.get("password")):
        return None
    return {
        "host": str(cfg["host"]),
        "port": int(cfg.get("port", 587)),
        "username": str(cfg["username"]),
        "password": str(cfg["password"]),
        "from_email": str(cfg.get("from_email") or cfg["username"]),
        "use_ssl": bool(cfg.get("use_ssl", False)),
    }


def send_email(cfg: dict, to_addr: str, subject: str, body: str) -> None:
    msg = EmailMessage()
    msg["From"] = cfg["from_email"]
    msg["To"] = to_addr
    msg["Subject"] = " ".join(subject.split())
    msg.set_content(body)
    context = ssl.create_default_context()
    if cfg["use_ssl"]:
        with smtplib.SMTP_SSL(cfg["host"], cfg["port"], timeout=20, context=context) as server:
            server.login(cfg["username"], cfg["password"])
            server.send_message(msg)
    else:
        with smtplib.SMTP(cfg["host"], cfg["port"], timeout=20) as server:
            server.ehlo()
            server.starttls(context=context)
            server.ehlo()
            server.login(cfg["username"], cfg["password"])
            server.send_message(msg)


def build_email_body(result: dict, srec: dict, wdf: pd.DataFrame, signer: str) -> str:
    dates = [r["date"] for r in result["rows"]]
    week = f"{fmt_date(min(dates))} al {fmt_date(max(dates))}"
    lines = [f"Hola {srec['name']},", "", f"Este es el resumen de tus propinas de la semana del {week}.", "",
             "Detalle por día:"]
    for r in wdf.to_dict("records"):
        lines.append(
            f"- {r['Día']} | {r['Área']} | {hours_fmt(r['Horas Trabajadas'])} h | "
            f"Propina {money(r['Propina ($)'])} | Bachero {money(r['Bachero'])} | Neto {money(r['Neto del día ($)'])}"
        )
    horas = f"- Horas trabajadas: {hours_fmt(srec['hours'])} h"
    if srec["adj_hours"]:
        horas += f" (incluye un ajuste manual de {signed_hours(srec['adj_hours'])} h)"
    lines += [
        "", "Resumen:", horas,
        f"- Propina: {money(srec['tip'])}",
        f"- Bachero: {money(srec['bachero'])} ({srec['bachero_days']} asistencias de lunes a sábado)",
        f"- Total menos bachero: {money(srec['total'])}",
        "", "Saludos,", signer,
    ]
    return "\n".join(lines)


def render_email_panel(result: dict, srec: dict, wdf: pd.DataFrame):
    person = srec["name"]
    auth = st.session_state.get("auth") or {}
    signer = auth.get("name") if auth.get("role") == "sucursal" else "Administración"
    registered = str(st.session_state.get("emails", {}).get(person, "") or "").strip()
    cfg = get_smtp_config()

    st.markdown("**Enviar resumen por correo**")
    # La clave incluye el correo registrado: si cambia en la tabla de trabajadores, el campo se actualiza.
    if cfg is not None:
        if registered:
            st.text_input("Correo del colaborador (cargado en la tabla de trabajadores)", value=registered,
                          disabled=True, key=f"mail_to_{person}_{registered}")
        else:
            st.warning("Este colaborador no tiene correo. Agrégalo en la tabla de trabajadores para poder enviarle el resumen.")
        to_addr = registered
    else:
        to_addr = st.text_input("Correo del colaborador", value=registered, key=f"mail_to_{person}_{registered}",
                                placeholder="nombre@correo.cl").strip()

    subject = st.text_input("Asunto", value=f"Resumen semanal de propinas - {person}", key=f"mail_subject_{person}")
    default_body = build_email_body(result, srec, wdf, signer)
    tag = hashlib.sha256(default_body.encode("utf-8")).hexdigest()[:8]
    body = st.text_area("Mensaje (editable)", value=default_body, height=320, key=f"mail_body_{person}_{tag}")

    if cfg is None:
        st.info('El envío real no está configurado (falta la sección [smtp] en Secrets): el botón simula el envío.')

    valid = bool(EMAIL_RE.match(to_addr))
    b1, b2 = st.columns(2)
    with b1:
        send = st.button("Enviar correo" if cfg else "Simular envío", key=f"mail_send_{person}", type="primary")
    with b2:
        if valid:
            url = f"mailto:{quote(to_addr)}?subject={quote(subject)}&body={quote(body)}"
            if len(url) < 1900:
                st.link_button("Abrir en mi programa de correo", url)
            else:
                st.caption("El mensaje es muy largo para abrirlo en el programa de correo.")

    if send:
        user_id = auth.get("username", "?")
        if not valid:
            st.error("Escribe un correo válido." if cfg is None else "Este colaborador no tiene un correo válido cargado.")
        elif not subject.strip() or not body.strip():
            st.error("El asunto y el mensaje no pueden estar vacíos.")
        elif cfg is None:
            st.success(f"Simulación: el correo para {to_addr} NO se envió realmente (SMTP no configurado).")
        elif to_addr.lower() != registered.lower():
            st.error("Solo se puede enviar al correo cargado en la tabla de trabajadores.")
        elif not email_quota_ok(user_id):
            st.error("Alcanzaste el límite de correos por hora. Intenta más tarde.")
        else:
            try:
                send_email(cfg, to_addr, subject, body)
                register_email(user_id)
                st.success(f"Correo enviado a {to_addr}.")
            except (smtplib.SMTPException, OSError, ValueError) as e:
                st.error(f"No se pudo enviar el correo: {e}")


# ============================================================================
# HERRAMIENTA: INTERFAZ
# ============================================================================
def describe_week(week: list) -> str:
    parts, i = [], 0
    while i < 7:
        j = i
        while j + 1 < 7 and week[j + 1] == week[i]:
            j += 1
        parts.append(f"{DAYS[i]}: {week[i]}" if i == j else f"{DAYS[i]} a {DAYS[j]}: {week[i]}")
        i = j + 1
    return "; ".join(parts)


def split_shift(ent: int, sal: int, cut_sec: int) -> tuple[float, float]:
    """Horas de un tramo [entrada, salida] que caen en el bloque Día (antes de la hora de corte) y en el
    bloque Noche (desde la hora de corte). Es la misma regla que se usa con las marcas del reloj.
    Si la salida es menor o igual que la entrada, se entiende que cruzó medianoche."""
    if sal <= ent:
        sal += DAY_SECONDS
    day = max(0, min(sal, cut_sec) - ent) / 3600
    night = max(0, sal - max(ent, cut_sec)) / 3600
    return day, night


def expand_replacements(reps: list, cut_sec: int) -> list:
    """Convierte cada reemplazo en filas (nombre, fecha, turno, horas): el horario real de cada día se
    prorratea entre el turno Día y el turno Noche según las horas trabajadas en cada bloque."""
    out = []
    for rp in reps:
        for d, (ent, sal) in sorted(rp["days"].items()):
            day_h, night_h = split_shift(ent, sal, cut_sec)
            if day_h > 0:
                out.append({"name": rp["name"], "date": d, "turno": "Día", "hours": day_h})
            if night_h > 0:
                out.append({"name": rp["name"], "date": d, "turno": "Noche", "hours": night_h})
    return out


def file_dates(att: pd.DataFrame) -> list:
    ds = sorted({to_date(x) for x in att["Fecha"]})
    if not ds:
        return []
    last = min(ds[-1], ds[0] + timedelta(days=30))
    return [ds[0] + timedelta(days=i) for i in range((last - ds[0]).days + 1)]


def add_replacement(taken: set):
    ss = st.session_state
    name = " ".join(str(ss.get("rep_name") or "").split())
    area = ss.get("rep_area")
    days = sorted(ss.get("rep_dates") or [])
    mail = (ss.get("rep_email") or "").strip()
    reps = ss.setdefault("replacements", [])

    def fail(msg):
        ss["rep_msg"] = ("error", msg)

    if not name:
        return fail("Escribe el nombre del reemplazo.")
    if len(name) > 60:
        return fail("El nombre es demasiado largo (máximo 60 caracteres).")
    if name.casefold() in taken or any(r["name"].casefold() == name.casefold() for r in reps):
        return fail("Ya existe un trabajador con ese nombre. Usa otro nombre o el ajuste manual de horas.")
    if area not in REPLACEMENT_AREAS:
        return fail("Elige el área del reemplazo.")
    if not days:
        return fail("Elige al menos un día trabajado.")

    spans, missing, same, too_long = {}, [], [], []
    for d in days:
        label = f"{DAYS[d.weekday()]} {d:%d-%m}"
        ent = parse_time(ss.get(f"rep_in_{d.isoformat()}"))
        sal = parse_time(ss.get(f"rep_out_{d.isoformat()}"))
        if ent is None or sal is None:
            missing.append(label)
            continue
        if ent == sal:
            same.append(label)
            continue
        if sal < ent:  # salió después de medianoche
            sal += DAY_SECONDS
        if sal - ent > MAX_SHIFT_SECONDS:
            too_long.append(label)
            continue
        spans[d] = (ent, sal)
    if missing:
        return fail("Indica la hora de entrada y de salida de cada día. Faltan: " + ", ".join(missing) + ".")
    if same:
        return fail("La entrada y la salida no pueden ser iguales: " + ", ".join(same) + ".")
    if too_long:
        return fail("Un turno no puede durar más de 16 horas. Revisa: " + ", ".join(too_long) + ".")
    if mail and not EMAIL_RE.match(mail):
        return fail("El correo no es válido.")

    reps.append({"name": name, "area": area, "days": spans, "email": mail})
    for d in days:
        ss.pop(f"rep_in_{d.isoformat()}", None)
        ss.pop(f"rep_out_{d.isoformat()}", None)
    ss["rep_name"], ss["rep_dates"], ss["rep_email"] = "", [], ""
    ss["rep_msg"] = ("ok", f"Reemplazo \"{name}\" agregado.")


def remove_replacement(i: int):
    lst = st.session_state.get("replacements", [])
    if 0 <= i < len(lst):
        lst.pop(i)


def render_replacements(att, taken: set, cutoff, modes: list):
    """Registro de reemplazos y personal temporal que no aparece en el reloj de control."""
    ss = st.session_state
    cut_sec = cutoff.hour * 3600 + cutoff.minute * 60 + cutoff.second
    st.caption(
        "Registra a quienes trabajaron sin marcar en el reloj: indica nombre, área, días trabajados y la hora de entrada y de salida de cada día. "
        f"Si el horario cruza la hora de corte ({cutoff:%H:%M}), las horas se reparten solas entre el turno Día y el turno Noche "
        "según lo realmente trabajado en cada bloque. Participan en el reparto de propinas y en el descuento Bachero como cualquier colaborador."
    )
    if att is None:
        st.info("Sube un archivo para registrar reemplazos: los días se eligen entre las fechas del archivo.")
        return

    msg = ss.pop("rep_msg", None)
    if msg:
        (st.success if msg[0] == "ok" else st.error)(msg[1])

    c1, c2 = st.columns(2)
    with c1:
        st.text_input("Nombre del reemplazo", key="rep_name", max_chars=60)
    with c2:
        st.selectbox("Área asignada", REPLACEMENT_AREAS, key="rep_area")
    st.multiselect("Días trabajados", file_dates(att), key="rep_dates",
                   format_func=lambda d: f"{DAYS[d.weekday()]} {fmt_date(d)}")
    selected = sorted(ss.get("rep_dates") or [])
    if selected:
        st.markdown("**Horario trabajado en cada día**")
        total = 0.0
        for d in selected:
            iso, wd = d.isoformat(), d.weekday()
            short = f"{DAYS[wd][:3]} {d:%d-%m}"
            ca, cb = st.columns(2)
            with ca:
                st.time_input(f"Entrada · {short}", value=None, step=300, key=f"rep_in_{iso}")
            with cb:
                st.time_input(f"Salida · {short}", value=None, step=300, key=f"rep_out_{iso}")
            ent, sal = parse_time(ss.get(f"rep_in_{iso}")), parse_time(ss.get(f"rep_out_{iso}"))
            if ent is None or sal is None:
                continue
            if ent == sal:
                st.caption("La entrada y la salida son iguales: revisa el horario.")
                continue
            day_h, night_h = split_shift(ent, sal, cut_sec)
            total += day_h + night_h
            if modes[wd]:
                st.caption(f"{hours_fmt(day_h + night_h)} h. Ese día está en Pozo Único: todas las horas cuentan en un solo pozo.")
            elif ss.get("rep_area") == "cocina":
                st.caption(f"{hours_fmt(day_h + night_h)} h. Cocina se reparte por día entero: las horas se suman.")
            else:
                st.caption(f"Turno Día: {hours_fmt(day_h)} h · Turno Noche: {hours_fmt(night_h)} h")
        st.caption(f"Total: {hours_fmt(total)} h en {len(selected)} día(s).")
    else:
        st.caption("Elige los días trabajados para ingresar el horario de cada uno.")

    st.text_input("Correo (opcional)", key="rep_email", help="Para enviarle su resumen semanal.")
    st.button("Agregar reemplazo", on_click=add_replacement, args=(taken,))

    reps = ss.get("replacements", [])
    if reps:
        st.markdown("**Reemplazos cargados**")
        for i, rp in enumerate(reps):
            col_t, col_b = st.columns([5, 1])
            days_txt = ", ".join(
                f"{DAYS[d.weekday()][:3]} {d:%d-%m}: {hhmm(e)}–{hhmm(x)}" for d, (e, x) in sorted(rp["days"].items())
            )
            total_h = sum((x - e) / 3600 for e, x in rp["days"].values())
            col_t.markdown(
                f"{rp['name']}: {rp['area']}, {hours_fmt(total_h)} h en {len(rp['days'])} día(s) ({days_txt})"
            )
            col_b.button("Quitar", key=f"rep_del_{i}", on_click=remove_replacement, args=(i,))


def fmt_pct(v: float) -> str:
    return f"{v:.2f}".rstrip("0").rstrip(".").replace(".", ",")


def config_owner(user: dict) -> str:
    """Sucursal cuya configuración se usa: la propia (sucursal) o la elegida por el administrador."""
    if user["role"] == "sucursal":
        return user["username"]
    return st.session_state.get("cfg_branch") or ""


def save_my_pcts():
    ss = st.session_state
    auth = ss.get("auth") or {}
    vals = {a: float(ss.get(f"pct_{a}") or 0.0) for a, _ in PCT_AREAS}
    owner = config_owner(auth) if auth else ""
    if not owner:
        return
    if round(sum(vals.values()), 6) != 100.0:
        ss["pct_msg"] = ("error", "Los porcentajes deben sumar exactamente 100% para guardarlos.")
        return
    err = set_pcts(owner, vals)
    ss["pct_msg"] = ("error", err) if err else ("ok", "Porcentajes guardados como los de tu sucursal.")


def render_pct_config(user: dict):
    ss = st.session_state
    owner = config_owner(user)
    saved = get_branch_pcts(owner) if owner else dict(DEFAULT_PCTS)
    stamp = (owner, tuple(sorted(saved.items())))
    if ss.get("pct_stamp") != stamp:  # cambió la sucursal o su configuración guardada: se vuelve a cargar
        for a, _ in PCT_AREAS:
            ss[f"pct_{a}"] = float(saved[a])
        ss["pct_stamp"] = stamp

    st.markdown("**Porcentajes de reparto por área**")
    st.caption(
        "Define qué parte del pozo recibe cada área. Deben sumar exactamente 100%. "
        "Si tu local no tiene un área, déjala en 0%."
    )
    cols = st.columns(3)
    for col, (a, label) in zip(cols, PCT_AREAS):
        with col:
            st.number_input(f"{label} (%)", min_value=0.0, max_value=100.0, step=0.5, format="%.2f", key=f"pct_{a}")

    vals = {a: float(ss.get(f"pct_{a}") or 0.0) for a, _ in PCT_AREAS}
    total = round(sum(vals.values()), 6)
    if total == 100.0:
        st.success("Los porcentajes suman 100%.")
    else:
        diff = round(100.0 - total, 6)
        st.warning(
            f"Los porcentajes suman {fmt_pct(total)}% ({'faltan' if diff > 0 else 'sobran'} {fmt_pct(abs(diff))} puntos). "
            "Deben sumar exactamente 100%: el cálculo queda bloqueado hasta corregirlo."
        )

    if owner:
        st.button("Guardar como porcentajes de mi sucursal" if user["role"] == "sucursal" else "Guardar como porcentajes de la sucursal elegida",
                  on_click=save_my_pcts, disabled=(total != 100.0))
    else:
        st.caption("Estos porcentajes valen solo para esta sesión. Elige una sucursal arriba o usa el Panel de Control de Acceso para fijarlos.")
    msg = ss.pop("pct_msg", None)
    if msg:
        (st.success if msg[0] == "ok" else st.error)(msg[1])
    return vals, total


def save_my_bachero():
    ss = st.session_state
    auth = ss.get("auth") or {}
    owner = config_owner(auth) if auth else ""
    if not owner:
        return
    vals = {a: int(ss.get(f"bach_{a}") or 0) for a, _ in BACHERO_AREAS}
    err = set_bachero(owner, vals)
    ss["bach_msg"] = ("error", err) if err else ("ok", "Montos guardados como los de tu sucursal.")


def render_bachero_config(user: dict) -> dict:
    ss = st.session_state
    owner = config_owner(user)
    saved = get_branch_bachero(owner) if owner else dict(DEFAULT_BACHERO)
    stamp = (owner, tuple(sorted(saved.items())))
    if ss.get("bach_stamp") != stamp:
        for a, _ in BACHERO_AREAS:
            ss[f"bach_{a}"] = int(saved[a])
        ss["bach_stamp"] = stamp

    with st.expander("Aporte del bachero"):
        st.caption(
            "Monto que se descuenta a cada persona por cada día que asistió de lunes a sábado, según su área ese día. "
            "Se multiplica por los días reales asistidos y se resta en la columna Bachero. "
            "Puedes subir o bajar el monto de cada área."
        )
        cols = st.columns(len(BACHERO_AREAS))
        for col, (a, label) in zip(cols, BACHERO_AREAS):
            with col:
                st.number_input(f"{label}: aporte por asistencia ($)", min_value=0, max_value=100000,
                                step=100, key=f"bach_{a}")
        if owner:
            st.button("Guardar como montos de mi sucursal" if user["role"] == "sucursal" else "Guardar como montos de la sucursal elegida",
                      on_click=save_my_bachero)
        else:
            st.caption("Estos montos valen solo para esta sesión. Elige una sucursal arriba o usa el Panel de Control de Acceso para fijarlos.")
        msg = ss.pop("bach_msg", None)
        if msg:
            (st.success if msg[0] == "ok" else st.error)(msg[1])
    return {a: int(ss.get(f"bach_{a}") or 0) for a, _ in BACHERO_AREAS}


def fmt_minutes(mins: int) -> str:
    m = abs(int(mins))
    return f"{'+' if mins > 0 else '-'}{m // 60} h {m % 60:02d} min"


def add_adjustment(areas: dict, modes: list):
    ss = st.session_state
    name, d = ss.get("adj_name"), ss.get("adj_date")
    mins = int(ss.get("adj_h", 0)) * 60 + int(ss.get("adj_m", 0))
    if not name or d is None:
        ss["adj_msg"] = ("error", "Elige un colaborador y una fecha.")
        return
    if mins == 0:
        ss["adj_msg"] = ("error", "Indica las horas o los minutos a ajustar.")
        return
    wd = d.weekday()
    area = areas.get(name, ["Omitir"] * 7)[wd]
    if area == "Omitir":
        ss["adj_msg"] = ("error", f"{name} no tiene un área asignada el {DAYS[wd].lower()} (está en Omitir).")
        return
    if modes[wd]:
        turno = "Único"
    elif area == "cocina":
        turno = "Día completo"
    else:
        turno = ss.get("adj_turno", "Día")
    if ss.get("adj_sign") == "Restar":
        mins = -mins
    ss.setdefault("adjustments", []).append(
        {"name": name, "date": d, "turno": turno, "minutes": mins, "note": (ss.get("adj_note") or "").strip()}
    )
    ss["adj_h"], ss["adj_m"], ss["adj_note"] = 0, 0, ""
    ss["adj_msg"] = ("ok", "Ajuste agregado.")


def remove_adjustment(i: int):
    lst = st.session_state.get("adjustments", [])
    if 0 <= i < len(lst):
        lst.pop(i)


def render_adjustments(areas: dict, modes: list, cutoff):
    att = st.session_state["attendance"]
    names = sorted(areas, key=str.casefold)
    dates = sorted({to_date(x) for x in att["Fecha"]})
    st.caption(
        "Suma o resta tiempo a un colaborador en un día concreto: por ejemplo, alguien que se fue sin marcar "
        "o que se quedó después de su marca. El ajuste se suma a sus horas antes de repartir las propinas."
    )

    msg = st.session_state.pop("adj_msg", None)
    if msg:
        (st.success if msg[0] == "ok" else st.error)(msg[1])

    c1, c2 = st.columns(2)
    with c1:
        st.selectbox("Colaborador (escribe para buscar)", names, index=None,
                     placeholder="Buscar colaborador…", key="adj_name")
    with c2:
        st.selectbox("Fecha", dates, format_func=lambda d: f"{DAYS[d.weekday()]} {fmt_date(d)}", key="adj_date")

    name, d = st.session_state.get("adj_name"), st.session_state.get("adj_date")
    if name and d is not None:
        wd = d.weekday()
        area = areas.get(name, ["Omitir"] * 7)[wd]
        if area == "Omitir":
            st.warning(f"{name} está en Omitir el {DAYS[wd].lower()}: no se pueden ajustar sus horas ese día.")
        elif modes[wd]:
            st.caption("Ese día está en Pozo Único: el ajuste se suma al día completo.")
        elif area == "cocina":
            st.caption("Cocina se calcula por día entero: el ajuste se suma al total del día.")
        else:
            st.selectbox("Turno", ["Día", "Noche"], key="adj_turno",
                         help=f"Día: antes de las {cutoff:%H:%M}. Noche: desde esa hora.")

    c3, c4, c5 = st.columns(3)
    with c3:
        st.radio("Operación", ["Sumar", "Restar"], horizontal=True, key="adj_sign")
    with c4:
        st.number_input("Horas", min_value=0, max_value=24, step=1, value=0, key="adj_h")
    with c5:
        st.number_input("Minutos", min_value=0, max_value=59, step=5, value=0, key="adj_m")
    st.text_input("Motivo (opcional)", key="adj_note")
    st.button("Agregar ajuste", on_click=add_adjustment, args=(areas, modes))

    adjs = st.session_state.get("adjustments", [])
    if adjs:
        st.markdown("**Ajustes cargados**")
        for i, a in enumerate(adjs):
            col_t, col_b = st.columns([5, 1])
            turno_txt = f", turno {a['turno']}" if a["turno"] in ("Día", "Noche") else ""
            note_txt = f" ({a['note']})" if a["note"] else ""
            col_t.markdown(
                f"{a['name']}: {DAYS[a['date'].weekday()]} {fmt_date(a['date'])}{turno_txt}, "
                f"**{fmt_minutes(a['minutes'])}**{note_txt}"
            )
            col_b.button("Quitar", key=f"adj_del_{i}", on_click=remove_adjustment, args=(i,))


def prefill_saved_emails(owner: str):
    """Rellena la columna Correo con los correos guardados de la sucursal (al subir el archivo o al cambiar de sucursal)."""
    ss = st.session_state
    df = ss.get("workers_df")
    if df is None or ss.get("workers_owner", "__sin_cargar__") == owner:
        return
    saved = get_branch_emails(owner) if owner else {}
    df = df.copy()
    df["Correo"] = pd.Series([saved.get(email_key(n), "") for n in df["Nombre"]], dtype=object)
    ss["workers_df"] = df
    ss["workers_owner"] = owner
    ss.pop("workers_editor", None)  # el editor se vuelve a crear con los correos cargados


def render_save_emails(owner: str, edited: pd.DataFrame):
    """Guarda los correos de la tabla en la sucursal activa y ofrece formas de hacerlos permanentes."""
    ss = st.session_state
    if not owner:
        st.caption("Los correos de esta tabla valen solo para esta sesión. Elige una sucursal arriba para guardarlos.")
        return
    n_saved = len(get_branch_emails(owner))
    temporary = storage_mode() == "archivo"
    err_storage = storage_error()
    if err_storage:
        st.error(f"No se pudo leer la base de datos ({err_storage}). Se muestran los últimos datos conocidos.")

    c1, c2 = st.columns([1, 2])
    with c1:
        clicked = st.button("Guardar correos de la sucursal", key="save_emails_btn")
    with c2:
        st.caption(f"Correos guardados en esta sucursal: {n_saved}. Se cargan solos al iniciar sesión; "
                   "si dejas vacío el correo de alguien y guardas, se borra el suyo.")
    if clicked:
        entries, remove, bad = {}, [], []
        for r in edited.to_dict("records"):
            name = r["Nombre"]
            mail = "" if is_missing(r.get("Correo")) else str(r["Correo"]).strip()
            if not mail:
                remove.append(name)
            elif EMAIL_RE.match(mail) and len(mail) <= MAX_EMAIL_LEN:
                entries[name] = mail
            else:
                bad.append(f"{name} ({mail})")
        if bad:
            st.error("Estos correos no son válidos; no se guardó nada: " + "; ".join(bad[:10]))
        else:
            err = set_branch_emails(owner, entries, remove)
            if err:
                st.error(err)
            else:
                st.success(f"Correos guardados: {len(entries)}" + (f" ({len(remove)} sin correo)." if remove else "."))
                if temporary:
                    st.info("Quedaron guardados mientras la app siga encendida. Para que sobrevivan a un reinicio, "
                            "descarga la copia de seguridad o haz que el administrador los agregue a Secrets (ver abajo).")

    with st.expander("Hacer los correos permanentes (copia de seguridad / Secrets)", expanded=False):
        if temporary:
            st.warning(
                "Streamlit Cloud borra los archivos de la app cuando la reinicia, y no tiene disco permanente. "
                "Por eso los correos guardados desde la app se pierden en un reinicio, salvo que uses una de estas dos opciones."
            )
        st.markdown("**Opción 1: copia de seguridad (la hace la propia sucursal)**")
        st.caption("Descarga la copia después de guardar. Si la app se reinicia y los correos desaparecen, súbela aquí para recuperarlos en un clic.")
        st.download_button("Descargar copia de seguridad de correos", data=emails_backup_json(owner),
                           file_name=f"correos_{owner}.json", mime="application/json", key="dl_emails_backup")
        up = st.file_uploader("Restaurar correos desde una copia", type=["json"], key="restore_emails_file")
        if up is not None and st.button("Restaurar correos", key="restore_emails_btn"):
            err, n = restore_emails_from_bytes(owner, up.getvalue())
            if err:
                st.error(err)
            else:
                ss.pop("workers_owner", None)  # vuelve a rellenar la tabla con los correos restaurados
                ss.pop("workers_editor", None)
                ss["emails_flash"] = f"Se restauraron {n} correos."
                st.rerun()
        st.markdown("**Opción 2: permanentes en Secrets (la hace el administrador, una vez)**")
        st.caption(
            "Pega este bloque en Settings > Secrets de la app, debajo de la sección [users." + owner + "]. "
            "Se cargan solos cada vez que la sucursal inicia sesión y no se pierden nunca. Cuando agregues correos nuevos, "
            "vuelve a copiar el bloque."
        )
        st.code(build_emails_toml(owner), language="toml")
    flash = ss.pop("emails_flash", None)
    if flash:
        st.success(flash)


def reset_tool_state():
    for k in ("file_sig", "file_info", "attendance", "fixes", "adjustments", "replacements", "emails", "workers_df", "workers_owner",
              "result", "result_sig", "workers_editor", "fix_editor", "person_view",
              "review_extra", "review_base", "review_keys", "review_sig", "review_ver", "fix_invalid"):
        st.session_state.pop(k, None)
    for k in [k for k in st.session_state if str(k).startswith(("mixdays_", "adj_", "rep_", "mail_", "rev_", "fix_editor_"))]:
        st.session_state.pop(k, None)


def render_tool(user: dict):
    role_label = "ADMINISTRACIÓN" if user["role"] == "admin" else f"SUCURSAL · {user['name']}"
    render_hero(
        "CONTROL FINANCIERO · RESTAURANTES",
        "Filtrado y cálculo de propinas",
        "Importa asistencia, configura turnos y áreas, registra los pozos y revisa una distribución trazable.",
        role_label,
    )

    with st.container(border=True, key="upload-card"):
        render_section_heading("01", "Cargar asistencia", "Importa el Excel semanal y revisa las marcas que necesitan corrección.")
        st.caption("El archivo debe tener las columnas Nombre, Fecha y Hora, con una fila por cada marca. Cada persona puede tener hasta 4 marcas por día (Entrada 1, Salida 1, Entrada 2, Salida 2). Carga una sola semana.")
        uploaded = st.file_uploader("Archivo Excel", type=["xlsx", "xls"], key="uploader")

        if uploaded is None:
            if "file_sig" in st.session_state:
                reset_tool_state()
        else:
            uploaded_bytes = uploaded.getvalue()
            sig = f"{uploaded.name}:{hashlib.sha256(uploaded_bytes).hexdigest()}"
            if st.session_state.get("file_sig") != sig:
                reset_tool_state()
                try:
                    marks, empties, skipped, sheet = read_marks(uploaded_bytes)
                    if not marks and not empties:
                        raise ValueError("El archivo no tiene marcas válidas (revisa los formatos de Fecha y Hora).")
                    attendance = build_attendance(marks, empties)
                    names = sorted(attendance["Nombre"].unique(), key=str.casefold)
                    extras = []
                    if empties:
                        extras.append(f"{len(empties)} con la hora vacía")
                    if skipped:
                        extras.append(f"{skipped} ignoradas por nombre o fecha inválidos")
                    st.session_state.update(
                        file_sig=sig,
                        attendance=attendance,
                        workers_df=pd.DataFrame({
                            "Nombre": names,
                            "Área Principal": ["atencion"] * len(names),
                            "Área mixta": [False] * len(names),
                            "Segunda Área": pd.Series([None] * len(names), dtype=object),
                            "Correo": pd.Series([""] * len(names), dtype=object),
                        }),
                        file_info=f'{len(marks) + len(empties)} filas leídas de la hoja "{sheet}"'
                        + (f" ({'; '.join(extras)})." if extras else "."),
                    )
                except Exception as e:  # noqa: BLE001
                    st.error(f"No se pudo leer el archivo: {e}")
            if "file_info" in st.session_state and "attendance" in st.session_state:
                st.caption(st.session_state["file_info"])
                render_missing_marks()

    render_workflow_progress()

    with st.container(border=True, key="setup-card"):
        render_section_heading("02", "Configurar turnos y equipo", "Define el modo de cada día, el reparto por áreas y las excepciones de asistencia.")
        all_single = all(st.session_state.get(f"single_{i}", False) for i in range(7))
        cutoff = st.time_input("Hora de corte de turno", value=dtime(17, 30), key="cutoff",
                               step=300, disabled=all_single,
                               help="En los días en Modo Turnos: antes de esta hora es turno Día; desde esta hora, turno Noche.")

        st.markdown("**Modo de cada día**")
        st.caption(
            "Desactivado = Modo Turnos (pozo de Día y pozo de Noche, según la hora de corte). "
            "Activado = Modo Pozo Único (un solo pozo para todo el día, ideal para festivos)."
        )
        mode_cols = st.columns(4)
        for i, day in enumerate(DAYS):
            with mode_cols[i % 4]:
                st.toggle(f"{day}: Pozo Único", value=False, key=f"single_{i}")
        modes = [bool(st.session_state.get(f"single_{i}", False)) for i in range(7)]

        if user["role"] == "admin":
            branches = load_users()
            st.selectbox(
                "Usar la configuración de la sucursal", [""] + sorted(branches), key="cfg_branch",
                format_func=lambda u: "Valores por defecto (sin sucursal)" if not u else f"{branches[u]['name']} ({u})",
                help="Carga los porcentajes, montos de Bachero y correos guardados de esa sucursal. Los cambios que guardes se aplican solo a ella.",
            )
        owner = config_owner(user)
        pcts_vals, pcts_total = render_pct_config(user)
        pcts_ok = pcts_total == 100.0

        bachero_vals = render_bachero_config(user)

        st.markdown("**Trabajadores encontrados**")
        areas = {}
        emails = {}
        mixed_errors = []
        if "workers_df" not in st.session_state:
            st.info("Sube un archivo para ver aquí a los trabajadores y asignarles un área.")
        else:
            prefill_saved_emails(owner)
            st.caption(
                "Elige el Área Principal de cada persona. Si trabaja en dos áreas según el día, marca Área mixta, "
                "elige su Segunda Área y luego indica abajo en qué días trabaja en ella."
            )
            edited = st.data_editor(
                st.session_state["workers_df"],
                key="workers_editor",
                hide_index=True,
                width="stretch",
                disabled=["Nombre"],
                column_config={
                    "Nombre": st.column_config.TextColumn("Nombre"),
                    "Área Principal": st.column_config.SelectboxColumn("Área Principal", options=AREAS, required=True),
                    "Área mixta": st.column_config.CheckboxColumn("Área mixta", help="Trabaja en dos áreas según el día de la semana."),
                    "Segunda Área": st.column_config.SelectboxColumn(
                        "Segunda Área", options=AREAS, required=False, help="Solo se usa si Área mixta está marcada."),
                    "Correo": st.column_config.TextColumn("Correo", help="Opcional: para enviarle su resumen semanal. Usa el botón Guardar correos para que quede guardado en la sucursal.", max_chars=MAX_EMAIL_LEN),
                },
            )

            render_save_emails(owner, edited)

            for k in [k for k in st.session_state if str(k).startswith("mixdays_")]:
                st.session_state[k] = st.session_state[k]

            records = edited.to_dict("records")
            if any(bool(r["Área mixta"]) for r in records):
                st.markdown("**Días de la Segunda Área**")
                st.caption("Selecciona los días en que cada persona trabaja en su Segunda Área. Los demás días cuentan en su Área Principal.")

            for r in records:
                name, main = r["Nombre"], r["Área Principal"]
                mail = r.get("Correo")
                if not is_missing(mail) and str(mail).strip():
                    emails[name] = str(mail).strip()
                if not bool(r["Área mixta"]):
                    areas[name] = [main] * 7
                    continue
                second = r["Segunda Área"]
                if is_missing(second):
                    mixed_errors.append(name)
                    second = main
                second_days = st.multiselect(
                    f"{name}: días en Segunda Área ({'sin elegir' if name in mixed_errors else second}); resto: {main}",
                    DAYS,
                    key=f"mixdays_{name}",
                )
                areas[name] = [second if DAYS[i] in second_days else main for i in range(7)]
                st.caption("Semana de " + name + " → " + describe_week(areas[name]))

            if mixed_errors:
                st.warning("Elige la Segunda Área de: " + ", ".join(mixed_errors) + ".")

        taken = {str(n).casefold() for n in areas}
        with st.expander("Reemplazos y personal sin marcaje (opcional)",
                         expanded=bool(st.session_state.get("replacements"))):
            render_replacements(st.session_state.get("attendance"), taken, cutoff, modes)
        replacements = list(st.session_state.get("replacements", []))
        for rp in replacements:
            areas[rp["name"]] = [rp["area"]] * 7
            if rp.get("email"):
                emails[rp["name"]] = rp["email"]
        cutoff_sec = cutoff.hour * 3600 + cutoff.minute * 60 + cutoff.second
        extra_hours = expand_replacements(replacements, cutoff_sec)
        st.session_state["emails"] = emails

        zero_areas = [a for a, _ in PCT_AREAS if pcts_vals[a] == 0]
        if zero_areas and areas:
            affected = sorted({n for n, week in areas.items() if any(x in zero_areas for x in week)}, key=str.casefold)
            if affected:
                st.warning(
                    f"Hay personas en un área con 0% ({', '.join(zero_areas)}): no recibirán propina por ese tiempo. "
                    "Revisa su área o los porcentajes. Personas: " + ", ".join(affected) + "."
                )

        if st.session_state.get("attendance") is not None and areas:
            with st.expander("Ajuste manual de horas (excepciones y turnos extra)",
                             expanded=bool(st.session_state.get("adjustments"))):
                render_adjustments(areas, modes, cutoff)
        adjustments = list(st.session_state.get("adjustments", []))

    with st.container(border=True, key="tips-card"):
        render_section_heading("03", "Registrar propinas recaudadas", "Ingresa el total de cada pozo según el modo operativo de cada día.")
        for k in [f"tip_{m}_{i}" for m in "udn" for i in range(7)]:
            if k in st.session_state:
                st.session_state[k] = st.session_state[k]

        def tip_input(label, key):
            return st.number_input(label, min_value=0, step=1000, value=0, format="%d", key=key)

        st.caption("Cada día muestra los campos que corresponden a su modo. Abre un día para ingresar sus pozos.")
        for i, day in enumerate(DAYS):
            with st.expander(day, expanded=(i == 0)):
                if modes[i]:
                    st.caption("Modo Pozo Único: un solo pozo para todo el día.")
                    tip_input("Pozo del día", f"tip_u_{i}")
                else:
                    st.caption(f"Modo Turnos: Día antes de las {cutoff:%H:%M}; Noche desde esa hora (incluye lo trabajado después de medianoche).")
                    a, b = st.columns(2)
                    with a:
                        tip_input("Turno Día", f"tip_d_{i}")
                    with b:
                        tip_input("Turno Noche", f"tip_n_{i}")
                if modes[i]:
                    day_sum = int(st.session_state.get(f"tip_u_{i}", 0))
                else:
                    day_sum = int(st.session_state.get(f"tip_d_{i}", 0)) + int(st.session_state.get(f"tip_n_{i}", 0))
                st.caption(f"Total del día: {money(day_sum)}")

        tips = {
            "unico": [int(st.session_state.get(f"tip_u_{i}", 0)) for i in range(7)],
            "dia": [int(st.session_state.get(f"tip_d_{i}", 0)) for i in range(7)],
            "noche": [int(st.session_state.get(f"tip_n_{i}", 0)) for i in range(7)],
        }
        week_total = sum(
            tips["unico"][i] if modes[i] else tips["dia"][i] + tips["noche"][i] for i in range(7)
        )
        st.markdown(f"Total semana: **{money(week_total)}**")

    with st.container(border=True, key="calculate-card"):
        render_section_heading("04", "Calcular y revisar distribución", "El cálculo respeta las áreas, los turnos, los ajustes manuales y los aportes configurados.")
        st.caption(
            f"Atención ({fmt_pct(pcts_vals['atencion'])}%) y barra ({fmt_pct(pcts_vals['barra'])}%) se reparten por turno "
            "en los días en Modo Turnos, o por el día entero en Pozo Único. "
            f"Cocina ({fmt_pct(pcts_vals['cocina'])}%) siempre se reparte por día entero, sobre el total recaudado ese día."
        )

        signature = json.dumps(
            {"f": st.session_state.get("file_sig"), "m": modes, "c": str(cutoff), "a": areas, "t": tips, "p": pcts_vals, "q": bachero_vals,
             "j": [(a["name"], str(a["date"]), a["turno"], a["minutes"]) for a in adjustments],
             "r": [(rp["name"], rp["area"], sorted((str(d), e, x) for d, (e, x) in rp["days"].items()))
                   for rp in replacements],
             "x": sorted((str(k), v["s"], v["drop"]) for k, v in (st.session_state.get("fixes") or {}).items())},
            sort_keys=True, ensure_ascii=False,
        )

        if st.button("Procesar y Ver Resultados", type="primary"):
            try:
                cut_sec = cutoff.hour * 3600 + cutoff.minute * 60 + cutoff.second
                attendance = st.session_state.get("attendance")
                if attendance is None:
                    raise ValueError("Primero sube el archivo Excel con las horas.")
                fixes = st.session_state.get("fixes") or {}
                final = apply_corrections(attendance, fixes)
                pairs, pending = resolve_pairs(final)
                if pending:
                    raise ValueError(
                        f"Quedan {len(pending)} registros con marcas faltantes sin resolver. "
                        "Complétalos en la tabla de registros con marcas faltantes (o márcalos como Descartar) y guarda las correcciones."
                    )
                if not pcts_ok:
                    raise ValueError(
                        f"Los porcentajes de reparto suman {fmt_pct(pcts_total)}%: deben sumar exactamente 100% para calcular."
                    )
                if mixed_errors:
                    raise ValueError("Elige la Segunda Área de: " + ", ".join(mixed_errors) + ".")
                pcts = {a: v / 100 for a, v in pcts_vals.items()}
                result = compute(pairs, areas, modes, cut_sec, tips, pcts, bachero_vals, adjustments, extra_hours)
                att_map = {(r["Nombre"], r["Fecha"]): r for r in attendance.to_dict("records")}
                n_drop = sum(1 for fx in fixes.values() if fx["drop"])
                n_fix = 0
                for k, fx in fixes.items():
                    if fx["drop"]:
                        continue
                    r = att_map.get(k)
                    original = [None if is_missing(r[c]) else int(r[c]) for c in SLOTS] if r else [None] * 4
                    if r is None or needs_review(r) or fx["s"] != original:
                        n_fix += 1
                if n_fix or n_drop:
                    result["warnings"].insert(0, f"Se integraron {n_fix} días corregidos a mano y se descartaron {n_drop}.")
                st.session_state["result"] = result
                st.session_state["result_sig"] = signature
            except ValueError as e:
                st.session_state.pop("result", None)
                st.error(str(e))

    result = st.session_state.get("result")
    if result:
        render_results(result, stale=st.session_state.get("result_sig") != signature)


def render_results(result: dict, stale: bool):
    with st.container(border=True, key="results-card"):
        st.divider()
        render_section_heading("✓", "Resultados y distribución", "Consulta los totales, revisa cada colaborador y exporta el detalle a Excel.")

        if stale:
            st.warning('Cambiaste datos después de calcular. Presiona "Procesar y Ver Resultados" para actualizar la tabla.')
        for w in result["warnings"]:
            st.warning(w)

        k1, k2, k3 = st.columns(3)
        k1.metric("Total Propinas Recaudadas ($)", money(result["collected"]))
        k2.metric("Total Horas Trabajadas", hours_fmt(result["total_hours"]))
        k3.metric("Personal Procesado", result["people"])
        if result["unassigned"] > 0:
            st.caption(f"{money(result['distributed'])} repartidos; {money(result['unassigned'])} quedaron sin repartir.")

        df = results_dataframe(result)
        sdf = summary_dataframe(result)
        query = norm(st.text_input("Buscar por nombre, área, día o turno", key="search"))
        view, sview = df, sdf
        if query:
            view = df[df.apply(lambda r: query in norm(" ".join(str(v) for v in r.values)), axis=1)]
            sview = sdf[sdf.apply(lambda r: query in norm(f"{r['Nombre']} {r['Área']}"), axis=1)]

        st.markdown(f"**Resumen por colaborador** ({len(sview)} personas)")
        st.caption(
            "Bachero: se descuentan " + join_es(
                [f"{money(result['bachero_rates'][a])} en {a}" for a, _ in BACHERO_AREAS]) +
            " por cada día de asistencia de lunes a sábado (atencion = garzón/garzona). "
            "Total menos bachero = Propina − Bachero."
        )
        s_styled = sview.style.format({
            "Horas Trabajadas": hours_fmt, "Ajuste manual (h)": signed_hours,
            "Propina ($)": money, "Bachero": money, "Total menos bachero": money,
        })
        st.dataframe(s_styled, hide_index=True, width="stretch")
        st.markdown(
            f"**Total{' (filas filtradas)' if query else ''}:** propinas {money(sview['Propina ($)'].sum())}, "
            f"Bachero {money(sview['Bachero'].sum())}, total menos bachero {money(sview['Total menos bachero'].sum())}"
        )

        st.markdown("**Resumen semanal por colaborador**")
        names = [x["name"] for x in result["summary"]]
        if st.session_state.get("person_view") not in names:
            st.session_state.pop("person_view", None)
        person = st.selectbox("Colaborador (escribe para buscar)", names, index=None,
                              placeholder="Elige un colaborador para ver su semana…", key="person_view")
        if person:
            srec = next(x for x in result["summary"] if x["name"] == person)
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Horas trabajadas", hours_fmt(srec["hours"]))
            m2.metric("Propina ($)", money(srec["tip"]))
            m3.metric("Bachero", money(srec["bachero"]))
            m4.metric("Total menos bachero", money(srec["total"]))
            extra = f"Área: {srec['area']}. Asistencias de lunes a sábado: {srec['bachero_days']}."
            if srec["adj_hours"]:
                extra += f" Ajuste manual incluido en las horas: {signed_hours(srec['adj_hours'])} h."
            if srec.get("replacement"):
                extra += " Reemplazo sin marcaje (horas cargadas a mano)."
            st.caption(extra)
            wdf = person_week_dataframe(result, person)
            st.dataframe(
                wdf.style.format({"Horas Trabajadas": hours_fmt, "Propina ($)": money, "Bachero": money, "Neto del día ($)": money}),
                hide_index=True, width="stretch",
            )
            render_email_panel(result, srec, wdf)

        st.markdown(f"**Detalle por día y turno** ({len(view)} filas)")
        styled = view.style.format({"Horas Trabajadas": hours_fmt, "Propina ($)": money})
        st.dataframe(styled, hide_index=True, width="stretch")
        st.markdown(
            f"**Total{' (filas filtradas)' if query else ''}:** {hours_fmt(view['Horas Trabajadas'].sum())} horas, "
            f"{money(view['Propina ($)'].sum())}"
        )

        st.download_button(
            "Descargar copia en Excel (.xlsx)",
            data=to_excel_bytes(df, sdf),
            file_name="distribucion_propinas.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


# ============================================================================
# PANEL DE CONTROL DE ACCESO (SOLO ADMIN)
# ============================================================================
def render_admin_panel():
    users = load_users()
    render_hero(
        "ADMINISTRACIÓN · ACCESOS",
        "Panel de control de acceso",
        "Gestiona sucursales, permisos, credenciales y parámetros de reparto desde un solo lugar.",
        "SOLO ADMINISTRACIÓN",
    )
    active_count = sum(1 for rec in users.values() if rec.get("active"))
    total_count = len(users)
    inactive_count = total_count - active_count
    metric_cols = st.columns(3)
    metric_cols[0].metric("Sucursales registradas", total_count)
    metric_cols[1].metric("Accesos activos", active_count)
    metric_cols[2].metric("Accesos desactivados", inactive_count)
    st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)

    flash = st.session_state.pop("flash", None)
    if flash:
        st.success(flash)

    if storage_mode() == "supabase":
        err_storage = storage_error()
        if err_storage:
            st.error(f"Almacenamiento permanente configurado, pero no responde: {err_storage}")
        else:
            st.success("Almacenamiento permanente activo (Supabase): usuarios, porcentajes, montos y correos no se pierden al reiniciar.")
        if st.button("Probar lectura y escritura en la base de datos"):
            for ok, msg in remote_selftest():
                (st.success if ok else st.error)(msg)
        local_only = [u for u in _read_file_overlay() if not str(u).startswith("__")]
        if local_only:
            st.info(f"Hay {len(local_only)} sucursal(es) guardadas en el archivo local de esta sesión. "
                    "Si no están en Supabase, cópialas antes de que la app se reinicie (no pisa lo que ya está en Supabase).")
            if st.button("Copiar datos del archivo local a Supabase"):
                err, n = migrate_file_to_remote()
                st.error(err) if err else st.success(f"Se copiaron {n} sucursal(es) nuevas a Supabase.")
    else:
        st.info(
            "Los cambios hechos aquí se guardan en un archivo del servidor. En Streamlit Cloud ese archivo se borra "
            "cuando la app se reinicia o se vuelve a desplegar: para hacerlos permanentes, configura [supabase] en Secrets "
            "(opcional, ver instrucciones al inicio del código) o usa "
            '"Generar configuración para st.secrets" al final de esta página (incluye porcentajes, montos y correos).'
        )

    render_section_heading("01", "Crear una sucursal", "Cada sucursal obtiene un usuario propio y parámetros iniciales de seguridad.")
    with st.form("create_branch", clear_on_submit=True):
        c1, c2, c3 = st.columns(3)
        new_user = c1.text_input("Usuario", help="Minúsculas, números, guion o guion bajo (3 a 32 caracteres).")
        new_name = c2.text_input("Nombre del Local / Sucursal")
        new_pass = c3.text_input("Contraseña inicial", type="password", help=f"Mínimo {MIN_PASSWORD_LEN} caracteres.")
        if st.form_submit_button("Crear sucursal"):
            err = create_branch(new_user, new_name, new_pass)
            if err:
                st.error(err)
            else:
                st.session_state["flash"] = f'Sucursal "{new_name.strip()}" creada.'
                st.rerun()

    render_section_heading("02", "Sucursales registradas", "Estado de acceso y origen de la configuración de cada cuenta.")
    if not users:
        st.info("Todavía no hay sucursales. Crea la primera con el formulario de arriba.")
    else:
        table = pd.DataFrame(
            [
                {"Usuario": u, "Sucursal": r["name"], "Estado": "Activa" if r["active"] else "Desactivada", "Origen": r["source"],
                 "Correos guardados": len(get_branch_emails(u))}
                for u, r in sorted(users.items())
            ]
        )
        st.dataframe(table, hide_index=True, width="stretch")

        render_section_heading("03", "Gestionar una sucursal", "Actualiza credenciales, estado de acceso y reglas de reparto.")
        selected = st.selectbox(
            "Sucursal", options=sorted(users), format_func=lambda u: f"{users[u]['name']} ({u})", key="manage_select"
        )
        rec = users[selected]
        a, b = st.columns(2)

        with a:
            st.markdown(f"**Estado actual:** {'Activa' if rec['active'] else 'Desactivada'}")
            label = "Desactivar sucursal" if rec["active"] else "Activar sucursal"
            if st.button(label, key=f"toggle_{selected}"):
                err = set_active(selected, not rec["active"])
                if err:
                    st.error(err)
                else:
                    st.session_state["flash"] = (
                        f'Sucursal "{rec["name"]}" {"desactivada: perderá el acceso de inmediato" if rec["active"] else "activada"}.'
                    )
                    st.rerun()

        with b:
            with st.form(f"pw_form_{selected}", clear_on_submit=True):
                st.markdown("**Cambiar contraseña**")
                p1 = st.text_input("Nueva contraseña", type="password")
                p2 = st.text_input("Repetir contraseña", type="password")
                if st.form_submit_button("Cambiar contraseña"):
                    if p1 != p2:
                        st.error("Las contraseñas no coinciden.")
                    else:
                        err = set_password(selected, p1)
                        if err:
                            st.error(err)
                        else:
                            st.session_state["flash"] = f'Contraseña de "{rec["name"]}" actualizada.'
                            st.rerun()

        st.markdown("**Porcentajes de reparto de la sucursal**")
        cur = branch_pcts(rec)
        with st.form(f"pct_form_{selected}"):
            pc = st.columns(3)
            new_p = {}
            for col, (area, label) in zip(pc, PCT_AREAS):
                with col:
                    new_p[area] = st.number_input(f"{label} (%)", min_value=0.0, max_value=100.0, step=0.5,
                                                  value=float(cur[area]), format="%.2f", key=f"adm_pct_{selected}_{area}")
            if st.form_submit_button("Guardar porcentajes"):
                total = round(sum(new_p.values()), 6)
                if total != 100.0:
                    st.error(f"Los porcentajes suman {fmt_pct(total)}%. Deben sumar exactamente 100%.")
                else:
                    err = set_pcts(selected, new_p)
                    if err:
                        st.error(err)
                    else:
                        st.session_state["flash"] = f'Porcentajes de "{rec["name"]}" guardados.'
                        st.rerun()

        st.markdown("**Aporte del bachero de la sucursal**")
        cur_bach = branch_bachero(rec)
        with st.form(f"bach_form_{selected}"):
            ac = st.columns(len(BACHERO_AREAS))
            new_bach = {}
            for col, (area, label) in zip(ac, BACHERO_AREAS):
                with col:
                    new_bach[area] = st.number_input(f"{label}: aporte por asistencia ($)", min_value=0, max_value=100000,
                                                    step=100, value=int(cur_bach[area]), key=f"adm_bach_{selected}_{area}")
            if st.form_submit_button("Guardar montos"):
                err = set_bachero(selected, new_bach)
                if err:
                    st.error(err)
                else:
                    st.session_state["flash"] = f'Montos de Bachero de "{rec["name"]}" guardados.'
                    st.rerun()

        render_section_heading("04", "Hacer los cambios permanentes", "Exporta la configuración cifrada para guardarla en los Secrets de Streamlit.")
        st.caption("Genera el bloque de configuración (con contraseñas ya cifradas) y pégalo en Settings > Secrets de tu app.")
        if st.button("Generar configuración para st.secrets"):
            toml = build_secrets_toml(users)
            st.code(toml, language="toml")
            st.download_button("Descargar como .toml", data=toml, file_name="sucursales_secrets.toml", mime="text/plain")


# ============================================================================
# PUNTO DE ENTRADA
# ============================================================================
def main():
    user = current_user()
    if not user:
        render_login()
        return

    with st.sidebar:
        st.markdown(
            '<div class="brand-lockup"><div class="brand-mark">✦</div>'
            '<div><div class="brand-name">Propinas</div>'
            '<div class="brand-sub">Gestión semanal</div></div></div>',
            unsafe_allow_html=True,
        )
        st.markdown("<div class='eyebrow' style='margin-bottom:8px'>SESIÓN ACTIVA</div>", unsafe_allow_html=True)
        st.markdown(f"**{html.escape(user['name'])}**")
        st.caption("Administrador" if user["role"] == "admin" else "Cuenta de sucursal")
        st.divider()
        page = "Cálculo de Propinas"
        if user["role"] == "admin":
            page = st.radio("Menú", ["Cálculo de Propinas", "Panel de Control de Acceso"], key="page")
        if st.button("Cerrar sesión"):
            logout()

    if page == "Panel de Control de Acceso" and user["role"] == "admin":
        render_admin_panel()
    else:
        render_tool(user)


if __name__ == "__main__":
    main()
