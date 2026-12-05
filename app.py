"""
Tablero RMM MedGlobal · Brigada de Salud Medellín y Bello 2026
Lee los datos del formulario Kobo «RMM MedGlobal · Brigada de Salud Medellín y Bello 2026» (rmm_medellin_bello_2026)
y se actualiza solo. Mismo modelo del tablero ENLAZA (Remedios).

- Modo EN VIVO: si existen los Secrets KOBO_TOKEN y KOBO_ASSET_UID.
- Modo DEMO: si no hay credenciales, genera datos de prueba con los códigos reales de formulario.xlsx.

El formulario tiene dos tipos de registro que se unen por la variable «clave_paciente»:
  · basico   → un registro por paciente (admisión: datos sociodemográficos, triaje)
  · atencion → uno o varios registros por paciente (consulta, enfermería, POCUS, SIVIGILA, etc.)
"""
import base64
import hashlib
import html
import re
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st
import streamlit.components.v1 as components

# ============================================================================
# CONFIGURACIÓN
# ============================================================================
st.set_page_config(page_title="RMM MedGlobal · Brigada de Salud Medellín y Bello", page_icon="🩺", layout="wide")

MINUTOS_ACTUALIZACION = 10          # cada cuántos minutos se vuelven a pedir datos a Kobo
BASE = Path(__file__).parent
XLSFORM = BASE / "formulario.xlsx"                 # RMM Medellín y Bello
XLSFORM_ENLAZA = BASE / "formulario_enlaza.xlsx"   # ENLAZA Remedios
ARCHIVO_FINAL = BASE / "datos_finales.csv.gz"      # base final unificada y sin datos personales
FECHA_CIERRE = "5/12/2026"
LOGOS = BASE / "medglobal_logo.png"   # logo MedGlobal del encabezado
IDIOMA_INICIAL = "es"               # "es" = español · "en" = inglés

# VERSIÓN PÚBLICA: True = sin comentarios textuales de PQR ni detalle de casos individuales.
# Cambia a False SOLO si el tablero es privado (Streamlit → Settings → Sharing → Only specific people).
VERSION_PUBLICA = True

# Metas de la brigada (opcional). Si se dejan vacías ({}), la sección «Avance frente a metas» no se muestra.
# Ejemplo: METAS = {"personas": 600, "atenciones": 1500, "remitidos": 60, "pcd": 30, "ssr": 80}
METAS = {}

# Nombres cortos para municipio y sede (en el formulario de Medellín el municipio es un cálculo y no trae etiqueta)
NOMBRES_FIJOS = {
    "municipio": {"remedios": "Remedios", "bello": "Bello", "medellin": "Medellín"},
    "sede": {"cs_la_cruzada": "La Cruzada (Remedios)", "bello_nueva_jerusalen": "Nueva Jerusalén (Bello)",
             "medellin_villatina": "Villatina (Medellín)"},
}

# Colores institucionales MedGlobal (azul del logo y azul oscuro del texto)
NAVY = "#1F2A5C"
NAVY_OSC = "#15143F"
TEAL = "#5470AC"
TEAL_OSC = "#3E5690"
AZUL = "#2E77AE"
AZUL_CLARO = "#A9BBE0"
GRIS = "#C9D2DB"
AMBAR = "#E3A33B"
ROJO = "#D9534F"
VERDE = "#3FA06B"

# Datos personales que NUNCA se muestran (se eliminan apenas se cargan los datos)
COLUMNAS_SENSIBLES = ["registrador_otro", "profesional_otro", "interprete_otro", "nombre_completo", "numero_documento", "numero_documento_conf", "numero_e", "numero_e_conf",
                      "ficha", "ficha_e", "telefono", "fecha_nac", "uic", "obs_clinicas", "pqr_texto",
                      "motivo_otro", "diagnostico_otro", "med_otro", "lab_otra", "ssr_otra", "enf_otro",
                      "pocus_hallazgo", "ekg_hallazgo", "pais_otro", "residencia_otro", "cargo_otro",
                      "especialidad_otra", "tipo_documento_otro", "ref_servicio_otro", "ref_ips_destino", "motivo_no_pasaporte_otro"]

ENO = [("vih", "VIH", "HIV"), ("sifilis", "Sífilis", "Syphilis"), ("hepb", "Hepatitis B", "Hepatitis B"),
       ("hepc", "Hepatitis C", "Hepatitis C"), ("dengue", "Dengue", "Dengue"), ("malaria", "Malaria", "Malaria"),
       ("tb", "Tuberculosis (baciloscopia)", "Tuberculosis (smear)"), ("leish", "Leishmaniasis", "Leishmaniasis")]


def secreto(nombre, defecto=None):
    try:
        return st.secrets[nombre]
    except Exception:
        return defecto


TOKEN = secreto("KOBO_TOKEN")
ASSET_UID = secreto("KOBO_ASSET_UID")
SERVIDOR = secreto("KOBO_SERVER", "https://kf.kobotoolbox.org").rstrip("/")
MODO_FINAL = ARCHIVO_FINAL.exists()
MODO_DEMO = not MODO_FINAL and not (TOKEN and ASSET_UID)


# ============================================================================
# ETIQUETAS
# ============================================================================
@st.cache_data(show_spinner=False)
def etiquetas_desde_xlsform(ruta):
    """{idioma: {variable: {codigo: etiqueta}}} leyendo el XLSForm."""
    survey = pd.read_excel(ruta, sheet_name="survey")
    choices = pd.read_excel(ruta, sheet_name="choices")
    var_a_lista = {}
    for _, r in survey.iterrows():
        tipo = str(r["type"])
        if tipo.startswith(("select_one ", "select_multiple ")):
            var_a_lista[r["name"]] = tipo.split(" ", 1)[1].strip()
    salida = {}
    for idioma, col in (("es", "label::Español (es)"), ("en", "label::English (en)")):
        col = col if col in choices else "label::Español (es)"
        por_lista = {}
        for _, r in choices.iterrows():
            por_lista.setdefault(r["list_name"], {})[str(r["name"])] = r[col]
        salida[idioma] = {v: por_lista.get(l, {}) for v, l in var_a_lista.items()}
    return salida


@st.cache_data(show_spinner=False)
def etiquetas_unidas():
    """Etiquetas de los dos formularios (RMM tiene prioridad; ENLAZA completa lo que falte)."""
    a, b = etiquetas_desde_xlsform(XLSFORM), etiquetas_desde_xlsform(XLSFORM_ENLAZA)
    return {i: {v: {**b[i].get(v, {}), **a[i].get(v, {})} for v in set(a[i]) | set(b[i])} for i in a}


@st.cache_data(show_spinner="Cargando la base final…")
def datos_finales():
    return pd.read_csv(ARCHIVO_FINAL, dtype=str, keep_default_na=True)


@st.cache_data(ttl=MINUTOS_ACTUALIZACION * 60, show_spinner=False)
def etiquetas_desde_kobo():
    """Igual, pero leyendo el formulario desplegado en Kobo (siempre al día)."""
    r = requests.get(f"{SERVIDOR}/api/v2/assets/{ASSET_UID}/", headers={"Authorization": f"Token {TOKEN}"},
                     params={"format": "json"}, timeout=60)
    r.raise_for_status()
    contenido = r.json()["content"]
    idiomas = [str(t or "") for t in contenido.get("translations", [None])]
    i_en = next((i for i, t in enumerate(idiomas) if "english" in t.lower()), 0)
    i_es = next((i for i, t in enumerate(idiomas) if "espa" in t.lower()), 0)
    var_a_lista = {q["name"]: q["select_from_list_name"]
                   for q in contenido["survey"] if "select_from_list_name" in q and "name" in q}
    salida = {}
    for idioma, i in (("es", i_es), ("en", i_en)):
        por_lista = {}
        for c in contenido.get("choices", []):
            lab = c.get("label", [c["name"]])
            por_lista.setdefault(c["list_name"], {})[c["name"]] = lab[i] if i < len(lab) and lab[i] else lab[0]
        salida[idioma] = {v: por_lista.get(l, {}) for v, l in var_a_lista.items()}
    return salida


# ============================================================================
# DATOS
# ============================================================================
@st.cache_data(ttl=MINUTOS_ACTUALIZACION * 60, show_spinner="Descargando datos de Kobo…")
def datos_desde_kobo():
    url = f"{SERVIDOR}/api/v2/assets/{ASSET_UID}/data/"
    params = {"format": "json", "limit": 1000}
    filas = []
    while url:                                   # Kobo pagina los resultados
        r = requests.get(url, headers={"Authorization": f"Token {TOKEN}"}, params=params, timeout=120)
        r.raise_for_status()
        js = r.json()
        filas.extend(js["results"])
        url, params = js.get("next"), None
    df = pd.json_normalize(filas)
    df.columns = [c.split("/")[-1] for c in df.columns]   # "b_basico/g_datos/sexo" -> "sexo"
    return df.loc[:, ~df.columns.duplicated()]


@st.cache_data(show_spinner=False)
def datos_demo(n=540, semilla=7):
    """Datos inventados con los códigos reales del formulario, solo para probar el tablero."""
    rng = np.random.default_rng(semilla)
    et = etiquetas_desde_xlsform(XLSFORM)["es"]
    dias = ["2026-12-03", "2026-12-04"]
    sede_dia = {"2026-12-03": ("bello", "bello_nueva_jerusalen", "05088"), "2026-12-04": ("medellin", "medellin_villatina", "05001")}
    cods = lambda var, sin=(): [c for c in et.get(var, {}) if c not in sin]
    frec = ["fiebre", "tos", "dolor_cabeza", "dolor_abdominal", "dolor_musculo", "renovacion_formula", "diarrea",
            "erupcion_cutanea", "dolor_articular", "sintomas_urinarios", "dolor_garganta"]
    motivos = cods("motivo_consulta", ("otro",))
    p_mot = np.array([6.0 if m in frec else 1.0 for m in motivos]); p_mot /= p_mot.sum()
    dx_comunes = ["viral_resp", "parasitosis", "gastritis", "hipertension", "diabetes", "itu", "dermatitis", "lumbalgia",
                  "cefalea", "bact_resp", "anemia", "vaginosis", "micotica", "artritis_no_inf", "escabiosis", "eda",
                  "dengue", "malaria", "ansiedad", "dislipidemia", "obesidad", "conjuntivitis", "salud_oral", "sin_patologia"]
    pesos_dx = np.linspace(3, 0.4, len(dx_comunes)); pesos_dx /= pesos_dx.sum()
    labs = ["glucometria", "vih", "sifilis", "hepatitis_b", "embarazo", "uroanalisis", "hemoglobina", "hpylori", "dengue",
            "malaria"]
    p_lab = np.array([6, 3, 3, 2, 2, 2, 2, 1.2, 1.5, 1.5]); p_lab /= p_lab.sum()
    meds = cods("med_tipo", ("otro", "no_entrego"))
    # códigos ficticios del equipo (el tablero nunca muestra nombres)
    por_esp = {e: f"prof_{i}" for i, e in enumerate(["med_emergencia", "med_familiar", "med_interna", "infectologia",
                                                       "dermatologia", "pediatria", "ginecologia"])}
    ecografista, interpretes, registro = "prof_eco", ["int_1", "int_2", "int_3", "int_4"], "reg_1"
    filas = []
    for i in range(n):
        dia = rng.choice(dias, p=[0.52, 0.48])
        muni, sede, divi = sede_dia[dia]
        sexo = "f" if rng.random() < 0.64 else "m"
        edad = int(np.clip(rng.gamma(1.4, 24), 0, 94))
        grupo = ("w" if edad >= 18 else "g") if sexo == "f" else ("m" if edad >= 18 else "b")
        consent = "si" if rng.random() < 0.96 else "no"
        if edad < 7:
            doc = "registro_civil"
        elif edad < 18:
            doc = "ti"
        else:
            doc = rng.choice(["cc", "ppt", "doc_ven", "sin_doc"], p=[0.88, 0.06, 0.04, 0.02])
        clave = f"D-{10_000_000 + i}" if consent == "si" and doc != "sin_doc" else f"F-{divi}-{dia[2:].replace('-', '')}-{i % 999 + 1}"
        prin = rng.choice(["desp", "refu", "migr", "reto", "victima", "acog", "otra", "ninguna"],
                          p=[0.28, 0.02, 0.06, 0.01, 0.13, 0.20, 0.25, 0.05])
        pob = prin + (" victima" if prin == "desp" and rng.random() < 0.5 else "")
        mef = sexo == "f" and 11 <= edad <= 55
        gest = "si" if mef and rng.random() < 0.09 else ("no" if mef else np.nan)
        lact = ("si" if rng.random() < 0.08 else "no") if mef and gest != "si" else np.nan
        pcd = "si" if rng.random() < (0.12 if edad >= 60 else 0.04) else "no"
        base = dict(fecha_actividad=dia, departamento="antioquia", municipio=muni, sede=sede,
                    clave_paciente=clave, divipola=divi)
        filas.append({**base, "tipo_registro": "basico", "cargo": "aux_datos", "registrador": registro, "consentimiento": consent,
                      "tipo_documento": doc, "sexo": sexo, "edad": edad, "grupo": grupo,
                      "pais_origen": "venezuela" if doc in ("ppt", "doc_ven") else "colombia",
                      "residencia": muni if rng.random() < 0.85 else "itagui", "poblacion": pob,
                      "poblacion_principal": prin,
                      "etnia": rng.choice(["ninguna", "afro", "indigena", "rrom", "no_responde"], p=[0.84, 0.1, 0.04, 0.005, 0.015]),
                      "afiliacion": "si" if rng.random() < 0.83 else "no", "gestante": gest, "lactante": lact,
                      "prioridad_atencion": rng.choice(["alta", "media", "baja"], p=[0.04, 0.42, 0.54]),
                      "servicios_previstos": "triaje medicina", "pcd": pcd, "ind_atenciones": 1, "ind_persona": 1})
        # --- consulta médica (todos los pacientes)
        esp = rng.random() < 0.32
        especialidad = " ".join(rng.choice(["med_emergencia", "med_familiar", "med_interna", "infectologia", "dermatologia"],
                                           size=2 if rng.random() < 0.15 else 1, replace=False)) if esp else np.nan
        dxs = list(rng.choice(dx_comunes, size=rng.integers(1, 3), replace=False, p=pesos_dx))
        if gest == "si":
            dxs = ["embarazo"] + dxs[:1]
        lab = " ".join(rng.choice(labs, size=rng.integers(1, 4), replace=False, p=p_lab)) if rng.random() < 0.64 else np.nan
        if gest == "si" and pd.isna(lab):
            lab = "vih sifilis"
        ekg = rng.choice(["normal", "anormal", "no_concluyente"], p=[0.8, 0.15, 0.05]) \
            if edad >= 40 and rng.random() < 0.3 else np.nan
        rad = rng.choice(["ecografia", "rx"]) if rng.random() < 0.03 else np.nan
        pocus_c = (rng.choice(["abdominal", "pelvico", "renal"]) if rng.random() < 0.06 else np.nan) if gest != "si" else np.nan
        pdx = [k for k, v in (("laboratorio", lab), ("pocus", pocus_c), ("radiologia", rad), ("ekg", ekg)) if pd.notna(v)]
        med = " ".join(rng.choice(meds, size=rng.integers(1, 4), replace=False)) if rng.random() < 0.97 else "no_entrego"
        if mef:
            ssr = ["pf_asesoria"] + [s for s, p in (("pf_metodo", 0.10), ("citologia", 0.05), ("its", 0.05)) if rng.random() < p]
            ssr = " ".join(ssr) if rng.random() < 0.92 else "no_aplica"
        elif edad >= 15 and rng.random() < 0.3:
            ssr = rng.choice(["pf_asesoria", "its"])
        else:
            ssr = "no_aplica"
        alarma = ("si" if rng.random() < 0.1 else "no") if gest == "si" else np.nan
        remit = "si" if alarma == "si" or rng.random() < 0.12 else "no"
        CRONICOS = {"hipertension", "diabetes", "dislipidemia", "asma", "epoc", "erc", "epilepsia", "hipotiroidismo",
                    "enfermedad_cronica", "artritis_inf", "depresion", "obesidad"}
        pas = rng.choice(["presento_previo", "entregado_hoy", "tiene_no_trajo", "no_recibio"], p=[0.15, 0.6, 0.1, 0.15]) \
            if CRONICOS & set(dxs) else np.nan
        n_esp = len(str(especialidad).split()) if esp else 1
        n_lab = 0 if pd.isna(lab) else len(lab.split())
        n_ssr = 0 if ssr == "no_aplica" else len(ssr.split())
        esp1 = str(especialidad).split()[0] if esp else rng.choice(list(por_esp) or ["x"])
        filas.append({**base, "tipo_registro": "atencion", "cargo": "interprete", "id_modo": "doc",
                      "profesional": por_esp.get(esp1, rng.choice(list(por_esp.values()) or ["otro_profesional"])),
                      "interprete": rng.choice(interpretes) if rng.random() < 0.9 else "sin_interprete",
                      "estaciones": "especialista" if esp else "medicina", "especialidad": especialidad,
                      "motivo_consulta": " ".join(rng.choice(motivos, size=rng.integers(1, 3), replace=False, p=p_mot)),
                      "pruebas_dx": " ".join(pdx) or "no_realizo",
                      "lab_pruebas": lab, "lab_alterado": np.nan if pd.isna(lab) else ("si" if rng.random() < 0.12 else "no"),
                      "ekg_resultado": ekg, "rad_tipo": rad,
                      "rad_resultado": rng.choice(["normal", "anormal"], p=[0.8, 0.2]) if pd.notna(rad) else np.nan,
 "diagnostico": " ".join(dict.fromkeys(dxs)),
                      "edad_gestacional": int(rng.integers(5, 39)) if gest == "si" else np.nan,
                      "signos_alarma": alarma, "orientacion_materna": ("si" if rng.random() < 0.9 else "no") if gest == "si" else np.nan,
                      "med_tipo": med, "ssr_serv": ssr, "pasaporte_salud": pas,
                      "motivo_no_pasaporte": rng.choice(["sin_existencias", "no_acepto", "dx_por_confirmar", "omision"],
                                                        p=[0.4, 0.2, 0.2, 0.2]) if pas == "no_recibio" else np.nan,
                      "docs_otros_prestadores": ("si" if rng.random() < 0.3 else "no") if pd.notna(pas) else np.nan,
                      "satisfaccion": rng.choice(["muy_bueno", "bueno", "regular", "malo", "no_sabe"], p=[0.78, 0.18, 0.02, 0.005, 0.015]),
                      "pqr": "si" if rng.random() < 0.06 else "no", "remitido": remit,
                      "ref_servicio": rng.choice(["materno", "imagenes", "cronicas", "pediatria", "salud_mental", "rehabilitacion",
                                                  "laboratorio", "urgencias"]) if remit == "si" else np.nan,
                      "ref_prioridad": rng.choice(["urgente", "prioritaria", "ordinaria"], p=[0.1, 0.4, 0.5]) if remit == "si" else np.nan,
                      "ref_proteccion": ("si" if rng.random() < 0.15 else "no") if remit == "si" else np.nan,
                      "n_atenciones": n_esp + n_lab + pd.notna(ekg) + pd.notna(rad) + (med != "no_entrego") + n_ssr})
        if filas[-1]["pqr"] == "si":
            filas[-1]["pqr_tipo"] = rng.choice(["felicitacion", "sugerencia", "queja", "peticion"], p=[0.5, 0.3, 0.15, 0.05])
        filas[-1]["ind_atenciones"] = filas[-1]["n_atenciones"]
        # --- POCUS
        if gest == "si" or pd.notna(pocus_c) or rng.random() < 0.03:
            tipo = "obst_confirmacion" if gest == "si" and rng.random() < 0.6 else (
                "obst_control" if gest == "si" else rng.choice(["abdominal", "pelvico", "renal", "tejidos"]))
            filas.append({**base, "tipo_registro": "atencion", "cargo": "medico", "estaciones": "pocus", "pocus_tipo": tipo,
                          "profesional": ecografista,
                          "pocus_embarazo": "si" if tipo == "obst_confirmacion" else np.nan,
                          "pocus_resultado": rng.choice(["normal", "anormal", "no_concluyente"], p=[0.8, 0.15, 0.05]),
                          "remitido": "no", "n_atenciones": 1, "ind_atenciones": 1})
        # --- Enfermería
        if rng.random() < 0.22:
            proc = " ".join(rng.choice(["curacion", "inyectologia", "nebulizacion", "sutura", "retiro_puntos", "lavado_oido"],
                                       size=rng.integers(1, 3), replace=False, p=[0.3, 0.3, 0.15, 0.1, 0.08, 0.07]))
            essr = "no_aplica" if not mef or rng.random() < 0.5 else rng.choice(["pf_metodo", "condones", "asesoria_its"])
            n_e = len(proc.split()) + (0 if essr == "no_aplica" else 1)
            filas.append({**base, "tipo_registro": "atencion", "cargo": "enfermero", "estaciones": "enfermeria",
                          "profesional": "otro_profesional",
                          "enf_proc": proc, "enf_ssr": essr, "remitido": "no", "n_atenciones": n_e, "ind_atenciones": n_e})
        # --- Eventos de notificación obligatoria
        mapa = {"vih": "vih", "sifilis": "sifilis", "hepatitis_b": "hepb", "dengue": "dengue", "malaria": "malaria"}
        eno = [mapa[x] for x in str(lab).split() if x in mapa]
        if eno:
            prob = {"vih": 0.01, "sifilis": 0.03, "hepb": 0.01, "dengue": 0.08, "malaria": 0.1}
            reg = {**base, "tipo_registro": "atencion", "cargo": "bacteriologo", "estaciones": "eno",
                   "eno_pruebas": " ".join(eno), "n_atenciones": 0, "ind_atenciones": 0}
            for e in eno:
                reg[f"eno_res_{e}"] = "reactivo" if rng.random() < prob[e] else "no_reactivo"
            if any(reg.get(f"eno_res_{e}") == "reactivo" for e in eno):
                reg["eno_notificado"] = "si" if rng.random() < 0.9 else "no"
            filas.append(reg)
    df = pd.DataFrame(filas)
    # en Kobo el triaje no lleva "n_atenciones": se usa ind_atenciones
    return df


# ============================================================================
# ESTILO (CSS)
# ============================================================================
st.markdown(f"""
<style>
  .block-container {{ padding-top: 1.2rem; padding-bottom: 2rem; max-width: 1220px; }}
  header[data-testid="stHeader"] {{ background: transparent; height: 2.2rem; }}

  .mg-header {{ background:linear-gradient(120deg,{NAVY_OSC} 0%,{NAVY} 62%,{TEAL_OSC} 100%); border-radius:10px;
               padding:20px 26px; display:flex; align-items:center; gap:24px; flex-wrap:wrap; margin-bottom:14px;
               box-shadow:0 4px 14px rgba(6,50,79,.18); }}
  .mg-logo {{ background:#fff; border-radius:10px; padding:8px 14px; display:flex; align-items:center; }}
  .mg-logo img {{ height:56px; }}
  .mg-htext {{ flex:1; min-width:260px; color:#fff; }}
  .mg-htext .k {{ color:#B9C8EA; font-size:0.78rem; font-weight:700; letter-spacing:.14em; text-transform:uppercase; }}
  .mg-htext h1 {{ color:#fff; font-size:1.75rem; margin:2px 0 0 0; padding:0; line-height:1.2; font-weight:700; }}
  .mg-htext p {{ color:#D3E2EE; margin:5px 0 0 0; font-size:0.9rem; }}
  .mg-badges {{ display:flex; flex-direction:column; gap:6px; }}
  .mg-badge {{ background:rgba(255,255,255,.14); border:1px solid rgba(255,255,255,.28); color:#fff; font-size:0.74rem;
               padding:3px 10px; border-radius:20px; text-align:center; }}

  .mg-sec {{ background:{NAVY}; color:#fff; font-weight:700; letter-spacing:.05em; font-size:0.93rem;
            padding:9px 16px; margin:30px 0 14px 0; border-radius:6px; text-transform:uppercase; }}
  .mg-sec.teal {{ background:{TEAL}; }}
  .mg-sec.mini {{ font-size:0.82rem; padding:6px 14px; margin-top:18px; }}
  .mg-sub {{ color:{NAVY}; font-weight:700; font-size:0.8rem; letter-spacing:.05em; text-transform:uppercase; margin:10px 0 8px 0; }}

  .mg-kpis {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(122px,1fr)); gap:10px; margin:6px 0 12px 0; }}
  .mg-kpi {{ background:#F6F9FC; border:1px solid #E0E7EF; border-radius:10px; padding:13px 8px; text-align:center; }}
  .mg-kpi .v {{ font-size:1.7rem; font-weight:700; color:{NAVY}; line-height:1.1; }}
  .mg-kpi .l {{ font-size:0.77rem; color:#566273; margin-top:4px; }}
  .mg-kpi.first {{ background:{NAVY}; border-color:{NAVY}; }}
  .mg-kpi.first .v, .mg-kpi.first .l {{ color:#fff; }}
  .mg-kpis.teal .v {{ color:{TEAL_OSC}; }}
  .mg-kpis.teal .mg-kpi.first {{ background:{TEAL}; border-color:{TEAL}; }}
  .mg-kpis.teal .mg-kpi.first .v {{ color:#fff; }}

  .mg-bar {{ display:grid; grid-template-columns:minmax(0,1.4fr) minmax(50px,1fr) 44px; align-items:center;
            gap:10px; font-size:0.85rem; color:#1F2430; margin:3px 0; }}
  .mg-bar .lb {{ white-space:nowrap; overflow:hidden; text-overflow:ellipsis; min-width:0; }}
  .mg-bars {{ padding-right:6px; }}
  .mg-bar .t {{ background:#EDF1F5; border-radius:6px; height:12px; overflow:hidden; }}
  .mg-bar .f {{ background:{NAVY}; height:12px; border-radius:6px; }}
  .mg-bar .n {{ text-align:right; font-weight:700; color:{NAVY}; }}
  .mg-bars.teal .f {{ background:{TEAL}; }}
  .mg-bars.teal .n {{ color:{TEAL_OSC}; }}

  .mg-goal {{ background:#fff; border:1px solid #E0E7EF; border-radius:10px; padding:12px 16px; margin:8px 0; }}
  .mg-goal .h {{ display:flex; justify-content:space-between; font-size:0.86rem; color:#1F2430; }}
  .mg-goal .h b {{ color:{NAVY}; }}
  .mg-goal .t {{ background:#EDF1F5; border-radius:8px; height:14px; overflow:hidden; margin-top:7px; }}
  .mg-goal .f {{ height:14px; border-radius:8px; background:linear-gradient(90deg,{TEAL} 0%,{NAVY} 100%); }}
  .mg-goal .s {{ font-size:0.74rem; color:#6A7584; margin-top:4px; }}

  .mg-note {{ font-size:0.8rem; color:#566273; font-style:italic; margin-top:6px; }}
  .mg-alert {{ background:#FFF7E3; border-left:5px solid {AMBAR}; padding:14px 18px; margin:14px 0;
              font-size:0.88rem; color:#2A2A2A; border-radius:4px; }}
  .mg-alert b.t {{ color:#8A6100; }}
  .mg-info {{ background:#EEF3F9; border-left:5px solid {NAVY}; padding:12px 18px; margin:12px 0; font-size:0.88rem;
             color:#2A2A2A; border-radius:4px; }}
  .mg-teal {{ background:#E9F6F7; border-left:5px solid {TEAL}; padding:12px 18px; margin:12px 0; font-size:0.86rem;
             color:#1F3F44; border-radius:4px; }}
  .mg-banner {{ background:#F1F6FA; border:1px solid #DCE6EF; color:{NAVY}; border-radius:10px; padding:11px 16px;
               margin:0 0 6px 0; font-size:0.88rem; }}
  .mg-chip {{ display:inline-block; background:#fff; color:{NAVY}; border:1px solid #BFD3E4; font-size:0.74rem;
             font-weight:700; padding:2px 9px; margin:6px 6px 0 0; border-radius:20px; }}

  table.mg {{ width:100%; border-collapse:collapse; font-size:0.85rem; color:#1F2430; }}
  table.mg th {{ background:{NAVY}; color:#fff; text-align:left; padding:7px 10px; font-weight:600; }}
  table.mg td {{ padding:7px 10px; border-bottom:1px solid #E4E8ED; }}
  table.mg tr:nth-child(even) td {{ background:#F6F9FC; }}
  table.mg tr.tot td {{ font-weight:700; border-top:2px solid {NAVY}; }}
  table.mg.teal th {{ background:{TEAL}; }}
  .pill {{ display:inline-block; color:#fff; font-size:0.72rem; font-weight:700; padding:2px 9px; border-radius:20px; }}
  .pill.rojo {{ background:{ROJO}; }} .pill.ambar {{ background:{AMBAR}; }} .pill.azul {{ background:{AZUL}; }}
  .pill.teal {{ background:{TEAL}; }} .pill.verde {{ background:{VERDE}; }}

  .mg-footer {{ background:{NAVY_OSC}; color:#C9D8E6; font-size:0.78rem; padding:12px 20px; margin-top:30px;
               display:flex; justify-content:space-between; flex-wrap:wrap; gap:8px; border-radius:8px; }}

  @media print {{
    @page {{ size: A4; margin: 10mm; }}
    * {{ -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }}
    section[data-testid="stSidebar"], header[data-testid="stHeader"], [data-testid="stToolbar"],
    [data-testid="stStatusWidget"], [data-testid="stDecoration"], [data-testid="collapsedControl"],
    [data-testid="stSidebarCollapsedControl"], .stAlert, iframe {{ display: none !important; }}
    html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"], .main,
    [data-testid="stMainBlockContainer"], .block-container {{
      overflow: visible !important; height: auto !important; position: static !important; }}
    .block-container {{ max-width: 100% !important; padding: 0 !important; }}
    .mg-sec {{ break-after: avoid; page-break-after: avoid; }}
    .mg-kpis, .mg-bar, .mg-goal, table.mg tr, .mg-alert, .mg-info, .mg-teal, .js-plotly-plot {{
      break-inside: avoid; page-break-inside: avoid; }}
    [data-testid="stHorizontalBlock"] {{ break-inside: avoid; page-break-inside: avoid; }}
  }}
</style>
""", unsafe_allow_html=True)


# ============================================================================
# COMPONENTES
# ============================================================================
def esc(x):
    return html.escape(str(x))


def seccion(titulo, color=""):
    st.markdown(f"<div class='mg-sec {color}'>■ {esc(titulo)}</div>", unsafe_allow_html=True)


def subseccion(titulo, color=""):
    st.markdown(f"<div class='mg-sec mini {color}'>▸ {esc(titulo)}</div>", unsafe_allow_html=True)


def subtitulo(t):
    st.markdown(f"<div class='mg-sub'>{esc(t)}</div>", unsafe_allow_html=True)


def kpis(items, clase="", primero=0):
    cel = "".join(f"<div class='mg-kpi{' first' if i < int(primero) else ''}'><div class='v'>{esc(v)}</div>"
                  f"<div class='l'>{esc(l)}</div></div>" for i, (v, l) in enumerate(items))
    st.markdown(f"<div class='mg-kpis {clase}'>{cel}</div>", unsafe_allow_html=True)


def barras_html(d, clase="", vacio="—"):
    """d: DataFrame con columnas categoria, n (ya ordenado)."""
    if d is None or d.empty or d["n"].sum() == 0:
        st.markdown(f"<div class='mg-note'>{esc(vacio)}</div>", unsafe_allow_html=True)
        return
    mx = max(d["n"].max(), 1)
    filas = "".join(
        f"<div class='mg-bar'><div class='lb' title='{esc(c)}'>{esc(c)}</div><div class='t'>"
        f"<div class='f' style='width:{100 * n / mx:.1f}%'></div></div><div class='n'>{int(n)}</div></div>"
        for c, n in zip(d["categoria"], d["n"]))
    st.markdown(f"<div class='mg-bars {clase}'>{filas}</div>", unsafe_allow_html=True)


def meta(titulo, valor, objetivo, detalle=""):
    if not objetivo:
        return
    p = min(valor / objetivo, 1)
    st.markdown(f"<div class='mg-goal'><div class='h'><span>{esc(titulo)}</span>"
                f"<span><b>{valor:,}</b> / {objetivo:,} · <b>{valor / objetivo:.1%}</b></span></div>"
                f"<div class='t'><div class='f' style='width:{100 * p:.1f}%'></div></div>"
                f"<div class='s'>{esc(detalle)}</div></div>".replace(",", "."), unsafe_allow_html=True)


def nota(texto, clase="mg-note"):
    st.markdown(f"<div class='{clase}'>{texto}</div>", unsafe_allow_html=True)


def tabla(cabecera, filas, total=None, crudo=(), clase=""):
    th = "".join(f"<th>{esc(c)}</th>" for c in cabecera)

    def celda(i, c):
        return f"<td>{c if i in crudo else esc(c)}</td>"
    tr = "".join("<tr>" + "".join(celda(i, c) for i, c in enumerate(f)) + "</tr>" for f in filas)
    if total:
        tr += "<tr class='tot'>" + "".join(f"<td>{esc(c)}</td>" for c in total) + "</tr>"
    st.markdown(f"<table class='mg {clase}'><tr>{th}</tr>{tr}</table>", unsafe_allow_html=True)


def pill(texto, color):
    return f"<span class='pill {color}'>{esc(texto)}</span>"


def dona(etiquetas, valores, colores):
    total = sum(valores) or 1
    leyenda = [f"{e} ({v}) — {v / total:.0%}" for e, v in zip(etiquetas, valores)]
    fig = go.Figure(go.Pie(labels=leyenda, values=valores, hole=0.64, sort=False, direction="clockwise",
                           marker=dict(colors=colores[:len(valores)], line=dict(color="#fff", width=2)),
                           textinfo="none", hovertemplate="%{label}<extra></extra>"))
    fig.update_layout(height=220, margin=dict(l=0, r=0, t=6, b=6), showlegend=False, paper_bgcolor="rgba(0,0,0,0)",
                      annotations=[dict(text=f"<b>{int(sum(valores))}</b>", x=0.5, y=0.5, showarrow=False,
                                        font=dict(size=22, color=NAVY))])
    izq, der = st.columns([1, 1.15], vertical_alignment="center")
    with izq:
        st.session_state["_n_dona"] = st.session_state.get("_n_dona", 0) + 1
        st.plotly_chart(fig, width="stretch", config={"displayModeBar": False}, key=f"dona_{st.session_state['_n_dona']}")
    with der:
        items = "".join(
            f"<div style='display:flex;align-items:center;gap:8px;margin:5px 0;font-size:0.85rem;color:#1F2430'>"
            f"<span style='width:12px;height:12px;flex:none;background:{c};border-radius:3px'></span>{esc(l)}</div>"
            for l, c in zip(leyenda, colores))
        st.markdown(items, unsafe_allow_html=True)


def tendencia(serie_x, series, colores, alto=250):
    """Barras agrupadas por día (personas y atenciones)."""
    fig = go.Figure()
    for (nombre, y), c in zip(series, colores):
        fig.add_bar(x=serie_x, y=y, name=nombre, marker_color=c, text=y, textposition="outside")
    fig.update_layout(height=alto, margin=dict(l=0, r=0, t=20, b=0), barmode="group", paper_bgcolor="rgba(0,0,0,0)",
                      plot_bgcolor="rgba(0,0,0,0)", legend=dict(orientation="h", y=1.15, x=0),
                      yaxis=dict(showgrid=True, gridcolor="#EDF1F5"), font=dict(size=12, color="#1F2430"))
    st.session_state["_n_dona"] = st.session_state.get("_n_dona", 0) + 1
    st.plotly_chart(fig, width="stretch", config={"displayModeBar": False}, key=f"tend_{st.session_state['_n_dona']}")


def pct(a, b, dec=0):
    return f"{a / b:.{dec}%}" if b else "—"


def miles(x):
    return f"{int(x):,}".replace(",", ".")


# ============================================================================
# BARRA LATERAL
# ============================================================================
with st.sidebar:
    idioma = st.radio("Idioma / Language", ["es", "en"], horizontal=True, index=["es", "en"].index(IDIOMA_INICIAL),
                      format_func=lambda x: "Español" if x == "es" else "English")
L = (lambda es, en: es) if idioma == "es" else (lambda es, en: en)

with st.sidebar:
    if MODO_FINAL:
        st.caption(L(f"**Informe final.** Base cerrada el {FECHA_CIERRE}: Remedios (ENLAZA) + Bello y Medellín (RMM).",
                     f"**Final report.** Database closed on {FECHA_CIERRE}: Remedios (ENLAZA) + Bello and Medellín (RMM)."))
    else:
        if st.button(L("🔄 Actualizar ahora", "🔄 Refresh now")):
            st.cache_data.clear()
            st.rerun()
        st.caption(L(f"La página se actualiza sola cada {MINUTOS_ACTUALIZACION} min.",
                     f"The page refreshes automatically every {MINUTOS_ACTUALIZACION} min.") + "  \n" +
                   L("Última actualización: ", "Last update: ") +
                   f"{datetime.now(ZoneInfo('America/Bogota')):%d/%m/%Y %H:%M} " + L("(hora Colombia)", "(Colombia time)"))

st.session_state["ultimo_refresco"] = time.time()
st.session_state["_n_dona"] = 0


@st.fragment(run_every=60)
def _vigilante_refresco():
    if time.time() - st.session_state.get("ultimo_refresco", time.time()) >= MINUTOS_ACTUALIZACION * 60:
        st.cache_data.clear()
        st.rerun()


if not MODO_FINAL:
    _vigilante_refresco()

with st.sidebar:
    st.divider()
    _boton = f"""
      <button onclick="window.parent.print()" style="width:100%;padding:9px 12px;border:none;border-radius:8px;
        background:{NAVY};color:#fff;font:600 14px 'Source Sans Pro',sans-serif;cursor:pointer;">
        📄 {L('Descargar PDF', 'Download PDF')}</button>"""
    if hasattr(st, "iframe"):
        st.iframe(_boton, height=48)
    else:
        components.html(_boton, height=48)
    st.caption(L("Se abre la ventana de impresión: elige **Guardar como PDF** como destino.",
                 "The print dialog will open: choose **Save as PDF** as the destination."))

# ============================================================================
# CARGA Y PREPARACIÓN
# ============================================================================
try:
    if MODO_FINAL:
        df = datos_finales()
        ET = etiquetas_unidas()[idioma]
    elif MODO_DEMO:
        df = datos_demo()
        ET = etiquetas_desde_xlsform(XLSFORM)[idioma]
    else:
        df = datos_desde_kobo()
        ET = etiquetas_desde_kobo()[idioma]
except requests.HTTPError as e:
    st.error(L(f"Kobo respondió con un error ({e.response.status_code}). Revisa el token, el UID del formulario y el servidor.",
               f"Kobo returned an error ({e.response.status_code}). Check the token, form UID and server."))
    st.stop()
except requests.RequestException:
    st.error(L("No se pudo conectar con Kobo. Revisa la conexión a internet o el servidor y pulsa «Actualizar ahora».",
               "Could not connect to Kobo. Check the internet connection or server and press “Refresh now”."))
    st.stop()

COLS = ["registrador", "profesional", "interprete", "fecha_actividad", "municipio", "sede", "tipo_registro", "clave_paciente", "sexo", "edad", "grupo", "pcd",
        "poblacion", "poblacion_principal", "etnia", "pais_origen", "afiliacion", "gestante", "lactante",
        "prioridad_atencion", "tipo_documento", "estaciones", "especialidad", "motivo_consulta", "diagnostico",
        "pruebas_dx", "lab_pruebas", "lab_alterado", "rad_tipo", "rad_resultado", "ekg_resultado", "med_tipo", "ssr_serv", "enf_proc", "enf_ssr", "pocus_tipo",
        "pocus_embarazo", "pocus_resultado", "edad_gestacional", "signos_alarma", "orientacion_materna", "satisfaccion",
        "pqr", "pqr_tipo", "remitido", "ref_servicio", "ref_prioridad", "ref_proteccion", "eno_pruebas", "eno_notificado",
        "ind_atenciones", "odo_proc", "psi_atencion", "fis_atencion", "nut_clasificacion", "vac_n", "edu_temas",
        "pasaporte_salud", "motivo_no_pasaporte", "docs_otros_prestadores"] + \
       [f"eno_res_{c}" for c, _, _ in ENO]
for c in COLS:
    if c not in df:
        df[c] = np.nan
SIN_ENVIOS = df.empty
df["fecha_actividad"] = pd.to_datetime(df["fecha_actividad"], errors="coerce")
for c in ("edad", "edad_gestacional", "ind_atenciones", "vac_n"):
    df[c] = pd.to_numeric(df[c], errors="coerce")
# La clave del paciente puede contener el número de documento: se reemplaza por un código cifrado
df["clave_paciente"] = df["clave_paciente"].fillna("").astype(str).map(
    lambda x: hashlib.sha256(x.encode()).hexdigest()[:12] if x else "")
df = df.drop(columns=[c for c in COLUMNAS_SENSIBLES if c in df], errors="ignore")


ALIAS = {"poblacion_principal": "poblacion"}   # variables calculadas que usan la lista de otra


def etq(var, codigo):
    if codigo in NOMBRES_FIJOS.get(var, {}):
        return NOMBRES_FIJOS[var][codigo]
    t = str(ET.get(ALIAS.get(var, var), {}).get(codigo, codigo))
    m = re.match(r"^(?:Medicamentos recetados|Prescribed medications?)\s*\((.*)\)\s*$", t, re.I)
    return m.group(1)[:1].upper() + m.group(1)[1:] if m else t


def conteo(d, var, multiple=False, orden=None, top=None, incluir_cero=False, excluir=()):
    if var not in d or d.empty:
        return pd.DataFrame(columns=["categoria", "n"])
    s = d[var].dropna().astype(str)
    s = s[s.str.strip() != ""]
    if multiple:
        s = s.str.split().explode()
    s = s[~s.isin(excluir)]
    vc = s.value_counts()
    if orden is not None:
        cods = [c for c in orden if (incluir_cero or c in vc.index) and c not in excluir]
        vc = vc.reindex(cods).fillna(0)
    out = pd.DataFrame({"categoria": [etq(var, c) for c in vc.index], "n": vc.values.astype(int)})
    return out.head(top) if top else out


def tiene(d, var, codigo):
    if var not in d:
        return pd.Series(False, index=d.index)
    return d[var].fillna("").astype(str).str.split().map(lambda x: codigo in x)


def n_items(d, var, excluir=()):
    """Número de opciones marcadas por fila (sin contar 'no se realizó' y similares)."""
    return d[var].fillna("").astype(str).str.split().map(lambda x: len([i for i in x if i not in excluir]))


# ============================================================================
# FILTROS
# ============================================================================
with st.sidebar:
    st.header(L("Filtros", "Filters"))
    munis = sorted(df["municipio"].dropna().unique(), key=lambda c: etq("municipio", c))
    sel_mun = st.multiselect(L("Municipio", "Municipality"), munis, default=munis, format_func=lambda c: etq("municipio", c))
    sedes = sorted(df.loc[df["municipio"].isin(sel_mun), "sede"].dropna().unique())
    sel_sede = st.multiselect(L("Sede de la brigada", "Brigade site"), sedes, default=sedes, format_func=lambda c: etq("sede", c))
    dias = sorted(df["fecha_actividad"].dropna().dt.date.unique())
    sel_dias = st.multiselect(L("Día de la brigada", "Brigade day"), dias, default=dias, format_func=lambda d: f"{d:%d/%m/%Y}")

f = df[(df["municipio"].isin(sel_mun) | df["municipio"].isna()) & (df["sede"].isin(sel_sede) | df["sede"].isna())
       & (df["fecha_actividad"].dt.date.isin(sel_dias) | df["fecha_actividad"].isna())].copy()

# --- Pacientes (registro básico) y atenciones (registros clínicos), unidos por la clave del paciente
P = f[f["tipo_registro"] == "basico"].sort_values("fecha_actividad").drop_duplicates("clave_paciente")
A = f[f["tipo_registro"] == "atencion"].copy()
demo_cols = ["clave_paciente", "sexo", "edad", "grupo", "pcd", "gestante", "lactante", "poblacion_principal"]
A = A.drop(columns=[c for c in demo_cols if c != "clave_paciente"], errors="ignore").merge(
    P[demo_cols], on="clave_paciente", how="left")
N = len(P)

# ============================================================================
# CONTROL DE CALIDAD (barra lateral; no sale en el PDF)
# ============================================================================
with st.sidebar:
    with st.expander(L("🔎 Control de calidad de datos", "🔎 Data quality checks")):
        claves_p = set(P["clave_paciente"])
        claves_a = set(A["clave_paciente"])
        a_sin_b = int((~A["clave_paciente"].isin(claves_p)).sum())
        p_sin_a = int((~P["clave_paciente"].isin(claves_a)).sum())
        dup = int(f[f["tipo_registro"] == "basico"].duplicated("clave_paciente").sum())
        eno_sin_notif = int(((A[[f"eno_res_{c}" for c, _, _ in ENO]] == "reactivo").any(axis=1)
                             & (A["eno_notificado"] != "si")).sum())
        lineas = [
            L(f"**{a_sin_b}** registros clínicos sin registro básico (¿documento o ficha mal digitados?).",
              f"**{a_sin_b}** clinical records without a basic registration (ID or ticket typed wrong?)."),
            L(f"**{p_sin_a}** pacientes registrados sin ninguna atención clínica.",
              f"**{p_sin_a}** registered patients without any clinical record."),
            L(f"**{dup}** registros básicos duplicados del mismo paciente.",
              f"**{dup}** duplicate basic registrations for the same patient."),
            L(f"**{eno_sin_notif}** resultados reactivos de SIVIGILA sin notificación confirmada.",
              f"**{eno_sin_notif}** reactive SIVIGILA results without confirmed notification."),
        ]
        st.markdown("\n".join(f"- {x}" for x in lineas))
        st.caption(L("Se corrigen en Kobo (Datos → editar el envío); el tablero se ajusta solo.",
                     "Fix them in Kobo (Data → edit submission); the dashboard updates itself."))

# ============================================================================
# ENCABEZADO
# ============================================================================
logo_html = ""
if LOGOS.exists():
    b64 = base64.b64encode(LOGOS.read_bytes()).decode()
    logo_html = f"<div class='mg-logo'><img src='data:image/png;base64,{b64}' alt='MedGlobal'></div>"
MESES = {"es": ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"],
         "en": ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]}


def fecha_corta(d):
    m = MESES[idioma][d.month - 1]
    return f"{d.day} {m}" if idioma == "es" else f"{m} {d.day}"


fechas = f["fecha_actividad"].dropna()
rango, n_dias = "", fechas.dt.date.nunique()
if not fechas.empty:
    a, b = fechas.min(), fechas.max()
    rango = f"{fecha_corta(a)}, {a.year}" if a.date() == b.date() else f"{fecha_corta(a)}–{fecha_corta(b)}, {b.year}"
lugares = ", ".join(etq("municipio", m) for m in f.groupby("municipio")["fecha_actividad"].min().sort_values().index) or "—"
st.markdown(f"""
<div class='mg-header'>
  {logo_html}
  <div class='mg-htext'>
    <div class='k'>{L('MedGlobal · Brigadas de salud en Antioquia · ENLAZA y RMM', 'MedGlobal · Health brigades in Antioquia · ENLAZA and RMM') if MODO_FINAL else L('MedGlobal · Misiones Médicas de Resiliencia (RMM)', 'MedGlobal · Resiliency Medical Missions (RMM)')}</div>
    <h1>{L('Brigadas de Salud · Remedios, Bello y Medellín', 'Health Brigades · Remedios, Bello and Medellín') if MODO_FINAL else L('Brigada de Salud · Medellín y Bello', 'Health Brigade · Medellín and Bello')}</h1>
    <p>{L('Informe final de la semana', 'Final weekly report') if MODO_FINAL else L('Tablero de monitoreo en tiempo real', 'Real-time monitoring dashboard')}
       {("· " + esc(lugares) + " · " + esc(rango)) if rango else ""}</p>
  </div>
  <div class='mg-badges'>
    <span class='mg-badge'>{L('Datos finales · cierre ' + FECHA_CIERRE, 'Final data · closed ' + FECHA_CIERRE) if MODO_FINAL else L('Datos en vivo · Kobo', 'Live data · Kobo')}</span>
    <span class='mg-badge'>{L('Versión pública' if VERSION_PUBLICA else 'Confidencial · Uso interno', 'Public version' if VERSION_PUBLICA else 'Confidential · Internal use')}</span>
  </div>
</div>""", unsafe_allow_html=True)

if MODO_DEMO:
    st.warning(L("**Modo demo:** datos inventados. Conecta Kobo para ver datos reales.",
                 "**Demo mode:** simulated data. Connect Kobo to see real data."))
if SIN_ENVIOS:
    st.success(L("✅ La conexión con Kobo funciona.", "✅ The connection to Kobo works."))
    st.info(L("El formulario todavía no tiene envíos. Apenas lleguen los primeros registros aparecerán aquí "
              "(pulsa «🔄 Actualizar ahora» en la barra izquierda).",
              "The form has no submissions yet. The first records will appear here as soon as they arrive "
              "(press “🔄 Refresh now” in the left sidebar)."))
    st.stop()
if N == 0:
    if f.empty:
        st.warning(L(f"Kobo tiene {len(df)} envío(s), pero ninguno coincide con los filtros seleccionados (municipio, sede, día). "
                     "Revisa los filtros de la barra izquierda.",
                     f"Kobo has {len(df)} submission(s), but none match the selected filters (municipality, site, day)."))
    else:
        st.warning(L(f"Hay {len(f)} registro(s) de atención, pero ningún **registro básico** del paciente. El tablero cuenta pacientes "
                     "a partir del registro básico: haz primero el registro básico y luego la atención con el mismo documento o ficha.",
                     f"There are {len(f)} clinical record(s) but no **basic registration**. Patients are counted from the basic "
                     "registration: complete it first, then the clinical record with the same ID or ticket."))
    st.stop()

primer_dia = f.groupby("sede")["fecha_actividad"].min().sort_values()
chips = "".join(f"<span class='mg-chip'>{esc(etq('sede', s))} · {fecha_corta(d)}</span>" for s, d in primer_dia.items() if pd.notna(d))
st.markdown(f"<div class='mg-banner'><b>{L('REPORTE CONSOLIDADO', 'CONSOLIDATED REPORT')}</b> — {n_dias} "
            f"{L('día(s) de brigada', 'brigade day(s)')} · {miles(N)} {L('pacientes', 'patients')} · "
            f"{f['sede'].nunique()} {L('sede(s)', 'site(s)')}<br>{chips}</div>", unsafe_allow_html=True)

# ============================================================================
# CÁLCULOS
# ============================================================================
mujeres = int((P["sexo"] == "f").sum()); hombres = int((P["sexo"] == "m").sum())
menores18 = int((P["edad"] < 18).sum()); menores5 = int((P["edad"] < 5).sum())
adultos = int(P["edad"].between(18, 59).sum()); mayores60 = int((P["edad"] >= 60).sum())
con_disc = int((P["pcd"] == "si").sum())
migrantes = int(P["poblacion"].fillna("").str.split().map(lambda x: bool({"migr", "refu"} & set(x))).sum())
desplazados = int(tiene(P, "poblacion", "desp").sum())
victimas = int(tiene(P, "poblacion", "victima").sum())
etnicos = int(P["etnia"].isin(["indigena", "afro", "rrom"]).sum())

consulta = A[tiene(A, "estaciones", "medicina") | tiene(A, "estaciones", "especialista")]
n_consultas = len(consulta)

# --- Atenciones por tipo (cada opción marcada = 1 atención, igual que en el formulario)
NO = ("no_realizo", "no_entrego", "no_aplica")
TIPOS = [
    ("triaje", L("Valoración clínica inicial (triaje)", "Initial clinical assessment (triage)"), pd.Series([1] * N)),
    ("medicina", L("Consulta de medicina general", "General medicine consultation"), tiene(A, "estaciones", "medicina").astype(int)),
    ("especialista", L("Consulta especializada", "Specialist consultation"),
     np.where(tiene(A, "estaciones", "especialista"), n_items(A, "especialidad").clip(lower=1), 0)),
    ("lab", L("Pruebas de laboratorio", "Laboratory tests"), n_items(A, "lab_pruebas", NO)),
    ("ekg", L("Electrocardiograma", "Electrocardiogram"), (A["ekg_resultado"].notna() & ~A["ekg_resultado"].isin(NO)).astype(int)),
    ("med", L("Entrega de medicamentos", "Medication dispensing"), (A["med_tipo"].notna() & ~tiene(A, "med_tipo", "no_entrego")).astype(int)),
    ("ssr", L("Salud sexual y reproductiva (consulta)", "Sexual & reproductive health (consultation)"), n_items(A, "ssr_serv", NO)),
    ("enf", L("Enfermería y procedimientos", "Nursing and procedures"), n_items(A, "enf_proc") + n_items(A, "enf_ssr", NO)),
    ("pocus", L("Ecografía en el punto de atención (POCUS)", "Point-of-care ultrasound (POCUS)"), A["pocus_tipo"].notna().astype(int)),
    ("rad", L("Radiología e imágenes", "Radiology and imaging"), n_items(A, "rad_tipo")),
    ("odo", L("Odontología", "Dentistry"), n_items(A, "odo_proc")),
    ("psi", L("Psicología y salud mental", "Psychology and mental health"), n_items(A, "psi_atencion")),
    ("nut", L("Nutrición", "Nutrition"), tiene(A, "estaciones", "nutricion").astype(int)),
    ("fis", L("Fisioterapia", "Physiotherapy"), n_items(A, "fis_atencion")),
    ("vac", L("Vacunación", "Vaccination"), A["vac_n"].fillna(0)),
    ("edu", L("Educación y consejería", "Health education"), tiene(A, "estaciones", "educacion").astype(int)),
]
atenciones_df = pd.DataFrame({"categoria": [t for _, t, _ in TIPOS], "n": [int(np.sum(v)) for _, _, v in TIPOS]})
atenciones_df = atenciones_df[atenciones_df["n"] > 0].sort_values("n", ascending=False)
total_atenciones = int(atenciones_df["n"].sum())
# Atenciones por paciente
A["_aten"] = sum(np.asarray(v) for k, _, v in TIPOS if k != "triaje")
por_paciente = (A.groupby("clave_paciente")["_aten"].sum().reindex(P["clave_paciente"]).fillna(0) + 1).astype(int)
# Promedio por paciente: solo pacientes con registro básico (los registros clínicos sin registro básico se ven en
# «Control de calidad»; sí suman al total de atenciones porque son servicios prestados)
prom_atenciones = float(por_paciente.mean()) if N else 0

remitidos_p = A.loc[A["remitido"] == "si", "clave_paciente"].nunique()
remisiones = int((A["remitido"] == "si").sum())
ruta_hi = int((A["ref_proteccion"] == "si").sum())

dx = conteo(A, "diagnostico", multiple=True)
dx_esp = dx[dx["categoria"] != etq("diagnostico", "otro")]
mot = conteo(A, "motivo_consulta", multiple=True)
mot_esp = mot[mot["categoria"] != etq("motivo_consulta", "otro")]
total_dx = int(dx["n"].sum()) if not dx.empty else 0

con_med = int((consulta["med_tipo"].notna() & ~tiene(consulta, "med_tipo", "no_entrego")).sum())
con_lab = int((n_items(consulta, "lab_pruebas", NO) > 0).sum())
n_pruebas = int(n_items(consulta, "lab_pruebas", NO).sum())
lab_alt = int((consulta["lab_alterado"] == "si").sum())
ekg_n = int((consulta["ekg_resultado"].notna() & ~consulta["ekg_resultado"].isin(NO)).sum())
ekg_anormal = int((consulta["ekg_resultado"] == "anormal").sum())
pocus_reg = A[A["pocus_tipo"].notna()]
rad_n = int(n_items(consulta, "rad_tipo").sum())
con_pdx = int((n_items(consulta, "pruebas_dx", NO) > 0).sum())

# --- Pasaporte de Salud (pacientes con condición crónica)
PAS_ORDEN = ["entregado_hoy", "presento_previo", "tiene_no_trajo", "no_recibio"]
PAS_CORTO = {"entregado_hoy": L("Lo recibió en la brigada (primera vez)", "Received it at the brigade (first time)"),
             "presento_previo": L("Presentó su pasaporte", "Showed their passport"),
             "tiene_no_trajo": L("Lo tiene, pero no lo trajo", "Has it but did not bring it"),
             "no_recibio": L("No lo tiene y no lo recibió", "Does not have it and did not receive it")}
pas_reg = A[A["pasaporte_salud"].notna() & (A["pasaporte_salud"].astype(str) != "")].copy()
pas_reg["_ord"] = pas_reg["pasaporte_salud"].map({c: i for i, c in enumerate(PAS_ORDEN)}).fillna(9)
pas_pac = pas_reg.sort_values("_ord").drop_duplicates("clave_paciente")
n_cron = len(pas_pac)
pas_n = {c: int((pas_pac["pasaporte_salud"] == c).sum()) for c in PAS_ORDEN}
con_pas = pas_n["entregado_hoy"] + pas_n["presento_previo"] + pas_n["tiene_no_trajo"]
docs_otros = int((pas_pac["docs_otros_prestadores"] == "si").sum())

cal = A["satisfaccion"]
cal_resp = int(cal.notna().sum())
muy_bueno, bueno = int((cal == "muy_bueno").sum()), int((cal == "bueno").sum())
negativos = int(cal.isin(["regular", "malo"]).sum())
pqr_n = int((A["pqr"] == "si").sum())

# --- SSR
mef = P[(P["sexo"] == "f") & P["edad"].between(11, 55)]
gestantes = int((P["gestante"] == "si").sum())
lactantes = int((P["lactante"] == "si").sum())
# Servicios de SSR = consulta + enfermería + tamizajes de laboratorio (VIH, sífilis, hepatitis B, embarazo)
LAB_SSR = {"vih": "lab_vih", "sifilis": "lab_sifilis", "hepatitis_b": "lab_hepb", "embarazo": "lab_embarazo"}
lab_ssr = A["lab_pruebas"].fillna("").astype(str).str.split().map(lambda x: " ".join(LAB_SSR[i] for i in x if i in LAB_SSR))
ssr_todo = pd.concat([A["ssr_serv"], A["enf_ssr"], lab_ssr]).dropna().astype(str).str.split().explode()
ssr_todo = ssr_todo[~ssr_todo.isin(NO) & (ssr_todo != "")]
con_ssr = A.loc[(n_items(A, "ssr_serv", NO) + n_items(A, "enf_ssr", NO) + lab_ssr.str.split().map(len)) > 0, "clave_paciente"]
mujeres_ssr = int(P[(P["sexo"] == "f") & P["clave_paciente"].isin(con_ssr)].shape[0])
mef_ssr = int(mef["clave_paciente"].isin(con_ssr).sum())
pf = A.loc[tiene(A, "ssr_serv", "pf_asesoria") | tiene(A, "enf_ssr", "pf_asesoria"), "clave_paciente"].nunique()
mef_pf = int(mef["clave_paciente"].isin(
    A.loc[tiene(A, "ssr_serv", "pf_asesoria") | tiene(A, "enf_ssr", "pf_asesoria"), "clave_paciente"]).sum())
metodo = int((tiene(A, "ssr_serv", "pf_metodo") | tiene(A, "enf_ssr", "pf_metodo")).sum())
semanas = A.loc[A["edad_gestacional"].notna()].drop_duplicates("clave_paciente")["edad_gestacional"]
tri1, tri2, tri3 = int((semanas < 14).sum()), int(semanas.between(14, 27).sum()), int((semanas >= 28).sum())
alarma = int((A["signos_alarma"] == "si").sum())
orient = int((A["orientacion_materna"] == "si").sum())
emb_pocus = int((A["pocus_embarazo"] == "si").sum())
pruebas_emb = int((tiene(A, "lab_pruebas", "embarazo") | tiene(A, "ssr_serv", "prueba_embarazo")
                   | tiene(A, "enf_ssr", "prueba_embarazo")).sum())

# --- SIVIGILA
eno_tab = []
for c, es, en in ENO:
    col = A[f"eno_res_{c}"]
    hechas, reac, pend = int(col.notna().sum()), int((col == "reactivo").sum()), int((col == "pendiente").sum())
    if hechas:
        eno_tab.append([L(es, en), hechas, reac, pct(reac, hechas, 1), pend])
reactivos_reg = A[(A[[f"eno_res_{c}" for c, _, _ in ENO]] == "reactivo").any(axis=1)]
notificados = int((reactivos_reg["eno_notificado"] == "si").sum())


def n_dx(codigos, d=A):
    m = pd.Series(False, index=d.index)
    for c in codigos:
        m |= tiene(d, "diagnostico", c)
    return int(m.sum())


def lista(dfc, k=3):
    return ", ".join(f"{c.lower()} ({n})" for c, n in dfc.head(k).values)


def por_grupo(claves):
    """Desagregación por sexo y edad (mujeres, niñas, hombres, niños) de un conjunto de pacientes."""
    g = P[P["clave_paciente"].isin(claves)]["grupo"].value_counts()
    v = [int(g.get(k, 0)) for k in ("w", "g", "m", "b")]
    return v + [sum(v)]


# ============================================================================
# 1. PERFIL DE LA POBLACIÓN
# ============================================================================
seccion(L("Perfil de la población atendida", "Patient population profile"))
kpis([(miles(N), L("Pacientes atendidos", "Patients seen")), (miles(total_atenciones), L("Atenciones en salud", "Health services")),
      (f"{prom_atenciones:.1f}", L("Atenciones por paciente", "Services per patient")), (pct(mujeres, N), L("Mujeres", "Women")),
      (pct(menores18, N), L("Menores de 18", "Under 18")), (pct(mayores60, N), L("60 años o más", "Aged 60+")),
      (pct(con_disc, N), L("Con discapacidad", "With disability"))], primero=2)
c1, c2 = st.columns(2, gap="large")
with c1:
    subtitulo(L("Distribución por sexo", "Distribution by sex"))
    g = conteo(P, "sexo", orden=list(ET.get("sexo", {}).keys()))
    dona(g["categoria"].tolist(), g["n"].tolist(), [TEAL, NAVY, GRIS])
with c2:
    subtitulo(L("Distribución por grupo de edad", "Distribution by age group"))
    dona([L("<5 años", "<5 yrs"), L("5–17 años", "5–17 yrs"), L("18–59 años", "18–59 yrs"), L("≥60 años", "≥60 yrs")],
         [menores5, menores18 - menores5, adultos, mayores60], [AZUL_CLARO, TEAL, NAVY, AMBAR])
c1, c2 = st.columns(2, gap="large")
with c1:
    subtitulo(L("Categoría poblacional (principal)", "Population category (main)"))
    barras_html(conteo(P, "poblacion_principal", orden=list(ET.get("poblacion", {}).keys())))
    nota(L(f"Personas desplazadas: {desplazados} · víctimas del conflicto: {victimas} · refugiadas o migrantes: {migrantes}. "
           "Una persona puede tener varias categorías; en el reporte se usa la principal.",
           f"Displaced: {desplazados} · conflict victims: {victimas} · refugees or migrants: {migrantes}. "
           "A person may have several categories; the report uses the main one."))
with c2:
    subtitulo(L("Pertenencia étnica", "Ethnicity"))
    barras_html(conteo(P, "etnia", orden=list(ET.get("etnia", {}).keys())), clase="teal")
    subtitulo(L("Prioridad de atención (triaje)", "Care priority (triage)"))
    barras_html(conteo(P, "prioridad_atencion", orden=["alta", "media", "baja"]).assign(
        categoria=lambda d: d["categoria"].str.split(" – ").str[0]))
    afil = int((P["afiliacion"] == "si").sum())
    nota(L(f"Afiliadas al sistema de salud: {afil} ({pct(afil, N)}). País de origen distinto a Colombia: "
           f"{int((P['pais_origen'].notna() & (P['pais_origen'] != 'colombia')).sum())}.",
           f"Enrolled in the health system: {afil} ({pct(afil, N)}). Country of origin other than Colombia: "
           f"{int((P['pais_origen'].notna() & (P['pais_origen'] != 'colombia')).sum())}."))

# ============================================================================
# 2. AVANCE FRENTE A METAS (solo si se definen METAS)
# ============================================================================
if METAS:
    seccion(L("Avance frente a las metas del proyecto", "Progress against project targets"))
    c1, c2 = st.columns(2, gap="large")
    with c1:
        meta(L("Personas atendidas", "People reached"), N, METAS.get("personas", 0), L("Personas únicas", "Unique people"))
        meta(L("Atenciones en salud", "Health services delivered"), total_atenciones, METAS.get("atenciones", 0),
             L("Cada servicio cuenta como una atención", "Each service counts as one"))
        meta(L("Personas remitidas", "People referred"), remitidos_p, METAS.get("remitidos", 0), L("Personas únicas remitidas", "Unique people referred"))
    with c2:
        meta(L("Personas con discapacidad", "People with disabilities"), con_disc, METAS.get("pcd", 0),
             L("Grupo de Washington (≥18) y funcionalidad (<18)", "Washington Group (≥18) and functioning (<18)"))
        meta(L("Mujeres con algún servicio de SSR", "Women with any SRH service"), mujeres_ssr, METAS.get("ssr", 0),
             L("Salud sexual y reproductiva", "Sexual & reproductive health"))
        nota(L("Metas de la brigada. El avance se calcula con los filtros aplicados.",
               "Brigade targets. Progress reflects the filters applied."))

# ============================================================================
# 3. RESUMEN EJECUTIVO
# ============================================================================
seccion(L("Resumen ejecutivo", "Executive summary"))
hallazgos = [
    L(f"<b>{miles(N)} pacientes atendidos</b> en {n_dias} día(s) de brigada. <b>{pct(mujeres, N)} mujeres</b>, "
      f"{pct(menores18, N)} menores de 18 años y {pct(mayores60, N)} de 60 años o más. Promedio <b>{N / n_dias:.0f} pacientes por día</b>.",
      f"<b>{miles(N)} patients seen</b> across {n_dias} brigade day(s). <b>{pct(mujeres, N)} women</b>, "
      f"{pct(menores18, N)} under 18 and {pct(mayores60, N)} aged 60+. Average <b>{N / n_dias:.0f} patients per day</b>."),
    L(f"<b>{miles(total_atenciones)} atenciones en salud</b> (promedio <b>{prom_atenciones:.1f} por paciente</b>): {esc(lista(atenciones_df, 4))}.",
      f"<b>{miles(total_atenciones)} health services</b> (average <b>{prom_atenciones:.1f} per patient</b>): {esc(lista(atenciones_df, 4))}."),
    L(f"Población priorizada: {desplazados} personas desplazadas, {victimas} víctimas del conflicto, {migrantes} refugiadas o migrantes, "
      f"{etnicos} con pertenencia étnica y <b>{con_disc} con discapacidad ({pct(con_disc, N)})</b>.",
      f"Priority groups: {desplazados} displaced, {victimas} conflict victims, {migrantes} refugees or migrants, "
      f"{etnicos} from ethnic groups and <b>{con_disc} with disabilities ({pct(con_disc, N)})</b>."),
]
if not mot_esp.empty:
    hallazgos.append(L(f"Principales motivos de consulta: <b>{esc(lista(mot_esp, 5))}</b>.",
                       f"Top chief complaints: <b>{esc(lista(mot_esp, 5))}</b>."))
if n_consultas:
    hallazgos.append(L(f"<b>{pct(con_med, n_consultas)} de las consultas entregaron medicamentos</b> y <b>{pct(con_lab, n_consultas)} "
                       f"incluyeron pruebas de laboratorio</b> ({n_pruebas} pruebas; {lab_alt} con algún resultado alterado).",
                       f"<b>{pct(con_med, n_consultas)} of consultations dispensed medications</b> and <b>{pct(con_lab, n_consultas)} "
                       f"included lab tests</b> ({n_pruebas} tests; {lab_alt} with an abnormal result)."))
hallazgos.append(L(f"<b>Salud sexual y reproductiva:</b> {mef_ssr} de {len(mef)} mujeres en edad fértil ({pct(mef_ssr, len(mef))}) "
                   f"recibieron algún servicio; {gestantes} gestantes y {lactantes} lactantes atendidas.",
                   f"<b>Sexual & reproductive health:</b> {mef_ssr} of {len(mef)} women of reproductive age ({pct(mef_ssr, len(mef))}) "
                   f"received a service; {gestantes} pregnant and {lactantes} breastfeeding women seen."))
hallazgos.append(L(f"<b>{remitidos_p} pacientes remitidos ({pct(remitidos_p, N)})</b> fuera de la brigada; {ruta_hi} con activación de la ruta de protección.",
                   f"<b>{remitidos_p} patients referred ({pct(remitidos_p, N)})</b> outside the brigade; {ruta_hi} with protection pathway activated."))
if eno_tab:
    hallazgos.append(L(f"Vigilancia en salud pública: <b>{len(reactivos_reg)} pacientes con resultado reactivo</b> en eventos de notificación "
                       f"obligatoria; {notificados} notificados a SIVIGILA.",
                       f"Public health surveillance: <b>{len(reactivos_reg)} patients with a reactive result</b> for notifiable diseases; "
                       f"{notificados} reported to SIVIGILA."))
if n_cron:
    hallazgos.append(L(f"<b>Pasaporte de Salud:</b> de {n_cron} pacientes con condición crónica, <b>{pas_n['entregado_hoy']} lo recibieron "
                       f"por primera vez</b> y {pas_n['presento_previo']} presentaron el suyo; {pas_n['no_recibio']} quedaron sin pasaporte.",
                       f"<b>Health Passport:</b> of {n_cron} patients with a chronic condition, <b>{pas_n['entregado_hoy']} received it "
                       f"for the first time</b> and {pas_n['presento_previo']} showed theirs; {pas_n['no_recibio']} were left without one."))
hallazgos.append(L(f"<b>{pct(muy_bueno + bueno, cal_resp)} calificó la atención como buena o muy buena</b>. "
                   f"Calificaciones negativas: {negativos}. Peticiones, quejas, reclamos, sugerencias o felicitaciones: {pqr_n}.",
                   f"<b>{pct(muy_bueno + bueno, cal_resp)} rated care as good or very good</b>. "
                   f"Negative ratings: {negativos}. Requests, complaints, suggestions or compliments: {pqr_n}."))
tabla(["#", L("Hallazgo clave (generado automáticamente desde Kobo)", "Key finding (auto-generated from Kobo)")],
      [[i + 1, h] for i, h in enumerate(hallazgos)], crudo=(1,))

# ============================================================================
# 4. ATENCIONES EN SALUD
# ============================================================================
seccion(L("Atenciones en salud", "Health services"))
kpis([(miles(total_atenciones), L("Total de atenciones", "Total services")),
      (f"{prom_atenciones:.1f}", L("Atenciones por paciente", "Services per patient")),
      (int((por_paciente >= 3).sum()), L("Pacientes con 3 o más", "Patients with 3+")),
      (int(por_paciente.max()) if N else 0, L("Máximo en un paciente", "Max for one patient"))], primero=1)
c1, c2 = st.columns([1.3, 1], gap="large")
with c1:
    subtitulo(L("Atenciones por tipo de servicio", "Services by type"))
    barras_html(atenciones_df)
with c2:
    subtitulo(L("Pacientes según número de atenciones", "Patients by number of services"))
    dist = por_paciente.clip(upper=7).value_counts().sort_index()
    barras_html(pd.DataFrame({"categoria": [(f"{k}+" if k == 7 else f"{k}") + " " + L("atenciones" if k > 1 else "atención", "services" if k > 1 else "service")
                                            for k in dist.index], "n": dist.values}), clase="teal")
    nota(L("Cada servicio cuenta como una atención: triaje, consulta, cada prueba de laboratorio, electrocardiograma, entrega de "
           "medicamentos, cada servicio de SSR, procedimientos de enfermería, POCUS, etc. Las pruebas de SIVIGILA no se cuentan dos veces.",
           "Each service counts as one: triage, consultation, each lab test, ECG, medication dispensing, each SRH service, nursing "
           "procedures, POCUS, etc. SIVIGILA tests are not counted twice."))
if n_dias > 1:
    subtitulo(L("Pacientes y atenciones por día", "Patients and services per day"))
    dias_x = sorted(P["fecha_actividad"].dt.date.unique())
    pac_d = P.groupby(P["fecha_actividad"].dt.date).size().reindex(dias_x).fillna(0).astype(int)
    A["_dia"] = A["fecha_actividad"].dt.date
    at_d = (A.groupby("_dia")["_aten"].sum().reindex(dias_x).fillna(0) + pac_d).astype(int)
    tendencia([fecha_corta(pd.Timestamp(d)) for d in dias_x],
              [(L("Pacientes", "Patients"), pac_d.tolist()), (L("Atenciones", "Services"), at_d.tolist())], [TEAL, NAVY])

# ============================================================================
# 5. ATENCIÓN CLÍNICA
# ============================================================================
seccion(L("Atención clínica", "Clinical care"))
c1, c2 = st.columns(2, gap="large")
with c1:
    subtitulo(L("Top 10 — Motivos de consulta", "Top 10 — Chief complaints"))
    barras_html(mot.head(10))
with c2:
    subtitulo(L("Top 10 — Diagnósticos clínicos", "Top 10 — Clinical diagnoses"))
    barras_html(dx.head(10), clase="teal")
c1, c2 = st.columns(2, gap="large")
with c1:
    subtitulo(L("Consultas por especialidad", "Consultations by specialty"))
    esp = conteo(A, "especialidad", multiple=True)
    gen = pd.DataFrame({"categoria": [L("Medicina general", "General medicine")], "n": [int(tiene(A, "estaciones", "medicina").sum())]})
    barras_html(pd.concat([gen, esp]).sort_values("n", ascending=False))
with c2:
    if total_dx:
        resp = n_dx(["viral_resp", "bact_resp"])
        gi = n_dx(["parasitosis", "gastritis", "hpylori", "eda"])
        ncd = n_dx(["hipertension", "diabetes", "dislipidemia", "epoc", "erc"])
        vect = n_dx(["dengue", "malaria", "leishmaniasis"])
        mental = n_dx(["depresion", "ansiedad", "tept", "consumo_spa"])
        nota(L(f"<b class='t'>⚠ RESUMEN EPIDEMIOLÓGICO (automático)</b><br>Diagnósticos más frecuentes: <b>{esc(lista(dx_esp, 3))}</b>.<br>"
               f"Respiratorio: <b>{resp} ({pct(resp, n_consultas)})</b> · Gastrointestinal: <b>{gi} ({pct(gi, n_consultas)})</b> · "
               f"Crónicas no transmisibles: <b>{ncd} ({pct(ncd, n_consultas)})</b> · Transmitidas por vectores (dengue, malaria, "
               f"leishmaniasis): <b>{vect}</b> · Salud mental: <b>{mental}</b>.<br><i>Interpretación: equipo clínico.</i>",
               f"<b class='t'>⚠ EPIDEMIOLOGICAL SUMMARY (automatic)</b><br>Most frequent diagnoses: <b>{esc(lista(dx_esp, 3))}</b>.<br>"
               f"Respiratory: <b>{resp} ({pct(resp, n_consultas)})</b> · Gastrointestinal: <b>{gi} ({pct(gi, n_consultas)})</b> · "
               f"Non-communicable: <b>{ncd} ({pct(ncd, n_consultas)})</b> · Vector-borne (dengue, malaria, leishmaniasis): "
               f"<b>{vect}</b> · Mental health: <b>{mental}</b>.<br><i>Interpretation: clinical team.</i>"), "mg-alert")

# ============================================================================
# 5b. PASAPORTE DE SALUD
# ============================================================================
seccion(L("Pasaporte de Salud · pacientes con condición crónica", "Health Passport · patients with a chronic condition"), "teal")
if n_cron:
    kpis([(n_cron, L("Pacientes crónicos", "Chronic patients")),
          (pct(con_pas, n_cron), L("Tienen pasaporte (incluye los entregados)", "Have a passport (incl. those given out)")),
          (pas_n["entregado_hoy"], L("Entregados en la brigada", "Given out at the brigade")),
          (pas_n["presento_previo"], L("Presentaron su pasaporte", "Showed their passport")),
          (pas_n["tiene_no_trajo"], L("Lo tienen, no lo trajeron", "Have it, didn't bring it")),
          (pas_n["no_recibio"], L("Sin pasaporte", "Without passport"))], clase="teal", primero=2)
    c1, c2 = st.columns(2, gap="large")
    with c1:
        subtitulo(L("Situación del pasaporte", "Passport status"))
        vals = [pas_n[c] for c in PAS_ORDEN]
        dona([PAS_CORTO[c] for c in PAS_ORDEN], vals, [TEAL, NAVY, AMBAR, ROJO])
    with c2:
        subtitulo(L("¿Por qué no recibió el pasaporte?", "Why was the passport not given?"))
        barras_html(conteo(pas_pac[pas_pac["pasaporte_salud"] == "no_recibio"], "motivo_no_pasaporte",
                           orden=list(ET.get("motivo_no_pasaporte", {}).keys())), clase="teal",
                    vacio=L("Todos los pacientes crónicos tienen pasaporte.", "All chronic patients have a passport."))
        nota(L(f"<b>{docs_otros} de {n_cron}</b> ({pct(docs_otros, n_cron)}) presentaron documentos de otros prestadores de salud.",
               f"<b>{docs_otros} of {n_cron}</b> ({pct(docs_otros, n_cron)}) showed records from other health providers."), "mg-teal")
    if MODO_FINAL:
        nota(L("El Pasaporte de Salud solo se registró en la brigada de Villatina (Medellín, 4 de diciembre).",
               "The Health Passport was only recorded at the Villatina brigade (Medellín, December 4)."), "mg-info")
    nota(L("Pacientes únicos con algún diagnóstico crónico (o control de enfermedad crónica) en la consulta médica. "
           "Si un paciente tuvo varias consultas, cuenta una vez con su mejor situación. Usa el filtro «Día de la brigada» para ver solo hoy.",
           "Unique patients with a chronic diagnosis (or chronic disease follow-up) in the medical consultation. "
           "Patients with several consultations count once with their best status. Use the «Brigade day» filter to see today only."))
else:
    nota(L("Aún no hay consultas con diagnóstico crónico registradas con la versión del formulario que incluye el Pasaporte de Salud.",
           "No consultations with a chronic diagnosis recorded yet with the form version that includes the Health Passport."))

# ============================================================================
# 6. MEDICAMENTOS Y AYUDAS DIAGNÓSTICAS
# ============================================================================
seccion(L("Medicamentos y pruebas diagnósticas", "Medications and diagnostic tests"))
kpis([(pct(con_med, n_consultas), L("Consultas con medicamentos", "Consultations with medications")),
      (pct(con_pdx, n_consultas), L("% consultas con pruebas diagnósticas", "% with diagnostic tests")),
      (n_pruebas, L("Pruebas de laboratorio", "Lab tests")), (len(pocus_reg), L("Ecografías POCUS", "POCUS scans")),
      (rad_n, L("Estudios de radiología", "Radiology studies")), (ekg_n, L("Electrocardiogramas", "ECGs"))])
c1, c2 = st.columns(2, gap="large")
with c1:
    subtitulo(L("Medicamentos entregados (n.º de consultas)", "Medications dispensed (no. of consultations)"))
    barras_html(conteo(A, "med_tipo", multiple=True, excluir=("no_entrego",)).sort_values("n", ascending=False).head(12))
with c2:
    subtitulo(L("Pruebas de laboratorio realizadas", "Lab tests performed"))
    barras_html(conteo(A, "lab_pruebas", multiple=True, excluir=NO).sort_values("n", ascending=False), clase="teal")
    subtitulo(L("POCUS por tipo de estudio", "POCUS by type of study"))
    barras_html(conteo(A, "pocus_tipo", multiple=True).sort_values("n", ascending=False))
    if rad_n:
        subtitulo(L("Radiología e imágenes", "Radiology and imaging"))
        barras_html(conteo(A, "rad_tipo", multiple=True).sort_values("n", ascending=False), clase="teal")
    nota(L(f"Pruebas con resultado alterado: {lab_alt}. Electrocardiogramas con hallazgo anormal: {ekg_anormal}.",
           f"Tests with abnormal results: {lab_alt}. ECGs with abnormal findings: {ekg_anormal}."))

# ============================================================================
# 7. SALUD SEXUAL Y REPRODUCTIVA
# ============================================================================
seccion(L("Salud sexual y reproductiva", "Sexual and reproductive health"), "teal")
nota(L("Seguimiento a los servicios de salud sexual y reproductiva del Paquete de Servicios Iniciales Mínimos (PSIM): planificación "
       "familiar, tamizajes, salud materna y atención a mujeres en edad fértil (11 a 55 años), gestantes y lactantes.",
       "Monitoring of sexual and reproductive health services from the Minimum Initial Service Package (MISP): family planning, "
       "screening, maternal health and care for women of reproductive age (11–55), pregnant and breastfeeding women."), "mg-teal")
kpis([(len(mef), L("Mujeres en edad fértil", "Women of reproductive age")), (pct(mef_ssr, len(mef)), L("Con algún servicio de SSR", "With any SRH service")),
      (pct(mef_pf, len(mef)), L("Con asesoría en planificación", "With family planning counseling")), (metodo, L("Métodos anticonceptivos", "Contraceptive methods")),
      (gestantes, L("Gestantes", "Pregnant women")), (lactantes, L("Lactantes", "Breastfeeding women"))], clase="teal", primero=1)
c1, c2 = st.columns([1.1, 1], gap="large")
with c1:
    subtitulo(L("Servicios de salud sexual y reproductiva", "Sexual & reproductive health services"))
    et_ssr = {**ET.get("enf_ssr", {}), **ET.get("ssr_serv", {}),
              "lab_vih": L("Tamizaje de VIH", "HIV screening"), "lab_sifilis": L("Tamizaje de sífilis", "Syphilis screening"),
              "lab_hepb": L("Tamizaje de hepatitis B", "Hepatitis B screening"), "lab_embarazo": L("Prueba de embarazo", "Pregnancy test")}
    vc = ssr_todo.value_counts()
    barras_html(pd.DataFrame({"categoria": [et_ssr.get(c, c) for c in vc.index], "n": vc.values}), clase="teal")
    nota(L("Incluye los servicios registrados en la consulta médica, por enfermería y los tamizajes de laboratorio "
           "(VIH, sífilis, hepatitis B y embarazo).",
           "Includes services recorded in medical consultations, by nursing, and lab screening (HIV, syphilis, hepatitis B, pregnancy)."))
with c2:
    subtitulo(L("Indicadores de salud materna", "Maternal health indicators"))
    tabla([L("Indicador", "Indicator"), L("Valor", "Value"), L("Estado", "Status")], [
        [L("Gestantes atendidas", "Pregnant women seen"), gestantes, pill(L("Activo", "Active"), "teal")],
        [L("3.er trimestre (≥28 semanas)", "3rd trimester (≥28 weeks)"), tri3, pill(L("Prioridad", "Priority"), "rojo")],
        [L("2.º trimestre (14–27 semanas)", "2nd trimester (14–27 weeks)"), tri2, pill(L("Monitorear", "Monitor"), "ambar")],
        [L("1.er trimestre (<14 semanas)", "1st trimester (<14 weeks)"), tri1, pill(L("Prenatal temprano", "Early antenatal"), "azul")],
        [L("Con signos de alarma obstétrica", "With obstetric warning signs"), alarma, pill(L("Remitir", "Refer"), "rojo") if alarma else "—"],
        [L("Orientación en salud materna", "Maternal health counseling"), f"{orient}/{gestantes}",
         pill(L("Completo", "Complete"), "verde") if gestantes and orient >= gestantes else pill(L("Parcial", "Partial"), "ambar")],
        [L("Embarazos confirmados por POCUS", "Pregnancies confirmed by POCUS"), emb_pocus, "—"],
        [L("Pruebas de embarazo", "Pregnancy tests"), pruebas_emb, "—"],
    ], crudo=(2,), clase="teal")
if gestantes:
    nota(L(f"<b>⚠ ACCIÓN PRIORITARIA</b><br>{tri3} gestante(s) en 3.er trimestre y {alarma} con signos de alarma obstétrica: verificar "
           f"que la remisión se haya hecho efectiva. {max(gestantes - orient, 0)} gestante(s) sin orientación en salud materna registrada.",
           f"<b>⚠ PRIORITY ACTION</b><br>{tri3} pregnant woman/women in 3rd trimester and {alarma} with obstetric warning signs: verify "
           f"that referral was completed. {max(gestantes - orient, 0)} pregnant woman/women without recorded maternal health counseling."),
         "mg-teal")

# ============================================================================
# 8. VIGILANCIA EN SALUD PÚBLICA
# ============================================================================
seccion(L("Vigilancia en salud pública (SIVIGILA)", "Public health surveillance (SIVIGILA)"))
if eno_tab:
    c1, c2 = st.columns([1.3, 1], gap="large")
    with c1:
        subtitulo(L("Pruebas para eventos de notificación obligatoria", "Tests for notifiable diseases"))
        tabla([L("Evento", "Disease"), L("Pruebas", "Tests"), L("Reactivas", "Reactive"), L("Positividad", "Positivity"),
               L("Pendientes", "Pending")], eno_tab,
              total=["TOTAL", sum(r[1] for r in eno_tab), sum(r[2] for r in eno_tab),
                     pct(sum(r[2] for r in eno_tab), sum(r[1] for r in eno_tab), 1), sum(r[4] for r in eno_tab)])
    with c2:
        kpis([(len(reactivos_reg), L("Pacientes con resultado reactivo", "Patients with reactive result")),
              (f"{notificados}/{len(reactivos_reg)}", L("Notificados a SIVIGILA", "Reported to SIVIGILA"))], primero=1)
        vect = n_dx(["dengue", "malaria", "leishmaniasis", "tuberculosis"])
        nota(L(f"Diagnósticos clínicos de eventos de interés (dengue, malaria, leishmaniasis, sospecha de tuberculosis): <b>{vect}</b>.",
               f"Clinical diagnoses of priority events (dengue, malaria, leishmaniasis, suspected TB): <b>{vect}</b>."), "mg-info")
else:
    nota(L("Aún no hay registros de pruebas para eventos de notificación obligatoria.", "No notifiable-disease test records yet."))

# ============================================================================
# 9. REMISIONES
# ============================================================================
seccion(L("Remisiones fuera de la brigada", "Referrals outside the brigade"))
kpis([(remitidos_p, L("Pacientes remitidos", "Patients referred")), (pct(remitidos_p, N), L("% de pacientes", "% of patients")),
      (int((A["ref_prioridad"] == "urgente").sum()), L("Remisiones urgentes", "Urgent referrals")),
      (ruta_hi, L("Con ruta de protección", "With protection pathway"))], primero=1)
c1, c2 = st.columns([1.2, 1], gap="large")
with c1:
    subtitulo(L("Servicio de destino", "Destination service"))
    barras_html(conteo(A, "ref_servicio").sort_values("n", ascending=False))
with c2:
    subtitulo(L("Prioridad de la remisión", "Referral priority"))
    r = conteo(A, "ref_prioridad", orden=["urgente", "prioritaria", "ordinaria"], incluir_cero=True)
    dona(r["categoria"].tolist(), r["n"].tolist(), [ROJO, AMBAR, TEAL])

# ============================================================================
# 10. SATISFACCIÓN Y PQR
# ============================================================================
seccion(L("Satisfacción y retroalimentación de los pacientes", "Patient satisfaction and feedback"))
c1, c2 = st.columns(2, gap="large")
q = conteo(A, "satisfaccion", orden=list(ET.get("satisfaccion", {}).keys()), incluir_cero=True)
with c1:
    subtitulo(L("¿Cómo califica la atención recibida?", "How do you rate the care received?"))
    qn = q[q["n"] > 0]
    dona(qn["categoria"].tolist(), qn["n"].tolist(), [NAVY, TEAL, AMBAR, ROJO, GRIS])
    nota(L(f"Basado en {cal_resp} respuestas. La pregunta la hace el médico al final de la consulta.",
           f"Based on {cal_resp} responses. Asked by the physician at the end of the consultation."))
with c2:
    subtitulo(L("Peticiones, quejas, reclamos, sugerencias y felicitaciones", "Requests, complaints, suggestions and compliments"))
    barras_html(conteo(A, "pqr_tipo", orden=list(ET.get("pqr_tipo", {}).keys())), clase="teal",
                vacio=L("Sin comentarios registrados.", "No feedback recorded."))
    nota(L(f"{pqr_n} pacientes dejaron un comentario. El texto se gestiona en el sistema de PQR de MedGlobal"
           + ("" if not VERSION_PUBLICA else " y no se muestra en la versión pública") + ".",
           f"{pqr_n} patients left feedback. The text is handled through MedGlobal's feedback system"
           + ("" if not VERSION_PUBLICA else " and is not shown in the public version") + "."))

# ============================================================================
# 11. DESAGREGACIÓN POR SEXO Y EDAD
# ============================================================================
seccion(L("Desagregación por sexo y edad", "Disaggregation by sex and age"))
todos = P["clave_paciente"]
filas = [
    [L("Personas atendidas", "People reached")] + por_grupo(todos),
    [L("Personas con discapacidad", "People with disabilities")] + por_grupo(P.loc[P["pcd"] == "si", "clave_paciente"]),
    [L("Personas remitidas", "People referred")] + por_grupo(A.loc[A["remitido"] == "si", "clave_paciente"]),
    [L("Personas con algún servicio de SSR", "People with any SRH service")] + por_grupo(con_ssr),
]
tabla([L("Indicador", "Indicator"), L("Mujeres ≥18", "Women ≥18"), L("Niñas <18", "Girls <18"), L("Hombres ≥18", "Men ≥18"),
       L("Niños <18", "Boys <18"), "Total"], filas)
nota(L("Personas únicas según el registro básico de cada paciente. Las atenciones se reportan como total, sin desagregación.",
       "Unique people from each patient's basic registration. Services are reported as a total, without disaggregation."))

subseccion(L("Personas atendidas por categoría poblacional", "People reached by population category"))
cat_rows = []
for c in ET.get("poblacion", {}):
    claves = P.loc[P["poblacion_principal"] == c, "clave_paciente"]
    v = por_grupo(claves)
    if v[-1]:
        cat_rows.append([etq("poblacion", c)] + v)
tabla([L("Categoría", "Category"), L("Mujeres ≥18", "Women ≥18"), L("Niñas <18", "Girls <18"), L("Hombres ≥18", "Men ≥18"),
       L("Niños <18", "Boys <18"), "Total"], cat_rows, total=["TOTAL"] + por_grupo(todos))

# ============================================================================
# 12. PACIENTES POR SEDE
# ============================================================================
seccion(L("Pacientes atendidos por sede", "Patients seen by site"))
por_sede = P.groupby("sede").agg(n=("sede", "size"), ini=("fecha_actividad", "min"), fin=("fecha_actividad", "max"))
mx = max(por_sede["n"].max(), 1) if not por_sede.empty else 1
filas = ""
for s, r in por_sede.iterrows():
    fechas_s = fecha_corta(r.ini) if r.ini.date() == r.fin.date() else f"{fecha_corta(r.ini)}–{fecha_corta(r.fin)}"
    filas += (f"<div class='mg-bar' style='grid-template-columns:minmax(0,1.2fr) 100px minmax(60px,2fr) 100px'>"
              f"<div class='lb'><b>{esc(etq('sede', s))}</b></div><div style='color:#566273'>{fechas_s}</div>"
              f"<div class='t'><div class='f' style='width:{100 * r.n / mx:.1f}%'></div></div>"
              f"<div class='n'>{int(r.n)} · {pct(r.n, N, 1)}</div></div>")
st.markdown(f"<div class='mg-bars'>{filas}</div>", unsafe_allow_html=True)

# ============================================================================
# 13. EQUIPO DE LA BRIGADA (sin nombres: los nombres son solo para control interno en Kobo)
# ============================================================================
seccion(L("Equipo de la brigada", "Brigade team"))
Ap = A[A["profesional"].notna() & (A["profesional"] != "")]
Ai = A[A["interprete"].notna() & (A["interprete"] != "")]
con_int = Ai[Ai["interprete"] != "sin_interprete"]
n_prof = Ap["profesional"].nunique()
dias_prof = Ap.groupby("profesional")["fecha_actividad"].apply(lambda x: x.dt.date.nunique()).sum()
pac_prof = Ap.groupby("profesional")["clave_paciente"].nunique().sum()
kpis([(n_prof, L("Profesionales que atendieron", "Providers who saw patients")),
      (f"{pac_prof / dias_prof:.0f}" if dias_prof else "—", L("Pacientes por profesional al día", "Patients per provider per day")),
      (con_int["interprete"].nunique(), L("Intérpretes", "Interpreters")),
      (pct(len(con_int), len(Ai)), L("Consultas médicas con intérprete", "Medical consultations with interpreter"))], primero=1)
nota(L("Promedios del equipo, sin identificar a ninguna persona. El detalle por profesional e intérprete es de control "
       "interno y se consulta en la base de Kobo.",
       "Team averages, without identifying anyone. Detail by provider and interpreter is for internal control and is "
       "available in the Kobo dataset."))

# ============================================================================
# 14. TABLA RESUMEN
# ============================================================================
seccion(L("Tabla resumen de indicadores clave", "Key indicators summary table"))
ind = [
    (L("Pacientes atendidos", "Patients seen"), N, "—", miles(N)),
    (L("Total de atenciones en salud", "Total health services"), total_atenciones, "—", miles(total_atenciones)),
    (L("Atenciones por paciente (promedio)", "Services per patient (average)"), int(por_paciente.sum()), N, f"{prom_atenciones:.1f}"),
    (L("% mujeres", "% women"), mujeres, N, pct(mujeres, N)),
    (L("% menores de 18 años", "% under 18"), menores18, N, pct(menores18, N)),
    (L("% personas mayores (≥60)", "% older adults (≥60)"), mayores60, N, pct(mayores60, N)),
    (L("% con discapacidad", "% with disability"), con_disc, N, pct(con_disc, N)),
    (L("% consultas con medicamentos", "% consultations with medications"), con_med, n_consultas, pct(con_med, n_consultas)),
    (L("% consultas con pruebas diagnósticas", "% consultations with diagnostic tests"), con_pdx, n_consultas, pct(con_pdx, n_consultas)),
    (L("% consultas con pruebas de laboratorio", "% consultations with lab tests"), con_lab, n_consultas, pct(con_lab, n_consultas)),
    (L("% mujeres en edad fértil con servicio de SSR", "% women of reproductive age with SRH service"), mef_ssr, len(mef), pct(mef_ssr, len(mef))),
    (L("% pacientes remitidos", "% patients referred"), remitidos_p, N, pct(remitidos_p, N)),
    (L("Reactivos notificados a SIVIGILA", "Reactive results reported to SIVIGILA"), notificados, len(reactivos_reg), pct(notificados, len(reactivos_reg))),
    (L("Satisfacción — buena o muy buena", "Satisfaction — good or very good"), muy_bueno + bueno, cal_resp, pct(muy_bueno + bueno, cal_resp)),
    (L("% pacientes crónicos con Pasaporte de Salud", "% chronic patients with Health Passport"), con_pas, n_cron, pct(con_pas, n_cron)),
]
tabla([L("Indicador", "Indicator"), L("Valor", "Value"), L("Denominador", "Denominator"), L("Resultado", "Result")],
      [[a, miles(b), c if isinstance(c, str) else miles(c), d] for a, b, c, d in ind])

st.markdown(f"""<div class='mg-footer'>
  <span>MedGlobal · {L('Brigadas de Salud Remedios, Bello y Medellín', 'Health Brigades Remedios, Bello and Medellín') if MODO_FINAL else 'RMM Brigada de Salud Medellín y Bello'} · {esc(rango)} · {miles(N)} {L('pacientes', 'patients')}</span>
  <span>{(L('Base final de Kobo', 'Final Kobo database') if MODO_FINAL else L('Generado automáticamente desde Kobo', 'Auto-generated from Kobo data'))} ·
        {L('Versión pública — sin datos personales', 'Public version — no personal data') if VERSION_PUBLICA else L('Uso interno · Confidencial', 'Internal use · Confidential')}</span>
</div>""", unsafe_allow_html=True)
