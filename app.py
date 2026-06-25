import streamlit as st
from openpyxl import load_workbook
import io
import re
from fractions import Fraction
 
# ==================================================
# FPS
# ==================================================
 
FPS_MAP = {
    "23.976":    Fraction(24000, 1001),
    "24":        Fraction(24, 1),
    "25":        Fraction(25, 1),
    "29.97 DF":  Fraction(30000, 1001),
    "29.97 NDF": Fraction(30000, 1001),
}
 
TC_PATTERN = re.compile(r'^\d{2}:\d{2}:\d{2}[:;]\d{2}$')
 
# ==================================================
# TC -> FRAMES
# Aritmética exacta con Fraction para evitar drift.
# El separador ; o : se normaliza a : antes de parsear.
# ==================================================
 
def tc_to_frames(tc: str, fps: Fraction) -> int:
    tc = tc.replace(";", ":")
    h, m, s, f = map(int, tc.split(":"))
    # Convertir hh:mm:ss a segundos totales, multiplicar por fps exacta,
    # luego sumar los frames sueltos. Todo en Fraction hasta el int() final.
    total_seconds = h * 3600 + m * 60 + s
    return int(Fraction(total_seconds) * fps) + f
 
# ==================================================
# FRAMES -> DROP FRAME TC (29.97 DF)
# Algoritmo SMPTE estándar.
# ==================================================
 
def frames_to_dropframe_tc(total_frames: int) -> str:
    fp10 = 17982   # frames por 10 minutos
    fpm  = 1798    # frames por minuto
    fph  = 107892  # frames por hora
    frames = total_frames % (fph * 24)
    if frames < 0:
        frames = 0
    m_rem = frames % fp10
    extra = 0 if m_rem < 2 else 2 + 2 * ((m_rem - 2) // fpm)
    frames += extra
    hh = frames // (30 * 3600); frames %= (30 * 3600)
    mm = frames // (30 * 60);   frames %= (30 * 60)
    ss = frames // 30;           ff = frames % 30
    return f"{hh:02}:{mm:02}:{ss:02};{ff:02}"
 
# ==================================================
# FRAMES -> NDF TC (cualquier fps)
# ==================================================
 
def frames_to_ndf_tc(total_frames: int, fps: Fraction) -> str:
    if total_frames < 0:
        total_frames = 0
    # Usar Fraction para evitar errores de redondeo en la división
    fps_num = fps.numerator
    fps_den = fps.denominator
    # total_frames en unidades de (frames * den / num) = ticks de 1/fps segundos
    # horas
    frames_per_hour = fps_num * 3600 // fps_den
    frames_per_min  = fps_num * 60   // fps_den
    frames_per_sec  = fps_num        // fps_den
 
    # Para fps enteras (24, 25) esta operación es exacta.
    # Para 29.97 NDF: fps = 30000/1001, frames_per_sec = 29 (entero), lo cual
    # introduce error en ss. Usamos la representación correcta:
    # ss e ff se calculan sobre el remanente usando la fps racional.
    hh = int(Fraction(total_frames, fps_num * 3600) * fps_den)
    rem = total_frames - hh * fps_num * 3600 // fps_den
    # Pero lo más robusto es calcular todo desde segundos fraccionarios:
    total_seconds_frac = Fraction(total_frames) / fps  # segundos exactos
    hh = int(total_seconds_frac // 3600)
    rem_sec = total_seconds_frac - hh * 3600
    mm = int(rem_sec // 60)
    rem_sec -= mm * 60
    ss = int(rem_sec)
    ff = int((rem_sec - ss) * fps)
    return f"{hh:02}:{mm:02}:{ss:02}:{ff:02}"
 
# ==================================================
# MODO 1 — CONVERSIÓN PROPORCIONAL (cambia fps)
# Ratio calculado con Fraction exacta para evitar drift acumulado.
# ==================================================
 
def convertir_proporcional(
    tc: str,
    ref_o: str,
    ref_d: str,
    fps_o: Fraction,
    fps_d: Fraction,
    df_d: bool,
) -> str:
    f_tc    = tc_to_frames(tc,    fps_o)
    f_ref_o = tc_to_frames(ref_o, fps_o)
    f_ref_d = tc_to_frames(ref_d, fps_d)
 
    dist = f_tc - f_ref_o
 
    # Ratio exacto: fps_d / fps_o como Fraction, sin pasar por float
    ratio = fps_d / fps_o  # Fraction / Fraction = Fraction exacta
 
    # Redondeo al frame más cercano con aritmética entera
    nueva_dist_frac = Fraction(dist) * ratio
    nueva_dist = int(nueva_dist_frac + Fraction(1, 2))  # round half-up exacto
 
    nuevo_total = f_ref_d + nueva_dist
    return frames_to_dropframe_tc(nuevo_total) if df_d else frames_to_ndf_tc(nuevo_total, fps_d)
 
# ==================================================
# MODO 2 — SOLO OFFSET (mismo fps, cambia inicio)
# TC_destino = TC_origen + (ref_d - ref_o)  [en frames]
# ==================================================
 
def convertir_offset(
    tc: str,
    ref_o: str,
    ref_d: str,
    fps: Fraction,
    df: bool,
) -> str:
    f_tc    = tc_to_frames(tc,    fps)
    f_ref_o = tc_to_frames(ref_o, fps)
    f_ref_d = tc_to_frames(ref_d, fps)
    offset      = f_ref_d - f_ref_o
    nuevo_total = f_tc + offset
    return frames_to_dropframe_tc(nuevo_total) if df else frames_to_ndf_tc(nuevo_total, fps)
 
# ==================================================
# SELECCIÓN DE REFERENCIA POR REEL
# Devuelve el par cuyo ref_o sea el más cercano
# anterior (o igual) al TC a convertir.
# ==================================================
 
def elegir_ref(tc: str, fps: Fraction, refs: list) -> tuple:
    f_tc = tc_to_frames(tc, fps)
    mejor = None
    mejor_f = -1
    for ref_o, ref_d in refs:
        try:
            f_r = tc_to_frames(ref_o, fps)
        except Exception:
            continue
        if f_r <= f_tc and f_r > mejor_f:
            mejor_f = f_r
            mejor = (ref_o, ref_d)
    return mejor if mejor else refs[0]
 
# ==================================================
# PROCESAR EXCEL
# ==================================================
 
def procesar_excel(wb, modo, fps_o, fps_d, df_d, refs, col, fila_inicio):
    ws = wb.active
    n_ok = n_err = 0
    errores = []
 
    for row in range(fila_inicio, ws.max_row + 1):
        celda = ws[f"{col}{row}"]
        valor = str(celda.value).strip() if celda.value else ""
        if not TC_PATTERN.match(valor):
            continue
        try:
            ref_o, ref_d = elegir_ref(valor, fps_o, refs)
            if modo == "conversion":
                nuevo = convertir_proporcional(valor, ref_o, ref_d, fps_o, fps_d, df_d)
            else:
                nuevo = convertir_offset(valor, ref_o, ref_d, fps_o, df_d)
            celda.value = nuevo
            n_ok += 1
        except Exception as e:
            n_err += 1
            errores.append(f"Fila {row}: '{valor}' → {e}")
 
    return wb, n_ok, n_err, errores
 
# ==================================================
# UI
# ==================================================
 
st.set_page_config(page_title="TC Reconform Tool", layout="centered", page_icon="🎬")
 
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Space+Mono:wght@400;700&family=Syne:wght@400;600;800&display=swap');
html, body, [class*="css"] { font-family: 'Syne', sans-serif; background-color: #0d0d0f; color: #e8e4dc; }
.stApp { background-color: #0d0d0f; }
h1, h2, h3 { font-family: 'Syne', sans-serif !important; font-weight: 800 !important; letter-spacing: -0.02em; }
.stButton > button {
    background: #e8c84a !important; color: #0d0d0f !important;
    font-family: 'Space Mono', monospace !important; font-weight: 700 !important;
    border: none !important; border-radius: 2px !important;
    padding: 0.6rem 2rem !important; letter-spacing: 0.05em; text-transform: uppercase;
}
.stButton > button:hover { background: #f5d96b !important; transform: translateY(-1px); }
.stTextInput > div > div > input,
.stNumberInput > div > div > input {
    font-family: 'Space Mono', monospace !important;
    background: #1a1a1f !important; border: 1px solid #2e2e38 !important;
    border-radius: 2px !important; color: #e8e4dc !important;
}
.stSelectbox > div > div { background: #1a1a1f !important; border: 1px solid #2e2e38 !important; border-radius: 2px !important; }
.stRadio > div { gap: 1rem; }
.divider { border: none; border-top: 1px solid #2e2e38; margin: 1.5rem 0; }
.reel-block {
    background: #1a1a1f; border-left: 3px solid #e8c84a;
    padding: 0.75rem 1rem; margin-bottom: 0.6rem; border-radius: 0 2px 2px 0;
}
.reel-label { color: #e8c84a; font-family: 'Space Mono', monospace; font-size: 0.7rem;
    font-weight: 700; text-transform: uppercase; letter-spacing: 0.1em; margin-bottom: 0.3rem; }
</style>
""", unsafe_allow_html=True)
 
st.markdown("# 🎬 TC Reconform Tool")
st.markdown("Conversión proporcional multi-reel · Drop Frame SMPTE · Offset puro")
st.markdown('<hr class="divider">', unsafe_allow_html=True)
 
# ---- MODO ----
st.markdown("### Modo de operación")
modo = st.radio(
    "¿Qué querés hacer?",
    options=["conversion", "offset"],
    format_func=lambda x: {
        "conversion": "🔄  Conversión proporcional (cambia fps)",
        "offset":     "↔️  Solo offset (mismo fps, nuevo inicio de reel)",
    }[x],
    horizontal=True,
)
 
st.markdown('<hr class="divider">', unsafe_allow_html=True)
 
# ---- FPS ----
st.markdown("### Framerates")
 
FPS_OPTS = ["23.976", "24", "25", "29.97 DF", "29.97 NDF"]
 
if modo == "conversion":
    c1, c2 = st.columns(2)
    with c1:
        fps_o_str = st.selectbox("FPS **origen**", FPS_OPTS, index=1)
    with c2:
        fps_d_str = st.selectbox("FPS **destino**", FPS_OPTS, index=3)
    fps_o = FPS_MAP[fps_o_str]
    fps_d = FPS_MAP[fps_d_str]
    df_d  = fps_d_str == "29.97 DF"
    df_o  = fps_o_str == "29.97 DF"
else:
    fps_o_str = st.selectbox("FPS de los TCs", FPS_OPTS, index=3)
    fps_o = FPS_MAP[fps_o_str]
    fps_d = fps_o
    df_d  = fps_o_str == "29.97 DF"
    df_o  = df_d
 
st.markdown('<hr class="divider">', unsafe_allow_html=True)
 
# ---- REFERENCIAS ----
st.markdown("### Referencias por reel")
if modo == "conversion":
    st.markdown(
        "Ingresá un par de TC por reel: el TC **origen** (en el fps original) "
        "y el TC **destino** correspondiente (en el fps destino). "
        "El algoritmo elige automáticamente el par correcto para cada TC."
    )
else:
    st.markdown(
        "Ingresá un par de TC por reel: el TC **actual** del reel y el TC **nuevo** "
        "al que debe mapearse. Todos los TCs del reel se desplazan por ese offset."
    )
 
if "n_reels" not in st.session_state:
    st.session_state.n_reels = 1
 
ca, cb = st.columns([1, 1])
with ca:
    if st.button("＋ Agregar reel"):
        st.session_state.n_reels += 1
with cb:
    if st.button("－ Quitar último") and st.session_state.n_reels > 1:
        st.session_state.n_reels -= 1
 
lbl_o = "TC origen" if modo == "conversion" else "TC actual"
lbl_d = "TC destino" if modo == "conversion" else "TC nuevo"
sep_d = ";" if df_d else ":"
ex_o  = "01:00:00:00"
ex_d  = f"01:00:00{sep_d}00"
 
refs_input = []
for i in range(st.session_state.n_reels):
    st.markdown(f"<div class='reel-block'><div class='reel-label'>Reel {i+1}</div>", unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        ro = st.text_input(f"{lbl_o} — Reel {i+1}", value=ex_o, key=f"ro_{i}")
    with c2:
        rd = st.text_input(f"{lbl_d} — Reel {i+1}", value=ex_d, key=f"rd_{i}")
    refs_input.append((ro.strip(), rd.strip()))
    st.markdown("</div>", unsafe_allow_html=True)
 
st.markdown('<hr class="divider">', unsafe_allow_html=True)
 
# ---- CONFIG EXCEL ----
st.markdown("### Configuración del Excel")
c1, c2 = st.columns(2)
with c1:
    col_inp = st.text_input("Columna de timecodes", value="A").upper().strip()
with c2:
    fila_ini = st.number_input("Fila inicial", min_value=1, value=1, step=1)
 
archivo = st.file_uploader("📄 Archivo Excel (.xlsx)", type=["xlsx"])
 
st.markdown('<hr class="divider">', unsafe_allow_html=True)
 
# ---- VALIDACIÓN ----
def validar_refs(refs):
    errs = []
    for i, (ro, rd) in enumerate(refs):
        if not TC_PATTERN.match(ro.replace(";", ":")):
            errs.append(f"Reel {i+1}: TC origen inválido → '{ro}'")
        if not TC_PATTERN.match(rd.replace(";", ":")):
            errs.append(f"Reel {i+1}: TC destino inválido → '{rd}'")
    return errs
 
# ---- BOTÓN ----
if st.button("🚀  Procesar"):
    errs = validar_refs(refs_input)
    if errs:
        for e in errs:
            st.error(e)
    elif not archivo:
        st.error("⚠️ Subí un archivo Excel primero.")
    else:
        with st.spinner("Procesando..."):
            try:
                wb = load_workbook(archivo)
                wb, n_ok, n_err, errores = procesar_excel(
                    wb, modo, fps_o, fps_d, df_d,
                    refs_input, col_inp, int(fila_ini)
                )
                out = io.BytesIO()
                wb.save(out)
                out.seek(0)
                nombre = archivo.name.replace(".xlsx", "") + "_RECONFORM.xlsx"
                st.success(
                    f"✅ {n_ok} timecodes procesados" +
                    (f" · {n_err} errores" if n_err else ".")
                )
                if errores:
                    with st.expander(f"Ver {n_err} error(es)"):
                        for e in errores:
                            st.code(e)
                st.download_button(
                    "📥 Descargar Excel",
                    data=out,
                    file_name=nombre,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            except Exception as e:
                st.error(f"❌ Error: {e}")
                st.exception(e)
 
st.markdown('<hr class="divider">', unsafe_allow_html=True)
st.markdown(
    "<small style='color:#444;font-family:Space Mono,monospace'>"
    "TC Reconform Tool · multi-reel · SMPTE DF · conversión proporcional + offset</small>",
    unsafe_allow_html=True
)
