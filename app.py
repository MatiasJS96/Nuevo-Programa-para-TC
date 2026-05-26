import streamlit as st
from openpyxl import load_workbook
import io
import re
from fractions import Fraction
 
# ==================================================
# FPS EXACTOS
# ==================================================
 
FPS_MAP = {
    "23.976": Fraction(24000, 1001),
    "24":     Fraction(24, 1),
    "25":     Fraction(25, 1),
    "29.97 DF":  Fraction(30000, 1001),
    "29.97 NDF": Fraction(30000, 1001),
}
 
TC_PATTERN = re.compile(r'^\d{2}:\d{2}:\d{2}[:;]\d{2}$')
 
# ==================================================
# TIMECODE -> FRAMES (aritmética exacta con Fraction)
# Soporta tanto NDF (:) como DF (;) en la entrada.
# Para DF, primero reconstruimos los frames reales
# deshaciendo los drops.
# ==================================================
 
def tc_to_frames(tc: str, fps: Fraction, is_dropframe: bool = False) -> int:
    """
    Convierte un timecode a frame count absoluto.
    Si is_dropframe=True, aplica corrección drop-frame (29.97 DF).
    """
    tc_clean = tc.replace(";", ":")
    h, m, s, f = map(int, tc_clean.split(":"))
 
    if is_dropframe:
        # Algoritmo estándar SMPTE drop-frame -> frame count
        drop_frames = 2  # para 29.97
        fps_int = 30
        total_minutes = 60 * h + m
        frame_count = (
            fps_int * 3600 * h
            + fps_int * 60 * m
            + fps_int * s
            + f
            - drop_frames * (total_minutes - total_minutes // 10)
        )
        return frame_count
    else:
        # NDF: multiplicación exacta con Fraction para evitar errores float
        total_seconds = h * 3600 + m * 60 + s
        # fps puede ser Fraction; usamos int() del producto exacto
        frame_count = int(Fraction(total_seconds) * fps) + f
        return frame_count
 
# ==================================================
# FRAMES -> DROP FRAME TC (29.97 DF)
# Algoritmo SMPTE estándar.
# ==================================================
 
def frames_to_dropframe_tc(total_frames: int) -> str:
    fps_int = 30
    drop_frames = 2
 
    frames_per_10min = 17982   # 30*600 - 18
    frames_per_min   = 1798    # 30*60 - 2
    frames_per_hour  = 107892  # frames_per_10min * 6
 
    frames = total_frames % (frames_per_hour * 24)
    if frames < 0:
        frames = 0
 
    d = frames // frames_per_10min
    m_rem = frames % frames_per_10min
 
    if m_rem < drop_frames:
        extra_drops = 0
    else:
        extra_drops = drop_frames + drop_frames * ((m_rem - drop_frames) // frames_per_min)
 
    frames += extra_drops
 
    hh = frames // (fps_int * 3600)
    frames %= (fps_int * 3600)
    mm = frames // (fps_int * 60)
    frames %= (fps_int * 60)
    ss = frames // fps_int
    ff = frames % fps_int
 
    return f"{hh:02}:{mm:02}:{ss:02};{ff:02}"
 
# ==================================================
# FRAMES -> NDF TC (cualquier fps)
# ==================================================
 
def frames_to_ndf_tc(total_frames: int, fps: Fraction) -> str:
    if total_frames < 0:
        total_frames = 0
 
    fps_int = int(fps)  # para NDF usamos fps entero o redondeado
    # Usamos la fracción exacta para calcular segundos totales
    total_seconds = int(Fraction(total_frames, 1) / fps)
    ff = total_frames - int(Fraction(total_seconds) * fps)
 
    hh = total_seconds // 3600
    total_seconds %= 3600
    mm = total_seconds // 60
    ss = total_seconds % 60
 
    return f"{hh:02}:{mm:02}:{ss:02}:{ff:02}"
 
# ==================================================
# CONVERSIÓN CON REFERENCIA
# ==================================================
 
def convertir_tc(
    tc_actual: str,
    ref_origen: str,
    ref_destino: str,
    fps_origen: Fraction,
    fps_destino: Fraction,
    df_origen: bool,
    df_destino: bool,
) -> str:
    """
    Convierte tc_actual del sistema origen al sistema destino,
    usando el par ref_origen/ref_destino como ancla proporcional.
    """
    f_actual      = tc_to_frames(tc_actual,  fps_origen,  df_origen)
    f_ref_origen  = tc_to_frames(ref_origen,  fps_origen,  df_origen)
    f_ref_destino = tc_to_frames(ref_destino, fps_destino, df_destino)
 
    # Distancia en frames desde la referencia origen
    distancia_origen = f_actual - f_ref_origen
 
    # Convertir esa distancia al fps destino
    # ratio exacto como Fraction para evitar error de float
    ratio = Fraction(fps_destino, fps_origen)
    distancia_destino = int(Fraction(distancia_origen) * ratio)
 
    nuevo_total = f_ref_destino + distancia_destino
 
    if df_destino:
        return frames_to_dropframe_tc(nuevo_total)
    else:
        return frames_to_ndf_tc(nuevo_total, fps_destino)
 
# ==================================================
# ELEGIR REFERENCIA PARA UN TC DADO
# Busca el par cuyo ref_origen sea el más cercano
# anterior (o igual) al tc_actual.
# ==================================================
 
def elegir_referencia(tc_actual: str, fps_origen: Fraction, df_origen: bool, refs: list) -> tuple:
    """
    refs: lista de (ref_origen_str, ref_destino_str)
    Devuelve el par de referencia correcto para tc_actual.
    """
    f_actual = tc_to_frames(tc_actual, fps_origen, df_origen)
 
    mejor = None
    mejor_frames = -1
 
    for ref_o, ref_d in refs:
        try:
            f_ref = tc_to_frames(ref_o, fps_origen, df_origen)
        except Exception:
            continue
        if f_ref <= f_actual and f_ref > mejor_frames:
            mejor_frames = f_ref
            mejor = (ref_o, ref_d)
 
    # Si ninguna referencia es anterior, usar la primera
    if mejor is None and refs:
        mejor = refs[0]
 
    return mejor
 
# ==================================================
# PROCESAR EXCEL
# ==================================================
 
def procesar_excel(
    workbook,
    fps_origen: Fraction,
    fps_destino: Fraction,
    df_origen: bool,
    df_destino: bool,
    refs: list,           # lista de (ref_origen_str, ref_destino_str)
    col_inpoint: str,
    fila_inicio: int,
) -> tuple:
    """
    Retorna (workbook_modificado, n_convertidos, n_errores, lista_de_errores)
    """
    ws = workbook.active
    n_ok = 0
    n_err = 0
    errores = []
 
    for row in range(fila_inicio, ws.max_row + 1):
        celda = ws[f"{col_inpoint}{row}"]
        valor = str(celda.value).strip() if celda.value else ""
 
        if not TC_PATTERN.match(valor):
            continue
 
        try:
            ref = elegir_referencia(valor, fps_origen, df_origen, refs)
            if ref is None:
                raise ValueError("Sin referencia disponible")
 
            nuevo_tc = convertir_tc(
                tc_actual=valor,
                ref_origen=ref[0],
                ref_destino=ref[1],
                fps_origen=fps_origen,
                fps_destino=fps_destino,
                df_origen=df_origen,
                df_destino=df_destino,
            )
            celda.value = nuevo_tc
            n_ok += 1
 
        except Exception as e:
            n_err += 1
            errores.append(f"Fila {row}: '{valor}' → {e}")
 
    return workbook, n_ok, n_err, errores
 
# ==================================================
# STREAMLIT UI
# ==================================================
 
st.set_page_config(
    page_title="TC Reconform Tool",
    layout="centered",
    page_icon="🎬"
)
 
# ---- CSS ----
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Space+Mono:wght@400;700&family=Syne:wght@400;600;800&display=swap');
 
html, body, [class*="css"] {
    font-family: 'Syne', sans-serif;
    background-color: #0d0d0f;
    color: #e8e4dc;
}
 
.stApp { background-color: #0d0d0f; }
 
h1, h2, h3 {
    font-family: 'Syne', sans-serif !important;
    font-weight: 800 !important;
    letter-spacing: -0.02em;
}
 
.stButton > button {
    background: #e8c84a !important;
    color: #0d0d0f !important;
    font-family: 'Space Mono', monospace !important;
    font-weight: 700 !important;
    border: none !important;
    border-radius: 2px !important;
    padding: 0.6rem 2rem !important;
    letter-spacing: 0.05em;
    text-transform: uppercase;
    transition: all 0.15s ease;
}
.stButton > button:hover {
    background: #f5d96b !important;
    transform: translateY(-1px);
}
 
.stTextInput > div > div > input,
.stNumberInput > div > div > input {
    font-family: 'Space Mono', monospace !important;
    background: #1a1a1f !important;
    border: 1px solid #2e2e38 !important;
    border-radius: 2px !important;
    color: #e8e4dc !important;
}
 
.stSelectbox > div > div {
    background: #1a1a1f !important;
    border: 1px solid #2e2e38 !important;
    border-radius: 2px !important;
}
 
.ref-row {
    background: #1a1a1f;
    border-left: 3px solid #e8c84a;
    padding: 0.75rem 1rem;
    margin-bottom: 0.5rem;
    border-radius: 0 2px 2px 0;
    font-family: 'Space Mono', monospace;
    font-size: 0.85rem;
}
 
.ref-row .reel-label {
    color: #e8c84a;
    font-weight: 700;
    font-size: 0.7rem;
    text-transform: uppercase;
    letter-spacing: 0.1em;
    margin-bottom: 0.3rem;
}
 
.divider {
    border: none;
    border-top: 1px solid #2e2e38;
    margin: 1.5rem 0;
}
 
.badge {
    display: inline-block;
    background: #1a1a1f;
    border: 1px solid #2e2e38;
    border-radius: 2px;
    padding: 0.2rem 0.6rem;
    font-family: 'Space Mono', monospace;
    font-size: 0.75rem;
    color: #888;
    margin-right: 0.5rem;
}
 
.badge.active {
    border-color: #e8c84a;
    color: #e8c84a;
}
</style>
""", unsafe_allow_html=True)
 
# ---- HEADER ----
st.markdown("# 🎬 TC Reconform Tool")
st.markdown("**Conversión proporcional multi-reel con soporte real para Drop Frame.**")
st.markdown('<hr class="divider">', unsafe_allow_html=True)
 
# ==================================================
# ARCHIVO
# ==================================================
archivo = st.file_uploader("📄 Archivo Excel (.xlsx)", type=["xlsx"])
 
# ==================================================
# FPS
# ==================================================
st.markdown("### Framerates")
col1, col2 = st.columns(2)
 
with col1:
    fps_origen_str = st.selectbox(
        "FPS **origen**",
        ["23.976", "24", "25", "29.97 NDF", "29.97 DF"],
        index=0
    )
 
with col2:
    fps_destino_str = st.selectbox(
        "FPS **destino**",
        ["29.97 DF", "29.97 NDF", "25", "24", "23.976"],
        index=0
    )
 
fps_origen  = FPS_MAP[fps_origen_str]
fps_destino = FPS_MAP[fps_destino_str]
df_origen   = fps_origen_str  == "29.97 DF"
df_destino  = fps_destino_str == "29.97 DF"
 
# ---- Badges de info ----
sep_origen  = ";" if df_origen  else ":"
sep_destino = ";" if df_destino else ":"
st.markdown(f"""
<span class='badge active'>ORIGEN: {fps_origen_str} · sep <code>{sep_origen}</code></span>
<span class='badge active'>DESTINO: {fps_destino_str} · sep <code>{sep_destino}</code></span>
""", unsafe_allow_html=True)
 
st.markdown('<hr class="divider">', unsafe_allow_html=True)
 
# ==================================================
# REFERENCIAS POR REEL
# ==================================================
st.markdown("### Referencias por reel")
st.markdown(
    "Ingresá un par de TC por cada reel (o cada vez que el TC "
    "haga un salto de hora). El algoritmo usa automáticamente "
    "el par cuyo TC origen sea el más cercano anterior al TC a convertir."
)
 
if "n_reels" not in st.session_state:
    st.session_state.n_reels = 1
 
col_add, col_rem = st.columns([1, 1])
with col_add:
    if st.button("＋ Agregar reel"):
        st.session_state.n_reels += 1
with col_rem:
    if st.button("－ Quitar último") and st.session_state.n_reels > 1:
        st.session_state.n_reels -= 1
 
refs_input = []
ex_o = "01:00:00:00"
ex_d = "01:00:00;00" if df_destino else "01:00:00:00"
 
for i in range(st.session_state.n_reels):
    st.markdown(f"<div class='ref-row'><div class='reel-label'>Reel {i+1}</div>", unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        ro = st.text_input(
            f"TC origen — Reel {i+1}",
            value=ex_o,
            key=f"ref_o_{i}",
            placeholder="HH:MM:SS:FF"
        )
    with c2:
        rd = st.text_input(
            f"TC destino — Reel {i+1}",
            value=ex_d,
            key=f"ref_d_{i}",
            placeholder="HH:MM:SS:FF o HH:MM:SS;FF"
        )
    refs_input.append((ro.strip(), rd.strip()))
    st.markdown("</div>", unsafe_allow_html=True)
 
st.markdown('<hr class="divider">', unsafe_allow_html=True)
 
# ==================================================
# CONFIG EXCEL
# ==================================================
st.markdown("### Configuración del Excel")
c1, c2 = st.columns(2)
with c1:
    col_inpoint = st.text_input("Columna INPOINT", value="A").upper().strip()
with c2:
    fila_inicio = st.number_input("Fila inicial", min_value=1, value=1, step=1)
 
st.markdown('<hr class="divider">', unsafe_allow_html=True)
 
# ==================================================
# VALIDACIÓN DE REFERENCIAS
# ==================================================
def validar_refs(refs, fps_o, df_o, fps_d, df_d):
    errores = []
    for i, (ro, rd) in enumerate(refs):
        if not TC_PATTERN.match(ro.replace(";", ":")):
            errores.append(f"Reel {i+1}: TC origen inválido → '{ro}'")
        if not TC_PATTERN.match(rd.replace(";", ":")):
            errores.append(f"Reel {i+1}: TC destino inválido → '{rd}'")
    return errores
 
# ==================================================
# BOTÓN PRINCIPAL
# ==================================================
if st.button("🚀  Convertir"):
 
    err_refs = validar_refs(refs_input, fps_origen, df_origen, fps_destino, df_destino)
 
    if err_refs:
        for e in err_refs:
            st.error(e)
 
    elif not archivo:
        st.error("⚠️ Subí un archivo Excel primero.")
 
    else:
        with st.spinner("Procesando..."):
            try:
                wb = load_workbook(archivo)
 
                wb, n_ok, n_err, errores = procesar_excel(
                    workbook=wb,
                    fps_origen=fps_origen,
                    fps_destino=fps_destino,
                    df_origen=df_origen,
                    df_destino=df_destino,
                    refs=refs_input,
                    col_inpoint=col_inpoint,
                    fila_inicio=int(fila_inicio),
                )
 
                output = io.BytesIO()
                wb.save(output)
                output.seek(0)
 
                nombre_base   = archivo.name.replace(".xlsx", "")
                nombre_salida = f"{nombre_base}_RECONFORM.xlsx"
 
                st.success(f"✅ Reconform completado — {n_ok} TC convertidos" +
                           (f", {n_err} errores" if n_err else "."))
 
                if errores:
                    with st.expander(f"Ver {n_err} error(es)"):
                        for e in errores:
                            st.code(e)
 
                st.download_button(
                    label="📥 Descargar Excel reconformado",
                    data=output,
                    file_name=nombre_salida,
                    mime=(
                        "application/vnd.openxmlformats-"
                        "officedocument.spreadsheetml.sheet"
                    )
                )
 
            except Exception as e:
                st.error(f"❌ Error al procesar el archivo: {e}")
                st.exception(e)
 
# ---- Footer ----
st.markdown('<hr class="divider">', unsafe_allow_html=True)
st.markdown(
    "<small style='color:#444; font-family:Space Mono,monospace'>"
    "TC Reconform Tool · aritmética exacta con Fraction · multi-reel · SMPTE DF</small>",
    unsafe_allow_html=True
)
