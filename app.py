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
# ==================================================

def tc_to_frames(tc: str, fps: Fraction) -> int:
    tc = tc.replace(";", ":")
    h, m, s, f = map(int, tc.split(":"))
    total_seconds = h * 3600 + m * 60 + s
    return int(Fraction(total_seconds) * fps) + f

# ==================================================
# FRAMES -> DROP FRAME
# ==================================================

def frames_to_dropframe_tc(total_frames: int) -> str:
    fp10 = 17982
    fpm  = 1798
    fph  = 107892

    frames = total_frames % (fph * 24)
    if frames < 0:
        frames = 0

    m_rem = frames % fp10
    extra = 0 if m_rem < 2 else 2 + 2 * ((m_rem - 2) // fpm)
    frames += extra

    hh = frames // (30 * 3600); frames %= (30 * 3600)
    mm = frames // (30 * 60);   frames %= (30 * 60)
    ss = frames // 30;          ff = frames % 30

    return f"{hh:02}:{mm:02}:{ss:02};{ff:02}"

# ==================================================
# FRAMES -> NDF (CORREGIDO)
# ==================================================

def frames_to_ndf_tc(total_frames: int, fps: Fraction) -> str:
    if total_frames < 0:
        total_frames = 0

    total_seconds = Fraction(total_frames, fps)

    hh = int(total_seconds // 3600)
    total_seconds -= hh * 3600

    mm = int(total_seconds // 60)
    total_seconds -= mm * 60

    ss = int(total_seconds)
    total_seconds -= ss

    ff = int(total_seconds * fps)  # exacto

    return f"{hh:02}:{mm:02}:{ss:02}:{ff:02}"

# ==================================================
# TC -> FRAMES OFFSET / CONVERSION
# ==================================================

def convertir_proporcional(tc, ref_o, ref_d, fps_o, fps_d, df_d):
    f_tc    = tc_to_frames(tc, fps_o)
    f_ref_o = tc_to_frames(ref_o, fps_o)
    f_ref_d = tc_to_frames(ref_d, fps_d)

    dist = f_tc - f_ref_o
    ratio = fps_d / fps_o

    nueva_dist = int(Fraction(dist) * ratio + Fraction(1, 2))
    nuevo_total = f_ref_d + nueva_dist

    return frames_to_dropframe_tc(nuevo_total) if df_d else frames_to_ndf_tc(nuevo_total, fps_d)


def convertir_offset(tc, ref_o, ref_d, fps, df):
    f_tc    = tc_to_frames(tc, fps)
    f_ref_o = tc_to_frames(ref_o, fps)
    f_ref_d = tc_to_frames(ref_d, fps)

    offset = f_ref_d - f_ref_o
    nuevo_total = f_tc + offset

    return frames_to_dropframe_tc(nuevo_total) if df else frames_to_ndf_tc(nuevo_total, fps)

# ==================================================
# SELECCIÓN REEL (CORREGIDA)
# ==================================================

def elegir_ref(tc, fps, refs):
    f_tc = tc_to_frames(tc, fps)

    for ref_o, ref_d in refs:
        try:
            f_r = tc_to_frames(ref_o, fps)
            if f_r == f_tc:
                return (ref_o, ref_d)
        except:
            continue

    mejor = None
    mejor_f = -1

    for ref_o, ref_d in refs:
        try:
            f_r = tc_to_frames(ref_o, fps)
        except:
            continue

        if f_r <= f_tc and f_r > mejor_f:
            mejor_f = f_r
            mejor = (ref_o, ref_d)

    return mejor if mejor else refs[0]

# ==================================================
# EXCEL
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
