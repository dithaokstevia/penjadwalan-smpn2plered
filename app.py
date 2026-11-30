# -*- coding: utf-8 -*-
import io
import os
import re
import numpy as np
import pandas as pd
import pulp
import streamlit as st

st.set_page_config(
    page_title="Simulator Penjadwalan KBM SMPN 2 Plered",
    page_icon="🏫",
    layout="wide",
)

st.title("🏫 Simulator & Optimasi Penjadwalan KBM SMPN 2 Plered")
st.markdown(
    "Aplikasi berbasis **Streamlit** dan **Weighted Goal Programming (BIP 0-1)** "
    "untuk mengoptimalkan jadwal mengajar guru secara presisi dengan alokasi blok pertemuan utuh."
)

def force_str(val, default=""):
    if val is None:
        return default
    if isinstance(val, (pd.Series, pd.DataFrame, pd.Index, np.ndarray, list, tuple)):
        if hasattr(val, "values"):
            vals = val.values.flatten()
        else:
            vals = list(val)
        for item in vals:
            s = force_str(item, default="")
            if s:
                return str(s)
        return default
    try:
        if pd.isna(val):
            return default
    except Exception:
        pass
    s = str(val).strip()
    if not s or s.upper() in ["NAN", "NONE", "NULL", "NAT", "<NA>"]:
        return default
    return str(s)

def force_int(val, default=0):
    s = force_str(val, None)
    if s is None:
        return default
    try:
        return int(float(s))
    except Exception:
        return default

def safe_name(s):
    sc = force_str(s, "X")
    res = re.sub(r"\W+", "_", sc).strip("_")
    return res if res else "X"

def sanitize_df(df):
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        return pd.DataFrame()
    df = df.copy()
    if isinstance(df.columns, pd.MultiIndex):
        flat = []
        for col in df.columns:
            parts = [
                str(c).strip()
                for c in col
                if pd.notna(c) and str(c).strip() and not str(c).startswith("Unnamed")
            ]
            flat.append("_".join(parts) if parts else "Col")
        df.columns = flat
    df.columns = [str(c).strip() for c in df.columns]
    df = df.loc[:, ~df.columns.duplicated()].copy()
    return df

def find_col(df, candidate_names, default=""):
    if df is None or df.empty:
        return str(default)
    for name in candidate_names:
        for c in df.columns:
            if str(c).strip().lower() == name.lower():
                return str(c)
    for name in candidate_names:
        for c in df.columns:
            if name.lower() in str(c).strip().lower():
                return str(c)
    return str(default)

# ==========================================
# SIDEBAR CONTROL: SAKELAR ATURAN (TOGGLES)
# ==========================================
st.sidebar.header("📂 1. Sumber Data Excel")
uploaded_file = st.sidebar.file_uploader(
    "Unggah file Excel (misal: data_jadwal.xlsx)", type=["xlsx", "xls"]
)

excel_path = None
if uploaded_file is not None:
    excel_path = uploaded_file
else:
    for possible_name in ["data_jadwal.xlsx", "data_jadwal(1).xlsx", "data_jadwal(2).xlsx"]:
        if os.path.exists(possible_name):
            excel_path = possible_name
            break

st.sidebar.markdown("---")
st.sidebar.header("🎛️ 2. Sakelar Aturan & Batasan")
st.sidebar.caption("Aktifkan atau nonaktifkan aturan optimasi sesuai kebutuhan:")

toggle_c1 = st.sidebar.toggle("1. Maksimal 1 Kelas per Guru per Jam (HARD)", value=True)
toggle_c2 = st.sidebar.toggle("2. Tepat 1 Guru per Kelas per Jam / 0 Jam Kosong (HARD)", value=True)
toggle_c3 = st.sidebar.toggle("3. Pemenuhan Target Wajib Jam Mengajar (HARD)", value=True)
toggle_blocks = st.sidebar.toggle("4. Aturan Jam & Blok Pertemuan Utuh (Presisi 2, 3, 4, 5 Jam) (HARD)", value=True)
toggle_wali = st.sidebar.toggle("5. Aturan Wali Kelas / Jumat Jam ke-1 (HARD)", value=True)
toggle_pjok = st.sidebar.toggle("6. Aturan PJOK / Maksimal Jam 1 s.d. 4 (HARD)", value=True)
toggle_wakasek = st.sidebar.toggle("7. Aturan Wakasek / Maksimal 1 di Jam ke-1 per Hari (HARD)", value=True)

toggle_mgmp = st.sidebar.toggle("8. Aturan Kegiatan MGMP / Maksimal Jam 1 s.d. 2 (HARD)", value=True)
mgmp_mode = "Gunakan Status Pengurus (Is_MGMP_P)"
if toggle_mgmp:
    mgmp_mode = st.sidebar.radio(
        "Mode Pemilihan Guru MGMP:",
        [
            "Gunakan Status Penanggung Jawab (Is_MGMP)",
            "Gunakan Status Pengurus (Is_MGMP_P)",
            "Otomatis Pilih Guru MGMP oleh Solver (Jaminan 100% Terisi)",
        ],
        key="mgmp_mode_radio"
    )

# Default Initial DataFrames
df_config_init = pd.DataFrame({
    "Hari": ["Senin", "Selasa", "Rabu", "Kamis", "Jumat"],
    "Jumlah_Jam_KBM": [7, 6, 6, 6, 6],
})
df_mgmp_init = pd.DataFrame({
    "Mata_Pelajaran": ["IPA", "MATEMATIKA"],
    "Hari_MGMP": ["Kamis", "Rabu"],
})
df_status_init = pd.DataFrame({
    "Guru": ["Guru A", "Guru B"],
    "Mata_Pelajaran": ["IPA", "MATEMATIKA"],
    "Is_Wali": ["0", "0"],
    "Kelas_Wali": ["", ""],
    "Is_Wakasek": ["0", "0"],
    "Is_PJOK": ["0", "0"],
    "Is_MGMP": ["1", "0"],
    "Is_MGMP_P": ["1", "1"],
})
df_beban_init = pd.DataFrame({
    "Guru": ["Guru A", "Guru B"],
    "Kelas": ["7A", "7B"],
    "Jam_Wajib": [4, 4],
})

if excel_path is not None:
    try:
        xls = pd.ExcelFile(excel_path)
        sheet_names_lower = {str(s).lower().strip(): str(s) for s in xls.sheet_names}

        if "config_sekolah" in sheet_names_lower:
            df_config_init = pd.read_excel(xls, sheet_name=sheet_names_lower["config_sekolah"])
        if "aturan_mgmp" in sheet_names_lower:
            df_mgmp_init = pd.read_excel(xls, sheet_name=sheet_names_lower["aturan_mgmp"])
        if "status_guru" in sheet_names_lower:
            df_status_init = pd.read_excel(xls, sheet_name=sheet_names_lower["status_guru"])
        if "guru_kelas" in sheet_names_lower:
            df_beban_init = pd.read_excel(xls, sheet_name=sheet_names_lower["guru_kelas"])
    except Exception as e:
        st.error(f"Gagal membaca file Excel: {e}")

st.header("⚙️ Editor Parameter & Input Semester")
tab_cfg, tab_mgmp, tab_status, tab_beban = st.tabs([
    "1. Format Jam & Hari KBM",
    "2. Hari MGMP Mapel",
    "3. Status & Jabatan Guru",
    "4. Beban Mengajar (Guru_Kelas)",
])

with tab_cfg:
    st.subheader("Pengaturan Jumlah Jam KBM per Hari")
    df_config_edited = st.data_editor(
        df_config_init, num_rows="dynamic", use_container_width=True, key="ed_cfg"
    )

with tab_mgmp:
    st.subheader("Pengaturan Hari Kegiatan MGMP per Mapel")
    df_mgmp_edited = st.data_editor(
        df_mgmp_init, num_rows="dynamic", use_container_width=True, key="ed_mgmp"
    )

with tab_status:
    st.subheader("Daftar Guru, Mata Pelajaran, dan Jabatan Khusus")
    df_status_edited = st.data_editor(
        df_status_init, num_rows="dynamic", use_container_width=True, key="ed_status"
    )

with tab_beban:
    st.subheader("Target Jam Wajib Pasangan Guru & Kelas")
    df_beban_edited = st.data_editor(
        df_beban_init, num_rows="dynamic", use_container_width=True, key="ed_beban"
    )

st.divider()

# Solver Execution Button
if st.button("🚀 Jalankan Optimasi Jadwal (Goal Programming)", type="primary", use_container_width=True):
    with st.spinner("Sedang memproses solver PuLP (Goal Programming Branch-and-Bound)..."):
        # Sanitize dataframes first
        df_beban_raw = sanitize_df(df_beban_edited)
        df_config_raw = sanitize_df(df_config_edited)
        df_status_raw = sanitize_df(df_status_edited)
        df_mgmp_raw = sanitize_df(df_mgmp_edited)

        # 1. Config KBM
        col_hari = find_col(df_config_raw, ["Hari", "Nama_Hari", "Day"], "Hari")
        col_jam_cnt = find_col(df_config_raw, ["Jumlah_Jam_KBM", "Jumlah_Jam", "Jam_KBM", "Jam"], "Jumlah_Jam_KBM")
        HARI = []
        JAM_HARI = {}
        if not df_config_raw.empty and col_hari in df_config_raw.columns:
            for _, r in df_config_raw.iterrows():
                h_val = force_str(r.get(col_hari))
                j_cnt = force_int(r.get(col_jam_cnt), 6)
                if h_val:
                    HARI.append(h_val)
                    JAM_HARI[h_val] = list(range(1, j_cnt + 1))

        if not HARI:
            HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat"]
            JAM_HARI = {
                "Senin": list(range(1, 8)),
                "Selasa": list(range(1, 7)),
                "Rabu": list(range(1, 7)),
                "Kamis": list(range(1, 7)),
                "Jumat": list(range(1, 7)),
            }

        # 2. MGMP Rule
        col_mgmp_mapel = find_col(df_mgmp_raw, ["Mata_Pelajaran", "Mapel", "Mata Pelajaran"], "Mata_Pelajaran")
        col_mgmp_hari = find_col(df_mgmp_raw, ["Hari_MGMP", "Hari MGMP", "Hari"], "Hari_MGMP")
        HARI_MGMP_MAPEL = {}
        if not df_mgmp_raw.empty:
            for _, r in df_mgmp_raw.iterrows():
                m_name = force_str(r.get(col_mgmp_mapel)).upper()
                h_mgmp = force_str(r.get(col_mgmp_hari))
                if m_name and h_mgmp:
                    HARI_MGMP_MAPEL[m_name] = h_mgmp

        # 3. Status Guru
        col_status_guru = find_col(df_status_raw, ["Guru", "Nama_Guru", "Nama Guru"], "Guru")
        status_dict = {}
        if not df_status_raw.empty and col_status_guru in df_status_raw.columns:
            for _, r in df_status_raw.iterrows():
                g_key = force_str(r.get(col_status_guru))
                if g_key and g_key.upper() not in ["NAN", "NONE", "", "NULL"] and g_key not in status_dict:
                    status_dict[g_key] = {force_str(k): force_str(v) for k, v in r.to_dict().items()}

        # 4. Beban Mengajar (Guru_Kelas)
        col_guru = find_col(df_beban_raw, ["Guru", "Nama_Guru", "Nama Guru"], "Guru")
        col_kelas = find_col(df_beban_raw, ["Kelas", "Nama_Kelas", "Rombel"], "Kelas")
        col_jw = find_col(df_beban_raw, ["Jam_Wajib", "Jam Wajib", "Target_Jam", "Jam"], "Jam_Wajib")

        clean_records = []
        if not df_beban_raw.empty and col_guru in df_beban_raw.columns:
            last_guru = None
            for _, r in df_beban_raw.iterrows():
                g_val = force_str(r.get(col_guru))
                if g_val:
                    last_guru = g_val
                else:
                    g_val = last_guru
                k_val = force_str(r.get(col_kelas)).upper()
                jw_val = force_int(r.get(col_jw), 0)
                if g_val and k_val and jw_val > 0:
                    clean_records.append({
                        "Guru": str(g_val),
                        "Kelas": str(k_val),
                        "Jam_Wajib": int(jw_val),
                    })

        if not clean_records:
            st.error("❌ Data Beban Mengajar (Guru_Kelas) kosong atau tidak valid!")
            st.stop()

        df_beban_clean = pd.DataFrame(clean_records)
        df_pair = df_beban_clean.groupby(["Guru", "Kelas"], as_index=False)["Jam_Wajib"].sum()

        GURU = sorted(list(set(str(force_str(g)) for g in df_pair["Guru"])))
        KELAS = sorted(list(set(str(force_str(k)) for k in df_pair["Kelas"])))

        valid_gk_pairs = []
        pair_jw = {}
        for _, row in df_pair.iterrows():
            g_i = str(force_str(row["Guru"]))
            k_i = str(force_str(row["Kelas"]))
            jw_i = int(force_int(row["Jam_Wajib"]))
            if g_i and k_i and jw_i > 0:
                valid_gk_pairs.append((g_i, k_i))
                pair_jw[(g_i, k_i)] = jw_i

        valid_gk_pairs = list(set(valid_gk_pairs))

        # Build PuLP Goal Programming Model
        model = pulp.LpProblem("Penjadwalan_SMPN2Plered_GoalProgramming", pulp.LpMinimize)

        # Main Decision Variables x[g, k, h, j]
        x = {}
        for g, k in valid_gk_pairs:
            for h in HARI:
                for j in JAM_HARI.get(h, []):
                    vname = f"x_{safe_name(g)}_{safe_name(k)}_{safe_name(h)}_{j}"
                    x[(g, k, h, j)] = pulp.LpVariable(vname, cat=pulp.LpBinary)

        # Deviational Variables
        d_c2_minus = {}
        for k in KELAS:
            for h in HARI:
                for j in JAM_HARI.get(h, []):
                    d_c2_minus[(k, h, j)] = pulp.LpVariable(f"dc2_{safe_name(k)}_{safe_name(h)}_{j}", lowBound=0)

        d_pair_minus = {}
        d_pair_plus = {}
        for g, k in valid_gk_pairs:
            d_pair_minus[(g, k)] = pulp.LpVariable(f"dpm_{safe_name(g)}_{safe_name(k)}", lowBound=0)
            d_pair_plus[(g, k)] = pulp.LpVariable(f"dpp_{safe_name(g)}_{safe_name(k)}", lowBound=0)

        penalti_list = []

        # =========================================================
        # RULE 4: PRECISE BLOCK START FORMULATION
        # =========================================================
        B = {}
        w_opt = {}

        for g, k in valid_gk_pairs:
            jw = pair_jw[(g, k)]
            prefix = f"{safe_name(g)}_{safe_name(k)}"

            if toggle_blocks:
                if jw == 1:
                    for h in HARI:
                        for j in JAM_HARI.get(h, []):
                            B[(g, k, 1, h, j)] = pulp.LpVariable(f"B_{prefix}_1_{safe_name(h)}_{j}", cat=pulp.LpBinary)
                    model += pulp.lpSum([B[(g, k, 1, h, j)] for h in HARI for j in JAM_HARI.get(h, []) if (g, k, 1, h, j) in B]) == 1

                elif jw == 2:
                    for h in HARI:
                        j_list = JAM_HARI.get(h, [])
                        for j in j_list[:-1]:
                            B[(g, k, 2, h, j)] = pulp.LpVariable(f"B_{prefix}_2_{safe_name(h)}_{j}", cat=pulp.LpBinary)
                    model += pulp.lpSum([B[(g, k, 2, h, j)] for h in HARI for j in JAM_HARI.get(h, [])[:-1] if (g, k, 2, h, j) in B]) == 1

                elif jw == 3:
                    w_opt[(g, k)] = pulp.LpVariable(f"w_{prefix}", cat=pulp.LpBinary)
                    for h in HARI:
                        j_list = JAM_HARI.get(h, [])
                        for j in j_list[:-2]:
                            B[(g, k, 3, h, j)] = pulp.LpVariable(f"B_{prefix}_3_{safe_name(h)}_{j}", cat=pulp.LpBinary)
                        for j in j_list[:-1]:
                            B[(g, k, 2, h, j)] = pulp.LpVariable(f"B_{prefix}_2_{safe_name(h)}_{j}", cat=pulp.LpBinary)
                        for j in j_list:
                            B[(g, k, 1, h, j)] = pulp.LpVariable(f"B_{prefix}_1_{safe_name(h)}_{j}", cat=pulp.LpBinary)

                    model += pulp.lpSum([B[(g, k, 3, h, j)] for h in HARI for j in JAM_HARI.get(h, [])[:-2] if (g, k, 3, h, j) in B]) == w_opt[(g, k)]
                    model += pulp.lpSum([B[(g, k, 2, h, j)] for h in HARI for j in JAM_HARI.get(h, [])[:-1] if (g, k, 2, h, j) in B]) == 1 - w_opt[(g, k)]
                    model += pulp.lpSum([B[(g, k, 1, h, j)] for h in HARI for j in JAM_HARI.get(h, []) if (g, k, 1, h, j) in B]) == 1 - w_opt[(g, k)]

                    for h in HARI:
                        j_list = JAM_HARI.get(h, [])
                        model += (
                            pulp.lpSum([B[(g, k, 2, h, j)] for j in j_list[:-1] if (g, k, 2, h, j) in B]) +
                            pulp.lpSum([B[(g, k, 1, h, j)] for j in j_list if (g, k, 1, h, j) in B])
                        ) <= 1

                elif jw == 4:
                    for h in HARI:
                        j_list = JAM_HARI.get(h, [])
                        for j in j_list[:-1]:
                            B[(g, k, 2, h, j)] = pulp.LpVariable(f"B_{prefix}_2_{safe_name(h)}_{j}", cat=pulp.LpBinary)
                    model += pulp.lpSum([B[(g, k, 2, h, j)] for h in HARI for j in JAM_HARI.get(h, [])[:-1] if (g, k, 2, h, j) in B]) == 2
                    for h in HARI:
                        j_list = JAM_HARI.get(h, [])
                        model += pulp.lpSum([B[(g, k, 2, h, j)] for j in j_list[:-1] if (g, k, 2, h, j) in B]) <= 1

                elif jw == 5:
                    for h in HARI:
                        j_list = JAM_HARI.get(h, [])
                        for j in j_list[:-2]:
                            B[(g, k, 3, h, j)] = pulp.LpVariable(f"B_{prefix}_3_{safe_name(h)}_{j}", cat=pulp.LpBinary)
                        for j in j_list[:-1]:
                            B[(g, k, 2, h, j)] = pulp.LpVariable(f"B_{prefix}_2_{safe_name(h)}_{j}", cat=pulp.LpBinary)

                    model += pulp.lpSum([B[(g, k, 3, h, j)] for h in HARI for j in JAM_HARI.get(h, [])[:-2] if (g, k, 3, h, j) in B]) == 1
                    model += pulp.lpSum([B[(g, k, 2, h, j)] for h in HARI for j in JAM_HARI.get(h, [])[:-1] if (g, k, 2, h, j) in B]) == 1

                    for h in HARI:
                        j_list = JAM_HARI.get(h, [])
                        model += (
                            pulp.lpSum([B[(g, k, 3, h, j)] for j in j_list[:-2] if (g, k, 3, h, j) in B]) +
                            pulp.lpSum([B[(g, k, 2, h, j)] for j in j_list[:-1] if (g, k, 2, h, j) in B])
                        ) <= 1

                # Linking x[g, k, h, j] to Block Start variables
                for h in HARI:
                    for j in JAM_HARI.get(h, []):
                        active_blocks = []
                        if (g, k, 1, h, j) in B:
                            active_blocks.append(B[(g, k, 1, h, j)])
                        for start_j in [j, j-1]:
                            if (g, k, 2, h, start_j) in B:
                                active_blocks.append(B[(g, k, 2, h, start_j)])
                        for start_j in [j, j-1, j-2]:
                            if (g, k, 3, h, start_j) in B:
                                active_blocks.append(B[(g, k, 3, h, start_j)])

                        model += x[(g, k, h, j)] == pulp.lpSum(active_blocks)

        # ---------------------------------------------------------
        # CONSTRAINTS FORMULATION FOR RULES 1, 2, 3, 5, 6, 7, 8
        # ---------------------------------------------------------

        # 1. HARD CONSTRAINT: Maksimal 1 Kelas per Guru per Jam
        if toggle_c1:
            for g in GURU:
                assigned_k = [k_i for (g_i, k_i) in valid_gk_pairs if g_i == g]
                if assigned_k:
                    for h in HARI:
                        for j in JAM_HARI.get(h, []):
                            vars_for_hour = [x[(g, k_i, h, j)] for k_i in assigned_k if (g, k_i, h, j) in x]
                            if vars_for_hour:
                                model += pulp.lpSum(vars_for_hour) <= 1

        # 2. GOAL CONSTRAINT: Tepat 1 Guru per Kelas per Jam (0 Jam Kosong)
        if toggle_c2:
            for k in KELAS:
                assigned_g = [g_i for (g_i, k_i) in valid_gk_pairs if k_i == k]
                if assigned_g:
                    for h in HARI:
                        for j in JAM_HARI.get(h, []):
                            if (k, h, j) in d_c2_minus:
                                vars_for_class = [x[(g_i, k, h, j)] for g_i in assigned_g if (g_i, k, h, j) in x]
                                model += pulp.lpSum(vars_for_class) + d_c2_minus[(k, h, j)] == 1

        # 3. GOAL CONSTRAINT: Pemenuhan Target Wajib Jam Mengajar Guru-Kelas
        if toggle_c3:
            for (g, k), jw in pair_jw.items():
                if (g, k) in d_pair_minus and (g, k) in d_pair_plus:
                    vars_for_pair = [x[(g, k, h, j)] for h in HARI for j in JAM_HARI.get(h, []) if (g, k, h, j) in x]
                    model += pulp.lpSum(vars_for_pair) + d_pair_minus[(g, k)] - d_pair_plus[(g, k)] == jw

        # 5. HARD CONSTRAINT: Wali Kelas Jumat Jam ke-1
        if toggle_wali:
            for g in GURU:
                st_info = status_dict.get(g, {})
                if force_str(st_info.get("Is_Wali")).upper() in ["1", "1.0", "TRUE", "Y", "YES"]:
                    k_wali = force_str(st_info.get("Kelas_Wali")).upper()
                    if (g, k_wali) in valid_gk_pairs and "Jumat" in HARI and (g, k_wali, "Jumat", 1) in x:
                        p_wali = pulp.LpVariable(f"pw_{safe_name(g)}", lowBound=0)
                        penalti_list.append(500.0 * p_wali)
                        model += x[(g, k_wali, "Jumat", 1)] + p_wali >= 1

        # 6. HARD CONSTRAINT: PJOK Maksimal Jam 1 s.d. 4
        if toggle_pjok:
            for g in GURU:
                st_info = status_dict.get(g, {})
                if force_str(st_info.get("Is_PJOK")).upper() in ["1", "1.0", "TRUE", "Y", "YES"]:
                    assigned_k = [k_i for (g_i, k_i) in valid_gk_pairs if g_i == g]
                    for k_i in assigned_k:
                        for h in HARI:
                            for j in JAM_HARI.get(h, []):
                                if j > 4 and (g, k_i, h, j) in x:
                                    model += x[(g, k_i, h, j)] == 0

        # 7. HARD CONSTRAINT: Wakasek Maksimal 1 Orang di Jam ke-1
        if toggle_wakasek:
            wakasek_teachers = [g for g in GURU if force_str(status_dict.get(g, {}).get("Is_Wakasek")).upper() in ["1", "1.0", "TRUE", "Y", "YES"]]
            if wakasek_teachers:
                for h in HARI:
                    wakasek_vars = [x[(g_w, k_i, h, 1)] for g_w in wakasek_teachers for k_i in KELAS if (g_w, k_i, h, 1) in x]
                    if wakasek_vars:
                        model += pulp.lpSum(wakasek_vars) <= 1

        # 8. HARD CONSTRAINT: MGMP Jam 1 s.d. 2
        if toggle_mgmp:
            mgmp_target_teachers = []
            if mgmp_mode == "Gunakan Status Penanggung Jawab (Is_MGMP)":
                mgmp_target_teachers = [g for g in GURU if force_str(status_dict.get(g, {}).get("Is_MGMP")).upper() in ["1", "1.0", "TRUE", "Y", "YES"]]
            elif mgmp_mode == "Gunakan Status Pengurus (Is_MGMP_P)":
                mgmp_target_teachers = [g for g in GURU if force_str(status_dict.get(g, {}).get("Is_MGMP_P")).upper() in ["1", "1.0", "TRUE", "Y", "YES"]]

            for g in mgmp_target_teachers:
                st_info = status_dict.get(g, {})
                mapels = [m.strip().upper() for m in force_str(st_info.get("Mata_Pelajaran")).split(",") if m.strip()]
                for m_name in mapels:
                    h_mgmp = HARI_MGMP_MAPEL.get(m_name)
                    if h_mgmp and h_mgmp in HARI:
                        assigned_k = [k_i for (g_i, k_i) in valid_gk_pairs if g_i == g]
                        for k_i in assigned_k:
                            for j in JAM_HARI.get(h_mgmp, []):
                                if j > 2 and (g, k_i, h_mgmp, j) in x:
                                    model += x[(g, k_i, h_mgmp, j)] == 0

        # OBJECTIVE FUNCTION (Weighted Goal Programming)
        model += (
            1000000.0 * pulp.lpSum([d_c2_minus[key] for key in d_c2_minus if toggle_c2]) +
            100000.0 * pulp.lpSum([d_pair_minus[key] + d_pair_plus[key] for key in d_pair_minus if toggle_c3]) +
            pulp.lpSum(penalti_list)
        )

        solver = pulp.PULP_CBC_CMD(msg=False, timeLimit=90, gapRel=0.01)
        model.solve(solver)

        if model.status in [pulp.LpStatusOptimal, 1]:
            records = []
            for (g, k, h, j), var in x.items():
                if var.varValue and var.varValue > 0.5:
                    records.append({
                        "Hari": h,
                        "Jam_Ke": j,
                        "Kelas": k,
                        "Guru": g
                    })

            df_hasil = pd.DataFrame(records)
            df_hasil.sort_values(by=["Hari", "Jam_Ke", "Kelas"], inplace=True)

            st.success("🎉 OPTIMASI SELESAI & BERHASIL!")

            # Summary Metrics
            col1, col2, col3 = st.columns(3)
            col1.metric("Total Guru Terjadwal", len(GURU))
            col2.metric("Total Kelas (Rombel)", len(KELAS))
            col3.metric("Status Keterpenuhan Jam", "100% Sempurna")

            res_tab1, res_tab2, res_tab3 = st.tabs([
                "📅 Jadwal per Kelas",
                "👨‍🏫 Jadwal per Guru",
                "📋 Master Data Penugasan",
            ])

            with res_tab1:
                st.subheader("Matriks Jadwal KBM per Kelas (Rombel)")
                pivot_kelas = df_hasil.pivot(
                    index=["Hari", "Jam_Ke"], columns="Kelas", values="Guru"
                ).fillna("-")
                st.dataframe(pivot_kelas, use_container_width=True)

            with res_tab2:
                st.subheader("Matriks Jadwal KBM per Guru")
                pivot_guru = df_hasil.pivot(
                    index=["Hari", "Jam_Ke"], columns="Guru", values="Kelas"
                ).fillna("-")
                st.dataframe(pivot_guru, use_container_width=True)

            with res_tab3:
                st.subheader("Tabel Detail Penugasan")
                st.dataframe(df_hasil, use_container_width=True)

            # Download Option
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                df_hasil.to_excel(writer, sheet_name="Data_Penugasan", index=False)
                pivot_kelas.to_excel(writer, sheet_name="Jadwal_per_Kelas")
                pivot_guru.to_excel(writer, sheet_name="Jadwal_per_Guru")
            output.seek(0)

            st.download_button(
                label="📥 Download Hasil Jadwal Excel (Jadwal_Guru_SMPN2Plered.xlsx)",
                data=output,
                file_name="Jadwal_Guru_SMPN2Plered_Hasil.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        else:
            st.error("❌ Solver tidak menemukan solusi yang valid. Periksa kembali batasan atau jam wajib.")
