@@ -0,0 +1,797 @@
# -*- coding: utf-8 -*-
import io
import os
import re
import numpy as np
import pandas as pd
import pulp
import streamlit as st
import matplotlib.pyplot as plt

st.set_page_config(
    page_title="Simulator Penjadwalan KBM SMPN 2 Plered",
    page_icon="🏫",
    layout="wide",
)

st.title("🏫 Simulator & Optimasi Penjadwalan KBM SMPN 2 Plered")
st.markdown(
    "Aplikasi berbasis **Streamlit** dan **Weighted Goal Programming (BIP 0-1)** "
    "untuk mengoptimalkan jadwal mengajar guru dan KBM kelas secara fleksibel dan presisi."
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

def pecah_blok_jam(jam, pecah_3_jam=False):
    if jam == 2:
        return [2]
    elif jam == 3:
        return [2, 1] if pecah_3_jam else [3]
    elif jam == 4:
        return [2, 2]
    elif jam == 5:
        return [3, 2]
    else:
        return [jam]

# Initialize Session State
if "solved" not in st.session_state:
    st.session_state["solved"] = False
if "df_hasil" not in st.session_state:
    st.session_state["df_hasil"] = None
if "df_beban_clean" not in st.session_state:
    st.session_state["df_beban_clean"] = None
if "df_config_clean" not in st.session_state:
    st.session_state["df_config_clean"] = None
if "mgmp_selected_info" not in st.session_state:
    st.session_state["mgmp_selected_info"] = []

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
    for possible_name in ["data_jadwal(1).xlsx", "data_jadwal.xlsx", "data_jadwal(2).xlsx"]:
        if os.path.exists(possible_name):
            excel_path = possible_name
            break

st.sidebar.markdown("---")
st.sidebar.header("🎛️ 2. Sakelar Aturan & Batasan")
st.sidebar.caption("Aktifkan atau nonaktifkan aturan optimasi sesuai kebutuhan:")

toggle_c1 = st.sidebar.toggle("1. Maksimal 1 Kelas per Guru per Jam (HARD)", value=True)
toggle_c2 = st.sidebar.toggle("2. Tepat 1 Guru per Kelas per Jam / 0 Jam Kosong (HARD)", value=True)
toggle_c3 = st.sidebar.toggle("3. Pemenuhan Target Wajib Jam Mengajar (HARD)", value=True)
toggle_blocks = st.sidebar.toggle("4. Aturan Blok Pertemuan Utuh (2 Jam / 3 Jam / 4 Jam 2+2 / 5 Jam 3+2) (HARD)", value=True)
toggle_pecah_3_jam = st.sidebar.toggle("   └─ Pecah Mapel 3 Jam menjadi 2 Jam + 1 Jam (Hari Berbeda)", value=False)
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
        df_config = sanitize_df(df_config_edited)
        df_status_raw = sanitize_df(df_status_edited)
        df_mgmp_raw = sanitize_df(df_mgmp_edited)

        # 1. Config KBM
        col_hari = find_col(df_config, ["Hari", "Nama_Hari", "Day"], "Hari")
        col_jam_cnt = find_col(df_config, ["Jumlah_Jam_KBM", "Jumlah_Jam", "Jam_KBM", "Jam"], "Jumlah_Jam_KBM")
        HARI = []
        JAM_HARI = {}
        if not df_config.empty and col_hari in df_config.columns:
            for _, r in df_config.iterrows():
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
        col_mapel_beban = find_col(df_beban_raw, ["Mata_Pelajaran", "Mapel", "Mata Pelajaran"], "Mata_Pelajaran")

        clean_records = []
        pair_mapel = {}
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
                m_val = force_str(r.get(col_mapel_beban))
                if g_val and k_val and jw_val > 0:
                    clean_records.append({
                        "Guru": str(g_val),
                        "Kelas": str(k_val),
                        "Mata_Pelajaran": m_val,
                        "Jam_Wajib": int(jw_val),
                    })
                    if not m_val:
                        m_val = force_str(status_dict.get(g_val, {}).get("Mata_Pelajaran"))
                    pair_mapel[(str(g_val), str(k_val))] = m_val

        if not clean_records:
            st.error("❌ Data Beban Mengajar (Guru_Kelas) kosong atau tidak valid!")
            st.stop()

        df_beban = pd.DataFrame(clean_records)
        df_pair = df_beban.groupby(["Guru", "Kelas"], as_index=False)["Jam_Wajib"].sum()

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

        var_keys = []
        for g, k in valid_gk_pairs:
            sg, sk = str(g), str(k)
            for h in HARI:
                sh = str(h)
                for j in JAM_HARI.get(sh, []):
                    sj = int(j)
                    var_keys.append((sg, sk, sh, sj))

        pair_keys = [(str(g), str(k)) for (g, k) in valid_gk_pairs]
        c2_keys = [(str(k), str(h), int(j)) for k in KELAS for h in HARI for j in JAM_HARI.get(str(h), [])]
        dh_keys = [(str(g), str(h)) for g in GURU for h in HARI]

        gap_keys = []
        for g, k in valid_gk_pairs:
            sg, sk = str(g), str(k)
            for h in HARI:
                sh = str(h)
                j_list = JAM_HARI.get(sh, [])
                for idx in range(len(j_list) - 2):
                    gap_keys.append((sg, sk, sh, int(j_list[idx])))

        # Decision Variables
        x = {}
        for g, k, h, j in var_keys:
            sg, sk, sh, sj = str(g), str(k), str(h), int(j)
            vname = f"x_{safe_name(sg)}_{safe_name(sk)}_{safe_name(sh)}_{sj}"
            x[(sg, sk, sh, sj)] = pulp.LpVariable(vname, cat=pulp.LpBinary)

        # Deviational & Auxiliary Variables
        d_pair_minus = {}
        d_pair_plus = {}
        for g, k in pair_keys:
            sg, sk = str(g), str(k)
            d_pair_minus[(sg, sk)] = pulp.LpVariable(f"dp_minus_{safe_name(sg)}_{safe_name(sk)}", lowBound=0)
            d_pair_plus[(sg, sk)] = pulp.LpVariable(f"dp_plus_{safe_name(sg)}_{safe_name(sk)}", lowBound=0)

        d_c2_minus = {}
        for k, h, j in c2_keys:
            sk, sh, sj = str(k), str(h), int(j)
            d_c2_minus[(sk, sh, sj)] = pulp.LpVariable(f"dc2_minus_{safe_name(sk)}_{safe_name(sh)}_{sj}", lowBound=0)

        z_gap = {}
        for g, k, h, j in gap_keys:
            sg, sk, sh, sj = str(g), str(k), str(h), int(j)
            z_gap[(sg, sk, sh, sj)] = pulp.LpVariable(f"zgap_{safe_name(sg)}_{safe_name(sk)}_{safe_name(sh)}_{sj}", lowBound=0)

        penalti_list = []

        # MGMP Mode Selection
        mgmp_teachers = set()
        mgmp_info_list = []

        if toggle_mgmp:
            if mgmp_mode == "Gunakan Status Penanggung Jawab (Is_MGMP)":
                for g in GURU:
                    st_info = status_dict.get(str(g), {})
                    val = force_str(st_info.get("Is_MGMP")).upper()
                    if val in ["1", "1.0", "TRUE", "Y", "YES"]:
                        mgmp_teachers.add(str(g))
                        m_raw = force_str(st_info.get("Mata_Pelajaran"))
                        mgmp_info_list.append({"Guru": g, "Mata_Pelajaran": m_raw, "Mode": "Penanggung Jawab (Is_MGMP)"})
            elif mgmp_mode == "Gunakan Status Pengurus (Is_MGMP_P)":
                for g in GURU:
                    st_info = status_dict.get(str(g), {})
                    val_p = force_str(st_info.get("Is_MGMP_P")).upper()
                    if val_p in ["1", "1.0", "TRUE", "Y", "YES"]:
                        mgmp_teachers.add(str(g))
                        m_raw = force_str(st_info.get("Mata_Pelajaran"))
                        mgmp_info_list.append({"Guru": g, "Mata_Pelajaran": m_raw, "Mode": "Pengurus (Is_MGMP_P)"})
            elif mgmp_mode == "Otomatis Pilih Guru MGMP oleh Solver (Jaminan 100% Terisi)":
                # Decision variable y[g] for automatic MGMP selection
                y_mgmp = {}
                for g in GURU:
                    st_info = status_dict.get(str(g), {})
                    m_raw = force_str(st_info.get("Mata_Pelajaran")).upper()
                    if any(m in HARI_MGMP_MAPEL for m in [x.strip() for x in m_raw.split(",") if x.strip()]):
                        y_mgmp[g] = pulp.LpVariable(f"ymgmp_{safe_name(g)}", cat=pulp.LpBinary)
                        mgmp_teachers.add(g)
                        mgmp_info_list.append({"Guru": g, "Mata_Pelajaran": m_raw, "Mode": "Otomatis Solver"})

        st.session_state["mgmp_selected_info"] = mgmp_info_list

        # ---------------------------------------------------------
        # CONSTRAINTS FORMULATION
        # ---------------------------------------------------------

        # 1. HARD CONSTRAINT: Maksimal 1 Kelas per Guru per Jam
        if toggle_c1:
            for g in GURU:
                sg = str(g)
                assigned_k = [k_i for (g_i, k_i) in valid_gk_pairs if g_i == sg]
                if assigned_k:
                    for h in HARI:
                        sh = str(h)
                        for j in JAM_HARI.get(sh, []):
                            j_i = int(j)
                            vars_for_hour = [x[(sg, str(k_i), sh, j_i)] for k_i in assigned_k if (sg, str(k_i), sh, j_i) in x]
                            if vars_for_hour:
                                model += pulp.lpSum(vars_for_hour) <= 1

        # 2. GOAL CONSTRAINT: Tepat 1 Guru per Kelas per Jam (0 Jam Kosong)
        if toggle_c2:
            for k in KELAS:
                sk = str(k)
                assigned_g = [g_i for (g_i, k_i) in valid_gk_pairs if k_i == sk]
                if assigned_g:
                    for h in HARI:
                        sh = str(h)
                        for j in JAM_HARI.get(sh, []):
                            j_i = int(j)
                            if (sk, sh, j_i) in d_c2_minus:
                                vars_for_class = [x[(str(g_i), sk, sh, j_i)] for g_i in assigned_g if (str(g_i), sk, sh, j_i) in x]
                                model += pulp.lpSum(vars_for_class) + d_c2_minus[(sk, sh, j_i)] == 1

        # 3. GOAL CONSTRAINT: Pemenuhan Target Wajib Jam Mengajar Guru-Kelas
        if toggle_c3:
            for (g, k), jw in pair_jw.items():
                sg, sk = str(g), str(k)
                if (sg, sk) in d_pair_minus and (sg, sk) in d_pair_plus:
                    vars_for_pair = [x[(sg, sk, str(h), int(j))] for h in HARI for j in JAM_HARI.get(str(h), []) if (sg, sk, str(h), int(j)) in x]
                    model += pulp.lpSum(vars_for_pair) + d_pair_minus[(sg, sk)] - d_pair_plus[(sg, sk)] == jw

        # 4. HARD CONSTRAINT: Formulasi pecah_blok_jam(jam, pecah_3_jam)
        b_vars = {}
        if toggle_blocks:
            for (g, k), jw in pair_jw.items():
                sg, sk = str(g), str(k)
                pola = pecah_blok_jam(jw, pecah_3_jam=toggle_pecah_3_jam)

                target_count = {1: 0, 2: 0, 3: 0}
                for durasi in pola:
                    if durasi in target_count:
                        target_count[durasi] += 1

                for h in HARI:
                    sh = str(h)
                    j_list = JAM_HARI[sh]
                    for L in [1, 2, 3]:
                        if target_count[L] > 0:
                            for j_start in j_list[:len(j_list) - L + 1]:
                                vname = f"b_{L}_{safe_name(sg)}_{safe_name(sk)}_{safe_name(sh)}_{j_start}"
                                b_vars[(sg, sk, L, sh, j_start)] = pulp.LpVariable(vname, cat=pulp.LpBinary)

                for L, total_butuh in target_count.items():
                    if total_butuh > 0:
                        model += pulp.lpSum([
                            b_vars[(sg, sk, L, str(h), j)]
                            for h in HARI
                            for j in JAM_HARI[str(h)][:len(JAM_HARI[str(h)]) - L + 1]
                            if (sg, sk, L, str(h), j) in b_vars
                        ]) == total_butuh

                        if total_butuh > 1:
                            for h in HARI:
                                sh = str(h)
                                model += pulp.lpSum([
                                    b_vars[(sg, sk, L, sh, j)]
                                    for j in JAM_HARI[sh][:len(JAM_HARI[sh]) - L + 1]
                                    if (sg, sk, L, sh, j) in b_vars
                                ]) <= 1

                for h in HARI:
                    sh = str(h)
                    for j in JAM_HARI[sh]:
                        covering_blocks = []
                        for L in [1, 2, 3]:
                            if target_count[L] > 0:
                                for j_start in range(max(1, j - L + 1), j + 1):
                                    if (sg, sk, L, sh, j_start) in b_vars:
                                        covering_blocks.append(b_vars[(sg, sk, L, sh, j_start)])

                        if (sg, sk, sh, j) in x:
                            if covering_blocks:
                                model += x[(sg, sk, sh, j)] == pulp.lpSum(covering_blocks)
                            else:
                                model += x[(sg, sk, sh, j)] == 0

        # 5. HARD CONSTRAINT: Wali Kelas (Jumat Jam ke-1)
        if toggle_wali:
            for g in GURU:
                sg = str(g)
                st_info = status_dict.get(sg, {})
                is_wali_val = force_str(st_info.get("Is_Wali")).upper()
                if is_wali_val in ["1", "1.0", "TRUE", "Y", "YES"]:
                    k_wali = str(force_str(st_info.get("Kelas_Wali"))).upper()
                    if (sg, k_wali) in valid_gk_pairs and "Jumat" in HARI and (sg, k_wali, "Jumat", 1) in x:
                        p_c5 = pulp.LpVariable(f"penalti_wali_{safe_name(sg)}", lowBound=0)
                        penalti_list.append(p_c5)
                        model += x[(sg, k_wali, "Jumat", 1)] + p_c5 >= 1

        # 6. HARD CONSTRAINT: PJOK (Jam 1 s.d. 4)
        if toggle_pjok:
            for g in GURU:
                sg = str(g)
                is_pjok_val = force_str(status_dict.get(sg, {}).get("Is_PJOK")).upper()
                if is_pjok_val in ["1", "1.0", "TRUE", "Y", "YES"]:
                    assigned_k = [k_i for (g_i, k_i) in valid_gk_pairs if g_i == sg]
                    for h in HARI:
                        sh = str(h)
                        for k_i in assigned_k:
                            sk_i = str(k_i)
                            for j in JAM_HARI.get(sh, []):
                                j_i = int(j)
                                if j_i > 4 and (sg, sk_i, sh, j_i) in x:
                                    model += x[(sg, sk_i, sh, j_i)] == 0

        # 7. HARD CONSTRAINT: Wakasek (Maksimal 1 di Jam ke-1 per Hari)
        if toggle_wakasek:
            wakasek_teachers = [
                str(g)
                for g in GURU
                if force_str(status_dict.get(str(g), {}).get("Is_Wakasek")).upper() in ["1", "1.0", "TRUE", "Y", "YES"]
            ]
            if wakasek_teachers:
                for h in HARI:
                    sh = str(h)
                    wakasek_vars = [
                        x[(g_w, str(k_i), sh, 1)]
                        for g_w in wakasek_teachers
                        for k_i in KELAS
                        if (g_w, str(k_i), sh, 1) in x
                    ]
                    if wakasek_vars:
                        model += pulp.lpSum(wakasek_vars) <= 1

        # 8. HARD CONSTRAINT: MGMP (Maksimal Jam 1 s.d. 2)
        if toggle_mgmp:
            for g in mgmp_teachers:
                sg = str(g)
                st_info = status_dict.get(sg, {})
                mapel_raw = force_str(st_info.get("Mata_Pelajaran"))
                mapel_list = [m.strip().upper() for m in mapel_raw.split(",") if m.strip()]
                for m_name in mapel_list:
                    h_mgmp = HARI_MGMP_MAPEL.get(m_name)
                    if h_mgmp and h_mgmp in HARI:
                        sh_mgmp = str(h_mgmp)
                        assigned_k = [k_i for (g_i, k_i) in valid_gk_pairs if g_i == sg]
                        for k_i in assigned_k:
                            sk_i = str(k_i)
                            for j in JAM_HARI.get(sh_mgmp, []):
                                j_i = int(j)
                                if j_i > 2 and (sg, sk_i, sh_mgmp, j_i) in x:
                                    model += x[(sg, sk_i, sh_mgmp, j_i)] == 0

        # Objective Function
        model += (
            1000000.0 * pulp.lpSum([d_pair_minus[key] + d_pair_plus[key] for key in pair_keys])
            + 500000.0 * pulp.lpSum([d_c2_minus[key] for key in c2_keys])
            + 100.0 * pulp.lpSum(penalti_list)
        )

        solver = pulp.PULP_CBC_CMD(msg=False, timeLimit=90, gapRel=0.01)
        model.solve(solver)

        records = []
        for (g, k, h, j), var in x.items():
            if var.varValue and var.varValue > 0.5:
                m_name = pair_mapel.get((g, k), "")
                records.append({
                    "Hari": h,
                    "Jam_Ke": j,
                    "Kelas": k,
                    "Mata_Pelajaran": m_name,
                    "Guru": g,
                    "Tampilan_Kelas": f"{m_name}\n({g})" if m_name else str(g),
                    "Tampilan_Guru": f"{k}\n({m_name})" if m_name else str(k),
                })

        if len(records) > 0:
            df_hasil = pd.DataFrame(records)
            df_hasil.sort_values(by=["Hari", "Jam_Ke", "Kelas"], inplace=True)
            st.session_state["df_hasil"] = df_hasil
            st.session_state["df_beban_clean"] = df_beban
            st.session_state["df_config_clean"] = df_config
            st.session_state["solved"] = True
            st.success("🎉 OPTIMASI SELESAI & BERHASIL!")
        else:
            st.session_state["solved"] = False
            st.error("❌ Solver tidak menemukan solusi yang valid. Periksa kembali batasan atau jam wajib.")

# ==========================================
# DISPLAY HASIL & ANALISIS EVALUASI LENGKAP
# ==========================================
if st.session_state["solved"] and st.session_state["df_hasil"] is not None:
    df_hasil = st.session_state["df_hasil"]
    df_beban = st.session_state["df_beban_clean"]
    df_config = st.session_state["df_config_clean"]

    GURU = sorted(list(df_hasil["Guru"].unique()))
    KELAS = sorted(list(df_hasil["Kelas"].unique()))
    HARI = [
        str(h).strip()
        for h in df_config["Hari"]
        if pd.notna(h) and str(h).strip() and str(h).strip().upper() not in ["NAN", "NONE", "", "NULL"]
    ]

    total_slot_sekolah = sum(
        force_int(r.get(find_col(df_config, ["Jumlah_Jam_KBM", "Jumlah_Jam", "Jam"], "Jumlah_Jam_KBM")), 6)
        for _, r in df_config.iterrows()
    ) * len(KELAS)
    total_jam_terjadwal = len(df_hasil)
    pct_kelas = (total_jam_terjadwal / max(1, total_slot_sekolah)) * 100.0

    total_target_guru = df_beban["Jam_Wajib"].sum() if "Jam_Wajib" in df_beban.columns else total_slot_sekolah
    pct_guru = (total_jam_terjadwal / max(1, total_target_guru)) * 100.0

    st.subheader("📊 Ringkasan Evaluasi Optimasi Jadwal")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Total Guru Terjadwal", len(GURU))
    m2.metric("Total Kelas (Rombel)", len(KELAS))
    m3.metric("Keterpenuhan Jam Wajib Guru", f"{pct_guru:.1f}%", f"{total_jam_terjadwal}/{total_target_guru} Jam")
    m4.metric("Keterisian Jam KBM Kelas", f"{pct_kelas:.1f}%", f"{total_jam_terjadwal}/{total_slot_sekolah} Slot")

    if st.session_state.get("mgmp_selected_info"):
        with st.expander("📋 Detail Penugasan Utusan Guru MGMP per Mata Pelajaran"):
            st.dataframe(pd.DataFrame(st.session_state["mgmp_selected_info"]), use_container_width=True)

    st.divider()

    # 7 TABS STREAMLIT DISPLAY
    t1, t2, t3, t4, t5, t6, t7 = st.tabs([
        "📅 1. Jadwal Setiap Kelas",
        "🏫 2. Jadwal per Kelas",
        "👨‍🏫 3. Jadwal per Guru",
        "🖼️ 4. Visualisasi Jadwal per Kelas",
        "🖼️ 5. Visualisasi Jadwal per Guru",
        "📊 6. Visualisasi Grafik Keterisian",
        "📋 7. Master Data & Export Excel",
    ])

    with t1:
        st.subheader("Matriks Jadwal KBM Seluruh Kelas (Rombel)")
        pivot_master = df_hasil.pivot(index=["Hari", "Jam_Ke"], columns="Kelas", values="Tampilan_Kelas").fillna("-")
        st.dataframe(pivot_master, use_container_width=True)

        buf1 = io.BytesIO()
        with pd.ExcelWriter(buf1, engine="openpyxl") as w:
            pivot_master.to_excel(w, sheet_name="Jadwal_Seluruh_Kelas")
        buf1.seek(0)
        st.download_button("📥 Download Matriks Jadwal Seluruh Kelas (.xlsx)", data=buf1, file_name="Jadwal_Seluruh_Kelas.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    with t2:
        st.subheader("Jadwal Spesifik per Kelas")
        sel_k = st.selectbox("Pilih Kelas / Rombel:", options=KELAS, key="sel_k_tab2")
        df_k = df_hasil[df_hasil["Kelas"] == sel_k]
        pivot_k = df_k.pivot(index="Jam_Ke", columns="Hari", values="Tampilan_Kelas").fillna("-")
        st.dataframe(pivot_k, use_container_width=True)

        buf2 = io.BytesIO()
        with pd.ExcelWriter(buf2, engine="openpyxl") as w:
            pivot_k.to_excel(w, sheet_name=f"Jadwal_Kelas_{sel_k}")
        buf2.seek(0)
        st.download_button(f"📥 Download Jadwal Kelas {sel_k} (.xlsx)", data=buf2, file_name=f"Jadwal_Kelas_{sel_k}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    with t3:
        st.subheader("Jadwal Mengajar Spesifik per Guru")
        sel_g = st.selectbox("Pilih Nama Guru:", options=GURU, key="sel_g_tab3")
        df_g = df_hasil[df_hasil["Guru"] == sel_g]
        pivot_g = df_g.pivot(index="Jam_Ke", columns="Hari", values="Tampilan_Guru").fillna("-")
        st.dataframe(pivot_g, use_container_width=True)

        buf3 = io.BytesIO()
        with pd.ExcelWriter(buf3, engine="openpyxl") as w:
            pivot_g.to_excel(w, sheet_name=f"Jadwal_Guru_{safe_name(sel_g)}")
        buf3.seek(0)
        st.download_button(f"📥 Download Jadwal Guru {sel_g} (.xlsx)", data=buf3, file_name=f"Jadwal_Guru_{safe_name(sel_g)}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    with t4:
        st.subheader("Tampilan Grafik Visualisasi Matriks Jadwal per Kelas")
        sel_k_vis = st.selectbox("Pilih Kelas Visualisasi:", options=KELAS, key="sel_k_vis_tab4")
        df_k_v = df_hasil[df_hasil["Kelas"] == sel_k_vis]
        p_k_v = df_k_v.pivot(index="Jam_Ke", columns="Hari", values="Tampilan_Kelas").fillna("-")

        fig1, ax1 = plt.subplots(figsize=(10, 5))
        ax1.axis("off")
        tb1 = ax1.table(cellText=p_k_v.values, rowLabels=p_k_v.index, colLabels=p_k_v.columns, loc="center", cellLoc="center")
        tb1.auto_set_font_size(False)
        tb1.set_fontsize(9)
        tb1.scale(1.2, 1.8)
        plt.title(f"Visualisasi Jadwal KBM - Kelas {sel_k_vis}", fontsize=12, fontweight="bold", pad=20)

        img_buf1 = io.BytesIO()
        plt.savefig(img_buf1, format="png", bbox_inches="tight", dpi=200)
        img_buf1.seek(0)
        plt.close(fig1)

        st.image(img_buf1, use_column_width=True)
        st.download_button(f"🖼️ Download Gambar Jadwal Kelas {sel_k_vis} (.png)", data=img_buf1, file_name=f"Visualisasi_Kelas_{sel_k_vis}.png", mime="image/png")

    with t5:
        st.subheader("Tampilan Grafik Visualisasi Matriks Mengajar per Guru")
        sel_g_vis = st.selectbox("Pilih Guru Visualisasi:", options=GURU, key="sel_g_vis_tab5")
        df_g_v = df_hasil[df_hasil["Guru"] == sel_g_vis]
        p_g_v = df_g_v.pivot(index="Jam_Ke", columns="Hari", values="Tampilan_Guru").fillna("-")

        fig2, ax2 = plt.subplots(figsize=(10, 5))
        ax2.axis("off")
        tb2 = ax2.table(cellText=p_g_v.values, rowLabels=p_g_v.index, colLabels=p_g_v.columns, loc="center", cellLoc="center")
        tb2.auto_set_font_size(False)
        tb2.set_fontsize(9)
        tb2.scale(1.2, 1.8)
        plt.title(f"Visualisasi Jadwal Mengajar - {sel_g_vis}", fontsize=12, fontweight="bold", pad=20)

        img_buf2 = io.BytesIO()
        plt.savefig(img_buf2, format="png", bbox_inches="tight", dpi=200)
        img_buf2.seek(0)
        plt.close(fig2)

        st.image(img_buf2, use_column_width=True)
        st.download_button(f"🖼️ Download Gambar Jadwal Guru {sel_g_vis} (.png)", data=img_buf2, file_name=f"Visualisasi_Guru_{safe_name(sel_g_vis)}.png", mime="image/png")

    with t6:
        st.subheader("Grafik Evaluasi Keterisian & Keterpenuhan Jam")
        col_g1, col_g2 = st.columns(2)

        with col_g1:
            st.markdown("##### Keterpenuhan Jam Wajib Guru")
            df_g_stat = df_hasil.groupby("Guru").size().reset_index(name="Realisasi")
            fig_bar1, ax_bar1 = plt.subplots(figsize=(6, 8))
            ax_bar1.barh(df_g_stat["Guru"], df_g_stat["Realisasi"], color="#2b5c8f")
            ax_bar1.set_xlabel("Jumlah Jam Mengajar")
            ax_bar1.set_title("Realisasi Jam Guru")
            plt.tight_layout()
            st.pyplot(fig_bar1)
            plt.close(fig_bar1)

        with col_g2:
            st.markdown("##### Keterisian Jam KBM per Kelas (Target 31 Jam)")
            df_k_stat = df_hasil.groupby("Kelas").size().reset_index(name="Realisasi")
            fig_bar2, ax_bar2 = plt.subplots(figsize=(6, 8))
            ax_bar2.bar(df_k_stat["Kelas"], df_k_stat["Realisasi"], color="#2e7d32")
            ax_bar2.set_ylabel("Jumlah Jam Terisi")
            ax_bar2.set_title("Realisasi KBM Kelas")
            plt.xticks(rotation=45)
            plt.tight_layout()
            st.pyplot(fig_bar2)
            plt.close(fig_bar2)

    with t7:
        st.subheader("Master Data Detail Penugasan & Export Paket Lengkap Excel")
        st.dataframe(df_hasil[["Hari", "Jam_Ke", "Kelas", "Mata_Pelajaran", "Guru"]], use_container_width=True)

        buf_full = io.BytesIO()
        with pd.ExcelWriter(buf_full, engine="openpyxl") as writer:
            df_hasil[["Hari", "Jam_Ke", "Kelas", "Mata_Pelajaran", "Guru"]].to_excel(writer, sheet_name="Master_Penugasan", index=False)
            pivot_master.to_excel(writer, sheet_name="Jadwal_Semua_Kelas")
            pivot_guru_all = df_hasil.pivot(index=["Hari", "Jam_Ke"], columns="Guru", values="Tampilan_Guru").fillna("-")
            pivot_guru_all.to_excel(writer, sheet_name="Jadwal_Semua_Guru")
        buf_full.seek(0)

        st.download_button(
            label="📥 Download Paket Jadwal Excel Lengkap (.xlsx)",
            data=buf_full,
            file_name="Jadwal_Guru_SMPN2Plered_Lengkap.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
