# -*- coding: utf-8 -*-
import io
import os
import re
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import pulp
import streamlit as st

def pecah_blok_jam(jam, pecah_3_jam=False):
    """
    Fungsi logika pecahan blok jam mengajar:
    - 2 Jam: [2] -> 1 kali duduk 2 jam berurutan
    - 3 Jam: [2, 1] jika pecah_3_jam=True, else [3] -> 3 jam berurutan atau 2+1 beda hari
    - 4 Jam: [2, 2] -> 2 jam di Hari A + 2 jam di Hari B (beda hari)
    - 5 Jam: [3, 2] -> 3 jam di Hari A + 2 jam di Hari B (beda hari)
    """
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

def clean_str(s):
    if s is None or pd.isna(s):
        return "X"
    if isinstance(s, (tuple, list)):
        s = "_".join(str(x) for x in s if pd.notna(x))
    res = "".join(c if c.isalnum() else "_" for c in str(s)).strip("_")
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

def safe_join(series):
    vals = [str(v).strip() for v in series if pd.notna(v) and str(v).strip() != "" and str(v).strip() != "-"]
    if not vals:
        return "-"
    return "\n".join(vals)

st.set_page_config(
    page_title="Simulator Penjadwalan KBM SMPN 2 Plered",
    page_icon="🏫",
    layout="wide",
)

st.title("🏫 Simulator & Optimasi Penjadwalan KBM SMPN 2 Plered")
st.markdown(
    "Aplikasi berbasis **Streamlit** dan **Weighted Goal Programming (BIP 0-1)** "
    "dengan integrasi fungsi presisi `pecah_blok_jam` untuk mengoptimalkan KBM secara dinamis."
)

# Sidebar Control
st.sidebar.header("📂 1. Sumber Data Excel")
uploaded_file = st.sidebar.file_uploader(
    "Unggah file Excel (misal: data_jadwal(1).xlsx)", type=["xlsx", "xls"]
)

default_file = "data_jadwal(1).xlsx"
if not os.path.exists(default_file):
    default_file = "data_jadwal.xlsx"

if uploaded_file is not None:
    excel_path = uploaded_file
elif os.path.exists(default_file):
    excel_path = default_file
else:
    excel_path = None

st.sidebar.markdown("---")
st.sidebar.header("🎛️ 2. Sakelar Aturan & Batasan")
st.sidebar.caption("Aktifkan atau nonaktifkan aturan optimasi sesuai kebutuhan:")

toggle_c1 = st.sidebar.toggle("1. Maksimal 1 Kelas per Guru per Jam (HARD)", value=True)
toggle_c2 = st.sidebar.toggle("2. Tepat 1 Guru per Kelas per Jam / 0 Jam Kosong (HARD)", value=True)
toggle_c3 = st.sidebar.toggle("3. Pemenuhan Target Wajib Jam Mengajar (HARD)", value=True)
toggle_blocks = st.sidebar.toggle("4. Aturan Blok Pertemuan Utuh (pecah_blok_jam) (HARD)", value=True)

toggle_pecah_3_jam = False
if toggle_blocks:
    toggle_pecah_3_jam = st.sidebar.checkbox(
        "Pecah Mapel 3 Jam menjadi [2, 1] di Hari Berbeda (Bawaan: [3] Utuh 1 Hari)",
        value=False,
    )

toggle_jam1_guru = st.sidebar.toggle("5. Pemerataan Jam ke-1 per Guru (SOFT)", value=True)
toggle_mgmp = st.sidebar.toggle("6. Aturan Penanggung Jawab / Pengurus MGMP / Maksimal Jam ke-2 (HARD)", value=True)

mgmp_mode = "Gunakan Status Pengurus (Is_MGMP_P)"
if toggle_mgmp:
    mgmp_mode = st.sidebar.radio(
        "Mode Pemilihan Guru MGMP:",
        [
            "Gunakan Pengurus MGMP (Is_MGMP_P) + Bagi Sisa Mapel ke Pengurus",
            "Gunakan Status Penanggung Jawab (Is_MGMP)",
            "Otomatis 1 Guru per Mapel MGMP",
        ],
        key="mgmp_mode_radio",
    )

toggle_wali = st.sidebar.toggle("7. Aturan Wali Kelas / Jumat Jam ke-1 (HARD)", value=True)
toggle_wakasek = st.sidebar.toggle("8. Aturan Wakasek / Maksimal 1 di Jam ke-1 per Hari (HARD)", value=True)
toggle_pjok = st.sidebar.toggle("9. Aturan PJOK / Maksimal Jam 1 s.d. 4 (HARD)", value=True)
toggle_beban_harian = st.sidebar.toggle("10. Pemerataan Jam Mengajar Guru per Hari (SOFT)", value=True)

# Default Dataframes
df_config_init = pd.DataFrame({
    "Hari": ["Senin", "Selasa", "Rabu", "Kamis", "Jumat"],
    "Jumlah_Jam_KBM": [7, 6, 6, 6, 6],
})
df_mgmp_init = pd.DataFrame({
    "Mata_Pelajaran": ["IPA", "MATEMATIKA"],
    "Hari_MGMP": ["Kamis", "Rabu"],
})
df_status_init = pd.DataFrame({
    "Guru": ["Guru A", "Guru B", "Guru C"],
    "Mata_Pelajaran": ["IPA", "MATEMATIKA", "BAHASA INDONESIA"],
    "Is_Wali": ["0", "0", "0"],
    "Kelas_Wali": ["", "", ""],
    "Is_Wakasek": ["0", "0", "0"],
    "Is_PJOK": ["0", "0", "0"],
    "Is_MGMP": ["1", "0", "0"],
    "Is_MGMP_P": ["1", "1", "1"],
})
df_beban_init = pd.DataFrame({
    "Guru": ["Guru A", "Guru B", "Guru C"],
    "Kelas": ["7A", "7B", "7C"],
    "Mata_Pelajaran": ["IPA", "MATEMATIKA", "BAHASA INDONESIA"],
    "Jam_Wajib": [4, 4, 4],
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
if st.button("🚀 Jalankan Optimasi Jadwal (BIP 0-1)", type="primary", use_container_width=True):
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
        col_mapel_beban = find_col(df_beban_raw, ["Mata_Pelajaran", "Mapel", "Mata Pelajaran"], "Mata_Pelajaran")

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
                m_val = force_str(r.get(col_mapel_beban))
                if g_val and k_val and jw_val > 0:
                    clean_records.append({
                        "Guru": str(g_val),
                        "Kelas": str(k_val),
                        "Mata_Pelajaran": str(m_val),
                        "Jam_Wajib": int(jw_val),
                    })

        if not clean_records:
            st.error("❌ Data Beban Mengajar (Guru_Kelas) kosong atau tidak valid!")
            st.stop()

        df_beban_clean = pd.DataFrame(clean_records)
        df_beban = df_beban_clean[df_beban_clean["Jam_Wajib"] > 0].copy()
        df_pair = df_beban.groupby(["Guru", "Kelas"], as_index=False)["Jam_Wajib"].sum()

        GURU = sorted(list(set(str(force_str(g)) for g in df_pair["Guru"])))
        KELAS = sorted(list(set(str(force_str(k)) for k in df_pair["Kelas"])))

        pair_mapel = {}
        for _, row in df_beban.iterrows():
            g_name, k_name = force_str(row["Guru"]), force_str(row["Kelas"])
            m_name = force_str(row.get("Mata_Pelajaran"))
            if not m_name:
                m_name = force_str(status_dict.get(g_name, {}).get("Mata_Pelajaran"))
            pair_mapel[(g_name, k_name)] = m_name

        valid_gk_pairs = []
        pair_jw_dict = {}
        for _, row in df_pair.iterrows():
            g_i = str(force_str(row["Guru"]))
            k_i = str(force_str(row["Kelas"]))
            jw_i = int(force_int(row["Jam_Wajib"]))
            if g_i and k_i and jw_i > 0:
                valid_gk_pairs.append((g_i, k_i))
                pair_jw_dict[(g_i, k_i)] = jw_i

        valid_gk_pairs = list(set(valid_gk_pairs))

        # MGMP Mode Processing
        mgmp_teachers = set()
        mgmp_info_list = []
        if toggle_mgmp:
            if mgmp_mode == "Gunakan Pengurus MGMP (Is_MGMP_P) + Bagi Sisa Mapel ke Pengurus":
                mgmp_p_teachers = []
                for g in GURU:
                    st_info = status_dict.get(g, {})
                    val_p = force_str(st_info.get("Is_MGMP_P")).upper()
                    if val_p in ["1", "1.0", "TRUE", "Y", "YES"]:
                        mgmp_p_teachers.append(g)
                if not mgmp_p_teachers:
                    for g in GURU:
                        st_info = status_dict.get(g, {})
                        val = force_str(st_info.get("Is_MGMP")).upper()
                        if val in ["1", "1.0", "TRUE", "Y", "YES"]:
                            mgmp_p_teachers.append(g)

                if mgmp_p_teachers:
                    teacher_load = {g: 0 for g in mgmp_p_teachers}
                    unassigned_mapels = []
                    for m_name, h_mgmp in HARI_MGMP_MAPEL.items():
                        m_upper = m_name.upper()
                        assigned_g = None
                        for g in mgmp_p_teachers:
                            st_info = status_dict.get(g, {})
                            g_mapels = [x.strip().upper() for x in force_str(st_info.get("Mata_Pelajaran")).upper().split(",") if x.strip()]
                            if m_upper in g_mapels:
                                assigned_g = g
                                break
                        if assigned_g:
                            teacher_load[assigned_g] += 1
                            mgmp_teachers.add(assigned_g)
                            mgmp_info_list.append({
                                "Mata_Pelajaran": m_upper,
                                "Hari_MGMP": h_mgmp,
                                "Guru_Yang_Datang_MGMP": assigned_g,
                                "Kategori": "Pengurus & Pengampu Mapel (Is_MGMP_P)",
                            })
                        else:
                            unassigned_mapels.append((m_upper, h_mgmp))

                    for m_upper, h_mgmp in unassigned_mapels:
                        min_g = min(mgmp_p_teachers, key=lambda g: teacher_load[g])
                        teacher_load[min_g] += 1
                        mgmp_teachers.add(min_g)
                        mgmp_info_list.append({
                            "Mata_Pelajaran": m_upper,
                            "Hari_MGMP": h_mgmp,
                            "Guru_Yang_Datang_MGMP": min_g,
                            "Kategori": "Pengurus (Penugasan Mapel Tambahan)",
                        })
            elif mgmp_mode == "Gunakan Status Penanggung Jawab (Is_MGMP)":
                for g in GURU:
                    st_info = status_dict.get(g, {})
                    val = force_str(st_info.get("Is_MGMP")).upper()
                    if val in ["1", "1.0", "TRUE", "Y", "YES"]:
                        mgmp_teachers.add(g)
                        mapel_raw = force_str(st_info.get("Mata_Pelajaran"))
                        mapel_list = [m.strip().upper() for m in mapel_raw.split(",") if m.strip()]
                        for m_upper in mapel_list:
                            h_mgmp = HARI_MGMP_MAPEL.get(m_upper)
                            if h_mgmp:
                                mgmp_info_list.append({
                                    "Mata_Pelajaran": m_upper,
                                    "Hari_MGMP": h_mgmp,
                                    "Guru_Yang_Datang_MGMP": g,
                                    "Kategori": "Penanggung Jawab (Is_MGMP)",
                                })

        st.session_state["mgmp_selected_info"] = mgmp_info_list

        # Build PuLP Goal Programming Model
        model = pulp.LpProblem("Penjadwalan_SMPN2Plered_Streamlit", pulp.LpMinimize)

        var_keys = [
            (str(g), str(k), str(h), int(j))
            for (g, k) in valid_gk_pairs
            for h in HARI
            for j in JAM_HARI.get(str(h), [])
        ]
        pair_keys = [(str(g), str(k)) for (g, k) in valid_gk_pairs]
        c2_keys = [(str(k), str(h), int(j)) for k in KELAS for h in HARI for j in JAM_HARI.get(str(h), [])]
        dh_keys = [(str(g), str(h)) for g in GURU for h in HARI]

        # Decision Variables
        x = {}
        for g, k, h, j in var_keys:
            vname = f"x_{safe_name(g)}_{safe_name(k)}_{safe_name(h)}_{j}"
            v = pulp.LpVariable(vname)
            v.cat = pulp.LpBinary
            v.lowBound = 0
            v.upBound = 1
            x[(g, k, h, j)] = v

        d_pair_minus = {}
        d_pair_plus = {}
        for g, k in pair_keys:
            vm = pulp.LpVariable(f"dp_minus_{safe_name(g)}_{safe_name(k)}")
            vm.lowBound = 0
            d_pair_minus[(g, k)] = vm

            vp = pulp.LpVariable(f"dp_plus_{safe_name(g)}_{safe_name(k)}")
            vp.lowBound = 0
            d_pair_plus[(g, k)] = vp

        d_c2_minus = {}
        for k, h, j in c2_keys:
            vc2 = pulp.LpVariable(f"dc2_minus_{safe_name(k)}_{safe_name(h)}_{j}")
            vc2.lowBound = 0
            d_c2_minus[(k, h, j)] = vc2

        penalti_list = []

        # RULE 1: Maksimal 1 Kelas per Guru per Jam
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

        # RULE 2: Tepat 1 Guru per Kelas per Jam (0 Jam Kosong)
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

        # RULE 3: Target Wajib Jam Mengajar Guru-Kelas
        if toggle_c3:
            for (g, k), jw in pair_jw_dict.items():
                sg, sk = str(g), str(k)
                if (sg, sk) in d_pair_minus and (sg, sk) in d_pair_plus:
                    vars_for_pair = [x[(sg, sk, str(h), int(j))] for h in HARI for j in JAM_HARI.get(str(h), []) if (sg, sk, str(h), int(j)) in x]
                    model += pulp.lpSum(vars_for_pair) + d_pair_minus[(sg, sk)] - d_pair_plus[(sg, sk)] == jw

        # RULE 4: BLOK PERTEMUAN PRESISI MENGGUNAKAN pecah_blok_jam(jw)
        b_vars = {}
        if toggle_blocks:
            for (g, k), jw in pair_jw_dict.items():
                pola_blok = pecah_blok_jam(jw, pecah_3_jam=toggle_pecah_3_jam)

                target_count = {1: 0, 2: 0, 3: 0}
                for durasi in pola_blok:
                    if durasi in target_count:
                        target_count[durasi] += 1

                for h in HARI:
                    j_list = JAM_HARI.get(h, list(range(1, 7)))
                    for L in [1, 2, 3]:
                        if target_count[L] > 0:
                            for j_start in j_list[:len(j_list) - L + 1]:
                                vname = f"b_{L}_{safe_name(g)}_{safe_name(k)}_{safe_name(h)}_{j_start}"
                                bv = pulp.LpVariable(vname, cat=pulp.LpBinary)
                                b_vars[(g, k, L, h, j_start)] = bv

                for L, total_butuh in target_count.items():
                    if total_butuh > 0:
                        model += pulp.lpSum([
                            b_vars[(g, k, L, h, j)]
                            for h in HARI
                            for j in JAM_HARI.get(h, list(range(1, 7)))[:len(JAM_HARI.get(h, list(range(1, 7)))) - L + 1]
                            if (g, k, L, h, j) in b_vars
                        ]) == total_butuh

                        if total_butuh > 1:
                            for h in HARI:
                                j_list = JAM_HARI.get(h, list(range(1, 7)))
                                model += pulp.lpSum([
                                    b_vars[(g, k, L, h, j)]
                                    for j in j_list[:len(j_list) - L + 1]
                                    if (g, k, L, h, j) in b_vars
                                ]) <= 1

                for h in HARI:
                    for j in JAM_HARI.get(h, list(range(1, 7))):
                        covering_blocks = []
                        for L in [1, 2, 3]:
                            if target_count[L] > 0:
                                for j_start in range(max(1, j - L + 1), j + 1):
                                    if (g, k, L, h, j_start) in b_vars:
                                        covering_blocks.append(b_vars[(g, k, L, h, j_start)])

                        if (g, k, h, j) in x:
                            if covering_blocks:
                                model += x[(g, k, h, j)] == pulp.lpSum(covering_blocks)
                            else:
                                model += x[(g, k, h, j)] == 0

        # RULE 5: Pemerataan Jam ke-1 per Guru
        if toggle_jam1_guru:
            target_jam1 = int(round(len(HARI) * len(KELAS) / max(1, len(GURU))))
            for g in GURU:
                d_j1_plus = pulp.LpVariable(f"dj1_plus_{safe_name(g)}", lowBound=0)
                d_j1_minus = pulp.LpVariable(f"dj1_minus_{safe_name(g)}", lowBound=0)
                penalti_list.append(100.0 * (d_j1_plus + d_j1_minus))
                assigned_k = [k for (g_i, k) in valid_gk_pairs if g_i == g]
                model += (
                    pulp.lpSum([x[g, k, h, 1] for h in HARI for k in assigned_k if (g, k, h, 1) in x])
                    + d_j1_minus
                    - d_j1_plus
                    == target_jam1
                )

        # RULE 6: Aturan MGMP (Maksimal Jam ke-2)
        if toggle_mgmp:
            for g in mgmp_teachers:
                st_info = status_dict.get(g, {})
                mapel_raw = force_str(st_info.get("Mata_Pelajaran"))
                mapel_list = [m.strip().upper() for m in mapel_raw.split(",") if m.strip()]
                for m_name in mapel_list:
                    h_mgmp = HARI_MGMP_MAPEL.get(m_name)
                    if h_mgmp and h_mgmp in HARI:
                        assigned_k = [k for (g_i, k) in valid_gk_pairs if g_i == g]
                        for k in assigned_k:
                            for j in JAM_HARI.get(h_mgmp, list(range(1, 7))):
                                if j > 2 and (g, k, h_mgmp, j) in x:
                                    model += x[g, k, h_mgmp, j] == 0

        # RULE 7: Wali Kelas (Jumat Jam ke-1)
        if toggle_wali:
            for g in GURU:
                st_info = status_dict.get(g, {})
                is_wali_val = force_str(st_info.get("Is_Wali")).upper()
                if is_wali_val in ["1", "1.0", "TRUE", "Y", "YES"]:
                    k_wali = force_str(st_info.get("Kelas_Wali")).upper()
                    if (g, k_wali) in valid_gk_pairs and "Jumat" in HARI and (g, k_wali, "Jumat", 1) in x:
                        p_c6 = pulp.LpVariable(f"penalti_wali_{safe_name(g)}", lowBound=0)
                        penalti_list.append(500.0 * p_c6)
                        model += x[g, k_wali, "Jumat", 1] + p_c6 >= 1

        # RULE 8: Wakasek (Maksimal 1 di Jam ke-1 per Hari)
        if toggle_wakasek:
            wakasek_teachers = [
                g for g in GURU
                if force_str(status_dict.get(g, {}).get("Is_Wakasek")).upper() in ["1", "1.0", "TRUE", "Y", "YES"]
            ]
            if wakasek_teachers:
                for h in HARI:
                    wakasek_vars = [x[g_w, k, h, 1] for g_w in wakasek_teachers for k in KELAS if (g_w, k, h, 1) in x]
                    if wakasek_vars:
                        model += pulp.lpSum(wakasek_vars) <= 1

        # RULE 9: Aturan PJOK (Maksimal Jam 1 s.d. 4)
        if toggle_pjok:
            for g in GURU:
                is_pjok_val = force_str(status_dict.get(g, {}).get("Is_PJOK")).upper()
                if is_pjok_val in ["1", "1.0", "TRUE", "Y", "YES"]:
                    assigned_k = [k for (g_i, k) in valid_gk_pairs if g_i == g]
                    for h in HARI:
                        for k in assigned_k:
                            for j in JAM_HARI.get(h, list(range(1, 7))):
                                if j > 4 and (g, k, h, j) in x:
                                    model += x[g, k, h, j] == 0

        # RULE 10: Pemerataan Jam Mengajar Guru per Hari
        if toggle_beban_harian:
            for g in GURU:
                assigned_k = [k for (g_i, k) in valid_gk_pairs if g_i == g]
                total_jw_g = sum(pair_jw_dict.get((g, k), 0) for k in assigned_k)
                target_daily = total_jw_g / len(HARI)
                for h in HARI:
                    d_dh_plus = pulp.LpVariable(f"ddh_plus_{safe_name(g)}_{safe_name(h)}", lowBound=0)
                    d_dh_minus = pulp.LpVariable(f"ddh_minus_{safe_name(g)}_{safe_name(h)}", lowBound=0)
                    penalti_list.append(1.0 * (d_dh_plus + d_dh_minus))
                    model += (
                        pulp.lpSum([x[g, k, h, j] for k in assigned_k for j in JAM_HARI.get(h, list(range(1, 7))) if (g, k, h, j) in x])
                        + d_dh_minus
                        - d_dh_plus
                        == target_daily
                    )

        # Objective Function
        model += (
            1000000.0 * pulp.lpSum([d_pair_minus[g, k] + d_pair_plus[g, k] for (g, k) in pair_keys])
            + 500000.0 * pulp.lpSum([d_c2_minus[key] for key in c2_keys if toggle_c2])
            + pulp.lpSum(penalti_list)
        )

        solver = pulp.PULP_CBC_CMD(msg=False, timeLimit=90, gapRel=0.01)
        model.solve(solver)

        records = []
        for (g, k, h, j), var in x.items():
            if var.varValue and var.varValue > 0.5:
                mapel_name = pair_mapel.get((g, k), "")
                records.append({
                    "Hari": h,
                    "Jam_Ke": j,
                    "Kelas": k,
                    "Mata_Pelajaran": mapel_name,
                    "Guru": g,
                    "Tampilan_Kelas": f"{mapel_name}\n({g})" if mapel_name else str(g),
                    "Tampilan_Guru": f"{k}\n({mapel_name})" if mapel_name else str(k),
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
            st.error("❌ Solver tidak menemukan solusi. Periksa kembali parameter input Anda.")

# ==========================================
# DISPLAY HASIL & ANALISIS EVALUASI LENGKAP (7 TABS LOOK & FEEL)
# ==========================================
if st.session_state["solved"] and st.session_state["df_hasil"] is not None:
    df_hasil = st.session_state["df_hasil"]
    df_beban = st.session_state["df_beban_clean"]
    df_config = st.session_state["df_config_clean"]

    GURU = sorted(list(df_hasil["Guru"].unique()))
    KELAS = sorted(list(df_hasil["Kelas"].unique()))
    HARI = [h for h in ["Senin", "Selasa", "Rabu", "Kamis", "Jumat"] if h in df_hasil["Hari"].unique()]

    JAM_HARI = {}
    for _, r in df_config.iterrows():
        JAM_HARI[str(r["Hari"]).strip()] = list(range(1, int(r["Jumlah_Jam_KBM"]) + 1))

    total_target_jam_guru = int(df_beban["Jam_Wajib"].sum())
    total_realisasi_jam_guru = int(len(df_hasil))
    pct_guru = (total_realisasi_jam_guru / total_target_jam_guru * 100) if total_target_jam_guru > 0 else 100.0

    total_slot_kbm_sekolah = int(sum(int(r["Jumlah_Jam_KBM"]) for _, r in df_config.iterrows()) * len(KELAS))
    pct_kelas = (total_realisasi_jam_guru / total_slot_kbm_sekolah * 100) if total_slot_kbm_sekolah > 0 else 100.0

    st.subheader("📊 Ringkasan Evaluasi Optimasi Jadwal")
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Total Guru Terjadwal", len(GURU))
    col2.metric("Total Kelas (Rombel)", len(KELAS))
    col3.metric("Keterpenuhan Jam Wajib Guru", f"{pct_guru:.1f}%", f"{total_realisasi_jam_guru}/{total_target_jam_guru} Jam Terpenuhi")
    col4.metric("Keterisian Jam KBM Kelas", f"{pct_kelas:.1f}%", f"{total_realisasi_jam_guru}/{total_slot_kbm_sekolah} Slot Terisi")

    if st.session_state["mgmp_selected_info"]:
        with st.expander("👥 Penugasan Utusan Guru yang Harus Datang MGMP per Mata Pelajaran", expanded=True):
            df_info_mgmp = pd.DataFrame(st.session_state["mgmp_selected_info"])
            st.dataframe(df_info_mgmp, use_container_width=True)

    # Empty slots calculation
    filled_set = set(zip(df_hasil["Kelas"], df_hasil["Hari"], df_hasil["Jam_Ke"]))
    empty_records = []
    for k in KELAS:
        for h in HARI:
            for j in JAM_HARI.get(h, []):
                if (k, h, j) not in filled_set:
                    empty_records.append({"Kelas": k, "Hari": h, "Jam_Ke": j})
    df_empty_slots = pd.DataFrame(empty_records)

    # Unfulfilled teacher hours
    df_real_g = df_hasil.groupby(["Guru", "Kelas"], as_index=False)["Jam_Ke"].count().rename(columns={"Jam_Ke": "Realisasi_Jam"})
    df_unfulfilled_g = pd.merge(df_beban, df_real_g, on=["Guru", "Kelas"], how="left").fillna(0)
    df_unfulfilled_g["Kurang_Jam"] = df_unfulfilled_g["Jam_Wajib"] - df_unfulfilled_g["Realisasi_Jam"]
    df_unfulfilled_g = df_unfulfilled_g[df_unfulfilled_g["Kurang_Jam"] > 0]

    st.markdown("---")
    c_det1, c_det2 = st.columns(2)
    with c_det1:
        if not df_empty_slots.empty:
            st.warning(f"⚠️ **Terdapat {len(df_empty_slots)} Slot Jam Kosong pada Kelas**")
            with st.expander("🔍 Lihat Rincian Jam Kosong Kelas per Hari (Kelas & Jam Ke-berapa)"):
                st.dataframe(df_empty_slots, use_container_width=True)
        else:
            st.success("✅ **100% Seluruh Slot Jam Kelas Terisi Penuh (0 Jam Kosong)**")

    with c_det2:
        if not df_unfulfilled_g.empty:
            st.error(f"❌ **Terdapat {len(df_unfulfilled_g)} Pasangan Guru-Kelas Belum Terpenuhi Jam Wajibnya**")
            with st.expander("🔍 Lihat Rincian Guru yang Kurang Jam (Guru Siapa, Kelas Apa, Berapa Jam)"):
                st.dataframe(df_unfulfilled_g[["Guru", "Kelas", "Jam_Wajib", "Realisasi_Jam", "Kurang_Jam"]], use_container_width=True)
        else:
            st.success("✅ **100% Jam Wajib Seluruh Guru Terpenuhi Sesuai Target**")

    # Pivot Tables
    pivot_kelas = df_hasil.pivot_table(index=["Hari", "Jam_Ke"], columns="Kelas", values="Tampilan_Kelas", aggfunc=safe_join).fillna("-")
    pivot_guru = df_hasil.pivot_table(index=["Hari", "Jam_Ke"], columns="Guru", values="Tampilan_Guru", aggfunc=safe_join).fillna("-")
    df_master = df_hasil[["Hari", "Jam_Ke", "Kelas", "Mata_Pelajaran", "Guru"]]

    # 7 TABS
    res_tab1, res_tab2, res_tab3, res_tab4, res_tab5, res_tab6, res_tab7 = st.tabs([
        "📅 Jadwal Setiap Kelas",
        "🏫 Jadwal per Kelas",
        "👨‍🏫 Jadwal per Guru",
        "🖼️ Visualisasi Jadwal per Kelas",
        "🖼️ Visualisasi Jadwal per Guru",
        "📊 Visualisasi Grafik Keterisian",
        "📋 Master Data & Export Excel",
    ])

    def draw_schedule_grid(title, df_grid):
        fig, ax = plt.subplots(figsize=(10, max(4, len(df_grid) * 0.7)))
        ax.axis("off")
        ax.set_title(title, fontsize=14, fontweight="bold", pad=15, color="#1a365d")
        table_data = []
        headers = ["Jam Ke"] + list(df_grid.columns)
        table_data.append(headers)
        for idx, row in df_grid.iterrows():
            r_vals = [f"Jam {idx}"] + [str(v) if str(v) != "-" else "" for v in row.values]
            table_data.append(r_vals)
        table = ax.table(cellText=table_data, loc="center", cellLoc="center")
        table.auto_set_font_size(False)
        table.set_fontsize(9)
        table.scale(1.2, 1.8)
        for (r, c), cell in table.get_celld().items():
            if r == 0:
                cell.set_facecolor("#2b5c8f")
                cell.get_text().set_color("white")
                cell.get_text().set_weight("bold")
            elif c == 0:
                cell.set_facecolor("#e2e8f0")
                cell.get_text().set_weight("bold")
            else:
                txt = cell.get_text().get_text()
                if txt.strip():
                    cell.set_facecolor("#ebf8ff")
                else:
                    cell.set_facecolor("#f7fafc")
        plt.tight_layout()
        return fig

    # TAB 1
    with res_tab1:
        st.subheader("📅 Matriks Jadwal KBM Setiap Kelas (Seluruh Rombel)")
        st.dataframe(pivot_kelas, use_container_width=True)
        out_setiap_k = io.BytesIO()
        with pd.ExcelWriter(out_setiap_k, engine="openpyxl") as w_sk:
            pivot_kelas.to_excel(w_sk, sheet_name="Jadwal_Setiap_Kelas")
        out_setiap_k.seek(0)
        st.download_button(
            label="📥 Download Excel Jadwal Setiap Kelas (.xlsx)",
            data=out_setiap_k,
            file_name="Jadwal_Setiap_Kelas_SMPN2Plered.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="dl_tab1",
        )

    # TAB 2
    with res_tab2:
        st.subheader("🏫 Tabel Jadwal Spesifik per Kelas")
        sel_k_tab2 = st.selectbox("Pilih Kelas (Rombel):", options=KELAS, key="sel_k_tab2")
        df_k_t2 = df_hasil[df_hasil["Kelas"] == sel_k_tab2]
        max_j_k2 = max([len(JAM_HARI.get(h, [])) for h in HARI]) if HARI else 7
        grid_k2 = pd.DataFrame("-", index=list(range(1, max_j_k2 + 1)), columns=HARI)
        for _, row in df_k_t2.iterrows():
            grid_k2.loc[row["Jam_Ke"], row["Hari"]] = f"{row['Mata_Pelajaran']}\n({row['Guru']})"
        st.markdown(f"##### Jadwal Pelajaran Kelas {sel_k_tab2}")
        st.dataframe(grid_k2, use_container_width=True)
        out_k_single = io.BytesIO()
        with pd.ExcelWriter(out_k_single, engine="openpyxl") as w_ks:
            grid_k2.to_excel(w_ks, sheet_name=f"Jadwal_Kelas_{sel_k_tab2}")
        out_k_single.seek(0)
        st.download_button(
            label=f"📥 Download Excel Jadwal Kelas {sel_k_tab2} (.xlsx)",
            data=out_k_single,
            file_name=f"Jadwal_Kelas_{sel_k_tab2}_SMPN2Plered.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="dl_tab2",
        )

    # TAB 3
    with res_tab3:
        st.subheader("👨‍🏫 Matriks & Tabel Jadwal per Guru")
        sel_g_tab3 = st.selectbox("Pilih Nama Guru:", options=GURU, key="sel_g_tab3")
        df_g_t3 = df_hasil[df_hasil["Guru"] == sel_g_tab3]
        max_j_g3 = max([len(JAM_HARI.get(h, [])) for h in HARI]) if HARI else 7
        grid_g3 = pd.DataFrame("-", index=list(range(1, max_j_g3 + 1)), columns=HARI)
        for _, row in df_g_t3.iterrows():
            grid_g3.loc[row["Jam_Ke"], row["Hari"]] = f"Kelas {row['Kelas']}\n({row['Mata_Pelajaran']})"
        st.markdown(f"##### Jadwal Mengajar Guru: {sel_g_tab3}")
        st.dataframe(grid_g3, use_container_width=True)
        out_g_single = io.BytesIO()
        with pd.ExcelWriter(out_g_single, engine="openpyxl") as w_gs:
            pivot_guru.to_excel(w_gs, sheet_name="Matriks_Semua_Guru")
            grid_g3.to_excel(w_gs, sheet_name=f"Guru_{clean_str(sel_g_tab3)[:20]}")
        out_g_single.seek(0)
        st.download_button(
            label=f"📥 Download Excel Jadwal Guru {sel_g_tab3} (.xlsx)",
            data=out_g_single,
            file_name=f"Jadwal_Guru_{clean_str(sel_g_tab3)}_SMPN2Plered.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="dl_tab3",
        )

    # TAB 4
    with res_tab4:
        st.subheader("🖼️ Visualisasi Grafik Gambar Jadwal per Kelas")
        sel_k_img = st.selectbox("Pilih Kelas (Rombel) untuk Visual Gambar:", options=KELAS, key="sel_k_img")
        df_k_img = df_hasil[df_hasil["Kelas"] == sel_k_img]
        max_j_ki = max([len(JAM_HARI.get(h, [])) for h in HARI]) if HARI else 7
        grid_k_img = pd.DataFrame("-", index=list(range(1, max_j_ki + 1)), columns=HARI)
        for _, row in df_k_img.iterrows():
            grid_k_img.loc[row["Jam_Ke"], row["Hari"]] = f"{row['Mata_Pelajaran']}\n({row['Guru']})"
        fig_k_grid = draw_schedule_grid(f"VISUALISASI JADWAL KELAS {sel_k_img}", grid_k_img)
        st.pyplot(fig_k_grid)
        img_buf_k = io.BytesIO()
        fig_k_grid.savefig(img_buf_k, format="png", dpi=200, bbox_inches="tight")
        img_buf_k.seek(0)
        plt.close(fig_k_grid)
        col_dl_img1, col_dl_img2 = st.columns(2)
        with col_dl_img1:
            st.download_button(
                label=f"🖼️ Download Gambar Visual Kelas {sel_k_img} (.png)",
                data=img_buf_k,
                file_name=f"Visual_Jadwal_Kelas_{sel_k_img}.png",
                mime="image/png",
                use_container_width=True,
                key="dl_tab4_img",
            )
        with col_dl_img2:
            out_k_img_xl = io.BytesIO()
            with pd.ExcelWriter(out_k_img_xl, engine="openpyxl") as w_kix:
                grid_k_img.to_excel(w_kix, sheet_name=f"Visual_Kelas_{sel_k_img}")
            out_k_img_xl.seek(0)
            st.download_button(
                label=f"📥 Download Excel Visual Kelas {sel_k_img} (.xlsx)",
                data=out_k_img_xl,
                file_name=f"Visual_Jadwal_Kelas_{sel_k_img}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="dl_tab4_xl",
            )

    # TAB 5
    with res_tab5:
        st.subheader("🖼️ Visualisasi Grafik Gambar Jadwal per Guru")
        sel_g_img = st.selectbox("Pilih Nama Guru untuk Visual Gambar:", options=GURU, key="sel_g_img")
        df_g_img = df_hasil[df_hasil["Guru"] == sel_g_img]
        max_j_gi = max([len(JAM_HARI.get(h, [])) for h in HARI]) if HARI else 7
        grid_g_img = pd.DataFrame("-", index=list(range(1, max_j_gi + 1)), columns=HARI)
        for _, row in df_g_img.iterrows():
            grid_g_img.loc[row["Jam_Ke"], row["Hari"]] = f"Kelas {row['Kelas']}\n({row['Mata_Pelajaran']})"
        fig_g_grid = draw_schedule_grid(f"VISUALISASI JADWAL MENGAJAR GURU: {sel_g_img}", grid_g_img)
        st.pyplot(fig_g_grid)
        img_buf_g = io.BytesIO()
        fig_g_grid.savefig(img_buf_g, format="png", dpi=200, bbox_inches="tight")
        img_buf_g.seek(0)
        plt.close(fig_g_grid)
        col_dl_gimg1, col_dl_gimg2 = st.columns(2)
        with col_dl_gimg1:
            st.download_button(
                label=f"🖼️ Download Gambar Visual Guru {sel_g_img} (.png)",
                data=img_buf_g,
                file_name=f"Visual_Jadwal_Guru_{clean_str(sel_g_img)}.png",
                mime="image/png",
                use_container_width=True,
                key="dl_tab5_img",
            )
        with col_dl_gimg2:
            out_g_img_xl = io.BytesIO()
            with pd.ExcelWriter(out_g_img_xl, engine="openpyxl") as w_gix:
                grid_g_img.to_excel(w_gix, sheet_name=f"Visual_Guru_{clean_str(sel_g_img)[:20]}")
            out_g_img_xl.seek(0)
            st.download_button(
                label=f"📥 Download Excel Visual Guru {sel_g_img} (.xlsx)",
                data=out_g_img_xl,
                file_name=f"Visual_Jadwal_Guru_{clean_str(sel_g_img)}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="dl_tab5_xl",
            )

    # TAB 6
    with res_tab6:
        st.subheader("📊 Visualisasi Grafik Keterisian Jam")
        st.markdown("##### 1. Grafik Keterpenuhan Jam Wajib per Guru")

        df_real_total_g = df_hasil.groupby("Guru", as_index=False)["Jam_Ke"].count().rename(columns={"Jam_Ke": "Realisasi_Jam"})
        df_target_g = df_beban.groupby("Guru", as_index=False)["Jam_Wajib"].sum().rename(columns={"Jam_Wajib": "Target_Jam"})
        df_chart_g = pd.merge(df_target_g, df_real_total_g, on="Guru", how="left").fillna(0)

        fig_g, ax_g = plt.subplots(figsize=(10, max(5, len(df_chart_g) * 0.4)))
        y_pos = np.arange(len(df_chart_g))
        bars_g = ax_g.barh(y_pos, df_chart_g["Realisasi_Jam"], color="#2b5c8f", height=0.55, label="Realisasi")
        ax_g.scatter(df_chart_g["Target_Jam"], y_pos, color="#d9534f", s=70, zorder=5, label="Target Wajib")

        for bar_i, target_i in zip(bars_g, df_chart_g["Target_Jam"]):
            w = bar_i.get_width()
            pct_i = int((w / target_i * 100)) if target_i > 0 else 100
            ax_g.text(w + 0.3, bar_i.get_y() + bar_i.get_height() / 2, f"{int(w)}/{int(target_i)} Jam ({pct_i}%)", ha="left", va="center", fontsize=9, fontweight="bold", color="#1a365d")

        ax_g.set_yticks(y_pos)
        ax_g.set_yticklabels(df_chart_g["Guru"], fontsize=9.5, fontweight="bold")
        ax_g.invert_yaxis()
        ax_g.set_xlabel("Jumlah Jam Mengajar", fontsize=10, fontweight="bold")
        ax_g.set_title("Keterpenuhan Jam Mengajar Guru (Target Wajib vs Realisasi)", fontsize=12, fontweight="bold")
        ax_g.legend(loc="lower right")
        plt.tight_layout()
        st.pyplot(fig_g)
        plt.close(fig_g)

        st.divider()
        st.markdown("##### 2. Grafik Keterisian Jam KBM per Kelas (Target 31 Jam)")

        df_kelas_jam = df_hasil.groupby("Kelas", as_index=False)["Jam_Ke"].count().rename(columns={"Jam_Ke": "Total_Jam"})
        fig_k, ax_k = plt.subplots(figsize=(11, 5))
        bars_k = ax_k.bar(df_kelas_jam["Kelas"], df_kelas_jam["Total_Jam"], color="#4682b4", width=0.55)
        ax_k.axhline(31, color="#d9534f", linestyle="--", linewidth=1.5, label="Target Full 31 Jam")

        for b_k in bars_k:
            h_k = b_k.get_height()
            ax_k.text(b_k.get_x() + b_k.get_width() / 2, h_k / 2, f"{int(h_k)} Jam", ha="center", va="center", color="white", fontsize=9, fontweight="bold")

        ax_k.set_xlabel("Rombongan Belajar (Kelas)", fontsize=10, fontweight="bold")
        ax_k.set_ylabel("Total Jam KBM Terisi", fontsize=10, fontweight="bold")
        ax_k.set_title("Distribusi Total Jam KBM Terisi per Kelas", fontsize=12, fontweight="bold")
        ax_k.legend(loc="upper right")
        plt.tight_layout()
        st.pyplot(fig_k)
        plt.close(fig_k)

        out_vis = io.BytesIO()
        with pd.ExcelWriter(out_vis, engine="openpyxl") as writer_vis:
            df_chart_g.to_excel(writer_vis, sheet_name="Keterpenuhan_Guru", index=False)
            df_kelas_jam.to_excel(writer_vis, sheet_name="Keterisian_Kelas", index=False)
        out_vis.seek(0)
        st.download_button(
            label="📥 Download Excel Data Visualisasi Grafik Keterisian (.xlsx)",
            data=out_vis,
            file_name="Data_Visualisasi_Keterisian_SMPN2Plered.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="dl_tab6",
        )

    # TAB 7
    with res_tab7:
        st.subheader("📋 Master Data Penugasan & Download Paket Excel Lengkap")
        st.dataframe(df_master, use_container_width=True)
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df_master.to_excel(writer, sheet_name="Data_Penugasan", index=False)
            pivot_kelas.to_excel(writer, sheet_name="Jadwal_Setiap_Kelas")
            pivot_guru.to_excel(writer, sheet_name="Jadwal_per_Guru")
            if not df_empty_slots.empty:
                df_empty_slots.to_excel(writer, sheet_name="Jam_Kosong_Kelas", index=False)
            if not df_unfulfilled_g.empty:
                df_unfulfilled_g.to_excel(writer, sheet_name="Guru_Kurang_Jam", index=False)
            if st.session_state["mgmp_selected_info"]:
                pd.DataFrame(st.session_state["mgmp_selected_info"]).to_excel(writer, sheet_name="Utusan_MGMP_Mapel", index=False)
        output.seek(0)
        st.download_button(
            label="📥 Download Paket Jadwal Excel Lengkap (.xlsx)",
            data=output,
            file_name="Jadwal_Guru_SMPN2Plered_Hasil.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="dl_tab7",
        )
