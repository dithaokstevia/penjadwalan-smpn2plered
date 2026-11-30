@@ -0,0 +1,729 @@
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
    "Aplikasi berbasis **Streamlit** dan **Goal Programming (BIP 0-1)** "
    "untuk mengoptimalkan jadwal mengajar guru secara dinamis per semester."
)

# ---------------------------------------------------------
# FUNGSI PECAH BLOK JAM (PERMINTAAN USER)
# ---------------------------------------------------------
def pecah_blok_jam(jam, pecah_3_jam=False):
    """
    Mengembalikan daftar durasi blok pertemuan berdasarkan total jam wajib:
    - 2 Jam -> [2] (1 kali duduk 2 jam berurutan)
    - 3 Jam -> [2, 1] (jika pecah_3_jam=True) atau [3] (1 kali duduk 3 jam)
    - 4 Jam -> [2, 2] (2 jam di Hari A + 2 jam di Hari B)
    - 5 Jam -> [3, 2] (3 jam di Hari A + 2 jam di Hari B)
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

# ---------------------------------------------------------
# HELPER FUNCTIONS
# ---------------------------------------------------------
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
    "Unggah file Excel (misal: data_jadwal(1).xlsx)", type=["xlsx", "xls"]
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
toggle_blocks = st.sidebar.toggle("4. Aturan Blok Pertemuan Utuh (Aturan pecah_blok_jam)", value=True)
toggle_pecah_3jam = st.sidebar.toggle("    └─ Pecah Mapel 3 Jam menjadi 2 Jam + 1 Jam (Hari Berbeda)", value=False)
toggle_wali = st.sidebar.toggle("5. Aturan Wali Kelas / Jumat Jam ke-1 (HARD)", value=True)
toggle_pjok = st.sidebar.toggle("6. Aturan PJOK / Maksimal Jam 1 s.d. 4 (HARD)", value=True)
toggle_wakasek = st.sidebar.toggle("7. Aturan Wakasek / Maksimal 1 di Jam ke-1 per Hari (HARD)", value=True)

toggle_mgmp = st.sidebar.toggle("8. Aturan Kegiatan MGMP / Maksimal Jam 1 s.d. 2 (HARD)", value=True)
mgmp_mode = "Gunakan Status Pengurus (Is_MGMP_P) + Bagi Sisa Mapel ke Pengampu"
if toggle_mgmp:
    mgmp_mode = st.sidebar.radio(
        "Mode Pemilihan Guru MGMP:",
        [
            "Gunakan Status Pengurus (Is_MGMP_P) + Bagi Sisa Mapel ke Pengampu",
            "Gunakan Status Penanggung Jawab (Is_MGMP)",
            "Otomatis Pilih Guru MGMP oleh Solver",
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
        sheet_lower = {str(s).lower().strip(): str(s) for s in xls.sheet_names}

        if "config_sekolah" in sheet_lower:
            df_config_init = pd.read_excel(xls, sheet_name=sheet_lower["config_sekolah"])
        if "aturan_mgmp" in sheet_lower:
            df_mgmp_init = pd.read_excel(xls, sheet_name=sheet_lower["aturan_mgmp"])
        if "status_guru" in sheet_lower:
            df_status_init = pd.read_excel(xls, sheet_name=sheet_lower["status_guru"])
        if "guru_kelas" in sheet_lower:
            df_beban_init = pd.read_excel(xls, sheet_name=sheet_lower["guru_kelas"])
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
if st.button("🚀 Jalankan Optimasi Jadwal (BIP 0-1 & Goal Programming)", type="primary", use_container_width=True):
    with st.spinner("Sedang memproses solver PuLP (Branch-and-Bound)..."):
        # Sanitize dataframes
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

        # 2. MGMP Rules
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
        col_mapel_beban = "Mata_Pelajaran" if "Mata_Pelajaran" in df_beban_raw.columns else "Mapel"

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
                m_val = force_str(r.get(col_mapel_beban)).upper()
                if not m_val and g_val in status_dict:
                    m_val = force_str(status_dict[g_val].get("Mata_Pelajaran")).upper()

                if g_val and k_val and jw_val > 0:
                    clean_records.append({
                        "Guru": str(g_val),
                        "Kelas": str(k_val),
                        "Jam_Wajib": int(jw_val),
                        "Mata_Pelajaran": m_val,
                    })
                    pair_mapel[(str(g_val), str(k_val))] = m_val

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

        # ---------------------------------------------------------
        # PEMBAGIAN MGMP DETAIL & PERIKSALAH MAPEL SEKUNDER GURU
        # ---------------------------------------------------------
        mgmp_teachers = set()
        mgmp_info_list = []

        if toggle_mgmp:
            if mgmp_mode == "Gunakan Status Pengurus (Is_MGMP_P) + Bagi Sisa Mapel ke Pengampu":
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

                for m_name, h_mgmp in HARI_MGMP_MAPEL.items():
                    m_upper = m_name.upper()
                    assigned_g = None
                    
                    # 1. Cari Pengurus Is_MGMP_P yang mengampu mapel ini
                    for g in mgmp_p_teachers:
                        st_info = status_dict.get(g, {})
                        g_mapels = [x.strip().upper() for x in force_str(st_info.get("Mata_Pelajaran")).split(",") if x.strip()]
                        if m_upper in g_mapels:
                            assigned_g = g
                            break

                    role_str = "Pengurus MGMP Mapel (Is_MGMP_P)"
                    
                    # 2. Jika tidak ada pengurus untuk mapel ini, tugaaskan guru pengampu mapel tersebut
                    if not assigned_g:
                        for g in GURU:
                            st_info = status_dict.get(g, {})
                            g_mapels = [x.strip().upper() for x in force_str(st_info.get("Mata_Pelajaran")).split(",") if x.strip()]
                            if m_upper in g_mapels:
                                assigned_g = g
                                role_str = "Guru Pengampu Mapel (Utusan Perwakilan Sekolah)"
                                break

                    if assigned_g:
                        mgmp_teachers.add(assigned_g)
                        st_info = status_dict.get(assigned_g, {})
                        all_g_mapels = [x.strip().upper() for x in force_str(st_info.get("Mata_Pelajaran")).split(",") if x.strip()]
                        secondary_mapels = [m for m in all_g_mapels if m != m_upper]
                        sec_str = ", ".join(secondary_mapels) if secondary_mapels else "-"

                        mgmp_info_list.append({
                            "Mata_Pelajaran_MGMP": m_upper,
                            "Hari_MGMP": h_mgmp,
                            "Guru_Utusan_Ditugaskan": assigned_g,
                            "Peran_Status": role_str,
                            "Detail_Keterangan_Tugas": f"Hadir di MGMP {m_upper} hari {h_mgmp} (Maksimal mengajar Jam 1-2 pada hari {h_mgmp})",
                            "Mapel_Lain_Diampu_Guru": sec_str
                        })

            elif mgmp_mode == "Gunakan Status Penanggung Jawab (Is_MGMP)":
                for g in GURU:
                    st_info = status_dict.get(g, {})
                    val = force_str(st_info.get("Is_MGMP")).upper()
                    if val in ["1", "1.0", "TRUE", "Y", "YES"]:
                        mgmp_teachers.add(g)
                        g_mapels = [x.strip().upper() for x in force_str(st_info.get("Mata_Pelajaran")).split(",") if x.strip()]
                        for m_upper in g_mapels:
                            if m_upper in HARI_MGMP_MAPEL:
                                h_mgmp = HARI_MGMP_MAPEL[m_upper]
                                sec_mapels = [m for m in g_mapels if m != m_upper]
                                sec_str = ", ".join(sec_mapels) if sec_mapels else "-"
                                mgmp_info_list.append({
                                    "Mata_Pelajaran_MGMP": m_upper,
                                    "Hari_MGMP": h_mgmp,
                                    "Guru_Utusan_Ditugaskan": g,
                                    "Peran_Status": "Penanggung Jawab (Is_MGMP)",
                                    "Detail_Keterangan_Tugas": f"Hadir di MGMP {m_upper} hari {h_mgmp} (Maksimal mengajar Jam 1-2 pada hari {h_mgmp})",
                                    "Mapel_Lain_Diampu_Guru": sec_str
                                })

            elif mgmp_mode == "Otomatis Pilih Guru MGMP oleh Solver":
                for m_name, h_mgmp in HARI_MGMP_MAPEL.items():
                    m_upper = m_name.upper()
                    selected_g = None
                    for (g, k), m_idx in pair_mapel.items():
                        if m_idx.upper() == m_upper:
                            selected_g = g
                            break
                    if selected_g:
                        mgmp_teachers.add(selected_g)
                        st_info = status_dict.get(selected_g, {})
                        all_g_mapels = [x.strip().upper() for x in force_str(st_info.get("Mata_Pelajaran")).split(",") if x.strip()]
                        sec_mapels = [m for m in all_g_mapels if m != m_upper]
                        sec_str = ", ".join(sec_mapels) if sec_mapels else "-"
                        mgmp_info_list.append({
                            "Mata_Pelajaran_MGMP": m_upper,
                            "Hari_MGMP": h_mgmp,
                            "Guru_Utusan_Ditugaskan": selected_g,
                            "Peran_Status": "Otomatis Ditentukan Solver",
                            "Detail_Keterangan_Tugas": f"Hadir di MGMP {m_upper} hari {h_mgmp} (Maksimal mengajar Jam 1-2 pada hari {h_mgmp})",
                            "Mapel_Lain_Diampu_Guru": sec_str
                        })

        st.session_state["mgmp_selected_info"] = mgmp_info_list

        # Build PuLP Model
        model = pulp.LpProblem("Penjadwalan_SMPN2Plered_GoalProgramming", pulp.LpMinimize)

        var_keys = [(str(g), str(k), str(h), int(j)) for (g, k) in valid_gk_pairs for h in HARI for j in JAM_HARI.get(str(h), [])]
        pair_keys = [(str(g), str(k)) for (g, k) in valid_gk_pairs]
        c2_keys = [(str(k), str(h), int(j)) for k in KELAS for h in HARI for j in JAM_HARI.get(str(h), [])]

        # Decision Variables
        x = {}
        for g, k, h, j in var_keys:
            sg, sk, sh, sj = str(g), str(k), str(h), int(j)
            vname = f"x_{safe_name(sg)}_{safe_name(sk)}_{safe_name(sh)}_{sj}"
            x[(sg, sk, sh, sj)] = pulp.LpVariable(vname, cat=pulp.LpBinary)

        # Deviational Variables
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

        penalti_list = []

        # ---------------------------------------------------------
        # FORMULASI KENDALA OPTIMASI
        # ---------------------------------------------------------

        # 1. HARD: Maksimal 1 Kelas per Guru per Jam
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

        # 2. GOAL: Tepat 1 Guru per Kelas per Jam (0 Jam Kosong)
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

        # 3. GOAL: Pemenuhan Target Wajib Jam Mengajar Guru-Kelas
        if toggle_c3:
            for (g, k), jw in pair_jw.items():
                sg, sk = str(g), str(k)
                if (sg, sk) in d_pair_minus and (sg, sk) in d_pair_plus:
                    vars_for_pair = [x[(sg, sk, str(h), int(j))] for h in HARI for j in JAM_HARI.get(str(h), []) if (sg, sk, str(h), int(j)) in x]
                    model += pulp.lpSum(vars_for_pair) + d_pair_minus[(sg, sk)] - d_pair_plus[(sg, sk)] == jw

        # 4. HARD: Integrasi Fungsi pecah_blok_jam(jam)
        if toggle_blocks:
            b_vars = {}
            for (g, k), jw in pair_jw.items():
                sg, sk = str(g), str(k)
                pola_blok = pecah_blok_jam(jw, pecah_3_jam=toggle_pecah_3jam)
                target_count = {1: 0, 2: 0, 3: 0}
                for durasi in pola_blok:
                    if durasi in target_count:
                        target_count[durasi] += 1

                for h in HARI:
                    sh = str(h)
                    j_list = JAM_HARI.get(sh, [])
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
                    for j in JAM_HARI.get(sh, []):
                        j_i = int(j)
                        covering_blocks = []
                        for L in [1, 2, 3]:
                            if target_count[L] > 0:
                                for j_start in range(max(1, j_i - L + 1), j_i + 1):
                                    if (sg, sk, L, sh, j_start) in b_vars:
                                        covering_blocks.append(b_vars[(sg, sk, L, sh, j_start)])

                        if (sg, sk, sh, j_i) in x:
                            if covering_blocks:
                                model += x[(sg, sk, sh, j_i)] == pulp.lpSum(covering_blocks)
                            else:
                                model += x[(sg, sk, sh, j_i)] == 0

        # 5. Wali Kelas Mengajar Jumat Jam ke-1
        if toggle_wali:
            for g in GURU:
                sg = str(g)
                st_info = status_dict.get(sg, {})
                is_wali_val = force_str(st_info.get("Is_Wali")).upper()
                if is_wali_val in ["1", "1.0", "TRUE", "Y", "YES"]:
                    k_wali = str(force_str(st_info.get("Kelas_Wali"))).upper()
                    if (sg, k_wali) in valid_gk_pairs and "Jumat" in HARI and (sg, k_wali, "Jumat", 1) in x:
                        p_c6 = pulp.LpVariable(f"penalti_wali_{safe_name(sg)}", lowBound=0)
                        penalti_list.append(1000.0 * p_c6)
                        model += x[(sg, k_wali, "Jumat", 1)] + p_c6 >= 1

        # 6. PJOK Maksimal Jam 1 s.d. 4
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

        # 7. Wakasek Maksimal 1 di Jam ke-1 per Hari
        if toggle_wakasek:
            wakasek_teachers = [
                str(g) for g in GURU
                if force_str(status_dict.get(str(g), {}).get("Is_Wakasek")).upper() in ["1", "1.0", "TRUE", "Y", "YES"]
            ]
            if wakasek_teachers:
                for h in HARI:
                    sh = str(h)
                    wakasek_vars = [x[(g_w, str(k_i), sh, 1)] for g_w in wakasek_teachers for k_i in KELAS if (g_w, str(k_i), sh, 1) in x]
                    if wakasek_vars:
                        model += pulp.lpSum(wakasek_vars) <= 1

        # 8. Guru MGMP Maksimal Jam 1 s.d. 2 di Hari MGMP
        if toggle_mgmp:
            for info in mgmp_info_list:
                g_mgmp = info["Guru_Utusan_Ditugaskan"]
                h_mgmp = info["Hari_MGMP"]
                if g_mgmp in GURU and h_mgmp in HARI:
                    sg, sh_mgmp = str(g_mgmp), str(h_mgmp)
                    assigned_k = [k_i for (g_i, k_i) in valid_gk_pairs if g_i == sg]
                    for k_i in assigned_k:
                        sk_i = str(k_i)
                        for j in JAM_HARI.get(sh_mgmp, []):
                            j_i = int(j)
                            if j_i > 2 and (sg, sk_i, sh_mgmp, j_i) in x:
                                model += x[(sg, sk_i, sh_mgmp, j_i)] == 0

        # Objective Function Goal Programming
        model += (
            1000000.0 * pulp.lpSum([d_pair_minus[key] + d_pair_plus[key] for key in pair_keys])
            + 500000.0 * pulp.lpSum([d_c2_minus[key] for key in c2_keys if toggle_c2])
            + pulp.lpSum(penalti_list)
        )

        solver = pulp.PULP_CBC_CMD(msg=False, timeLimit=60, gapRel=0.0)
        model.solve(solver)

        if model.status in [pulp.LpStatusOptimal, 1]:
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
                    })

            df_hasil = pd.DataFrame(records)
            df_hasil.sort_values(by=["Hari", "Jam_Ke", "Kelas"], inplace=True)

            st.session_state["df_hasil"] = df_hasil
            st.session_state["df_beban_clean"] = df_beban_clean
            st.session_state["df_config_clean"] = df_config_raw
            st.session_state["solved"] = True
            st.success("🎉 OPTIMASI SELESAI & BERHASIL!")
        else:
            st.session_state["solved"] = False
            st.error("❌ Solver tidak menemukan solusi yang valid. Periksa kembali batasan atau jam wajib.")

# ==========================================
# HASIL TAMPILAN & ANALISIS JADWAL
# ==========================================
if st.session_state.get("solved") and st.session_state.get("df_hasil") is not None:
    df_hasil = st.session_state["df_hasil"]
    df_beban = st.session_state["df_beban_clean"]
    df_config = st.session_state["df_config_clean"]

    GURU = sorted(list(df_hasil["Guru"].unique()))
    KELAS = sorted(list(df_hasil["Kelas"].unique()))

    total_target_jam_guru = int(df_beban["Jam_Wajib"].sum())
    total_realisasi_jam_guru = int(len(df_hasil))
    pct_guru = (total_realisasi_jam_guru / total_target_jam_guru * 100) if total_target_jam_guru > 0 else 100.0

    col_jam_cnt = find_col(df_config, ["Jumlah_Jam_KBM", "Jumlah_Jam", "Jam_KBM", "Jam"], "Jumlah_Jam_KBM")
    total_slot_kbm_sekolah = int(sum(force_int(r.get(col_jam_cnt), 6) for _, r in df_config.iterrows()) * len(KELAS))
    pct_kelas = (total_realisasi_jam_guru / total_slot_kbm_sekolah * 100) if total_slot_kbm_sekolah > 0 else 100.0

    st.subheader("📊 Ringkasan Evaluasi Optimasi Jadwal")
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Total Guru Terjadwal", len(GURU))
    col2.metric("Total Kelas (Rombel)", len(KELAS))
    col3.metric("Keterpenuhan Jam Wajib Guru", f"{pct_guru:.1f}%", f"{total_realisasi_jam_guru}/{total_target_jam_guru} Jam")
    col4.metric("Keterisian Jam KBM Kelas", f"{pct_kelas:.1f}%", f"{total_realisasi_jam_guru}/{total_slot_kbm_sekolah} Slot")

    # EXPANDER PENUGASAN DETIL UTUSAN MGMP
    if st.session_state.get("mgmp_selected_info"):
        with st.expander("👥 Penugasan Detil Utusan Guru yang Harus Datang MGMP per Mata Pelajaran", expanded=True):
            df_info_mgmp = pd.DataFrame(st.session_state["mgmp_selected_info"])
            st.dataframe(df_info_mgmp, use_container_width=True)

    # TABEL JADWAL OUTPUT
    res_tab1, res_tab2, res_tab3 = st.tabs([
        "📅 1. Jadwal per Kelas (Matriks)",
        "👨‍🏫 2. Jadwal per Guru (Matriks)",
        "📋 3. Detail Data Penugasan (Master)",
    ])

    with res_tab1:
        st.subheader("Matriks Jadwal KBM per Kelas (Rombel)")
        pivot_kelas = df_hasil.pivot(index=["Hari", "Jam_Ke"], columns="Kelas", values="Guru").fillna("-")
        st.dataframe(pivot_kelas, use_container_width=True)

    with res_tab2:
        st.subheader("Matriks Jadwal KBM per Guru")
        pivot_guru = df_hasil.pivot(index=["Hari", "Jam_Ke"], columns="Guru", values="Kelas").fillna("-")
        st.dataframe(pivot_guru, use_container_width=True)

    with res_tab3:
        st.subheader("Tabel Detail Penugasan Master")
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
