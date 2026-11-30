# -*- coding: utf-8 -*-
import io
import os
import re
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import pulp
import streamlit as st

# ==========================================
# KONFIGURASI HALAMAN STREAMLIT
# ==========================================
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


# ==========================================
# FUNGSI BANTUAN (HELPER FUNCTIONS)
# ==========================================
def force_str(val, default=""):
    if val is None:
        return default
    if isinstance(val, (pd.Series, pd.DataFrame, pd.Index, np.ndarray, list, tuple)):
        vals = val.values.flatten() if hasattr(val, "values") else list(val)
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


def is_truthy(val):
    return force_str(val).upper() in ["1", "1.0", "TRUE", "Y", "YES", "YA"]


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
    return [jam]


def to_excel_bytes(df_dict):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for sheet_name, df_item in df_dict.items():
            df_item.to_excel(writer, sheet_name=sheet_name[:31])
    buf.seek(0)
    return buf


# ==========================================
# INISIALISASI SESSION STATE
# ==========================================
DEFAULT_STATE = {
    "solved": False,
    "df_hasil": None,
    "df_beban_clean": None,
    "df_config_clean": None,
    "mgmp_selected_info": [],
}
for k_state, v_state in DEFAULT_STATE.items():
    if k_state not in st.session_state:
        st.session_state[k_state] = v_state


# ==========================================
# SIDEBAR: SUMBER DATA & SAKELAR ATURAN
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
toggle_blocks = st.sidebar.toggle(
    "4. Aturan Blok Pertemuan Utuh (2 Jam / 3 Jam / 4 Jam 2+2 / 5 Jam 3+2) (HARD)",
    value=True,
)
toggle_pecah_3_jam = st.sidebar.toggle(
    " └─ Pecah Mapel 3 Jam menjadi 2 Jam + 1 Jam (Hari Berbeda)",
    value=False,
    disabled=not toggle_blocks,
)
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
        key="mgmp_mode_radio",
    )


# ==========================================
# DATA AWAL & PEMBACAAN EXCEL
# ==========================================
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
    "Mata_Pelajaran": ["IPA", "MATEMATIKA"],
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


# ==========================================
# EDITOR PARAMETER & INPUT SEMESTER
# ==========================================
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


# ==========================================
# EKSEKUSI SOLVER OPTIMASI (GOAL PROGRAMMING)
# ==========================================
if st.button("🚀 Jalankan Optimasi Jadwal (Goal Programming)", type="primary", use_container_width=True):
    with st.spinner("Sedang memproses solver PuLP (Goal Programming Branch-and-Bound)..."):
        df_beban_raw = sanitize_df(df_beban_edited)
        df_config = sanitize_df(df_config_edited)
        df_status_raw = sanitize_df(df_status_edited)
        df_mgmp_raw = sanitize_df(df_mgmp_edited)

        # 1. Parsing Config KBM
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

        # 2. Parsing Aturan MGMP
        col_mgmp_mapel = find_col(df_mgmp_raw, ["Mata_Pelajaran", "Mapel", "Mata Pelajaran"], "Mata_Pelajaran")
        col_mgmp_hari = find_col(df_mgmp_raw, ["Hari_MGMP", "Hari MGMP", "Hari"], "Hari_MGMP")
        HARI_MGMP_MAPEL = {}
        if not df_mgmp_raw.empty:
            for _, r in df_mgmp_raw.iterrows():
                m_name = force_str(r.get(col_mgmp_mapel)).upper()
                h_mgmp = force_str(r.get(col_mgmp_hari))
                if m_name and h_mgmp:
                    HARI_MGMP_MAPEL[m_name] = h_mgmp

        # 3. Parsing Status Guru
        col_status_guru = find_col(df_status_raw, ["Guru", "Nama_Guru", "Nama Guru"], "Guru")
        status_dict = {}
        if not df_status_raw.empty and col_status_guru in df_status_raw.columns:
            for _, r in df_status_raw.iterrows():
                g_key = force_str(r.get(col_status_guru))
                if g_key and g_key not in status_dict:
                    status_dict[g_key] = {force_str(k): force_str(v) for k, v in r.to_dict().items()}

        # 4. Parsing Beban Mengajar (Guru_Kelas)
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
                    if not m_val:
                        m_val = force_str(status_dict.get(g_val, {}).get("Mata_Pelajaran"))
                    clean_records.append({
                        "Guru": str(g_val),
                        "Kelas": str(k_val),
                        "Mata_Pelajaran": m_val,
                        "Jam_Wajib": int(jw_val),
                    })
                    pair_mapel[(str(g_val), str(k_val))] = m_val

        if not clean_records:
            st.error("❌ Data Beban Mengajar (Guru_Kelas) kosong atau tidak valid!")
            st.stop()

        df_beban = pd.DataFrame(clean_records)
        df_pair = df_beban.groupby(["Guru", "Kelas"], as_index=False)["Jam_Wajib"].sum()

        GURU = sorted(df_pair["Guru"].unique().tolist())
        KELAS = sorted(df_pair["Kelas"].unique().tolist())

        valid_gk_pairs = []
        pair_jw = {}
        for _, row in df_pair.iterrows():
            g_i = force_str(row["Guru"])
            k_i = force_str(row["Kelas"])
            jw_i = force_int(row["Jam_Wajib"])
            if g_i and k_i and jw_i > 0:
                valid_gk_pairs.append((g_i, k_i))
                pair_jw[(g_i, k_i)] = jw_i

        valid_gk_pairs = sorted(list(set(valid_gk_pairs)))

        # ==========================================
        # FORMULASI MODEL PULP GOAL PROGRAMMING
        # ==========================================
        model = pulp.LpProblem("Penjadwalan_SMPN2Plered_GoalProgramming", pulp.LpMinimize)

        # Variabel Keputusan Utama x[g, k, h, j]
        x = {}
        for g, k in valid_gk_pairs:
            for h in HARI:
                for j in JAM_HARI.get(h, []):
                    vname = f"x_{safe_name(g)}_{safe_name(k)}_{safe_name(h)}_{j}"
                    x[(g, k, h, j)] = pulp.LpVariable(vname, cat=pulp.LpBinary)

        # Variabel Deviasi Goal Programming
        d_pair_minus = {
            (g, k): pulp.LpVariable(f"dp_minus_{safe_name(g)}_{safe_name(k)}", lowBound=0)
            for g, k in valid_gk_pairs
        }
        d_pair_plus = {
            (g, k): pulp.LpVariable(f"dp_plus_{safe_name(g)}_{safe_name(k)}", lowBound=0)
            for g, k in valid_gk_pairs
        }
        d_c2_minus = {
            (k, h, j): pulp.LpVariable(f"dc2_minus_{safe_name(k)}_{safe_name(h)}_{j}", lowBound=0)
            for k in KELAS
            for h in HARI
            for j in JAM_HARI.get(h, [])
        }
        penalti_list = []

        # ------------------------------------------
        # CONSTRAINTS
        # ------------------------------------------
        # 1. Maksimal 1 Kelas per Guru per Jam (HARD)
        if toggle_c1:
            for g in GURU:
                assigned_k = [k_i for (g_i, k_i) in valid_gk_pairs if g_i == g]
                if assigned_k:
                    for h in HARI:
                        for j in JAM_HARI.get(h, []):
                            vars_for_hour = [x[(g, k_i, h, j)] for k_i in assigned_k if (g, k_i, h, j) in x]
                            if vars_for_hour:
                                model += pulp.lpSum(vars_for_hour) <= 1

        # 2. Tepat 1 Guru per Kelas per Jam / 0 Jam Kosong (GOAL)
        if toggle_c2:
            for k in KELAS:
                assigned_g = [g_i for (g_i, k_i) in valid_gk_pairs if k_i == k]
                if assigned_g:
                    for h in HARI:
                        for j in JAM_HARI.get(h, []):
                            vars_for_class = [x[(g_i, k, h, j)] for g_i in assigned_g if (g_i, k, h, j) in x]
                            model += pulp.lpSum(vars_for_class) + d_c2_minus[(k, h, j)] == 1

        # 3. Pemenuhan Target Wajib Jam Mengajar (GOAL)
        if toggle_c3:
            for (g, k), jw in pair_jw.items():
                vars_for_pair = [
                    x[(g, k, h, j)]
                    for h in HARI
                    for j in JAM_HARI.get(h, [])
                    if (g, k, h, j) in x
                ]
                model += pulp.lpSum(vars_for_pair) + d_pair_minus[(g, k)] - d_pair_plus[(g, k)] == jw

        # 4. Blok Pertemuan Utuh & Berurutan (HARD)
        b_vars = {}
        if toggle_blocks:
            for (g, k), jw in pair_jw.items():
                pola = pecah_blok_jam(jw, pecah_3_jam=toggle_pecah_3_jam)
                target_count = {}
                for durasi in pola:
                    target_count[durasi] = target_count.get(durasi, 0) + 1

                for h in HARI:
                    j_list = JAM_HARI[h]
                    for L, cnt in target_count.items():
                        if cnt > 0:
                            for j_start in j_list[: len(j_list) - L + 1]:
                                vname = f"b_{L}_{safe_name(g)}_{safe_name(k)}_{safe_name(h)}_{j_start}"
                                b_vars[(g, k, L, h, j_start)] = pulp.LpVariable(vname, cat=pulp.LpBinary)

                for L, total_butuh in target_count.items():
                    if total_butuh > 0:
                        model += (
                            pulp.lpSum([
                                b_vars[(g, k, L, h, j)]
                                for h in HARI
                                for j in JAM_HARI[h][: len(JAM_HARI[h]) - L + 1]
                                if (g, k, L, h, j) in b_vars
                            ])
                            == total_butuh
                        )
                        # Maksimal 1 blok berdurasi sama di hari yang sama (misal 4 jam -> 2+2 di hari beda)
                        if total_butuh > 1:
                            for h in HARI:
                                model += (
                                    pulp.lpSum([
                                        b_vars[(g, k, L, h, j)]
                                        for j in JAM_HARI[h][: len(JAM_HARI[h]) - L + 1]
                                        if (g, k, L, h, j) in b_vars
                                    ])
                                    <= 1
                                )

                # Hubungkan variabel blok b_vars ke variabel jam x
                for h in HARI:
                    for j in JAM_HARI[h]:
                        covering_blocks = []
                        for L, cnt in target_count.items():
                            if cnt > 0:
                                for j_start in range(max(1, j - L + 1), j + 1):
                                    if (g, k, L, h, j_start) in b_vars:
                                        covering_blocks.append(b_vars[(g, k, L, h, j_start)])
                        if (g, k, h, j) in x:
                            model += x[(g, k, h, j)] == (pulp.lpSum(covering_blocks) if covering_blocks else 0)

        # 5. Wali Kelas: Jumat Jam ke-1
        if toggle_wali:
            for g in GURU:
                st_info = status_dict.get(g, {})
                if is_truthy(st_info.get("Is_Wali")):
                    k_wali = force_str(st_info.get("Kelas_Wali")).upper()
                    if (g, k_wali) in valid_gk_pairs and "Jumat" in HARI and (g, k_wali, "Jumat", 1) in x:
                        p_c5 = pulp.LpVariable(f"penalti_wali_{safe_name(g)}", lowBound=0)
                        penalti_list.append(p_c5)
                        model += x[(g, k_wali, "Jumat", 1)] + p_c5 >= 1

        # 6. Guru PJOK: Maksimal Jam ke-1 s.d. ke-4
        if toggle_pjok:
            for g in GURU:
                if is_truthy(status_dict.get(g, {}).get("Is_PJOK")):
                    assigned_k = [k_i for (g_i, k_i) in valid_gk_pairs if g_i == g]
                    for h in HARI:
                        for k_i in assigned_k:
                            for j in JAM_HARI.get(h, []):
                                if j > 4 and (g, k_i, h, j) in x:
                                    model += x[(g, k_i, h, j)] == 0

        # 7. Wakasek: Maksimal 1 Orang Mengajar di Jam ke-1 per Hari
        if toggle_wakasek:
            wakasek_teachers = [g for g in GURU if is_truthy(status_dict.get(g, {}).get("Is_Wakasek"))]
            if wakasek_teachers:
                for h in HARI:
                    wakasek_vars = [
                        x[(g_w, k_i, h, 1)]
                        for g_w in wakasek_teachers
                        for k_i in KELAS
                        if (g_w, k_i, h, 1) in x
                    ]
                    if wakasek_vars:
                        model += pulp.lpSum(wakasek_vars) <= 1

        # 8. Kegiatan MGMP: Guru Utusan Kosong Setelah Jam ke-2 di Hari MGMP
        y_mgmp = {}
        mgmp_info_list = []
        if toggle_mgmp:
            if mgmp_mode in [
                "Gunakan Status Penanggung Jawab (Is_MGMP)",
                "Gunakan Status Pengurus (Is_MGMP_P)",
            ]:
                col_flag = "Is_MGMP" if "Is_MGMP)" in mgmp_mode else "Is_MGMP_P"
                for g in GURU:
                    st_info = status_dict.get(g, {})
                    if is_truthy(st_info.get(col_flag)):
                        m_raw = force_str(st_info.get("Mata_Pelajaran"))
                        mgmp_info_list.append({"Guru": g, "Mata_Pelajaran": m_raw, "Mode": mgmp_mode})
                        mapel_list = [m.strip().upper() for m in m_raw.split(",") if m.strip()]
                        for m_name in mapel_list:
                            h_mgmp = HARI_MGMP_MAPEL.get(m_name)
                            if h_mgmp and h_mgmp in HARI:
                                assigned_k = [k_i for (g_i, k_i) in valid_gk_pairs if g_i == g]
                                for k_i in assigned_k:
                                    for j in JAM_HARI.get(h_mgmp, []):
                                        if j > 2 and (g, k_i, h_mgmp, j) in x:
                                            model += x[(g, k_i, h_mgmp, j)] == 0

            elif mgmp_mode == "Otomatis Pilih Guru MGMP oleh Solver (Jaminan 100% Terisi)":
                mapel_candidates = {m: [] for m in HARI_MGMP_MAPEL}
                for g in GURU:
                    st_info = status_dict.get(g, {})
                    m_raw = force_str(st_info.get("Mata_Pelajaran")).upper()
                    mapel_list = [m.strip() for m in m_raw.split(",") if m.strip()]
                    matched = [m for m in mapel_list if m in HARI_MGMP_MAPEL]
                    if matched:
                        y_mgmp[g] = pulp.LpVariable(f"ymgmp_{safe_name(g)}", cat=pulp.LpBinary)
                        for m_name in matched:
                            mapel_candidates[m_name].append(g)
                            h_mgmp = HARI_MGMP_MAPEL[m_name]
                            if h_mgmp in HARI:
                                assigned_k = [k_i for (g_i, k_i) in valid_gk_pairs if g_i == g]
                                for k_i in assigned_k:
                                    for j in JAM_HARI.get(h_mgmp, []):
                                        if j > 2 and (g, k_i, h_mgmp, j) in x:
                                            # Jika y_mgmp[g] == 1, maka x harus 0 di jam > 2 hari MGMP
                                            model += x[(g, k_i, h_mgmp, j)] <= 1 - y_mgmp[g]

                # Minimal 1 guru terpilih per mapel MGMP yang punya kandidat
                for m_name, cand_list in mapel_candidates.items():
                    if cand_list:
                        model += pulp.lpSum([y_mgmp[g] for g in cand_list]) >= 1

        # Fungsi Tujuan (Minimize Total Deviasi & Penalti)
        model += (
            1_000_000.0 * pulp.lpSum([d_pair_minus[key] + d_pair_plus[key] for key in valid_gk_pairs])
            + 500_000.0 * pulp.lpSum([d_c2_minus[key] for key in d_c2_minus])
            + 100.0 * pulp.lpSum(penalti_list)
        )

        # Jalankan Solver CBC
        solver = pulp.PULP_CBC_CMD(msg=False, timeLimit=90, gapRel=0.01)
        model.solve(solver)

        # Catat hasil MGMP otomatis jika dipilih solver
        if toggle_mgmp and y_mgmp:
            for g, var_y in y_mgmp.items():
                if var_y.varValue and var_y.varValue > 0.5:
                    m_raw = force_str(status_dict.get(g, {}).get("Mata_Pelajaran"))
                    mgmp_info_list.append({"Guru": g, "Mata_Pelajaran": m_raw, "Mode": "Otomatis Solver"})
        st.session_state["mgmp_selected_info"] = mgmp_info_list

        # Ekstrak Hasil Jadwal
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

        if records:
            df_hasil = pd.DataFrame(records)
            df_hasil["Hari"] = pd.Categorical(df_hasil["Hari"], categories=HARI, ordered=True)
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
# TAMPILAN HASIL & ANALISIS EVALUASI
# ==========================================
if st.session_state["solved"] and st.session_state["df_hasil"] is not None:
    df_hasil = st.session_state["df_hasil"]
    df_beban = st.session_state["df_beban_clean"]
    df_config = st.session_state["df_config_clean"]

    GURU = sorted(df_hasil["Guru"].unique().tolist())
    KELAS = sorted(df_hasil["Kelas"].unique().tolist())
    HARI = [
        force_str(h)
        for h in df_config["Hari"]
        if force_str(h)
    ]

    col_jam_cfg = find_col(df_config, ["Jumlah_Jam_KBM", "Jumlah_Jam", "Jam"], "Jumlah_Jam_KBM")
    total_slot_sekolah = (
        sum(force_int(r.get(col_jam_cfg), 6) for _, r in df_config.iterrows()) * len(KELAS)
    )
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

    t1, t2, t3, t4, t5, t6, t7 = st.tabs([
        "📅 1. Jadwal Setiap Kelas",
        "🏫 2. Jadwal per Kelas",
        "👨‍🏫 3. Jadwal per Guru",
        "🖼️ 4. Visualisasi Jadwal per Kelas",
        "🖼️ 5. Visualisasi Jadwal per Guru",
        "📊 6. Visualisasi Grafik Keterisian",
        "📋 7. Master Data & Export Excel",
    ])

    # TAB 1: Matriks Semua Kelas
    with t1:
        st.subheader("Matriks Jadwal KBM Seluruh Kelas (Rombel)")
        pivot_master = (
            df_hasil.pivot(index=["Hari", "Jam_Ke"], columns="Kelas", values="Tampilan_Kelas")
            .fillna("-")
        )
        st.dataframe(pivot_master, use_container_width=True)
        st.download_button(
            "📥 Download Matriks Jadwal Seluruh Kelas (.xlsx)",
            data=to_excel_bytes({"Jadwal_Seluruh_Kelas": pivot_master}),
            file_name="Jadwal_Seluruh_Kelas.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    # TAB 2: Jadwal per Kelas
    with t2:
        st.subheader("Jadwal Spesifik per Kelas")
        sel_k = st.selectbox("Pilih Kelas / Rombel:", options=KELAS, key="sel_k_tab2")
        df_k = df_hasil[df_hasil["Kelas"] == sel_k]
        pivot_k = df_k.pivot(index="Jam_Ke", columns="Hari", values="Tampilan_Kelas").fillna("-")
        st.dataframe(pivot_k, use_container_width=True)
        st.download_button(
            f"📥 Download Jadwal Kelas {sel_k} (.xlsx)",
            data=to_excel_bytes({f"Jadwal_Kelas_{sel_k}": pivot_k}),
            file_name=f"Jadwal_Kelas_{sel_k}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    # TAB 3: Jadwal per Guru
    with t3:
        st.subheader("Jadwal Mengajar Spesifik per Guru")
        sel_g = st.selectbox("Pilih Nama Guru:", options=GURU, key="sel_g_tab3")
        df_g = df_hasil[df_hasil["Guru"] == sel_g]
        pivot_g = df_g.pivot(index="Jam_Ke", columns="Hari", values="Tampilan_Guru").fillna("-")
        st.dataframe(pivot_g, use_container_width=True)
        st.download_button(
            f"📥 Download Jadwal Guru {sel_g} (.xlsx)",
            data=to_excel_bytes({f"Jadwal_Guru_{safe_name(sel_g)}": pivot_g}),
            file_name=f"Jadwal_Guru_{safe_name(sel_g)}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    # TAB 4: Visualisasi PNG per Kelas
    with t4:
        st.subheader("Tampilan Grafik Visualisasi Matriks Jadwal per Kelas")
        sel_k_vis = st.selectbox("Pilih Kelas Visualisasi:", options=KELAS, key="sel_k_vis_tab4")
        df_k_v = df_hasil[df_hasil["Kelas"] == sel_k_vis]
        p_k_v = df_k_v.pivot(index="Jam_Ke", columns="Hari", values="Tampilan_Kelas").fillna("-")

        fig1, ax1 = plt.subplots(figsize=(10, 5))
        ax1.axis("off")
        tb1 = ax1.table(
            cellText=p_k_v.values,
            rowLabels=p_k_v.index,
            colLabels=p_k_v.columns,
            loc="center",
            cellLoc="center",
        )
        tb1.auto_set_font_size(False)
        tb1.set_fontsize(9)
        tb1.scale(1.2, 1.8)
        plt.title(f"Visualisasi Jadwal KBM - Kelas {sel_k_vis}", fontsize=12, fontweight="bold", pad=20)

        img_buf1 = io.BytesIO()
        plt.savefig(img_buf1, format="png", bbox_inches="tight", dpi=200)
        img_buf1.seek(0)
        plt.close(fig1)

        st.image(img_buf1, use_container_width=True)
        st.download_button(
            f"🖼️ Download Gambar Jadwal Kelas {sel_k_vis} (.png)",
            data=img_buf1,
            file_name=f"Visualisasi_Kelas_{sel_k_vis}.png",
            mime="image/png",
        )

    # TAB 5: Visualisasi PNG per Guru
    with t5:
        st.subheader("Tampilan Grafik Visualisasi Matriks Mengajar per Guru")
        sel_g_vis = st.selectbox("Pilih Guru Visualisasi:", options=GURU, key="sel_g_vis_tab5")
        df_g_v = df_hasil[df_hasil["Guru"] == sel_g_vis]
        p_g_v = df_g_v.pivot(index="Jam_Ke", columns="Hari", values="Tampilan_Guru").fillna("-")

        fig2, ax2 = plt.subplots(figsize=(10, 5))
        ax2.axis("off")
        tb2 = ax2.table(
            cellText=p_g_v.values,
            rowLabels=p_g_v.index,
            colLabels=p_g_v.columns,
            loc="center",
            cellLoc="center",
        )
        tb2.auto_set_font_size(False)
        tb2.set_fontsize(9)
        tb2.scale(1.2, 1.8)
        plt.title(f"Visualisasi Jadwal Mengajar - {sel_g_vis}", fontsize=12, fontweight="bold", pad=20)

        img_buf2 = io.BytesIO()
        plt.savefig(img_buf2, format="png", bbox_inches="tight", dpi=200)
        img_buf2.seek(0)
        plt.close(fig2)

        st.image(img_buf2, use_container_width=True)
        st.download_button(
            f"🖼️ Download Gambar Jadwal Guru {sel_g_vis} (.png)",
            data=img_buf2,
            file_name=f"Visualisasi_Guru_{safe_name(sel_g_vis)}.png",
            mime="image/png",
        )

    # TAB 6: Grafik Evaluasi Keterisian
    with t6:
        st.subheader("Grafik Evaluasi Keterisian & Keterpenuhan Jam")
        col_g1, col_g2 = st.columns(2)

        with col_g1:
            st.markdown("##### Keterpenuhan Jam Wajib Guru")
            df_g_stat = (
                df_hasil.groupby("Guru")
                .size()
                .reset_index(name="Realisasi")
                .sort_values("Realisasi", ascending=True)
            )
            fig_bar1, ax_bar1 = plt.subplots(figsize=(6, max(4, len(df_g_stat) * 0.3)))
            ax_bar1.barh(df_g_stat["Guru"], df_g_stat["Realisasi"], color="#2b5c8f")
            ax_bar1.set_xlabel("Jumlah Jam Terjadwal")
            ax_bar1.set_title("Realisasi Jam Mengajar per Guru")
            plt.tight_layout()
            st.pyplot(fig_bar1)
            plt.close(fig_bar1)

        with col_g2:
            st.markdown("##### Keterisian Jam KBM per Kelas")
            df_k_stat = (
                df_hasil.groupby("Kelas")
                .size()
                .reset_index(name="Terisi")
                .sort_values("Kelas", ascending=False)
            )
            fig_bar2, ax_bar2 = plt.subplots(figsize=(6, max(4, len(df_k_stat) * 0.3)))
            ax_bar2.barh(df_k_stat["Kelas"], df_k_stat["Terisi"], color="#2e8b57")
            ax_bar2.set_xlabel("Jumlah Jam Terisi")
            ax_bar2.set_title("Total Jam Terisi per Kelas")
            plt.tight_layout()
            st.pyplot(fig_bar2)
            plt.close(fig_bar2)

    # TAB 7: Master Data & Export Lengkap
    with t7:
        st.subheader("Master Data Hasil & Export Excel Lengkap")
        df_rekap_guru = (
            df_beban.groupby("Guru", as_index=False)["Jam_Wajib"]
            .sum()
            .merge(
                df_hasil.groupby("Guru").size().reset_index(name="Jam_Terjadwal"),
                on="Guru",
                how="left",
            )
            .fillna({"Jam_Terjadwal": 0})
        )
        df_rekap_guru["Jam_Terjadwal"] = df_rekap_guru["Jam_Terjadwal"].astype(int)
        df_rekap_guru["Selisih"] = df_rekap_guru["Jam_Terjadwal"] - df_rekap_guru["Jam_Wajib"]

        st.markdown("##### Rekap Keterpenuhan Jam per Guru")
        st.dataframe(df_rekap_guru, use_container_width=True)

        st.markdown("##### Tabel Raw Jadwal Lengkap")
        st.dataframe(
            df_hasil[["Hari", "Jam_Ke", "Kelas", "Mata_Pelajaran", "Guru"]],
            use_container_width=True,
        )

        pivot_master_all = (
            df_hasil.pivot(index=["Hari", "Jam_Ke"], columns="Kelas", values="Tampilan_Kelas")
            .fillna("-")
        )
        st.download_button(
            "📦 Download Paket Lengkap Jadwal (.xlsx - Multi Sheet)",
            data=to_excel_bytes({
                "Matriks_Semua_Kelas": pivot_master_all,
                "Data_Mentah_Jadwal": df_hasil[["Hari", "Jam_Ke", "Kelas", "Mata_Pelajaran", "Guru"]].set_index("Hari"),
                "Rekap_Jam_Guru": df_rekap_guru.set_index("Guru"),
            }),
            file_name="Paket_Lengkap_Jadwal_KBM.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
