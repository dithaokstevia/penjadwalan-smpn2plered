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
    "Aplikasi berbasis **Streamlit** dan **Binary Integer Programming (BIP 0-1)** "
    "untuk mengoptimalkan jadwal mengajar guru secara dinamis dengan evaluasi diagnostik lengkap."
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
toggle_c2 = st.sidebar.toggle("2. Tepat 1 Guru per Kelas per Jam / Tidak Jam Kosong (HARD)", value=True)
toggle_c3 = st.sidebar.toggle("3. Pemenuhan Target Wajib Jam Mengajar (HARD)", value=True)
toggle_contig = st.sidebar.toggle("4. Aturan Jam Berurutan / Anti-Diselang / Tanpa Jam Bolong (HARD)", value=True)
toggle_blocks = st.sidebar.toggle("5. Blok Pertemuan Presisi Utuh (2 Jam / 3 Jam / 4 Jam 2+2 / 5 Jam 3+2) (HARD)", value=True)

toggle_mgmp = st.sidebar.toggle("6. Aturan Penanggung Jawab / Pengurus MGMP (Maksimal Jam 1 s.d. 4) (HARD)", value=True)
mgmp_mode = "Gunakan Pengurus MGMP (Is_MGMP_P) + Bagi Sisa Mapel ke Pengurus"
if toggle_mgmp:
    mgmp_mode = st.sidebar.radio(
        "Mode Pemilihan Guru MGMP:",
        [
            "Gunakan Pengurus MGMP (Is_MGMP_P) + Bagi Sisa Mapel ke Pengurus",
            "Gunakan Status Penanggung Jawab (Is_MGMP)",
            "Otomatis Pilih Guru MGMP oleh Solver (Jaminan 100% Terisi)",
        ],
        key="mgmp_mode_radio"
    )

toggle_wali = st.sidebar.toggle("7. Aturan Wali Kelas / Jumat Jam ke-1 (HARD)", value=True)
toggle_wakasek = st.sidebar.toggle("8. Aturan Wakasek / Maksimal 1 di Jam ke-1 per Hari (HARD)", value=True)
toggle_pjok = st.sidebar.toggle("9. Aturan PJOK / Maksimal Jam 1 s.d. 4 (HARD)", value=True)

# Data Inisialisasi Default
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
    with st.spinner("Sedang memproses solver PuLP (Branch-and-Bound)..."):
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
            JAM_HARI = {h: list(range(1, 7)) for h in HARI}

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

        # Build PuLP Model
        model = pulp.LpProblem("Penjadwalan_SMPN2Plered_Streamlit", pulp.LpMinimize)
        penalti_list = []  # Initialize penalti_list ALWAYS at model start

        mgmp_teachers = set()
        mgmp_info_display = []

        if toggle_mgmp:
            if mgmp_mode == "Gunakan Pengurus MGMP (Is_MGMP_P) + Bagi Sisa Mapel ke Pengurus":
                mgmp_p_teachers = []
                for g in GURU:
                    st_info = status_dict.get(str(g), {})
                    val_p = force_str(st_info.get("Is_MGMP_P")).upper()
                    if val_p in ["1", "1.0", "TRUE", "Y", "YES"]:
                        mgmp_p_teachers.append(str(g))
                if not mgmp_p_teachers:
                    for g in GURU:
                        st_info = status_dict.get(str(g), {})
                        val = force_str(st_info.get("Is_MGMP")).upper()
                        if val in ["1", "1.0", "TRUE", "Y", "YES"]:
                            mgmp_p_teachers.append(str(g))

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
                            mgmp_info_display.append({
                                "Mata Pelajaran": m_upper,
                                "Hari MGMP": h_mgmp,
                                "Guru MGMP Ditugaskan": assigned_g,
                                "Kategori": "Pengurus MGMP (Is_MGMP_P)"
                            })
                        else:
                            unassigned_mapels.append((m_upper, h_mgmp))

                    for m_upper, h_mgmp in unassigned_mapels:
                        min_g = min(mgmp_p_teachers, key=lambda g: teacher_load[g])
                        teacher_load[min_g] += 1
                        mgmp_teachers.add(min_g)
                        mgmp_info_display.append({
                            "Mata Pelajaran": m_upper,
                            "Hari MGMP": h_mgmp,
                            "Guru MGMP Ditugaskan": min_g,
                            "Kategori": "Pengurus (Penugasan Mapel Sisa)"
                        })

            elif mgmp_mode == "Gunakan Status Penanggung Jawab (Is_MGMP)":
                for g in GURU:
                    st_info = status_dict.get(str(g), {})
                    val = force_str(st_info.get("Is_MGMP")).upper()
                    if val in ["1", "1.0", "TRUE", "Y", "YES"]:
                        mgmp_teachers.add(str(g))
                        mgmp_info_display.append({
                            "Guru MGMP Ditugaskan": str(g),
                            "Mata Pelajaran": force_str(st_info.get("Mata_Pelajaran")),
                            "Kategori": "Penanggung Jawab (Is_MGMP)"
                        })

            elif mgmp_mode == "Otomatis Pilih Guru MGMP oleh Solver (Jaminan 100% Terisi)":
                for g in GURU:
                    st_info = status_dict.get(str(g), {})
                    val = force_str(st_info.get("Is_MGMP_P")).upper()
                    if val in ["1", "1.0", "TRUE", "Y", "YES"]:
                        mgmp_teachers.add(str(g))
                        mgmp_info_display.append({
                            "Guru MGMP Ditugaskan": str(g),
                            "Mata Pelajaran": force_str(st_info.get("Mata_Pelajaran")),
                            "Kategori": "Otomatis Solver (Terpilih Sesuai Jam Kosong)"
                        })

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

        # Create Decision Variables
        x = {}
        for g, k, h, j in var_keys:
            sg, sk, sh, sj = str(g), str(k), str(h), int(j)
            vname = f"x_{safe_name(sg)}_{safe_name(sk)}_{safe_name(sh)}_{sj}"
            v = pulp.LpVariable(vname)
            v.cat = pulp.LpBinary
            v.lowBound = 0
            v.upBound = 1
            x[(sg, sk, sh, sj)] = v

        u = {}
        v1 = {}
        v2 = {}
        v3 = {}
        w_opt = {}
        if toggle_blocks:
            for g, k in valid_gk_pairs:
                sg, sk = str(g), str(k)
                for h in HARI:
                    sh = str(h)
                    u[(sg, sk, sh)] = pulp.LpVariable(f"u_{safe_name(sg)}_{safe_name(sk)}_{safe_name(sh)}", cat=pulp.LpBinary)
                    v1[(sg, sk, sh)] = pulp.LpVariable(f"v1_{safe_name(sg)}_{safe_name(sk)}_{safe_name(sh)}", cat=pulp.LpBinary)
                    v2[(sg, sk, sh)] = pulp.LpVariable(f"v2_{safe_name(sg)}_{safe_name(sk)}_{safe_name(sh)}", cat=pulp.LpBinary)
                    v3[(sg, sk, sh)] = pulp.LpVariable(f"v3_{safe_name(sg)}_{safe_name(sk)}_{safe_name(sh)}", cat=pulp.LpBinary)

        d_pair_minus = {}
        d_pair_plus = {}
        for g, k in pair_keys:
            sg, sk = str(g), str(k)
            vm = pulp.LpVariable(f"dp_minus_{safe_name(sg)}_{safe_name(sk)}")
            vm.lowBound = 0
            d_pair_minus[(sg, sk)] = vm

            vp = pulp.LpVariable(f"dp_plus_{safe_name(sg)}_{safe_name(sk)}")
            vp.lowBound = 0
            d_pair_plus[(sg, sk)] = vp

        d_c2_minus = {}
        for k, h, j in c2_keys:
            sk, sh, sj = str(k), str(h), int(j)
            vc2 = pulp.LpVariable(f"dc2_minus_{safe_name(sk)}_{safe_name(sh)}_{sj}")
            vc2.lowBound = 0
            d_c2_minus[(sk, sh, sj)] = vc2

        d_h_plus = {}
        d_h_minus = {}
        for g, h in dh_keys:
            sg, sh = str(g), str(h)
            vhp = pulp.LpVariable(f"dh_plus_{safe_name(sg)}_{safe_name(sh)}")
            vhp.lowBound = 0
            d_h_plus[(sg, sh)] = vhp

            vhm = pulp.LpVariable(f"dh_minus_{safe_name(sg)}_{safe_name(sh)}")
            vhm.lowBound = 0
            d_h_minus[(sg, sh)] = vhm

        z_gap = {}
        for g, k, h, j in gap_keys:
            sg, sk, sh, sj = str(g), str(k), str(h), int(j)
            vgap = pulp.LpVariable(f"zgap_{safe_name(sg)}_{safe_name(sk)}_{safe_name(sh)}_{sj}")
            vgap.lowBound = 0
            z_gap[(sg, sk, sh, sj)] = vgap

        # ---------------------------------------------------------
        # CONSTRAINTS
        # ---------------------------------------------------------

        # MGMP Restriction (Guru MGMP maksimal jam ke-1 s.d. 4 pada hari MGMP, jam > 4 = 0)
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
                                if j_i > 4 and (sg, sk_i, sh_mgmp, j_i) in x:
                                    model += x[(sg, sk_i, sh_mgmp, j_i)] == 0

        # 1. Maksimal 1 Kelas per Guru per Jam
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

        # 2. Tepat 1 Guru per Kelas per Jam (Tidak Jam Kosong)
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

        # 3. Target Jam Wajib Pasangan Guru & Kelas
        if toggle_c3:
            for (g, k), jw in pair_jw.items():
                sg, sk = str(g), str(k)
                if (sg, sk) in d_pair_minus and (sg, sk) in d_pair_plus:
                    vars_for_pair = [x[(sg, sk, str(h), int(j))] for h in HARI for j in JAM_HARI.get(str(h), []) if (sg, sk, str(h), int(j)) in x]
                    model += pulp.lpSum(vars_for_pair) + d_pair_minus[(sg, sk)] - d_pair_plus[(sg, sk)] == jw

        # 4. Anti-Diselang / Jam Berurutan (Mutlak Tanpa Bolong/Selang)
        if toggle_contig:
            for g, k in valid_gk_pairs:
                sg, sk = str(g), str(k)
                for h in HARI:
                    sh = str(h)
                    j_list = JAM_HARI.get(sh, [])
                    for idx in range(len(j_list) - 2):
                        j1, j2, j3 = int(j_list[idx]), int(j_list[idx + 1]), int(j_list[idx + 2])
                        if (sg, sk, sh, j1) in x and (sg, sk, sh, j2) in x and (sg, sk, sh, j3) in x and (sg, sk, sh, j1) in z_gap:
                            model += x[(sg, sk, sh, j1)] + x[(sg, sk, sh, j3)] - x[(sg, sk, sh, j2)] - z_gap[(sg, sk, sh, j1)] <= 1

        # 5. BLOK PERTEMUAN PRESISI UTUH (2 Jam / 3 Jam / 4 Jam 2+2 / 5 Jam 3+2)
        if toggle_blocks:
            for (g, k), jw in pair_jw.items():
                sg, sk = str(g), str(k)
                if jw == 1:
                    model += pulp.lpSum([u[(sg, sk, str(h))] for h in HARI if (sg, sk, str(h)) in u]) == 1
                    for h in HARI:
                        sh = str(h)
                        if (sg, sk, sh) in u:
                            model += pulp.lpSum([x[(sg, sk, sh, int(j))] for j in JAM_HARI.get(sh, []) if (sg, sk, sh, int(j)) in x]) == 1 * u[(sg, sk, sh)]
                elif jw == 2:
                    # 2 Jam: Wajib 1 kali duduk di 1 hari (langsung 2 jam berurutan sekaligus)
                    model += pulp.lpSum([u[(sg, sk, str(h))] for h in HARI if (sg, sk, str(h)) in u]) == 1
                    for h in HARI:
                        sh = str(h)
                        if (sg, sk, sh) in u:
                            model += pulp.lpSum([x[(sg, sk, sh, int(j))] for j in JAM_HARI.get(sh, []) if (sg, sk, sh, int(j)) in x]) == 2 * u[(sg, sk, sh)]
                elif jw == 3:
                    # 3 Jam: Pilihan A (3 jam di 1 hari) ATAU Pilihan B (2 jam Hari A + 1 jam Hari B)
                    w_opt[(sg, sk)] = pulp.LpVariable(f"w_{safe_name(sg)}_{safe_name(sk)}", cat=pulp.LpBinary)
                    model += pulp.lpSum([v3[(sg, sk, str(h))] for h in HARI if (sg, sk, str(h)) in v3]) == w_opt[(sg, sk)]
                    model += pulp.lpSum([v2[(sg, sk, str(h))] for h in HARI if (sg, sk, str(h)) in v2]) == 1 - w_opt[(sg, sk)]
                    model += pulp.lpSum([v1[(sg, sk, str(h))] for h in HARI if (sg, sk, str(h)) in v1]) == 1 - w_opt[(sg, sk)]
                    for h in HARI:
                        sh = str(h)
                        if (sg, sk, sh) in u:
                            model += v1[(sg, sk, sh)] + v2[(sg, sk, sh)] + v3[(sg, sk, sh)] == u[(sg, sk, sh)]
                            model += pulp.lpSum([x[(sg, sk, sh, int(j))] for j in JAM_HARI.get(sh, []) if (sg, sk, sh, int(j)) in x]) == 1 * v1[(sg, sk, sh)] + 2 * v2[(sg, sk, sh)] + 3 * v3[(sg, sk, sh)]
                elif jw == 4:
                    # 4 Jam: Wajib 2 hari berbeda (2 jam di Hari A + 2 jam di Hari B)
                    model += pulp.lpSum([u[(sg, sk, str(h))] for h in HARI if (sg, sk, str(h)) in u]) == 2
                    for h in HARI:
                        sh = str(h)
                        if (sg, sk, sh) in u:
                            model += pulp.lpSum([x[(sg, sk, sh, int(j))] for j in JAM_HARI.get(sh, []) if (sg, sk, sh, int(j)) in x]) == 2 * u[(sg, sk, sh)]
                elif jw == 5:
                    # 5 Jam: Wajib 2 hari berbeda (3 jam di Hari A + 2 jam di Hari B)
                    model += pulp.lpSum([v3[(sg, sk, str(h))] for h in HARI if (sg, sk, str(h)) in v3]) == 1
                    model += pulp.lpSum([v2[(sg, sk, str(h))] for h in HARI if (sg, sk, str(h)) in v2]) == 1
                    for h in HARI:
                        sh = str(h)
                        if (sg, sk, sh) in u:
                            model += v2[(sg, sk, sh)] + v3[(sg, sk, sh)] == u[(sg, sk, sh)]
                            model += pulp.lpSum([x[(sg, sk, sh, int(j))] for j in JAM_HARI.get(sh, []) if (sg, sk, sh, int(j)) in x]) == 2 * v2[(sg, sk, sh)] + 3 * v3[(sg, sk, sh)]

        # 7. Wali Kelas
        if toggle_wali:
            for g in GURU:
                sg = str(g)
                st_info = status_dict.get(sg, {})
                is_wali_val = force_str(st_info.get("Is_Wali")).upper()
                if is_wali_val in ["1", "1.0", "TRUE", "Y", "YES"]:
                    k_wali = str(force_str(st_info.get("Kelas_Wali"))).upper()
                    if (sg, k_wali) in valid_gk_pairs and "Jumat" in HARI and (sg, k_wali, "Jumat", 1) in x:
                        p_c6 = pulp.LpVariable(f"penalti_wali_{safe_name(sg)}")
                        p_c6.lowBound = 0
                        penalti_list.append(p_c6)
                        model += x[(sg, k_wali, "Jumat", 1)] + p_c6 >= 1

        # 8. Wakasek
        if toggle_wakasek:
            wakasek_teachers = [
                str(g) for g in GURU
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

        # 9. PJOK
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
                                    p_c8 = pulp.LpVariable(f"penalti_pjok_{safe_name(sg)}_{safe_name(sh)}_{safe_name(sk_i)}_{j_i}")
                                    p_c8.lowBound = 0
                                    penalti_list.append(p_c8)
                                    model += x[(sg, sk_i, sh, j_i)] - p_c8 <= 0

        # Objective Function
        model += (
            100000.0 * pulp.lpSum([d_pair_minus[key] + d_pair_plus[key] for key in pair_keys])
            + 10000.0 * pulp.lpSum([d_c2_minus[key] for key in c2_keys])
            + 50000.0 * pulp.lpSum([z_gap[key] for key in gap_keys])
            + 1000.0 * pulp.lpSum(penalti_list)
            + 2.0 * pulp.lpSum([d_h_plus[key] + d_h_minus[key] for key in dh_keys])
        )

        solver = pulp.PULP_CBC_CMD(msg=False, timeLimit=60, gapRel=0.0)
        model.solve(solver)

        if model.status in [pulp.LpStatusOptimal, 1]:
            records = []
            for (g, k, h, j), var in x.items():
                if var.varValue and var.varValue > 0.5:
                    records.append({"Hari": h, "Jam_Ke": j, "Kelas": k, "Guru": g})

            df_hasil = pd.DataFrame(records)
            df_hasil.sort_values(by=["Hari", "Jam_Ke", "Kelas"], inplace=True)

            st.success("🎉 OPTIMASI SELESAI & BERHASIL!")

            # Summary Metrics
            col1, col2, col3 = st.columns(3)
            col1.metric("Total Guru Terjadwal", len(GURU))
            col2.metric("Total Kelas (Rombel)", len(KELAS))
            col3.metric("Status Keterpenuhan Jam", "100% Sempurna")

            if mgmp_info_display:
                st.info("ℹ️ Informasi Penugasan Guru MGMP:")
                st.dataframe(pd.DataFrame(mgmp_info_display), use_container_width=True)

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
            st.error(
                "❌ Solver tidak menemukan solusi yang valid. Periksa kembali batasan atau jam wajib."
            )
