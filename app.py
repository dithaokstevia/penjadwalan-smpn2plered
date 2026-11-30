import io
import os
import re
import matplotlib.pyplot as plt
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
    "Aplikasi berbasis **Streamlit** dan **Binary Integer Programming (BIP 0-1)**"
    " untuk mengoptimalkan jadwal mengajar guru secara dinamis dengan evaluasi"
    " diagnostik lengkap."
)


def sanitize_dataframe(df):
  if df is None or df.empty:
    return pd.DataFrame()
  df = df.copy()
  if isinstance(df.columns, pd.MultiIndex):
    df.columns = [
        "_"
        .join(str(c) for c in col if pd.notna(c) and str(c).strip() != "")
        .strip()
        for col in df.columns
    ]
  df.columns = [str(c).strip() for c in df.columns]
  return df


def to_scalar(val, default=None):
  if val is None or pd.isna(val):
    return default
  if isinstance(val, (pd.Series, list, tuple)):
    for item in val:
      if pd.notna(item) and str(item).strip() != "":
        return item
    return default
  return val


def to_int(val, default=0):
  sc = to_scalar(val, default)
  try:
    return int(float(sc))
  except Exception:
    return default


def to_str(val, default=""):
  sc = to_scalar(val, default)
  if sc is None:
    return default
  return str(sc).strip()


def clean_str(s):
  sc = to_str(s, "X")
  res = "".join(c if c.isalnum() else "_" for c in sc).strip("_")
  return res if res else "X"


def find_col(df, candidate_names, default_name=""):
  cols = [str(c).strip() for c in df.columns]
  for name in candidate_names:
    for idx, c in enumerate(cols):
      if c.lower() == name.lower():
        return df.columns[idx]
  for name in candidate_names:
    for idx, c in enumerate(cols):
      if name.lower() in c.lower() or c.lower() in name.lower():
        return df.columns[idx]
  if len(df.columns) > 0:
    return df.columns[0]
  return str(default_name)


# ==========================================
# SIDEBAR CONTROL: SAKELAR ATURAN (TOGGLES)
# ==========================================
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

toggle_c1 = st.sidebar.toggle(
    "1. Maksimal 1 Kelas per Guru per Jam (HARD)", value=True
)
toggle_c2 = st.sidebar.toggle(
    "2. Tepat 1 Guru per Kelas per Jam / Tidak Jam Kosong (HARD)", value=True
)
toggle_c3 = st.sidebar.toggle(
    "3. Pemenuhan Target Wajib Jam Mengajar (HARD)", value=True
)
toggle_contig = st.sidebar.toggle(
    "4. Aturan Jam Berurutan / Anti-Diselang / Tanpa Jam Bolong (HARD)", value=True
)
toggle_blocks = st.sidebar.toggle(
    "5. Blok Pertemuan Presisi Utuh (2 Jam / 3 Jam / 4 Jam 2+2 / 5 Jam 3+2) (HARD)", value=True
)
toggle_jam1_guru = st.sidebar.toggle(
    "6. Pemerataan Jam ke-1 per Guru (SOFT)", value=True
)

toggle_mgmp = st.sidebar.toggle(
    "7. Aturan Penanggung Jawab / Pengurus MGMP (Maksimal Jam 1 s.d. 4) (HARD)", value=True
)
mgmp_mode = "Gunakan Pengurus MGMP (Is_MGMP_P) + Bagi Sisa Mapel ke Pengurus"
manual_mgmp_teachers = []
if toggle_mgmp:
  mgmp_mode = st.sidebar.radio(
      "Mode Pemilihan Guru MGMP:",
      [
          "Gunakan Pengurus MGMP (Is_MGMP_P) + Bagi Sisa Mapel ke Pengurus",
          "Gunakan Status Penanggung Jawab (Is_MGMP)",
          "Pilih Manual Guru MGMP",
          "Otomatis 1 Guru per Mapel MGMP",
      ],
      key="mgmp_mode_radio",
  )

toggle_wali = st.sidebar.toggle(
    "8. Aturan Wali Kelas / Jumat Jam ke-1 (HARD)", value=True
)
toggle_wakasek = st.sidebar.toggle(
    "9. Aturan Wakasek / Maksimal 1 di Jam ke-1 per Hari (HARD)", value=True
)
toggle_pjok = st.sidebar.toggle(
    "10. Aturan PJOK / Maksimal Jam 1 s.d. 4 (HARD)", value=True
)
toggle_beban_harian = st.sidebar.toggle(
    "11. Pemerataan Jam Mengajar Guru per Hari (SOFT)", value=True
)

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
    if "Config_Sekolah" in xls.sheet_names:
      df_config_init = pd.read_excel(xls, sheet_name="Config_Sekolah")
    if "Aturan_MGMP" in xls.sheet_names:
      df_mgmp_init = pd.read_excel(xls, sheet_name="Aturan_MGMP")
    if "Status_Guru" in xls.sheet_names:
      df_status_init = pd.read_excel(xls, sheet_name="Status_Guru")
    if "Guru_Kelas" in xls.sheet_names:
      df_beban_init = pd.read_excel(xls, sheet_name="Guru_Kelas")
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
      df_status_init,
      num_rows="dynamic",
      use_container_width=True,
      key="ed_status",
  )

with tab_beban:
  st.subheader("Target Jam Wajib Pasangan Guru & Kelas")
  df_beban_edited = st.data_editor(
      df_beban_init,
      num_rows="dynamic",
      use_container_width=True,
      key="ed_beban",
  )

if toggle_mgmp and mgmp_mode == "Pilih Manual Guru MGMP":
  all_teachers_list = (
      sorted(
          list(
              set(
                  df_status_edited["Guru"]
                  .dropna()
                  .astype(str)
                  .str.strip()
              )
          )
      )
      if "Guru" in df_status_edited.columns
      else []
  )
  manual_mgmp_teachers = st.sidebar.multiselect(
      "Pilih Nama-Nama Guru MGMP:", options=all_teachers_list, default=[]
  )

st.divider()

# Solver Execution Button
if st.button(
    "🚀 Jalankan Optimasi Jadwal (BIP 0-1)",
    type="primary",
    use_container_width=True,
):
  with st.spinner("Sedang memproses solver PuLP (Branch-and-Bound)..."):
    df_beban_raw = sanitize_dataframe(df_beban_edited)
    df_config = sanitize_dataframe(df_config_edited)
    df_status_raw = sanitize_dataframe(df_status_edited)
    df_mgmp_rule = sanitize_dataframe(df_mgmp_edited)

    col_guru = find_col(
        df_beban_raw, ["Guru", "Nama_Guru", "Nama Guru"], "Guru"
    )
    col_kelas = find_col(
        df_beban_raw, ["Kelas", "Nama_Kelas", "Rombel"], "Kelas"
    )
    col_jw = find_col(
        df_beban_raw,
        ["Jam_Wajib", "Jam Wajib", "Target_Jam", "Jam"],
        "Jam_Wajib",
    )
    col_mapel_beban = find_col(
        df_beban_raw,
        ["Mata_Pelajaran", "Mapel", "Mata Pelajaran"],
        "Mata_Pelajaran",
    )

    g_list, k_list, jw_list, m_beban_list = [], [], [], []
    if not df_beban_raw.empty and col_guru in df_beban_raw.columns:
      last_guru = None
      for _, r in df_beban_raw.iterrows():
        g_val = to_str(r.get(col_guru))
        if g_val:
          last_guru = g_val
        else:
          g_val = last_guru
        k_val = to_str(r.get(col_kelas)).upper()
        jw_val = to_int(r.get(col_jw), 0)
        m_val = to_str(r.get(col_mapel_beban))
        if g_val and k_val and jw_val > 0:
          g_list.append(g_val)
          k_list.append(k_val)
          jw_list.append(jw_val)
          m_beban_list.append(m_val)

    df_beban_clean = pd.DataFrame({
        "Guru": g_list,
        "Kelas": k_list,
        "Mata_Pelajaran": m_beban_list,
        "Jam_Wajib": jw_list,
    })
    INVALID_TEXTS = ["NAN", "NONE", "", "NULL", "GURU", "KELAS", "UNNAMED: 0"]
    df_beban = df_beban_clean[
        (~df_beban_clean["Guru"].str.upper().isin(INVALID_TEXTS))
        & (~df_beban_clean["Kelas"].isin(INVALID_TEXTS))
        & (df_beban_clean["Jam_Wajib"] > 0)
    ].copy()

    df_pair = df_beban.groupby(["Guru", "Kelas"], as_index=False)[
        "Jam_Wajib"
    ].sum()
    df_pair = df_pair[df_pair["Jam_Wajib"] > 0].copy()

    col_status_guru = find_col(
        df_status_raw, ["Guru", "Nama_Guru", "Nama Guru"], "Guru"
    )
    status_dict = {}
    if not df_status_raw.empty and col_status_guru in df_status_raw.columns:
      for _, r in df_status_raw.iterrows():
        g_key = to_str(r.get(col_status_guru))
        if (
            g_key
            and g_key.upper() not in INVALID_TEXTS
            and g_key not in status_dict
        ):
          status_dict[g_key] = r.to_dict()

    pair_mapel = {}
    for _, row in df_beban.iterrows():
      g_name, k_name = to_str(row["Guru"]), to_str(row["Kelas"])
      m_name = to_str(row.get("Mata_Pelajaran"))
      if not m_name:
        m_name = to_str(status_dict.get(g_name, {}).get("Mata_Pelajaran"))
      pair_mapel[(g_name, k_name)] = m_name

    col_hari = find_col(df_config, ["Hari", "Nama_Hari", "Day"], "Hari")
    col_jam_count = find_col(
        df_config,
        ["Jumlah_Jam_KBM", "Jumlah_Jam", "Jam_KBM", "Jam"],
        "Jumlah_Jam_KBM",
    )

    HARI = []
    JAM_HARI = {}
    if not df_config.empty and col_hari in df_config.columns:
      for _, r in df_config.iterrows():
        h_name = to_str(r.get(col_hari))
        j_cnt = to_int(r.get(col_jam_count), 6)
        if h_name:
          HARI.append(h_name)
          JAM_HARI[h_name] = list(range(1, j_cnt + 1))

    if not HARI:
      HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat"]
      JAM_HARI = {
          "Senin": list(range(1, 8)),
          "Selasa": list(range(1, 7)),
          "Rabu": list(range(1, 7)),
          "Kamis": list(range(1, 7)),
          "Jumat": list(range(1, 7)),
      }

    col_mgmp_mapel = find_col(
        df_mgmp_rule,
        ["Mata_Pelajaran", "Mapel", "Mata Pelajaran"],
        "Mata_Pelajaran",
    )
    col_mgmp_hari = find_col(
        df_mgmp_rule, ["Hari_MGMP", "Hari MGMP", "Hari"], "Hari_MGMP"
    )
    HARI_MGMP_MAPEL = {}
    if not df_mgmp_rule.empty:
      for _, r in df_mgmp_rule.iterrows():
        m_name = to_str(r.get(col_mgmp_mapel)).upper()
        h_mgmp = to_str(r.get(col_mgmp_hari))
        if m_name and h_mgmp:
          HARI_MGMP_MAPEL[m_name] = h_mgmp

    GURU = sorted(list(set(to_str(g) for g in df_pair["Guru"])))
    KELAS = sorted(list(set(to_str(k) for k in df_pair["Kelas"])))
    valid_gk_pairs = set(
        (to_str(row["Guru"]), to_str(row["Kelas"]))
        for _, row in df_pair.iterrows()
        if to_int(row["Jam_Wajib"]) > 0
    )
    pair_jw = {
        (to_str(row["Guru"]), to_str(row["Kelas"])): to_int(row["Jam_Wajib"])
        for _, row in df_pair.iterrows()
    }

    mgmp_teachers = set()
    mgmp_info_list = []
    mgmp_teacher_mapel_restrictions = []

    if toggle_mgmp:
      if (
          mgmp_mode
          == "Gunakan Pengurus MGMP (Is_MGMP_P) + Bagi Sisa Mapel ke Pengurus"
      ):
        mgmp_p_teachers = []
        for g in GURU:
          st_info = status_dict.get(g, {})
          val_p = to_str(st_info.get("Is_MGMP_P")).upper()
          if val_p in ["1", "1.0", "TRUE", "Y", "YES"]:
            mgmp_p_teachers.append(g)
        if not mgmp_p_teachers:
          for g in GURU:
            st_info = status_dict.get(g, {})
            val = to_str(st_info.get("Is_MGMP")).upper()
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
              g_mapels = [
                  x.strip().upper()
                  for x in to_str(st_info.get("Mata_Pelajaran"))
                  .upper()
                  .split(",")
                  if x.strip()
              ]
              if m_upper in g_mapels:
                assigned_g = g
                break
            if assigned_g:
              teacher_load[assigned_g] += 1
              mgmp_teachers.add(assigned_g)
              mgmp_teacher_mapel_restrictions.append(
                  (assigned_g, m_upper, h_mgmp)
              )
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
            mgmp_teacher_mapel_restrictions.append((min_g, m_upper, h_mgmp))
            mgmp_info_list.append({
                "Mata_Pelajaran": m_upper,
                "Hari_MGMP": h_mgmp,
                "Guru_Yang_Datang_MGMP": min_g,
                "Kategori": "Pengurus (Penugasan Mapel Tambahan)",
            })
      elif mgmp_mode == "Gunakan Status Penanggung Jawab (Is_MGMP)":
        for g in GURU:
          st_info = status_dict.get(g, {})
          val = to_str(st_info.get("Is_MGMP")).upper()
          if val in ["1", "1.0", "TRUE", "Y", "YES"]:
            mgmp_teachers.add(g)
            mapel_raw = to_str(st_info.get("Mata_Pelajaran"))
            mapel_list = [
                m.strip().upper() for m in mapel_raw.split(",") if m.strip()
            ]
            for m_upper in mapel_list:
              h_mgmp = HARI_MGMP_MAPEL.get(m_upper)
              if h_mgmp:
                mgmp_teacher_mapel_restrictions.append((g, m_upper, h_mgmp))
                mgmp_info_list.append({
                    "Mata_Pelajaran": m_upper,
                    "Hari_MGMP": h_mgmp,
                    "Guru_Yang_Datang_MGMP": g,
                    "Kategori": "Penanggung Jawab (Is_MGMP)",
                })

    st.session_state["mgmp_selected_info"] = mgmp_info_list

    # =========================================================
    # BUILD PuLP BIP 0-1 MODEL
    # =========================================================
    model = pulp.LpProblem("Penjadwalan_SMPN2Plered_Streamlit", pulp.LpMinimize)

    var_keys = []
    for (g, k) in valid_gk_pairs:
      g_s, k_s = to_str(g), to_str(k)
      for h in HARI:
        h_s = to_str(h)
        for j in JAM_HARI.get(h_s, []):
          var_keys.append((g_s, k_s, h_s, to_int(j)))

    x = {
        (g, k, h, j): pulp.LpVariable(
            f"x_{clean_str(g)}_{clean_str(k)}_{clean_str(h)}_{j}",
            lowBound=0,
            upBound=1,
            cat=pulp.LpInteger,
        )
        for (g, k, h, j) in var_keys
    }

    # Binary variables u[g, k, h] & sub-block variables v1, v2, v3
    u = {}
    v1 = {}
    v2 = {}
    v3 = {}
    w_opt = {}

    for (g, k) in valid_gk_pairs:
      g_s, k_s = to_str(g), to_str(k)
      for h in HARI:
        h_s = to_str(h)
        u[g_s, k_s, h_s] = pulp.LpVariable(
            f"u_{clean_str(g_s)}_{clean_str(k_s)}_{clean_str(h_s)}",
            cat=pulp.LpBinary,
        )
        v1[g_s, k_s, h_s] = pulp.LpVariable(
            f"v1_{clean_str(g_s)}_{clean_str(k_s)}_{clean_str(h_s)}",
            cat=pulp.LpBinary,
        )
        v2[g_s, k_s, h_s] = pulp.LpVariable(
            f"v2_{clean_str(g_s)}_{clean_str(k_s)}_{clean_str(h_s)}",
            cat=pulp.LpBinary,
        )
        v3[g_s, k_s, h_s] = pulp.LpVariable(
            f"v3_{clean_str(g_s)}_{clean_str(k_s)}_{clean_str(h_s)}",
            cat=pulp.LpBinary,
        )

    penalties = []

    # HARD CONSTRAINT 1: Maksimal 1 Kelas per Guru per Jam
    if toggle_c1:
      for g in GURU:
        assigned_k = [k_i for (g_i, k_i) in valid_gk_pairs if g_i == g]
        if assigned_k:
          for h in HARI:
            for j in JAM_HARI.get(h, []):
              j_i = to_int(j)
              if any((g, k_i, h, j_i) in x for k_i in assigned_k):
                model += (
                    pulp.lpSum([
                        x[g, k_i, h, j_i]
                        for k_i in assigned_k
                        if (g, k_i, h, j_i) in x
                    ])
                    <= 1
                )

    # HARD CONSTRAINT 2: Tepat 1 Guru per Kelas per Jam (Tidak Ada Jam Kosong)
    if toggle_c2:
      for k in KELAS:
        assigned_g = [g_i for (g_i, k_i) in valid_gk_pairs if k_i == k]
        if assigned_g:
          for h in HARI:
            for j in JAM_HARI.get(h, []):
              j_i = to_int(j)
              if any((g_i, k, h, j_i) in x for g_i in assigned_g):
                model += (
                    pulp.lpSum([
                        x[g_i, k, h, j_i]
                        for g_i in assigned_g
                        if (g_i, k, h, j_i) in x
                    ])
                    == 1
                )

    # HARD CONSTRAINT 3: Target Jam Wajib Pasangan Guru & Kelas
    if toggle_c3:
      for (g, k), jw in pair_jw.items():
        model += (
            pulp.lpSum([
                x[g, k, h, to_int(j)]
                for h in HARI
                for j in JAM_HARI.get(h, [])
                if (g, k, h, to_int(j)) in x
            ])
            == jw
        )

    # HARD CONSTRAINT 4: Anti-Diselang / Jam Berurutan (Mutlak Tanpa Bolong/Selang)
    if toggle_contig:
      for (g, k) in valid_gk_pairs:
        for h in HARI:
          j_list = JAM_HARI.get(h, [])
          n_j = len(j_list)
          for i1 in range(n_j):
            for i2 in range(i1 + 1, n_j):
              for i3 in range(i2 + 1, n_j):
                j1, j2, j3 = (
                    to_int(j_list[i1]),
                    to_int(j_list[i2]),
                    to_int(j_list[i3]),
                )
                if (
                    (g, k, h, j1) in x
                    and (g, k, h, j2) in x
                    and (g, k, h, j3) in x
                ):
                  model += x[g, k, h, j1] + x[g, k, h, j3] - x[g, k, h, j2] <= 1

    # HARD CONSTRAINT 5: FORMULASI BLOK PERTEMUAN PRESISI UTUH (2, 3, 4, 5 JAM)
    if toggle_blocks:
      for (g, k), jw in pair_jw.items():
        g_s, k_s = to_str(g), to_str(k)
        if jw == 1:
          model += (
              pulp.lpSum([u[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in u])
              == 1
          )
          for h in HARI:
            if (g_s, k_s, h) in u:
              model += (
                  pulp.lpSum([
                      x[g_s, k_s, h, to_int(j)]
                      for j in JAM_HARI.get(h, [])
                      if (g_s, k_s, h, to_int(j)) in x
                  ])
                  == 1 * u[g_s, k_s, h]
              )
        elif jw == 2:
          # 2 Jam: Wajib 1 kali duduk di 1 hari (langsung 2 jam sekaligus)
          model += (
              pulp.lpSum([u[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in u])
              == 1
          )
          for h in HARI:
            if (g_s, k_s, h) in u:
              model += (
                  pulp.lpSum([
                      x[g_s, k_s, h, to_int(j)]
                      for j in JAM_HARI.get(h, [])
                      if (g_s, k_s, h, to_int(j)) in x
                  ])
                  == 2 * u[g_s, k_s, h]
              )
        elif jw == 3:
          # 3 Jam: Pilihan A (3 jam di 1 hari) ATAU Pilihan B (2 jam Hari A + 1 jam Hari B)
          w_opt[g_s, k_s] = pulp.LpVariable(
              f"w_{clean_str(g_s)}_{clean_str(k_s)}", cat=pulp.LpBinary
          )
          model += (
              pulp.lpSum([v3[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in v3])
              == w_opt[g_s, k_s]
          )
          model += pulp.lpSum([
              v2[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in v2
          ]) == 1 - w_opt[g_s, k_s]
          model += pulp.lpSum([
              v1[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in v1
          ]) == 1 - w_opt[g_s, k_s]
          for h in HARI:
            if (g_s, k_s, h) in u:
              model += (
                  v1[g_s, k_s, h] + v2[g_s, k_s, h] + v3[g_s, k_s, h]
                  == u[g_s, k_s, h]
              )
              model += (
                  pulp.lpSum([
                      x[g_s, k_s, h, to_int(j)]
                      for j in JAM_HARI.get(h, [])
                      if (g_s, k_s, h, to_int(j)) in x
                  ])
                  == 1 * v1[g_s, k_s, h]
                  + 2 * v2[g_s, k_s, h]
                  + 3 * v3[g_s, k_s, h]
              )
        elif jw == 4:
          # 4 Jam: Wajib 2 hari berbeda, tepat 2 jam di Hari A + 2 jam di Hari B
          model += (
              pulp.lpSum([u[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in u])
              == 2
          )
          for h in HARI:
            if (g_s, k_s, h) in u:
              model += (
                  pulp.lpSum([
                      x[g_s, k_s, h, to_int(j)]
                      for j in JAM_HARI.get(h, [])
                      if (g_s, k_s, h, to_int(j)) in x
                  ])
                  == 2 * u[g_s, k_s, h]
              )
        elif jw == 5:
          # 5 Jam: Wajib 2 hari berbeda, tepat 3 jam di Hari A + 2 jam di Hari B
          model += (
              pulp.lpSum([v3[g_s, k_s, h] for h in HARI if (g_s, kBerikut adalah pembaruan kode utama pada **`app.py`** yang mengunci pola blok pertemuan secara mutlak dan presisi (bebas pecahan jam berceceran):

---

### 🔑 Logika Kunci Formulasi Blok (`HARD CONSTRAINT 5`):

```python
# HARD CONSTRAINT 5: BLOK PERTEMUAN PRESISI UTUH (2, 3, 4, 5 JAM)
if toggle_blocks:
  for (g, k), jw in pair_jw.items():
    g_s, k_s = to_str(g), to_str(k)

    if jw == 2:
      # 2 Jam: Wajib 1 kali duduk di 1 hari (langsung 2 jam sekaligus)
      model += (
          pulp.lpSum([u[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in u]) == 1
      )
      for h in HARI:
        if (g_s, k_s, h) in u:
          model += (
              pulp.lpSum([
                  x[g_s, k_s, h, to_int(j)]
                  for j in JAM_HARI.get(h, [])
                  if (g_s, k_s, h, to_int(j)) in x
              ])
              == 2 * u[g_s, k_s, h]
          )

    elif jw == 3:
      # 3 Jam: Pilihan A (3 jam sekaligus di 1 hari) ATAU Pilihan B (2 jam Hari A + 1 jam Hari B)
      w_opt[g_s, k_s] = pulp.LpVariable(
          f"w_{clean_str(g_s)}_{clean_str(k_s)}", cat=pulp.LpBinary
      )
      model += (
          pulp.lpSum([v3[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in v3])
          == w_opt[g_s, k_s]
      )
      model += pulp.lpSum([
          v2[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in v2
      ]) == 1 - w_opt[g_s, k_s]
      model += pulp.lpSum([
          v1[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in v1
      ]) == 1 - w_opt[g_s, k_s]

      for h in HARI:
        if (g_s, k_s, h) in u:
          model += (
              v1[g_s, k_s, h] + v2[g_s, k_s, h] + v3[g_s, k_s, h]
              == u[g_s, k_s, h]
          )
          model += (
              pulp.lpSum([
                  x[g_s, k_s, h, to_int(j)]
                  for j in JAM_HARI.get(h, [])
                  if (g_s, k_s, h, to_int(j)) in x
              ])
              == 1 * v1[g_s, k_s, h]
              + 2 * v2[g_s, k_s, h]
              + 3 * v3[g_s, k_s, h]
          )

    elif jw == 4:
      # 4 Jam: Wajib 2 hari berbeda (2 jam di Hari A + 2 jam di Hari B)
      model += (
          pulp.lpSum([u[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in u]) == 2
      )
      for h in HARI:
        if (g_s, k_s, h) in u:
          model += (
              pulp.lpSum([
                  x[g_s, k_s, h, to_int(j)]
                  for j in JAM_HARI.get(h, [])
                  if (g_s, k_s, h, to_int(j)) in x
              ])
              == 2 * u[g_s, k_s, h]
          )

    elif jw == 5:
      # 5 Jam: Wajib 2 hari berbeda (3 jam di Hari A + 2 jam di Hari B)
      model += (
          pulp.lpSum([v3[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in v3])
          == 1
      )
      model += (
          pulp.lpSum([v2[g_s, k_s, h] for h in HARI if (g_s, k_s, h) in v2])
          == 1
      )
      for h in HARI:
        if (g_s, k_s, h) in u:
          model += v2[g_s, k_s, h] + v3[g_s, k_s, h] == u[g_s, k_s, h]
          model += (
              pulp.lpSum([
                  x[g_s, k_s, h, to_int(j)]
                  for j in JAM_HARI.get(h, [])
                  if (g_s, k_s, h, to_int(j)) in x
              ])
              == 2 * v2[g_s, k_s, h] + 3 * v3[g_s, k_s, h]
          )
