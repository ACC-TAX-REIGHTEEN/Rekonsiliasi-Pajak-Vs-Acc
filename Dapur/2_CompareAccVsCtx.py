import configparser
import fnmatch
import os
import warnings
import pandas as pd


def read_excel_adaptive(file_path, preferred_engine=None, **kwargs):
    engines = []
    if preferred_engine:
        engines.append(preferred_engine)
    for eng in ("calamine", "openpyxl"):
        if eng not in engines:
            engines.append(eng)

    last_error = None
    for eng in engines:
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                return pd.read_excel(file_path, engine=eng, **kwargs), eng
        except ImportError as e:
            last_error = e
            continue
        except Exception as e:
            last_error = e
            print(f"--> Engine {eng} gagal untuk {file_path} ({e}), mencoba engine lain...")
    raise last_error


def is_first_column_empty(df):
    if len(df.columns) == 0:
        return False
    first_col_name = str(df.columns[0]).strip()
    first_col = df.iloc[:, 0]
    is_header_empty = first_col_name == "" or first_col_name.startswith("Unnamed:")
    is_values_empty = first_col.isna().all() or first_col.dropna().astype(str).str.strip().eq("").all()
    return is_header_empty and is_values_empty


def has_iso_datetime_values(series):
    sample = series.dropna().astype(str).str.strip()
    sample = sample[sample != ""]
    if sample.empty:
        return False
    iso_pattern = r"^\d{4}-\d{2}-\d{2}(?:$|[T\s]\d{2}:\d{2}:\d{2})"
    return bool(sample.str.match(iso_pattern).any())


def strip_tz_if_any(parsed):
    if pd.api.types.is_datetime64_any_dtype(parsed):
        if getattr(parsed.dt, "tz", None) is not None:
            parsed = parsed.dt.tz_localize(None)
        return parsed.astype("datetime64[ns]")
    cleaned_tz = parsed.map(
        lambda x: x.replace(tzinfo=None) if hasattr(x, "tzinfo") and x.tzinfo is not None else x
    )
    return pd.to_datetime(cleaned_tz, errors="coerce").astype("datetime64[ns]")


def parse_tanggal_faktur(series, is_old_format):
    if pd.api.types.is_datetime64_any_dtype(series):
        parsed = pd.to_datetime(series, errors="coerce")
        return strip_tz_if_any(parsed)

    cleaned = series.map(lambda x: x.strip() if isinstance(x, str) else x)
    valid_mask = cleaned.notna() & cleaned.astype(str).str.strip().ne("")

    if is_old_format:
        formats = ["%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M:%S.%f", "ISO8601", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"]
    else:
        formats = ["%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M:%S.%f", "ISO8601", "%Y-%m-%d"]

    result = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    for fmt in formats:
        pending_mask = valid_mask & result.isna()
        if not pending_mask.any():
            break
        try:
            parsed = pd.to_datetime(cleaned.loc[pending_mask], format=fmt, errors="coerce")
            result.loc[pending_mask] = strip_tz_if_any(parsed)
        except (ValueError, TypeError):
            continue

    pending_mask = valid_mask & result.isna()
    if pending_mask.any():
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            parsed = pd.to_datetime(
                cleaned.loc[pending_mask],
                dayfirst=not is_old_format,
                errors="coerce"
            )
            result.loc[pending_mask] = strip_tz_if_any(parsed)

    return result


def find_export_files(patterns):
    excluded_names = {"acc.xls", "acc_temp.xlsx", "komparasi acc vs ctx.xlsx"}
    all_files = sorted(
        f for f in os.listdir(".")
        if os.path.isfile(f)
        and not f.startswith("~$")
        and f.lower() not in excluded_names
    )
    found = []
    seen = set()
    for pattern in patterns:
        pat_lower = pattern.lower()
        for f in all_files:
            if fnmatch.fnmatch(f.lower(), pat_lower):
                norm_path = os.path.normcase(os.path.abspath(f))
                if norm_path not in seen:
                    seen.add(norm_path)
                    found.append(f)
    return found


def normalize_columns(df, canonical_col_map):
    new_cols = []
    used_in_file = set()
    for col in df.columns:
        clean_col = str(col).strip()
        key = clean_col.lower()
        if key not in canonical_col_map:
            canonical_col_map[key] = clean_col
        candidate = canonical_col_map[key]
        if candidate in used_in_file:
            candidate = clean_col
        used_in_file.add(candidate)
        new_cols.append(candidate)
    df.columns = new_cols
    return df


def safe_fillna_empty(df):
    return df.astype(object).where(pd.notna(df), "")


def auto_adjust_columns(worksheet, df):
    for i, col in enumerate(df.columns):
        max_len_data = df[col].astype(str).map(len).max()
        if pd.isna(max_len_data):
            max_len_data = 0
        worksheet.set_column(i, i, max(max_len_data, len(str(col))) + 2)


def main():
    print("--> Memulai proses...")

    config_file = "config.conf"
    calc_gap = 0.0

    if os.path.exists(config_file):
        try:
            config = configparser.ConfigParser()
            config.read(config_file)

            if "CALC" in config and "calc_gap" in config["CALC"]:
                calc_gap = float(config["CALC"]["calc_gap"])
                print(f"--> Konfigurasi ditemukan: Toleransi selisih (calc_gap) = {calc_gap}")
            else:
                print("--> Seksi [CALC] atau kunci 'calc_gap' tidak ditemukan. Menggunakan default gap = 0.0")
        except Exception as e:
            print(f"--> Gagal membaca {config_file}: {e}. Menggunakan default gap = 0.0")
    else:
        print(f"--> File {config_file} tidak ditemukan. Menggunakan default gap = 0.0")

    file_acc = "Acc_temp.xlsx"
    export_patterns = [
        "data_export*.xlsx",
        "data_export.xlsx",
        "data.xlsx",
        "data*.xlsx"
    ]

    if not os.path.exists(file_acc):
        print(f"--> File {file_acc} tidak ditemukan.")
        return

    export_files = find_export_files(export_patterns)
    if not export_files:
        print("--> File data_export*.xlsx, data_export.xlsx, data.xlsx, atau data*.xlsx tidak ditemukan.")
        return

    print(f"--> Ditemukan {len(export_files)} file export: {', '.join(export_files)}")
    print(f"--> Membaca file acuan: {file_acc}")

    try:
        df_acc, active_engine = read_excel_adaptive(file_acc)
        print(f"--> Engine aktif: {active_engine}")
    except Exception as e:
        print(f"--> Gagal membaca {file_acc}: {e}")
        return

    required_exp_cols = ["Tanggal Faktur Pajak", "Referensi", "PPN", "Status Faktur"]
    canonical_col_map = {col.lower(): col for col in required_exp_cols}
    exp_dfs = []

    for file_export_path in export_files:
        print(f"--> Membaca file export: {file_export_path}")
        try:
            df_part, _ = read_excel_adaptive(file_export_path, preferred_engine=active_engine)
        except Exception as e:
            print(f"--> Gagal membaca {file_export_path}: {e}")
            continue

        col_a_empty = is_first_column_empty(df_part)
        if col_a_empty:
            df_part = df_part.iloc[:, 1:].copy()

        df_part = normalize_columns(df_part, canonical_col_map)

        missing_exp_cols = [col for col in required_exp_cols if col not in df_part.columns]
        if missing_exp_cols:
            print(f"--> Melewati {file_export_path}, kolom wajib tidak ditemukan: {', '.join(missing_exp_cols)}")
            continue

        is_iso_date = has_iso_datetime_values(df_part["Tanggal Faktur Pajak"])
        is_old_format = col_a_empty or is_iso_date

        if col_a_empty and is_old_format:
            print(f"--> [{file_export_path}] Format terdeteksi: data lama (kolom A kosong, tanggal ISO)")
        elif is_old_format:
            print(f"--> [{file_export_path}] Format terdeteksi: data lama (tanggal ISO)")
        else:
            print(f"--> [{file_export_path}] Format terdeteksi: data baru (kolom A terisi, tanggal DD/MM/YYYY)")

        df_part["Referensi"] = df_part["Referensi"].fillna("").astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
        df_part["Tanggal Faktur Pajak"] = parse_tanggal_faktur(df_part["Tanggal Faktur Pajak"], is_old_format)
        df_part["PPN"] = pd.to_numeric(df_part["PPN"], errors="coerce").fillna(0)

        exp_dfs.append(df_part)

    if not exp_dfs:
        print("--> Tidak ada file export valid yang dapat diproses.")
        return

    df_exp = pd.concat(exp_dfs, ignore_index=True)
    print(f"--> Total baris gabungan data export: {len(df_exp)} dari {len(exp_dfs)} file")

    print("--> Membersihkan format Referensi dan Tanggal Acc_temp...")

    df_acc["No. Referensi"] = df_acc["No. Referensi"].fillna("").astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    df_acc["Tanggal"] = pd.to_datetime(df_acc["Tanggal"], dayfirst=True, errors="coerce")
    df_acc["Tgl. Pajak"] = pd.to_datetime(df_acc["Tgl. Pajak"], dayfirst=True, errors="coerce")
    df_acc["Jumlah Pajak"] = pd.to_numeric(df_acc["Jumlah Pajak"], errors="coerce").fillna(0)

    total_pajak_acc = df_acc["Jumlah Pajak"].sum()
    total_ppn_exp = df_exp["PPN"].sum()
    selisih_total = total_pajak_acc - total_ppn_exp

    print("--> Menggabungkan data...")

    df_merge = pd.merge(
        df_acc,
        df_exp[["Tanggal Faktur Pajak", "Referensi", "PPN", "Status Faktur"]],
        left_on="No. Referensi",
        right_on="Referensi",
        how="outer",
        indicator=True
    )

    print("--> Menganalisis selisih...")

    def analisa_baris(row):
        if row["_merge"] == "left_only":
            return "Hanya ada di Acc_temp"
        if row["_merge"] == "right_only":
            return "Hanya ada di Data Export"

        keterangan = []
        val_pajak = row["Jumlah Pajak"] if pd.notnull(row["Jumlah Pajak"]) else 0
        val_ppn = row["PPN"] if pd.notnull(row["PPN"]) else 0

        if abs(val_pajak - val_ppn) > calc_gap:
            keterangan.append("Selisih Nominal")

        tgl_acc = row["Tgl. Pajak"]
        tgl_exp = row["Tanggal Faktur Pajak"]

        if pd.notnull(tgl_acc) and pd.notnull(tgl_exp):
            if tgl_acc.date() != tgl_exp.date():
                keterangan.append("Beda Tanggal")

        return ", ".join(keterangan) if keterangan else "Cocok"

    df_merge["Keterangan Analisis"] = df_merge.apply(analisa_baris, axis=1)

    df_merge["Tanggal (Str)"] = df_merge["Tanggal"].dt.strftime("%d/%m/%Y").fillna("")
    df_merge["Tgl. Pajak (Str)"] = df_merge["Tgl. Pajak"].dt.strftime("%d/%m/%Y").fillna("")
    df_merge["Tanggal Faktur Pajak (Str)"] = df_merge["Tanggal Faktur Pajak"].dt.strftime("%d/%m/%Y").fillna("")

    cols_final = [
        "No. Referensi", "Referensi",
        "Jumlah Pajak", "PPN",
        "Tanggal (Str)", "Tgl. Pajak (Str)", "Tanggal Faktur Pajak (Str)",
        "Status Faktur",
        "Keterangan Analisis"
    ]

    df_final = df_merge[cols_final].copy()

    numeric_cols = ["Jumlah Pajak", "PPN"]
    for col in numeric_cols:
        df_final[col] = df_final[col].fillna(0)

    for col in df_final.columns:
        if col not in numeric_cols:
            df_final[col] = df_final[col].astype(object).where(pd.notna(df_final[col]), "")

    df_final["Sort_Key"] = df_final["Keterangan Analisis"].apply(lambda x: 1 if x == "Cocok" else 0)
    df_final = df_final.sort_values(by=["Sort_Key", "No. Referensi"]).drop(columns=["Sort_Key"])

    print("--> Membuat file output dengan format Excel...")

    output_filename = "Komparasi Acc vs Ctx.xlsx"
    df_acc_clean = safe_fillna_empty(df_acc)
    df_exp_clean = safe_fillna_empty(df_exp)

    with pd.ExcelWriter(output_filename, engine="xlsxwriter") as writer:
        workbook = writer.book

        fmt_header_green = workbook.add_format({"bold": True, "bg_color": "#C6EFCE", "border": 1, "align": "center", "valign": "vcenter"})
        fmt_header_orange = workbook.add_format({"bold": True, "bg_color": "#FFEB9C", "border": 1, "align": "center", "valign": "vcenter"})
        fmt_currency = workbook.add_format({"num_format": "#,##0", "border": 1})
        fmt_border = workbook.add_format({"border": 1})
        fmt_red_text = workbook.add_format({"font_color": "#9C0006", "bg_color": "#FFC7CE", "border": 1})

        worksheet = workbook.add_worksheet("Hasil Analisis")

        worksheet.merge_range("A1:B1", "A. Ringkasan Total", fmt_header_orange)
        worksheet.write("A2", "Total Jumlah Pajak (Acc_temp)", fmt_border)
        worksheet.write("B2", total_pajak_acc, fmt_currency)
        worksheet.write("A3", "Total PPN (Data Export)", fmt_border)
        worksheet.write("B3", total_ppn_exp, fmt_currency)
        worksheet.write("A4", "Selisih Total", fmt_border)
        worksheet.write("B4", selisih_total, fmt_currency)

        start_row = 6
        worksheet.merge_range(f"A{start_row}:I{start_row}", "B. Detail Data Komparasi", fmt_header_green)

        for col_num, value in enumerate(df_final.columns):
            worksheet.write(start_row, col_num, value, fmt_header_green)

        for row_num, row_data in enumerate(df_final.values):
            current_row = start_row + 1 + row_num
            status = row_data[-1]

            for col_num, cell_value in enumerate(row_data):
                cell_fmt = fmt_border
                if col_num in (2, 3):
                    cell_fmt = fmt_currency
                if status != "Cocok" and col_num == 8:
                    cell_fmt = fmt_red_text
                worksheet.write(current_row, col_num, cell_value, cell_fmt)

        auto_adjust_columns(worksheet, df_final)

        df_acc_clean.to_excel(writer, sheet_name="Data Asli Acc_temp", index=False)
        auto_adjust_columns(writer.sheets["Data Asli Acc_temp"], df_acc_clean)

        df_exp_clean.to_excel(writer, sheet_name="Data Asli Export", index=False)
        auto_adjust_columns(writer.sheets["Data Asli Export"], df_exp_clean)

    print(f"--> Selesai. Hasil tersimpan di: {output_filename}")


if __name__ == "__main__":
    main()
