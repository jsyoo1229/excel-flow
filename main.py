import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font


def is_identifier(column):
    name = "".join(column.split())
    return name.endswith(("번호", "우편번호", "연락처", "코드", "바코드", "휴대폰", "전화", "품번"))


def read_orders(file, encoding, orders):
    if orders:
        return pd.read_csv(file, encoding=encoding, dtype="string", keep_default_na=False)
    headers = pd.read_csv(file, encoding=encoding, nrows=0).columns
    types = {name: "string" for name in headers if is_identifier(name)}
    return pd.read_csv(file, encoding=encoding, dtype=types)


ORDER_HEADERS = {
    "주문번호": ("주문번호", "주문ID", "주문코드"),
    "상품명": ("상품명", "주문상품명", "제품명"),
    "수량": ("수량", "구매수량", "주문수량"),
    "결제금액": ("결제금액", "총결제금액", "실결제금액"),
}
ALIASES = {alias: field for field, aliases in ORDER_HEADERS.items() for alias in aliases}


def normalize_orders(file, frame):
    names = [ALIASES.get("".join(name.split()).upper(), name) for name in frame.columns]
    if len(names) != len(set(names)) or "원본파일" in names:
        raise ValueError(f"{file.name} · 중복된 열 또는 예약된 열 이름 / ambiguous columns")
    if not {"주문번호", "상품명"}.issubset(names):
        raise ValueError(f"{file.name} · 주문번호와 상품명이 필요합니다 / missing order ID or product")
    frame.columns = names
    frame.insert(0, "원본파일", file.name)
    return frame


def clean_csv_files(data_folder, output_file, remove_missing=True, lang="en", orders=False):
    # Find all CSV files in the selected folder
    csv_files = list(data_folder.glob("*.csv"))

    if not csv_files:
        raise ValueError("선택한 폴더에 CSV 파일이 없습니다." if lang == "ko" else "No CSV files were found in the selected folder.")


    # Read CSV files
    dataframes = []
    failed_files = []

    for file in csv_files:
        try:
            try:
                df = read_orders(file, "utf-8-sig", orders)
            except UnicodeDecodeError:
                df = read_orders(file, "cp949", orders)

            # Remove whitespace from column names
            df.columns = df.columns.str.strip()

            dataframes.append((file, df))

        except Exception:
            failed_files.append(file)


    if not dataframes:
        raise ValueError("CSV 파일을 읽을 수 없습니다. 인코딩과 형식을 확인하세요." if lang == "ko" else "None of the CSV files could be read.")


    # Count column structures
    column_counts = {}

    for file, df in dataframes:
        columns = tuple(df.columns)

        if columns in column_counts:
            column_counts[columns] += 1
        else:
            column_counts[columns] = 1


    # Use the most common column structure
    main_columns = max(
        column_counts,
        key=column_counts.get
    )


    # Keep files matching the main structure
    valid_dataframes = []
    skipped_files = []

    for file, df in dataframes:
        if orders:
            valid_dataframes.append(normalize_orders(file, df))
        elif tuple(df.columns) == main_columns:
            valid_dataframes.append(df)
        else:
            skipped_files.append(file)


    # Combine valid CSV files
    combined = pd.concat(
        valid_dataframes,
        ignore_index=True
    )


    # Clean text columns
    for column in combined.select_dtypes(include=["object", "string"]).columns:
        if not pd.api.types.is_string_dtype(combined[column]):
            continue
        combined[column] = combined[column].str.strip()
        combined[column] = combined[column].replace("", pd.NA)


    # Find text-like columns
    candidate_columns = (
        combined
        .select_dtypes(include=["object", "string"])
        .columns
        .tolist()
    )

    # Convert numeric-looking columns
    for column in candidate_columns:
        if is_identifier(column) or (orders and column not in ("수량", "결제금액")):
            continue
        cleaned_values = (
            combined[column]
            .astype("string")
            .str.replace(",", "", regex=False)
            .str.replace("$", "", regex=False)
            .str.replace(r"^₩(?=\d)|(?<=\d)원$", "", regex=True)
        )

        numeric_values = pd.to_numeric(
            cleaned_values,
            errors="coerce"
        )

        non_missing = combined[column].notna()

        if numeric_values[non_missing].notna().all():
            combined[column] = numeric_values


    # Detect date columns
    for column in combined.select_dtypes(include=["object", "string"]).columns:
        if is_identifier(column) or (orders and column not in ("수량", "결제금액")):
            continue
        try:
            parsed_dates = pd.to_datetime(
                combined[column],
                format="mixed",
                errors="coerce"
            )

            non_missing = combined[column].notna()

            if parsed_dates[non_missing].notna().all():
                combined[column] = parsed_dates

        except Exception:
            pass


    # Remove duplicates
    rows_before_cleaning = len(combined)

    cleaned = combined.drop_duplicates()

    duplicate_rows_removed = (
        rows_before_cleaning - len(cleaned)
    )


    # Handle missing values
    rows_before_missing = len(cleaned)

    if remove_missing:
        cleaned = cleaned.dropna(subset=["주문번호", "상품명"] if orders else None)

    missing_rows_removed = (
        rows_before_missing - len(cleaned)
    )


    # Export to Excel
    cleaned.to_excel(
        output_file,
        index=False
    )


    # Format the Excel output
    workbook = load_workbook(output_file)
    worksheet = workbook.active
    if lang == "ko":
        worksheet.title = "정리 결과"


    # Make header cells bold
    for cell in worksheet[1]:
        cell.font = Font(bold=True)


    # Freeze the header row
    worksheet.freeze_panes = "A2"


    # Add filters to the header row
    worksheet.auto_filter.ref = worksheet.dimensions


        # Format date columns
    for column_index, column_name in enumerate(
        cleaned.columns,
        start=1
    ):
        if pd.api.types.is_datetime64_any_dtype(
            cleaned[column_name]
        ):
            for row_index in range(
                2,
                worksheet.max_row + 1
            ):
                worksheet.cell(
                    row=row_index,
                    column=column_index
                ).number_format = "yyyy-mm-dd"


    # Automatically adjust column widths
    for column_cells in worksheet.columns:
        max_length = 0

        for cell in column_cells:
            if cell.value is not None:
                cell_length = sum(2 if ord(c) > 127 else 1 for c in str(cell.value))

                max_length = max(
                    max_length,
                    cell_length
                )

        column_letter = get_column_letter(
            column_cells[0].column
        )

        worksheet.column_dimensions[column_letter].width = (
            min(max_length + 2, 50)
        )


    # Save the formatted Excel file
    workbook.save(output_file)


    # Return cleaning results
    return {
        "files_found": len(csv_files),
        "files_read": len(dataframes),
        "files_processed": len(valid_dataframes),
        "files_skipped": len(skipped_files),
        "files_failed": len(failed_files),
        "rows_before_cleaning": rows_before_cleaning,
        "duplicate_rows_removed": duplicate_rows_removed,
        "missing_rows_removed": missing_rows_removed,
        "rows_after_cleaning": len(cleaned),
    }

if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="CSV → Excel")
    parser.add_argument("folder", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--lang", choices=["en", "ko"], default="en")
    parser.add_argument("--orders", action="store_true", help="한국어 주문서 열 통합 / Korean orders")
    parser.add_argument("--keep-missing", action="store_true")
    args = parser.parse_args()
    try:
        result = clean_csv_files(args.folder, args.output, not args.keep_missing, args.lang, args.orders)
    except (ValueError, OSError) as error:
        parser.error(str(error))
    if args.lang == "ko":
        print(f"처리 {result['files_processed']}개 · 건너뜀 {result['files_skipped']}개 · 실패 {result['files_failed']}개")
        print(f"중복 제거 {result['duplicate_rows_removed']}행 · 결측 제거 {result['missing_rows_removed']}행")
        print(f"{result['rows_after_cleaning']}행 저장 완료 · {args.output}")
    else:
        print(result)
