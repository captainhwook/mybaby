from pathlib import Path
from openpyxl import Workbook, load_workbook


def get_sheet_name_from_filename(file_path: Path) -> str:
    parts = file_path.stem.split("_")
    if len(parts) >= 4:
        name = parts[3]  # 0-based index: 0,1,2,3 → 4th item
    else:
        name = file_path.stem  # fallback
    return name[:31]  # enforce Excel limit


def combine_excels() -> None:
    script_dir = Path(__file__).parent.resolve()
    output_file = script_dir / "Combined Sheets.xlsx"

    # Create new workbook and remove default sheet
    combined_wb = Workbook()
    combined_wb.remove(combined_wb.active)

    # Collect Excel files (skip temp files + output file)
    excel_files = sorted(
        [
            p for p in script_dir.glob("*.xlsx")
            if not p.name.startswith("~$")
            and p.resolve() != output_file.resolve()
        ]
    )

    if not excel_files:
        print("No Excel files found to combine.")
        return

    for file_path in excel_files:
        print(f"Processing: {file_path.name}")

        src_wb = load_workbook(file_path, data_only=True)
        src_ws = src_wb.worksheets[0]

        # Determine sheet name
        base_name = get_sheet_name_from_filename(file_path)
        sheet_name = base_name

        # Ensure uniqueness
        counter = 1
        while sheet_name in combined_wb.sheetnames:
            suffix = f"_{counter}"
            sheet_name = base_name[: 31 - len(suffix)] + suffix
            counter += 1

        dest_ws = combined_wb.create_sheet(title=sheet_name)

        # Copy values
        for row in src_ws.iter_rows():
            for cell in row:
                dest_ws[cell.coordinate].value = cell.value

        src_wb.close()

    combined_wb.save(output_file)
    print(f"\nDone! Created: {output_file.name}")


if __name__ == "__main__":
    combine_excels()