"""
automotive_dummy_data.xlsx 전체 시트를 읽어서 파이썬 자료구조로 변환한다.
pandas 없이 openpyxl만 사용 (이 PC에서 pandas DLL이 차단되어 있음).
"""
from openpyxl import load_workbook

XLSX_PATH = "automotive_dummy_data.xlsx"


def load_sheet_as_dicts(ws):
    rows_iter = ws.iter_rows(values_only=True)
    headers = next(rows_iter)
    return [dict(zip(headers, row)) for row in rows_iter]


def load_all_sheets(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    data = {}
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        data[sheet_name] = load_sheet_as_dicts(ws)
    wb.close()
    return data


def main():
    data = load_all_sheets(XLSX_PATH)

    print("=== 시트별 행 개수 ===")
    for sheet_name, rows in data.items():
        print(f"{sheet_name}: {len(rows)}행")

    print("\n=== 각 시트 첫 번째 행 샘플 ===")
    for sheet_name, rows in data.items():
        if rows:
            print(f"\n[{sheet_name}]")
            for key, value in rows[0].items():
                print(f"  {key}: {value}")

    return data


if __name__ == "__main__":
    main()
