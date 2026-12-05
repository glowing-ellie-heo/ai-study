"""
차량 제조업 헤비 더미 데이터 생성 스크립트
pandas 없이 openpyxl + numpy + Faker 로 다중 시트 엑셀 파일을 만든다.
"""
import random
import datetime as dt

import numpy as np
from faker import Faker
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

SEED = 42
random.seed(SEED)
np.random.seed(SEED)
fake = Faker("ko_KR")
Faker.seed(SEED)

OUT_PATH = "automotive_dummy_data.xlsx"

PLANTS = ["1공장", "2공장", "3공장"]
LINES = ["A라인", "B라인", "C라인", "D라인"]
SHIFTS = ["1교대", "2교대", "3교대"]
MODELS = ["SED-100", "SED-200", "SUV-300", "SUV-400", "TRK-500", "HAT-600", "EV-700", "EV-800"]
DEFECT_TYPES = ["도장불량", "용접불량", "조립불량", "전장불량", "치수불량", "소음/진동", "누유"]
SEVERITY = ["경미", "보통", "심각"]
STATIONS = ["차체공정", "도장공정", "조립공정", "검사공정", "출하전검사"]
DOWNTIME_REASONS = ["설비고장", "자재부족", "작업자교육", "계획정비", "품질이슈", "라인교체", "전력이상"]
PART_CATEGORIES = ["엔진부품", "변속기부품", "전장부품", "차체부품", "내장부품", "섀시부품", "배터리부품"]
ROLES = ["조립작업자", "용접작업자", "품질검사원", "설비정비원", "라인관리자", "자재관리원"]

N_PRODUCTION = 20000
N_QUALITY = 8000
N_EQUIPMENT = 50
N_OEE_DAYS = 100
N_PARTS = 200
N_INVENTORY_SNAPSHOTS = 50
N_WORKFORCE = 3000
N_SUPPLIERS = 30

DATE_START = dt.date(2024, 1, 1)
DATE_END = dt.date(2026, 12, 4)
DATE_RANGE_DAYS = (DATE_END - DATE_START).days


def random_date():
    return DATE_START + dt.timedelta(days=random.randint(0, DATE_RANGE_DAYS))


HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)


def write_sheet(wb, title, headers, rows, col_widths=None):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    for row in rows:
        ws.append(row)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    if col_widths:
        for i, w in enumerate(col_widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
    return ws


def gen_suppliers():
    rows = []
    countries = ["대한민국", "중국", "일본", "독일", "미국", "베트남"]
    grades = ["A", "B", "C"]
    for i in range(1, N_SUPPLIERS + 1):
        sup_id = f"SUP-{i:03d}"
        name = f"{fake.company_prefix() if hasattr(fake, 'company_prefix') else fake.last_name()}{random.choice(['정밀','산업','테크','모빌리티','부품','소재'])}"
        rows.append([
            sup_id, name, random.choice(countries), random.choice(grades),
            random_date().isoformat(),
        ])
    return rows


def gen_bom(supplier_ids):
    rows = []
    for i in range(1, N_PARTS + 1):
        part_no = f"PRT-{i:05d}"
        category = random.choice(PART_CATEGORIES)
        model = random.choice(MODELS)
        unit_cost = round(np.random.uniform(500, 450000), 0)
        supplier_id = random.choice(supplier_ids)
        rows.append([part_no, f"{category}-{i:04d}", category, model, unit_cost, supplier_id])
    return rows


def gen_production():
    rows = []
    order_nos = []
    for i in range(1, N_PRODUCTION + 1):
        order_no = f"ORD-{i:06d}"
        order_nos.append(order_no)
        plant = random.choice(PLANTS)
        line = random.choice(LINES)
        shift = random.choice(SHIFTS)
        model = random.choice(MODELS)
        plan_qty = random.randint(80, 260)
        loss_ratio = np.random.beta(2, 30)
        actual_qty = max(0, int(plan_qty * (1 - loss_ratio)))
        cycle_time = round(np.random.normal(65, 8), 1)
        downtime_min = max(0, round(np.random.exponential(12), 1))
        operator_id = f"EMP-{random.randint(1, N_WORKFORCE):05d}"
        rows.append([
            random_date().isoformat(), plant, line, shift, model, order_no,
            plan_qty, actual_qty, cycle_time, downtime_min, operator_id,
        ])
    return rows, order_nos


def gen_quality(order_nos):
    rows = []
    sample_orders = random.sample(order_nos, min(N_QUALITY, len(order_nos)))
    for i, order_no in enumerate(sample_orders, start=1):
        insp_id = f"QC-{i:06d}"
        rows.append([
            insp_id, order_no, random_date().isoformat(),
            random.choice(DEFECT_TYPES), f"D-{random.randint(100,999)}",
            random.choice(SEVERITY), random.choice(STATIONS),
            f"EMP-{random.randint(1, N_WORKFORCE):05d}",
            round(np.random.exponential(20), 1),
            round(np.random.uniform(10000, 800000), 0),
        ])
    return rows


def gen_equipment_oee():
    rows = []
    equipment_ids = [f"EQ-{i:03d}" for i in range(1, N_EQUIPMENT + 1)]
    for eq_id in equipment_ids:
        plant = random.choice(PLANTS)
        line = random.choice(LINES)
        for _ in range(N_OEE_DAYS):
            availability = np.random.uniform(0.75, 0.99)
            performance = np.random.uniform(0.80, 0.99)
            quality = np.random.uniform(0.90, 0.999)
            oee = availability * performance * quality
            rows.append([
                eq_id, random_date().isoformat(), plant, line,
                round(availability * 100, 1), round(performance * 100, 1),
                round(quality * 100, 1), round(oee * 100, 1),
                random.choice(DOWNTIME_REASONS),
                round(np.random.exponential(15), 1),
            ])
    return rows


def gen_inventory(parts):
    rows = []
    warehouses = ["중앙창고", "1공장창고", "2공장창고", "3공장창고"]
    for part_no, part_name, category, model, unit_cost, supplier_id in parts:
        reorder_point = random.randint(50, 500)
        for _ in range(N_INVENTORY_SNAPSHOTS):
            stock_qty = max(0, int(np.random.normal(reorder_point * 1.5, reorder_point * 0.6)))
            lead_time = random.randint(3, 45)
            snap_date = random_date()
            rows.append([
                part_no, part_name, supplier_id, random.choice(warehouses),
                snap_date.isoformat(), stock_qty, reorder_point, unit_cost,
                lead_time, (snap_date + dt.timedelta(days=lead_time)).isoformat(),
            ])
    return rows


def gen_workforce():
    rows = []
    for i in range(1, N_WORKFORCE + 1):
        emp_id = f"EMP-{i:05d}"
        name = fake.name()
        plant = random.choice(PLANTS)
        line = random.choice(LINES)
        shift = random.choice(SHIFTS)
        role = random.choice(ROLES)
        hire_date = DATE_START - dt.timedelta(days=random.randint(0, 365 * 15))
        attendance = round(np.random.uniform(85, 100), 1)
        rows.append([emp_id, name, plant, line, shift, role, hire_date.isoformat(), attendance])
    return rows


def main():
    wb = Workbook()
    wb.remove(wb.active)

    print("공급사 마스터 생성...")
    supplier_rows = gen_suppliers()
    write_sheet(wb, "공급사마스터", ["공급사ID", "공급사명", "국가", "품질등급", "계약시작일"],
                supplier_rows, [10, 20, 10, 8, 12])
    supplier_ids = [r[0] for r in supplier_rows]

    print("BOM/원가 생성...")
    bom_rows = gen_bom(supplier_ids)
    write_sheet(wb, "BOM_원가", ["부품번호", "부품명", "부품카테고리", "적용모델", "단가", "공급사ID"],
                bom_rows, [10, 20, 14, 10, 10, 10])

    print("생산실적 생성... (20,000행)")
    production_rows, order_nos = gen_production()
    write_sheet(wb, "생산실적",
                ["생산일자", "공장", "라인", "교대", "모델", "오더번호", "계획수량", "실생산수량",
                 "평균사이클타임(초)", "다운타임(분)", "작업자사번"],
                production_rows, [12, 8, 8, 8, 10, 12, 10, 12, 16, 12, 12])

    print("품질/불량 생성... (8,000행)")
    quality_rows = gen_quality(order_nos)
    write_sheet(wb, "품질불량",
                ["검사ID", "오더번호", "검사일자", "불량유형", "불량코드", "심각도", "발견공정",
                 "검사자사번", "수리시간(분)", "재작업비용"],
                quality_rows, [10, 12, 12, 12, 10, 8, 12, 12, 12, 12])

    print("설비가동(OEE) 생성... (5,000행)")
    oee_rows = gen_equipment_oee()
    write_sheet(wb, "설비가동OEE",
                ["설비ID", "날짜", "공장", "라인", "가용성(%)", "성능(%)", "품질(%)", "OEE(%)",
                 "다운타임원인", "다운타임(분)"],
                oee_rows, [10, 12, 8, 8, 10, 10, 10, 10, 14, 12])

    print("부품재고/공급망 생성... (10,000행)")
    inventory_rows = gen_inventory(bom_rows)
    write_sheet(wb, "부품재고",
                ["부품번호", "부품명", "공급사ID", "창고", "스냅샷일자", "재고수량", "재주문점",
                 "단가", "리드타임(일)", "입고예정일"],
                inventory_rows, [10, 20, 10, 10, 12, 10, 10, 10, 12, 12])

    print("인력/근무 생성... (3,000행)")
    workforce_rows = gen_workforce()
    write_sheet(wb, "인력근무",
                ["사번", "이름", "공장", "라인", "교대", "직무", "입사일", "근태율(%)"],
                workforce_rows, [10, 12, 8, 8, 8, 12, 12, 10])

    print(f"저장 중: {OUT_PATH}")
    wb.save(OUT_PATH)
    print("완료!")


if __name__ == "__main__":
    main()
