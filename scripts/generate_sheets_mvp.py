import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, PieChart, Reference

def create_mvp_workbook():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    font_family = "Malgun Gothic"
    title_font = Font(name=font_family, size=15, bold=True, color="1E293B")
    header_font = Font(name=font_family, size=11, bold=True, color="FFFFFF")
    sub_header_font = Font(name=font_family, size=10, bold=True, color="334155")
    data_font = Font(name=font_family, size=10, color="0F172A")
    bold_font = Font(name=font_family, size=10, bold=True, color="0F172A")
    kpi_val_font = Font(name=font_family, size=18, bold=True, color="1E3A8A")
    kpi_lbl_font = Font(name=font_family, size=10, bold=True, color="64748B")

    primary_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    secondary_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
    input_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    gray_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    kpi_bg_fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")

    thin_border = Border(
        left=Side(style='thin', color='CBD5E1'),
        right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'),
        bottom=Side(style='thin', color='CBD5E1')
    )
    thick_bottom = Border(
        left=Side(style='thin', color='CBD5E1'),
        right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'),
        bottom=Side(style='medium', color='1E3A8A')
    )

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    # =========================================================================
    # 1. 00_환경설정
    # =========================================================================
    ws0 = wb.create_sheet(title="00_환경설정")
    ws0.views.sheetView[0].showGridLines = True
    ws0["A1"] = "⚙️ 시스템 환경설정 및 단가/발주 정책 마스터"
    ws0["A1"].font = title_font
    ws0.row_dimensions[1].height = 35

    configs = [
        ("현재 활성 시즌", "2025 SS", "텍스트 (모든 시트의 기준 시즌으로 연동됨)"),
        ("도매가 배율 (Wholesale)", 1.80, "제조원가 대비 배율 (기본 1.80배)"),
        ("유통가 배율 (Vendor)", 2.30, "제조원가 대비 벤더/유통 공급 배율 (기본 2.30배)"),
        ("소매가 배율 (Retail MSRP)", 3.20, "제조원가 대비 권장소비자가격 배율 (기본 3.20배)"),
        ("시즌 트렌드 신장율", 0.05, "전년 대비 기본 판매 성장 목표율 (5% = 0.05)"),
        ("기본 안전재고율 (Buffer)", 0.15, "품절 방지용 여유 버퍼율 (15% = 0.15)"),
        ("최소 발주 단위 (MOQ)", 10, "공장 최소 생산 올림 단위 (개)"),
        ("동시 접속 사용자 수", 10, "기준 동시 협업 작업자 수"),
    ]

    ws0["A3"] = "설정 항목 (Parameter)"
    ws0["B3"] = "설정값 (Value)"
    ws0["C3"] = "단위 및 설명 (Description)"
    for col in ["A", "B", "C"]:
        ws0[f"{col}3"].font = header_font
        ws0[f"{col}3"].fill = primary_fill
        ws0[f"{col}3"].alignment = align_center
    ws0.row_dimensions[3].height = 26

    for r_idx, (k, v, desc) in enumerate(configs, start=4):
        ws0.row_dimensions[r_idx].height = 22
        ws0[f"A{r_idx}"] = k
        ws0[f"B{r_idx}"] = v
        ws0[f"C{r_idx}"] = desc
        ws0[f"A{r_idx}"].font = bold_font
        ws0[f"A{r_idx}"].alignment = align_left
        ws0[f"A{r_idx}"].border = thin_border

        ws0[f"B{r_idx}"].font = bold_font
        ws0[f"B{r_idx}"].alignment = align_center
        ws0[f"B{r_idx}"].fill = input_fill
        ws0[f"B{r_idx}"].border = thin_border
        if isinstance(v, float) and v < 1.0:
            ws0[f"B{r_idx}"].number_format = "0.0%"
        elif isinstance(v, float):
            ws0[f"B{r_idx}"].number_format = "0.00"
        elif isinstance(v, int):
            ws0[f"B{r_idx}"].number_format = "#,##0"

        ws0[f"C{r_idx}"].font = data_font
        ws0[f"C{r_idx}"].alignment = align_left
        ws0[f"C{r_idx}"].border = thin_border

    ws0.column_dimensions["A"].width = 28
    ws0.column_dimensions["B"].width = 18
    ws0.column_dimensions["C"].width = 45

    # =========================================================================
    # 2. 01_원가기초_마스터
    # =========================================================================
    ws1 = wb.create_sheet(title="01_원가기초_마스터")
    ws1.views.sheetView[0].showGridLines = True
    ws1["A1"] = "📋 [마스터] 품목별 원자재가/임가공가 기초 데이터 (MRP 연동)"
    ws1["A1"].font = title_font
    ws1.row_dimensions[1].height = 35

    h1 = ["품목코드", "품목명", "카테고리", "규격/색상", "원자재가(원)", "임가공가(원)", "기타부자재가(원)", "제조원가(원)"]
    ws1.row_dimensions[3].height = 26
    for c_idx, h in enumerate(h1, start=1):
        cell = ws1.cell(row=3, column=c_idx, value=h)
        cell.font = header_font
        cell.fill = primary_fill
        cell.alignment = align_center
        cell.border = thin_border

    sample_items = [
        ("JK-25SS-001", "시그니처 테일러드 자켓", "아우터", "Navy / Free", 28500, 18000, 2500),
        ("TC-25SS-002", "클래식 싱글 트렌치코트", "아우터", "Beige / M", 32000, 21000, 3000),
        ("SH-25SS-003", "프렌치 린넨 오버핏 셔츠", "상의", "White / L", 12500, 8500, 1200),
        ("TS-25SS-004", "프리미엄 수피마 반팔 티", "상의", "Black / XL", 5800, 4200, 800),
        ("NT-25SS-005", "브이넥 니트 베스트", "상의", "Ivory / Free", 9200, 6800, 1000),
        ("SL-25SS-006", "테이퍼드 밴딩 슬랙스", "하의", "Charcoal / 32", 14500, 9500, 1500),
        ("DP-25SS-007", "와이드 스트레이트 데님", "하의", "Blue / 30", 16800, 11000, 1800),
        ("BG-25SS-008", "헤비 캔버스 에코백", "잡화", "Natural / One", 4500, 3500, 600),
    ]

    for r_idx, item in enumerate(sample_items, start=4):
        ws1.row_dimensions[r_idx].height = 22
        ws1.cell(row=r_idx, column=1, value=item[0]).alignment = align_center
        ws1.cell(row=r_idx, column=2, value=item[1]).alignment = align_left
        ws1.cell(row=r_idx, column=3, value=item[2]).alignment = align_center
        ws1.cell(row=r_idx, column=4, value=item[3]).alignment = align_center
        for c in range(1, 5):
            ws1.cell(row=r_idx, column=c).font = data_font
            ws1.cell(row=r_idx, column=c).border = thin_border

        for offset, cost_val in enumerate(item[4:], start=5):
            c_cell = ws1.cell(row=r_idx, column=offset, value=cost_val)
            c_cell.font = data_font
            c_cell.fill = input_fill
            c_cell.alignment = align_right
            c_cell.number_format = "#,##0"
            c_cell.border = thin_border

        cost_cell = ws1.cell(row=r_idx, column=8, value=f"=SUM(E{r_idx}:G{r_idx})")
        cost_cell.font = bold_font
        cost_cell.alignment = align_right
        cost_cell.number_format = "#,##0"
        cost_cell.fill = gray_fill
        cost_cell.border = thin_border

    for col_l in ["A", "B", "C", "D", "E", "F", "G", "H"]:
        ws1.column_dimensions[col_l].width = 16
    ws1.column_dimensions["B"].width = 26

    # =========================================================================
    # 3. 02_4단계_단가표
    # =========================================================================
    ws2 = wb.create_sheet(title="02_4단계_단가표")
    ws2.views.sheetView[0].showGridLines = True
    ws2["A1"] = "🏷️ [자동 산출] 4단계 단가표 (제조원가 ➔ 도매 ➔ 유통 ➔ 소매)"
    ws2["A1"].font = title_font
    ws2.row_dimensions[1].height = 35

    h2 = ["시즌", "품목코드", "품목명", "카테고리", "1단계: 제조원가", "2단계: 도매가", "도매 마진율", "3단계: 유통가", "유통 마진율", "4단계: 소매가(MSRP)", "소매 마진율"]
    ws2.row_dimensions[3].height = 26
    for c_idx, h in enumerate(h2, start=1):
        cell = ws2.cell(row=3, column=c_idx, value=h)
        cell.font = header_font
        cell.fill = primary_fill
        cell.alignment = align_center
        cell.border = thin_border

    for r_idx in range(4, 4 + len(sample_items)):
        ws2.row_dimensions[r_idx].height = 22
        ws2.cell(row=r_idx, column=1, value="='00_환경설정'!$B$4").alignment = align_center
        ws2.cell(row=r_idx, column=2, value=f"='01_원가기초_마스터'!A{r_idx}").alignment = align_center
        ws2.cell(row=r_idx, column=3, value=f"=VLOOKUP(B{r_idx}, '01_원가기초_마스터'!A:D, 2, FALSE)").alignment = align_left
        ws2.cell(row=r_idx, column=4, value=f"=VLOOKUP(B{r_idx}, '01_원가기초_마스터'!A:D, 3, FALSE)").alignment = align_center
        ws2.cell(row=r_idx, column=5, value=f"=VLOOKUP(B{r_idx}, '01_원가기초_마스터'!A:H, 8, FALSE)").alignment = align_right
        ws2.cell(row=r_idx, column=5).number_format = "#,##0"

        ws2.cell(row=r_idx, column=6, value=f"=ROUND(E{r_idx} * '00_환경설정'!$B$5, -2)").alignment = align_right
        ws2.cell(row=r_idx, column=6).number_format = "#,##0"
        ws2.cell(row=r_idx, column=7, value=f"=(F{r_idx} - E{r_idx}) / F{r_idx}").alignment = align_right
        ws2.cell(row=r_idx, column=7).number_format = "0.0%"

        ws2.cell(row=r_idx, column=8, value=f"=ROUND(E{r_idx} * '00_환경설정'!$B$6, -2)").alignment = align_right
        ws2.cell(row=r_idx, column=8).number_format = "#,##0"
        ws2.cell(row=r_idx, column=9, value=f"=(H{r_idx} - E{r_idx}) / H{r_idx}").alignment = align_right
        ws2.cell(row=r_idx, column=9).number_format = "0.0%"

        ws2.cell(row=r_idx, column=10, value=f"=ROUNDUP(E{r_idx} * '00_환경설정'!$B$7, -3)").alignment = align_right
        ws2.cell(row=r_idx, column=10).number_format = "#,##0"
        ws2.cell(row=r_idx, column=11, value=f"=(J{r_idx} - E{r_idx}) / J{r_idx}").alignment = align_right
        ws2.cell(row=r_idx, column=11).number_format = "0.0%"

        for c in range(1, 12):
            ws2.cell(row=r_idx, column=c).font = data_font
            ws2.cell(row=r_idx, column=c).border = thin_border
            if c in [5, 6, 8, 10]:
                ws2.cell(row=r_idx, column=c).font = bold_font

    ws2.column_dimensions["A"].width = 12
    ws2.column_dimensions["B"].width = 16
    ws2.column_dimensions["C"].width = 25
    ws2.column_dimensions["D"].width = 14
    for col_l in ["E", "F", "G", "H", "I", "J", "K"]:
        ws2.column_dimensions[col_l].width = 16

    # =========================================================================
    # 4. 03_시즌_판매재고입력
    # =========================================================================
    ws3 = wb.create_sheet(title="03_시즌_판매재고입력")
    ws3.views.sheetView[0].showGridLines = True
    ws3["A1"] = "✍️ [10인 동시 입력] 시즌 판매 실적 및 재고 조사 폼 (노란색 셀만 입력)"
    ws3["A1"].font = title_font
    ws3.row_dimensions[1].height = 35

    h3 = ["품목코드 (고정)", "품목명 (자동)", "카테고리 (자동)", "직전시즌 판매량 (입력)", "현재고 수량 (입력)", "거래처 선발주량 (입력)", "담당자 비고 (입력)"]
    ws3.row_dimensions[3].height = 26
    for c_idx, h in enumerate(h3, start=1):
        cell = ws3.cell(row=3, column=c_idx, value=h)
        cell.font = header_font
        cell.fill = primary_fill if c_idx <= 3 else secondary_fill
        cell.alignment = align_center
        cell.border = thin_border

    sample_inputs = [
        (350, 45, 120, "메인 거래처 백화점 선발주"),
        (280, 20, 80, "봄 시즌 조기 납품 요청"),
        (520, 65, 150, "원단 공급 원활"),
        (1200, 150, 400, "기본 베이직 라인 스테디셀러"),
        (430, 80, 50, "컬러 배색 신규 추가"),
        (680, 95, 200, "블랙/차콜 컬러 추가 수요 예상"),
        (510, 40, 160, "데님 워싱 가공기간 3주 소요"),
        (320, 110, 50, "프로모션 사은품 포함"),
    ]

    for r_idx, (sales, stock, pre, note) in enumerate(sample_inputs, start=4):
        ws3.row_dimensions[r_idx].height = 22
        ws3.cell(row=r_idx, column=1, value=f"='01_원가기초_마스터'!A{r_idx}").alignment = align_center
        ws3.cell(row=r_idx, column=2, value=f"='01_원가기초_마스터'!B{r_idx}").alignment = align_left
        ws3.cell(row=r_idx, column=3, value=f"='01_원가기초_마스터'!C{r_idx}").alignment = align_center
        for c in range(1, 4):
            ws3.cell(row=r_idx, column=c).font = data_font
            ws3.cell(row=r_idx, column=c).fill = gray_fill
            ws3.cell(row=r_idx, column=c).border = thin_border

        c_sales = ws3.cell(row=r_idx, column=4, value=sales)
        c_stock = ws3.cell(row=r_idx, column=5, value=stock)
        c_pre = ws3.cell(row=r_idx, column=6, value=pre)
        c_note = ws3.cell(row=r_idx, column=7, value=note)

        for cell_item in [c_sales, c_stock, c_pre]:
            cell_item.font = bold_font
            cell_item.fill = input_fill
            cell_item.alignment = align_right
            cell_item.number_format = "#,##0"
            cell_item.border = thin_border

        c_note.font = data_font
        c_note.fill = input_fill
        c_note.alignment = align_left
        c_note.border = thin_border

    ws3.column_dimensions["A"].width = 16
    ws3.column_dimensions["B"].width = 26
    ws3.column_dimensions["C"].width = 14
    ws3.column_dimensions["D"].width = 20
    ws3.column_dimensions["E"].width = 18
    ws3.column_dimensions["F"].width = 20
    ws3.column_dimensions["G"].width = 30

    # =========================================================================
    # 5. 04_발주수량예측
    # =========================================================================
    ws4 = wb.create_sheet(title="04_발주수량예측")
    ws4.views.sheetView[0].showGridLines = True
    ws4["A1"] = "📊 [자동 산출] 시즌 제품별 발주 수량 예측 및 소요 예산"
    ws4["A1"].font = title_font
    ws4.row_dimensions[1].height = 35

    h4 = ["품목코드", "품목명", "카테고리", "예측 판매량", "총 필요수량(안전재고포함)", "현재고", "최종 추천 발주수량", "발주 소요예산 (원가기준)"]
    ws4.row_dimensions[3].height = 26
    for c_idx, h in enumerate(h4, start=1):
        cell = ws4.cell(row=3, column=c_idx, value=h)
        cell.font = header_font
        cell.fill = primary_fill
        cell.alignment = align_center
        cell.border = thin_border

    for r_idx in range(4, 4 + len(sample_items)):
        ws4.row_dimensions[r_idx].height = 22
        ws4.cell(row=r_idx, column=1, value=f"='01_원가기초_마스터'!A{r_idx}").alignment = align_center
        ws4.cell(row=r_idx, column=2, value=f"='01_원가기초_마스터'!B{r_idx}").alignment = align_left
        ws4.cell(row=r_idx, column=3, value=f"='01_원가기초_마스터'!C{r_idx}").alignment = align_center

        ws4.cell(row=r_idx, column=4, value=f"=ROUND('03_시즌_판매재고입력'!D{r_idx} * (1 + '00_환경설정'!$B$8), 0)").alignment = align_right
        ws4.cell(row=r_idx, column=4).number_format = "#,##0"

        ws4.cell(row=r_idx, column=5, value=f"=ROUND(D{r_idx} * (1 + '00_환경설정'!$B$9) + '03_시즌_판매재고입력'!F{r_idx}, 0)").alignment = align_right
        ws4.cell(row=r_idx, column=5).number_format = "#,##0"

        ws4.cell(row=r_idx, column=6, value=f"='03_시즌_판매재고입력'!E{r_idx}").alignment = align_right
        ws4.cell(row=r_idx, column=6).number_format = "#,##0"

        ws4.cell(row=r_idx, column=7, value=f"=CEILING(MAX(0, E{r_idx} - F{r_idx}), '00_환경설정'!$B$10)").alignment = align_right
        ws4.cell(row=r_idx, column=7).number_format = "#,##0"
        ws4.cell(row=r_idx, column=7).font = bold_font
        ws4.cell(row=r_idx, column=7).fill = kpi_bg_fill

        ws4.cell(row=r_idx, column=8, value=f"=G{r_idx} * '02_4단계_단가표'!E{r_idx}").alignment = align_right
        ws4.cell(row=r_idx, column=8).number_format = "#,##0"
        ws4.cell(row=r_idx, column=8).font = bold_font

        for c in range(1, 9):
            ws4.cell(row=r_idx, column=c).border = thin_border

    sum_row = 4 + len(sample_items)
    ws4.row_dimensions[sum_row].height = 25
    ws4.cell(row=sum_row, column=1, value="합계 (Total)").alignment = align_center
    ws4.cell(row=sum_row, column=1).font = bold_font
    ws4.cell(row=sum_row, column=1).fill = gray_fill
    for c in range(2, 7):
        ws4.cell(row=sum_row, column=c, value="").fill = gray_fill

    ws4.cell(row=sum_row, column=7, value=f"=SUM(G4:G{sum_row-1})").alignment = align_right
    ws4.cell(row=sum_row, column=7).number_format = "#,##0"
    ws4.cell(row=sum_row, column=7).font = bold_font
    ws4.cell(row=sum_row, column=7).fill = gray_fill

    ws4.cell(row=sum_row, column=8, value=f"=SUM(H4:H{sum_row-1})").alignment = align_right
    ws4.cell(row=sum_row, column=8).number_format = "#,##0"
    ws4.cell(row=sum_row, column=8).font = bold_font
    ws4.cell(row=sum_row, column=8).fill = gray_fill

    for c in range(1, 9):
        ws4.cell(row=sum_row, column=c).border = thick_bottom

    ws4.column_dimensions["A"].width = 16
    ws4.column_dimensions["B"].width = 26
    ws4.column_dimensions["C"].width = 14
    for col_l in ["D", "E", "F", "G", "H"]:
        ws4.column_dimensions[col_l].width = 20

    # =========================================================================
    # 6. 05_시즌별_누적이력
    # =========================================================================
    ws5 = wb.create_sheet(title="05_시즌별_누적이력")
    ws5.views.sheetView[0].showGridLines = True
    ws5["A1"] = "🗄️ [영구 보존] 시즌 마감 스냅샷 이력 데이터 (수식 없음, 순수 값 보존)"
    ws5["A1"].font = title_font
    ws5.row_dimensions[1].height = 35

    h5 = ["마감일시", "시즌명", "품목코드", "품목명", "카테고리", "제조원가", "도매가", "유통가", "소매가", "직전판매량", "당시재고", "업체선발주량", "최종발주수량", "발주예산"]
    ws5.row_dimensions[3].height = 26
    for c_idx, h in enumerate(h5, start=1):
        cell = ws5.cell(row=3, column=c_idx, value=h)
        cell.font = header_font
        cell.fill = primary_fill
        cell.alignment = align_center
        cell.border = thin_border

    past_records = [
        ("2024-08-30 18:00:00", "2024 FW", "JK-24FW-001", "헤비 울 블레이저", "아우터", 52000, 93600, 119600, 169000, 420, 30, 150, 480, 24960000),
        ("2024-08-30 18:00:00", "2024 FW", "CT-24FW-002", "캐시미어 더블 코트", "아우터", 78000, 140400, 179400, 250000, 280, 15, 100, 320, 24960000),
        ("2024-08-30 18:00:00", "2024 FW", "KN-24FW-003", "케이블 라운드 니트", "상의", 18500, 33300, 42600, 60000, 850, 80, 250, 900, 16650000)
    ]
    for r_idx, rec in enumerate(past_records, start=4):
        ws5.row_dimensions[r_idx].height = 22
        for c_idx, val in enumerate(rec, start=1):
            cell = ws5.cell(row=r_idx, column=c_idx, value=val)
            cell.font = data_font
            cell.border = thin_border
            if c_idx in [1, 2, 3, 5]:
                cell.alignment = align_center
            elif c_idx == 4:
                cell.alignment = align_left
            else:
                cell.alignment = align_right
                cell.number_format = "#,##0"

    for col_l in ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N"]:
        ws5.column_dimensions[col_l].width = 16
    ws5.column_dimensions["A"].width = 20
    ws5.column_dimensions["D"].width = 24

    # =========================================================================
    # 7. 06_이력조회
    # =========================================================================
    ws6 = wb.create_sheet(title="06_이력조회")
    ws6.views.sheetView[0].showGridLines = True
    ws6["A1"] = "🔍 시즌별 과거 단가표 및 발주 실적 조회"
    ws6["A1"].font = title_font
    ws6.row_dimensions[1].height = 35

    ws6["A3"] = "조회 대상 시즌 선택:"
    ws6["A3"].font = bold_font
    ws6["B3"] = "2024 FW"
    ws6["B3"].font = bold_font
    ws6["B3"].fill = input_fill
    ws6["B3"].alignment = align_center
    ws6["B3"].border = thin_border

    ws6["A5"] = "※ 구글 시트에서는 =FILTER('05_시즌별_누적이력'!C4:N, '05_시즌별_누적이력'!B4:B = B3) 수식을 통해 선택한 시즌의 단가/발주 내역이 자동 필터링되어 나타납니다."
    ws6["A5"].font = data_font

    # =========================================================================
    # 8. 07_대시보드 (Dashboard) + 실제 차트 2종 탑재!
    # =========================================================================
    ws7 = wb.create_sheet(title="07_대시보드")
    ws7.views.sheetView[0].showGridLines = True
    ws7["A1"] = "📈 시즌 경영 총괄 Executive KPI 대시보드"
    ws7["A1"].font = title_font
    ws7.row_dimensions[1].height = 35

    ws7["A2"] = "기준 시즌: ='00_환경설정'!$B$4"
    ws7["A2"].font = bold_font

    kpis = [
        ("B4", "C5", "총 관리 품목 수", "=COUNTA('01_원가기초_마스터'!A4:A11)", "#,##0개"),
        ("E4", "F5", "총 추천 발주 수량", "=SUM('04_발주수량예측'!G4:G11)", "#,##0개"),
        ("H4", "I5", "총 발주 소요 예산", "=SUM('04_발주수량예측'!H4:H11)", "#,##0원"),
        ("K4", "L5", "평균 소매 마진율", "=AVERAGE('02_4단계_단가표'!K4:K11)", "0.0%"),
    ]

    for start_pos, end_pos, label, formula, num_fmt in kpis:
        s_col = start_pos[0]
        s_row = int(start_pos[1:])
        ws7[start_pos] = label
        ws7[start_pos].font = kpi_lbl_font
        ws7[start_pos].alignment = align_center

        val_pos = f"{s_col}{s_row+1}"
        ws7[val_pos] = formula
        ws7[val_pos].font = kpi_val_font
        ws7[val_pos].alignment = align_center
        ws7[val_pos].number_format = num_fmt
        ws7[val_pos].fill = kpi_bg_fill

    # 대시보드 요약 테이블 (차트 참조용으로도 활용)
    ws7["B7"] = "📊 품목별 현재고 vs 추천 발주 수량 요약 데이터"
    ws7["B7"].font = bold_font
    
    dash_table_headers = ["품목명", "현재고 수량", "추천 발주량", "소요 예산(원)"]
    for idx, h_text in enumerate(dash_table_headers, start=2):
        cell = ws7.cell(row=8, column=idx, value=h_text)
        cell.font = header_font
        cell.fill = primary_fill
        cell.alignment = align_center
        cell.border = thin_border

    for i in range(len(sample_items)):
        r = 9 + i
        r_src = 4 + i
        ws7.cell(row=r, column=2, value=f"='04_발주수량예측'!B{r_src}").font = data_font # 품목명
        ws7.cell(row=r, column=3, value=f"='04_발주수량예측'!F{r_src}").font = data_font # 현재고
        ws7.cell(row=r, column=4, value=f"='04_발주수량예측'!G{r_src}").font = bold_font # 발주량
        ws7.cell(row=r, column=5, value=f"='04_발주수량예측'!H{r_src}").font = data_font # 예산

        ws7.cell(row=r, column=2).border = thin_border
        ws7.cell(row=r, column=3).border = thin_border
        ws7.cell(row=r, column=4).border = thin_border
        ws7.cell(row=r, column=5).border = thin_border

        ws7.cell(row=r, column=3).number_format = "#,##0"
        ws7.cell(row=r, column=4).number_format = "#,##0"
        ws7.cell(row=r, column=5).number_format = "#,##0"

    # 차트 1: 묶은 세로 막대 차트 (현재고 vs 추천 발주량)
    bar_chart = BarChart()
    bar_chart.type = "col"
    bar_chart.style = 10
    bar_chart.title = "품목별 현재고 vs 추천 발주 수량 비교 (pcs)"
    bar_chart.y_axis.title = "수량 (pcs)"
    bar_chart.x_axis.title = "품목"
    bar_chart.width = 16
    bar_chart.height = 10

    data_ref = Reference(ws7, min_col=3, min_row=8, max_col=4, max_row=8 + len(sample_items))
    cats_ref = Reference(ws7, min_col=2, min_row=9, max_row=8 + len(sample_items))
    bar_chart.add_data(data_ref, titles_from_data=True)
    bar_chart.set_categories(cats_ref)
    ws7.add_chart(bar_chart, "G8")

    # 차트 2: 카테고리별 예산 비중 원형 차트 (카테고리 요약 데이터 구성)
    ws7["B18"] = "카테고리"
    ws7["C18"] = "발주 예산(원)"
    for c_idx, h in enumerate(["카테고리", "발주 예산(원)"], start=2):
        cell = ws7.cell(row=18, column=c_idx, value=h)
        cell.font = header_font
        cell.fill = secondary_fill
        cell.alignment = align_center
        cell.border = thin_border

    cat_summaries = [
        ("아우터", "=SUMIF('04_발주수량예측'!$C$4:$C$11, \"아우터\", '04_발주수량예측'!$H$4:$H$11)"),
        ("상의", "=SUMIF('04_발주수량예측'!$C$4:$C$11, \"상의\", '04_발주수량예측'!$H$4:$H$11)"),
        ("하의", "=SUMIF('04_발주수량예측'!$C$4:$C$11, \"하의\", '04_발주수량예측'!$H$4:$H$11)"),
        ("잡화", "=SUMIF('04_발주수량예측'!$C$4:$C$11, \"잡화\", '04_발주수량예측'!$H$4:$H$11)")
    ]
    for idx, (cat_name, cat_form) in enumerate(cat_summaries, start=19):
        ws7.cell(row=idx, column=2, value=cat_name).font = data_font
        ws7.cell(row=idx, column=2).alignment = align_center
        ws7.cell(row=idx, column=2).border = thin_border

        ws7.cell(row=idx, column=3, value=cat_form).font = bold_font
        ws7.cell(row=idx, column=3).alignment = align_right
        ws7.cell(row=idx, column=3).number_format = "#,##0"
        ws7.cell(row=idx, column=3).border = thin_border

    pie_chart = PieChart()
    pie_chart.title = "카테고리별 발주 소요 예산 비중"
    pie_chart.width = 14
    pie_chart.height = 9

    pie_data = Reference(ws7, min_col=3, min_row=18, max_row=22)
    pie_labels = Reference(ws7, min_col=2, min_row=19, max_row=22)
    pie_chart.add_data(pie_data, titles_from_data=True)
    pie_chart.set_categories(pie_labels)
    ws7.add_chart(pie_chart, "G22")

    ws7.column_dimensions["A"].width = 10
    ws7.column_dimensions["B"].width = 24
    ws7.column_dimensions["C"].width = 16
    ws7.column_dimensions["D"].width = 16
    ws7.column_dimensions["E"].width = 18
    ws7.column_dimensions["F"].width = 4
    for c in ["G", "H", "I", "J", "K", "L", "M", "N", "O"]:
        ws7.column_dimensions[c].width = 12

    wb.save("Sheet_Demo_MVP_v1.0.xlsx")
    print("Sheet_Demo_MVP_v1.0.xlsx updated with real Charts in 07_대시보드!")

if __name__ == "__main__":
    create_mvp_workbook()
