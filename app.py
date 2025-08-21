import io
import re
import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Alignment, Border, Side, Font, PatternFill
from openpyxl.utils import get_column_letter
from docx import Document
import streamlit as st

st.set_page_config(page_title="사후정산 웹 자동화", layout="wide")
st.title("📄 사후정산 업로드 자동화 (웹버전)")

st.sidebar.header("모드 선택")
mode = st.sidebar.radio(
    "Choose a mode",
    [
        "A) 검정보고서/사진보고서 DOCX → 엑셀 변환",
        "B) 완성본 엑셀(_완성본.xlsx) → 데이터 추출/합본"
    ],
)

# =============== 공용 유틸 ===============

def parse_c11_japan_korea(val: str):
    """
    C11 셀에서 'xxxx ,japan/xxxx, korea' 패턴을 파싱해서 (japan, korea) 반환
    """
    if val is None:
        return None, None, None
    s = str(val)
    m = re.search(r"\s*([^\s,\/]+)[\s,]+japan\s*\/\s*([^\s,\/]+)[\s,]+korea", s, flags=re.IGNORECASE)
    if m:
        return m.group(1).strip(), m.group(2).strip(), None
    return None, None, s  # raw 반환

def make_xlsx_download(df: pd.DataFrame, filename: str, sheet_name: str = "Sheet1"):
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    bio.seek(0)
    st.download_button(
        "📥 결과 엑셀 다운로드",
        data=bio,
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# =============== 모드 A: DOCX → 엑셀 ===============

if mode.startswith("A)"):
    st.subheader("A) 검정보고서/사진보고서 DOCX → 엑셀 변환")
    st.caption("*.docx만 지원합니다. *.doc는 업로드 전에 Word에서 '다른 이름으로 저장'으로 docx로 변환해주세요.")

    files = st.file_uploader("DOCX 파일 여러 개 업로드", type=["docx"], accept_multiple_files=True)

    if files:
        rows = []
        for f in files:
            try:
                doc = Document(f)
            except Exception as e:
                st.error(f"{f.name}: 파일 열기 실패 - {e}")
                continue

            # 표 1과 3에서 key-value 추출 (기존 로직과 유사)
            def clean_value(val1, val2):
                if 'quantity on b/l' in val1.lower():
                    num = re.search(r"[\d,]+", val2.replace(",", ""))
                    if num:
                        try:
                            q = int(float(num.group().replace(",", "")))
                            val2 = f"{q:,d}"
                        except:
                            pass
                if 'arrival date' in val1.lower():
                    m = re.search(r"([A-Za-z]+ \d{1,2}, \d{4})", val2)
                    if m:
                        try:
                            dt = datetime.datetime.strptime(m.group(1), "%B %d, %Y")
                            val2 = dt.strftime("%Y-%m-%d")
                        except:
                            pass
                return val2

            extracted = []
            # 테이블 1
            if len(doc.tables) >= 1:
                t1 = doc.tables[0]
                for r in t1.rows:
                    cells = r.cells
                    if len(cells) >= 3 and cells[0].text.strip():
                        k = cells[0].text.strip()
                        v = clean_value(k, cells[2].text.strip())
                        extracted.append((k, v))
            # 테이블 3
            if len(doc.tables) >= 3:
                t3 = doc.tables[2]
                for r in t3.rows:
                    cells = r.cells
                    if len(cells) >= 3 and cells[0].text.strip():
                        k = cells[0].text.strip()
                        v = clean_value(k, cells[2].text.strip())
                        extracted.append((k, v))

            # 발행일 추출 (문서 말미에서)
            def extract_issued_date_from_docx(document: Document):
                for para in document.paragraphs[::-1]:
                    txt = para.text.strip()
                    m = re.search(r"Issued this (\d{1,2})(?:st|nd|rd|th)? day of ([A-Za-z]+),\s*(\d{4})", txt, re.IGNORECASE)
                    if m:
                        day = int(m.group(1))
                        month = m.group(2).strip().lower().capitalize()
                        year = int(m.group(3))
                        try:
                            month_number = datetime.datetime.strptime(month, "%B").month
                            return f"{year:04d}-{month_number:02d}-{day:02d}"
                        except:
                            return ""
                return ""

            issued = extract_issued_date_from_docx(doc)
            # 행 구성
            if extracted:
                v1 = [k for k, _ in extracted]
                v2 = [v for _, v in extracted]
                issued_col = [issued] + [""] * (len(v1) - 1)
                for i in range(len(v1)):
                    rows.append({
                        "파일명": f.name,
                        "발행일": issued_col[i],
                        "값1": v1[i],
                        "값2": v2[i],
                    })

        if rows:
            df = pd.DataFrame(rows)
            st.success(f"총 {len(files)}개 파일 처리 완료, {len(df)}행 추출")
            st.dataframe(df.head(100), use_container_width=True)
            make_xlsx_download(df, f"docx_extracted_{datetime.datetime.now():%Y%m%d_%H%M}.xlsx", "DocxData")
        else:
            st.warning("추출된 데이터가 없습니다. 문서 테이블 구조를 확인해주세요.")

# =============== 모드 B: 완성본 엑셀 → 추출/합본 ===============

if mode.startswith("B)"):
    st.subheader("B) 완성본 엑셀(_완성본.xlsx) 추출/합본")
    st.caption("각 폴더에서 생성된 **…_완성본.xlsx** 파일들을 여러 개 업로드하면, 기본정보 + (판매)FINAL_ACCOUNT의 주요 값들을 합쳐서 한 번에 다운로드합니다.")

    files = st.file_uploader("완성본 엑셀 파일 업로드 (여러 개 가능)", type=["xlsx"], accept_multiple_files=True)

    if files:
        out_rows = []
        for f in files:
            try:
                wb = openpyxl.load_workbook(f, data_only=True)
            except Exception as e:
                st.error(f"{f.name}: 엑셀 열기 실패 - {e}")
                continue

            # 기본정보
            if "기본정보" not in wb.sheetnames:
                st.warning(f"{f.name}: '기본정보' 시트 없음 → 건너뜀")
                continue
            wsi = wb["기본정보"]

            # 기본정보 셀들
            cell_get = lambda addr: (wsi[addr].value if addr in wsi else None)
            C3  = wsi["C3"].value
            C6  = wsi["C6"].value
            C7  = wsi["C7"].value
            C8  = wsi["C8"].value
            C13 = wsi["C13"].value
            C14 = wsi["C14"].value
            C11 = wsi["C11"].value
            C12 = wsi["C12"].value
            C15 = wsi["C15"].value

            c11_jp, c11_kr, c11_raw = parse_c11_japan_korea(C11)

            # (판매)FINAL_ACCOUNT
            sheet_name = "(판매)FINAL_ACCOUNT"
            E24_E41_vals = [None]*18
            E42 = None
            E45 = None
            if sheet_name in wb.sheetnames:
                wsfa = wb[sheet_name]
                # E24~E41
                e_vals = []
                for r in range(24, 42):
                    e_vals.append(wsfa[f"E{r}"].value)
                E24_E41_vals = e_vals
                E42 = wsfa["E42"].value
                E45 = wsfa["E45"].value
            else:
                st.warning(f"{f.name}: '{sheet_name}' 시트 없음 → 해당 부분은 빈 값 처리")

            # 한 행으로 합치기
            row = {
                "파일명": f.name,
                "C3": C3, "C6": C6, "C7": C7, "C8": C8,
                "C13": C13, "C14": C14,
                "C11_japan": c11_jp, "C11_korea": c11_kr, "C11_raw": c11_raw,
                "C12": C12, "C15": C15,
                "E42": E42, "E45": E45,
            }
            # E24~E41 18개
            for i, r in enumerate(range(24, 42)):
                row[f"E{r}"] = E24_E41_vals[i]
            out_rows.append(row)

        if out_rows:
            out_df = pd.DataFrame(out_rows)
            # 보기 편한 컬럼 순서
            cols = [
                "파일명", "C3","C6","C7","C8","C13","C14",
                "C11_japan","C11_korea","C11_raw","C12","C15","E42","E45"
            ] + [f"E{r}" for r in range(24,42)]
            out_df = out_df.reindex(columns=cols)

            st.success(f"총 {len(files)}개 파일 처리 완료, {len(out_df)}행")
            st.dataframe(out_df.head(100), use_container_width=True)

            # 간단 스타일로 엑셀 꾸며서 내려주기
            bio = io.BytesIO()
            wb_out = openpyxl.Workbook()
            ws_out = wb_out.active
            ws_out.title = "Extracted"

            ws_out.append(out_df.columns.tolist())
            for _, r in out_df.iterrows():
                ws_out.append([r.get(c) for c in out_df.columns])

            align = Alignment(horizontal="center", vertical="center")
            border = Border(left=Side(style='thin'), right=Side(style='thin'),
                            top=Side(style='thin'), bottom=Side(style='thin'))
            header_font = Font(bold=True, color="FFFFFF")
            header_fill = PatternFill("solid", fgColor="3C78D8")

            for cell in ws_out[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = align
                cell.border = border
            for row in ws_out.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = align
                    cell.border = border

            # 열 너비 자동(대략)
            for j, col in enumerate(out_df.columns, start=1):
                width = max(10, min(50, int(max(len(str(col)), out_df[col].astype(str).map(len, na_action='ignore').max() if not out_df[col].empty else 10) * 1.2)))
                ws_out.column_dimensions[get_column_letter(j)].width = width

            wb_out.save(bio)
            bio.seek(0)
            st.download_button(
                "📥 합본 엑셀 다운로드",
                data=bio,
                file_name=f"final_extract_{datetime.datetime.now():%Y%m%d_%H%M}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        else:
            st.warning("추출된 행이 없습니다. 업로드한 파일의 시트/셀 구성을 확인해주세요.")
