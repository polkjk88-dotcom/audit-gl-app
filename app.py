from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation
import io
import re
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import streamlit as st


@dataclass
class JournalEntry:
    row_num: int
    posting_date: str | None = None
    posting_dt: datetime | None = None
    voucher_no: str = ""
    account_name: str = ""
    counter_account: str = ""
    debit: Decimal = Decimal("0")
    credit: Decimal = Decimal("0")
    description: str = ""
    prepared_by: str = ""
    approved_by: str = ""
    flags: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    @property
    def net_amount(self) -> Decimal:
        return self.debit - self.credit

    @property
    def abs_amount(self) -> Decimal:
        return max(abs(self.debit), abs(self.credit))

    def flag(self, code: str, reason: str) -> None:
        if code not in self.flags:
            self.flags.append(code)
        self.notes.append(f"[{code}] {reason}")


@dataclass
class TrialBalanceRow:
    account_code: str
    account_name: str
    current_amt: Decimal
    prior_amt: Decimal
    diff_amt: Decimal = Decimal("0")
    diff_pct: Decimal | None = None
    flags: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    def flag(self, code: str, reason: str) -> None:
        if code not in self.flags:
            self.flags.append(code)
        self.notes.append(f"[{code}] {reason}")


def parse_dt(value: Any) -> tuple[str | None, datetime | None]:
    if value is None or str(value).strip() == "":
        return None, None
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d"), value

    raw = str(value).strip().replace(".", "-").replace("/", "-")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d", "%y-%m-%d"):
        try:
            dt = datetime.strptime(raw, fmt)
            return dt.strftime("%Y-%m-%d"), dt
        except ValueError:
            continue

    m8 = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", raw)
    if m8:
        dt = datetime.strptime(f"{m8.group(1)}-{m8.group(2)}-{m8.group(3)}", "%Y-%m-%d")
        return dt.strftime("%Y-%m-%d"), dt
    return None, None


def parse_dec(value: Any) -> Decimal:
    if value is None or str(value).strip() == "":
        return Decimal("0")
    if isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
        return Decimal(str(value))
    txt = str(value).strip().replace("원", "").replace(",", "").replace(" ", "")
    neg = False
    if txt.startswith("(") and txt.endswith(")"):
        neg = True
        txt = txt[1:-1]
    if txt.startswith("-"):
        neg = True
        txt = txt[1:]
    try:
        val = Decimal(txt)
        return -val if neg else val
    except InvalidOperation:
        return Decimal("0")


def is_month_end(dt: datetime) -> bool:
    return dt.day >= 28


def _find_col(headers: list[str], candidates: tuple[str, ...]) -> str | None:
    for cand in candidates:
        for h in headers:
            if cand in h:
                return h
    return None


def load_gl_from_file_obj(file_obj: Any) -> list[JournalEntry]:
    wb = load_workbook(file_obj, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    headers = [str(h).strip() if h is not None else f"col_{i}" for i, h in enumerate(rows[0])]
    col_date = _find_col(headers, ("전기일", "일자", "날짜", "회계일", "date"))
    col_voucher = _find_col(headers, ("전표", "번호", "voucher"))
    col_acct = _find_col(headers, ("계정과목", "계정명", "계정", "account"))
    col_counter = _find_col(headers, ("상대계정", "상대", "counter"))
    col_debit = _find_col(headers, ("차변", "debit"))
    col_credit = _find_col(headers, ("대변", "credit"))
    col_desc = _find_col(headers, ("적요", "내용", "설명", "desc"))
    col_prep = _find_col(headers, ("작성자", "기안자", "입력자", "prepared"))
    col_appr = _find_col(headers, ("승인자", "결재자", "approved"))

    entries: list[JournalEntry] = []
    for idx, r in enumerate(rows[1:], start=2):
        row_map = {headers[i]: r[i] if i < len(r) else None for i in range(len(headers))}
        first_cell = str(r[0] or "").strip() if r else ""
        if not any(v is not None and str(v).strip() != "" for v in r):
            continue
        if any(kw in first_cell for kw in ("합계", "소계", "총계")):
            continue

        d_str, dt_obj = parse_dt(row_map.get(col_date) if col_date else None)
        entries.append(
            JournalEntry(
                row_num=idx,
                posting_date=d_str,
                posting_dt=dt_obj,
                voucher_no=str(row_map.get(col_voucher) or f"ROW-{idx}").strip(),
                account_name=str(row_map.get(col_acct) or "미분류계정").strip(),
                counter_account=str(row_map.get(col_counter) or "").strip(),
                debit=parse_dec(row_map.get(col_debit) if col_debit else 0),
                credit=parse_dec(row_map.get(col_credit) if col_credit else 0),
                description=str(row_map.get(col_desc) or "").strip(),
                prepared_by=str(row_map.get(col_prep) or "").strip(),
                approved_by=str(row_map.get(col_appr) or "").strip(),
            )
        )
    return entries


def load_tb_from_file_obj(file_obj: Any) -> list[TrialBalanceRow]:
    wb = load_workbook(file_obj, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    headers = [str(h).strip() if h is not None else f"col_{i}" for i, h in enumerate(rows[0])]
    col_code = _find_col(headers, ("계정코드", "코드", "code"))
    col_name = _find_col(headers, ("계정과목", "계정명", "계정", "account"))
    col_curr = _find_col(headers, ("당기금액", "당기잔액", "당기", "current"))
    col_prior = _find_col(headers, ("전기금액", "전기잔액", "전기", "prior", "prev"))

    tb_rows: list[TrialBalanceRow] = []
    for r in rows[1:]:
        if not r or not any(v is not None and str(v).strip() != "" for v in r):
            continue
        row_map = {headers[i]: r[i] if i < len(r) else None for i in range(len(headers))}
        acct_name = str(row_map.get(col_name) or "").strip()
        if not acct_name or any(kw in acct_name for kw in ("합계", "소계", "총계")):
            continue

        tb_rows.append(
            TrialBalanceRow(
                account_code=str(row_map.get(col_code) or "").strip(),
                account_name=acct_name,
                current_amt=parse_dec(row_map.get(col_curr) if col_curr else 0),
                prior_amt=parse_dec(row_map.get(col_prior) if col_prior else 0),
            )
        )
    return tb_rows


def build_sample_entries() -> list[JournalEntry]:
    raw_items = [
        (2, "2026-11-03 10:15:00", "V-001", "보통예금", "매출채권", "15000000", "0", "거래처 대금 회수", "김민수", "이부장"),
        (3, "2026-11-07 14:20:00", "V-002", "여비교통비", "보통예금", "125000", "0", "출장 교통비", "김민수", "이부장"),
        (4, "2026-11-08 23:45:00", "V-003", "가지급금", "현금", "9999000", "0", "심야 현금 지급", "박준호", "박준호"),
        (5, "2026-12-30 22:10:00", "V-004", "대손상각비", "대손충당금", "32000000", "0", "기말 대손충당금 추가 설정", "박준호", "이부장"),
        (6, "2026-12-31 18:05:00", "V-005", "퇴직급여충당부채", "퇴직급여", "0", "18500000", "기말 충당부채 환입 조정", "최지현", "최지현"),
        (7, "2026-12-31 20:30:00", "V-006", "특수관계자대여금", "보통예금", "45000000", "0", "특수관계사 단기 자금 대여", "박준호", "이부장"),
        (8, "2026-12-31 21:00:00", "V-007", "재고자산평가손실", "재고자산평가충당금", "12000000", "0", "연말 재고 평가손실 계상", "김민수", "이부장"),
    ]
    result: list[JournalEntry] = []
    for row_num, d_raw, v_no, acct, counter, dr, cr, desc, prep, appr in raw_items:
        d_str, dt_obj = parse_dt(d_raw)
        result.append(
            JournalEntry(
                row_num=row_num,
                posting_date=d_str,
                posting_dt=dt_obj,
                voucher_no=v_no,
                account_name=acct,
                counter_account=counter,
                debit=parse_dec(dr),
                credit=parse_dec(cr),
                description=desc,
                prepared_by=prep,
                approved_by=appr,
            )
        )
    return result


def build_sample_tb() -> list[TrialBalanceRow]:
    sample = [
        ("103", "보통예금", Decimal("240000000"), Decimal("195000000")),
        ("108", "매출채권", Decimal("185000000"), Decimal("120000000")),
        ("114", "특수관계자대여금", Decimal("45000000"), Decimal("0")),
        ("153", "재고자산", Decimal("98000000"), Decimal("102000000")),
        ("251", "퇴직급여충당부채", Decimal("31500000"), Decimal("50000000")),
        ("812", "여비교통비", Decimal("14500000"), Decimal("13800000")),
        ("825", "대손상각비", Decimal("32000000"), Decimal("8500000")),
    ]
    return [
        TrialBalanceRow(account_code=c, account_name=n, current_amt=cur, prior_amt=pri)
        for c, n, cur, pri in sample
    ]


def run_audit_checks(
    entries: list[JournalEntry],
    high_amount_threshold: Decimal = Decimal("20000000"),
    fiscal_year_end_month: int = 12,
) -> list[JournalEntry]:
    high_risk_accounts = ("가지급금", "가수금", "단기대여금", "특수관계자", "미수금", "선급금", "현금")
    reserve_accounts = ("충당금", "충당부채", "대손상각", "평가손실", "감액손실", "퇴직급여충당")
    related_party_keywords = ("특수관계", "계열사", "자회사", "모회사", "지배기업", "종속기업", "임원", "주주")
    closing_keywords = ("결산", "마감", "수정", "환입", "평가", "충당", "이연", "발생", "미지급", "선수")
    non_routine_keywords = ("소송", "배상", "합의", "자산매각", "처분손실", "처분이익", "손상차손", "자문료", "컨설팅")

    acct_totals: dict[str, Decimal] = defaultdict(Decimal)
    acct_counts: Counter[str] = Counter()
    reserve_month_end_counts: Counter[str] = Counter()

    for e in entries:
        acct_totals[e.account_name] += e.abs_amount
        acct_counts[e.account_name] += 1
        if e.posting_dt and is_month_end(e.posting_dt) and any(rk in e.account_name for rk in reserve_accounts):
            reserve_month_end_counts[e.account_name] += 1

    dup_counter: Counter[tuple[str | None, str, Decimal]] = Counter(
        (e.posting_date, e.account_name, e.abs_amount) for e in entries if e.abs_amount > 0
    )

    for e in entries:
        combined_text = f"{e.account_name} {e.counter_account} {e.description}"

        if e.posting_dt is not None:
            if e.posting_dt.weekday() >= 5:
                e.flag("WEEKEND_POSTING", f"주말({e.posting_date}) 전표 전기")
            if e.posting_dt.hour >= 22 or e.posting_dt.hour < 6:
                e.flag("OFF_HOURS", f"심야 시간({e.posting_dt.strftime('%H:%M')}) 전표 입력")

        if e.prepared_by and e.approved_by and e.prepared_by == e.approved_by:
            e.flag("SAME_MAKER_APPROVER", f"작성자와 승인자 동일({e.prepared_by})")

        if e.debit < 0 or e.credit < 0:
            e.flag("NEGATIVE_AMOUNT", f"음수 금액 존재(차변:{e.debit}, 대변:{e.credit})")
        if e.debit > 0 and e.credit > 0:
            e.flag("BOTH_DR_CR", "차변·대변 동시 기입 전표")

        if any(hr in e.account_name for hr in high_risk_accounts):
            e.flag("HIGH_RISK_ACCOUNT", f"고위험 계정({e.account_name}) 거래")
        if e.abs_amount >= high_amount_threshold:
            e.flag("LARGE_AMOUNT", f"고액 거래({e.abs_amount:,}원 >= {high_amount_threshold:,}원)")

        amt_str = str(int(abs(e.abs_amount)))
        if len(amt_str) >= 4 and re.search(r"(\d)\1{2,}", amt_str):
            e.flag("REPEATED_DIGITS", f"반복 숫자 패턴 금액({e.abs_amount:,}원)")
        if dup_counter[(e.posting_date, e.account_name, e.abs_amount)] >= 2:
            e.flag("DUPLICATE_CANDIDATE", "동일 일자·계정·금액 복수 건 발생")

        if acct_counts[e.account_name] <= 2 and acct_totals[e.account_name] >= high_amount_threshold:
            e.flag("RARE_HIGH_ACCT", f"단발/소수 건수 계정 고액 집계({acct_totals[e.account_name]:,}원)")

        if e.posting_dt is not None:
            is_fye_month = e.posting_dt.month == fiscal_year_end_month
            if is_fye_month and is_month_end(e.posting_dt):
                e.flag("FYE_CLOSING_WINDOW", f"결산월({fiscal_year_end_month}월) 마감 구간({e.posting_date}) 전표")
            elif is_month_end(e.posting_dt) and any(ck in e.description for ck in closing_keywords):
                e.flag("MONTH_END_ADJUSTMENT", f"월말({e.posting_date}) 결산·조정성 적요({e.description})")

        if any(rk in combined_text for rk in reserve_accounts):
            if "환입" in e.description or e.net_amount < 0:
                e.flag("RESERVE_REVERSAL", f"충당금·평가 관련 환입 또는 역방향 금액({e.description})")
            if e.posting_dt is not None and e.posting_dt.month == fiscal_year_end_month and is_month_end(e.posting_dt):
                e.flag("FYE_RESERVE_BOOKING", f"결산월 마감일 충당·평가 계정 계상({e.account_name})")
            if reserve_month_end_counts[e.account_name] == 1 and e.abs_amount >= high_amount_threshold * Decimal("0.5"):
                e.flag("LUMP_SUM_RESERVE", f"월말 단발성 충당·평가 계상({e.abs_amount:,}원)")

        if any(rp in combined_text for rp in related_party_keywords):
            e.flag("RELATED_PARTY_TX", f"특수관계자·임직원 관련 거래 의심({combined_text})")
        if any(nk in combined_text for nk in non_routine_keywords):
            e.flag("NON_ROUTINE_TX", f"비경상·추정·분쟁 관련 키워드({e.description})")

    return entries


def compare_trial_balance(
    tb_rows: list[TrialBalanceRow],
    abs_threshold: Decimal = Decimal("20000000"),
    pct_threshold: Decimal = Decimal("30.0"),
) -> list[TrialBalanceRow]:
    for row in tb_rows:
        row.diff_amt = row.current_amt - row.prior_amt
        if row.prior_amt != 0:
            row.diff_pct = ((row.diff_amt / abs(row.prior_amt)) * Decimal("100")).quantize(Decimal("0.1"))
        else:
            row.diff_pct = None

        if abs(row.diff_amt) >= abs_threshold:
            row.flag("TB_SURGE_ABS", f"전기 대비 증감액 기준 초과({row.diff_amt:+,}원)")
        if row.diff_pct is not None and abs(row.diff_pct) >= pct_threshold:
            row.flag("TB_SURGE_PCT", f"전기 대비 증감률 기준 초과({row.diff_pct:+}%)")
        elif row.prior_amt == 0 and row.current_amt != 0:
            row.flag("TB_NEW_ACCT", f"전기 0원 → 당기 신규 발생({row.current_amt:+,}원)")
        elif row.prior_amt != 0 and row.current_amt == 0:
            row.flag("TB_ZEROED_ACCT", f"전기 {row.prior_amt:+,}원 → 당기 잔액 0원 소멸")
    return tb_rows


def build_account_summary_rows(entries: list[JournalEntry], tb_rows: list[TrialBalanceRow]) -> list[list[Any]]:
    tb_by_acct = {r.account_name: r for r in tb_rows}
    gl_total_cnt: Counter[str] = Counter()
    gl_dr_sum: dict[str, Decimal] = defaultdict(Decimal)
    gl_cr_sum: dict[str, Decimal] = defaultdict(Decimal)
    gl_flag_cnt: Counter[str] = Counter()
    gl_flag_dr: dict[str, Decimal] = defaultdict(Decimal)
    gl_flag_cr: dict[str, Decimal] = defaultdict(Decimal)
    gl_flag_codes: dict[str, Counter[str]] = defaultdict(Counter)

    for e in entries:
        acct = e.account_name
        gl_total_cnt[acct] += 1
        gl_dr_sum[acct] += e.debit
        gl_cr_sum[acct] += e.credit
        if e.flags:
            gl_flag_cnt[acct] += 1
            gl_flag_dr[acct] += e.debit
            gl_flag_cr[acct] += e.credit
            for code in e.flags:
                gl_flag_codes[acct][code] += 1

    all_accounts: list[str] = []
    seen: set[str] = set()
    for r in tb_rows:
        if r.account_name not in seen:
            seen.add(r.account_name)
            all_accounts.append(r.account_name)
    for e in entries:
        if e.account_name not in seen:
            seen.add(e.account_name)
            all_accounts.append(e.account_name)

    summary_rows: list[list[Any]] = []
    for acct in all_accounts:
        tb = tb_by_acct.get(acct)
        tb_flags = ", ".join(tb.flags) if tb and tb.flags else ""
        has_tb_surge = bool(tb and tb.flags)
        has_gl_flag = gl_flag_cnt[acct] > 0

        if has_tb_surge and has_gl_flag:
            priority_label = "우선검토(TB급변+GL이상)"
        elif has_tb_surge:
            priority_label = "시산표급변확인"
        elif has_gl_flag:
            priority_label = "원장이상확인"
        else:
            priority_label = "정상"

        summary_rows.append([
            priority_label,
            tb.account_code if tb else "",
            acct,
            float(tb.prior_amt) if tb else 0.0,
            float(tb.current_amt) if tb else 0.0,
            float(tb.diff_amt) if tb else 0.0,
            float(tb.diff_pct) if (tb and tb.diff_pct is not None) else ("신규/N/A" if tb else "TB미포함"),
            tb_flags,
            gl_total_cnt[acct],
            float(gl_dr_sum[acct]),
            float(gl_cr_sum[acct]),
            gl_flag_cnt[acct],
            float(gl_flag_dr[acct]),
            float(gl_flag_cr[acct]),
            ", ".join(f"{k}({v})" for k, v in gl_flag_codes[acct].most_common()),
        ])

    rank = {"우선검토(TB급변+GL이상)": 0, "시산표급변확인": 1, "원장이상확인": 2, "정상": 3}
    summary_rows.sort(key=lambda r: (rank.get(r[0], 9), -abs(float(r[5]))))
    return summary_rows


def _style_sheet(ws: Any, currency_cols: set[int] | None = None, percent_cols: set[int] | None = None) -> None:
    currency_cols = currency_cols or set()
    percent_cols = percent_cols or set()
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    ws.freeze_panes = "A2"

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_idx in range(2, ws.max_row + 1):
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if col_idx in currency_cols and isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0;-#,##0;0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx in percent_cols and isinstance(cell.value, (int, float)):
                cell.number_format = "+0.0;-0.0;0.0"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            sum(1.8 if ord(ch) > 127 else 1.0 for ch in str(ws.cell(row=r, column=col_idx).value or ""))
            for r in range(1, ws.max_row + 1)
        )
        ws.column_dimensions[col_letter].width = min(max(max_len + 3.5, 10.0), 50.0)


def export_audit_report_bytes(entries: list[JournalEntry], tb_rows: list[TrialBalanceRow]) -> bytes:
    wb = Workbook()
    ws_acct = wb.active
    ws_acct.title = "계정별종합검토"
    ws_acct.append([
        "검토우선순위", "계정코드", "계정과목",
        "전기금액", "당기금액", "증감액", "증감률(%)", "시산표급변플래그",
        "원장총전표수", "원장차변합계", "원장대변합계",
        "이상전표수", "이상전표차변합계", "이상전표대변합계", "원장이상플래그내역",
    ])
    for row in build_account_summary_rows(entries, tb_rows):
        ws_acct.append(row)
    _style_sheet(ws_acct, currency_cols={4, 5, 6, 10, 11, 13, 14}, percent_cols={7})

    ws_flag = wb.create_sheet(title="이상거래발췌")
    headers_all = [
        "원본행", "전기일", "전표번호", "계정과목", "상대계정",
        "차변", "대변", "적요", "작성자", "승인자", "이상플래그", "검토메모",
    ]
    ws_flag.append(headers_all)
    for e in entries:
        if e.flags:
            ws_flag.append([
                e.row_num, e.posting_date or "", e.voucher_no, e.account_name, e.counter_account,
                float(e.debit), float(e.credit), e.description, e.prepared_by, e.approved_by,
                ", ".join(e.flags), " | ".join(e.notes),
            ])
    _style_sheet(ws_flag, currency_cols={6, 7})

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def main() -> None:
    st.set_page_config(page_title="회계감사 GL·TB 점검", layout="wide")
    st.title("회계감사 원장(GL)·시산표(TB) 이상 점검")
    st.caption("엑셀 파일을 올리거나 기본 샘플로 바로 실행해 이상 거래·급변 계정을 확인해 보세요.")

    with st.sidebar:
        st.header("1. 엑셀 파일 선택")
        gl_file = st.file_uploader("원장(GL) 엑셀 (.xlsx)", type=["xlsx", "xlsm"])
        tb_file = st.file_uploader("시산표(TB) 엑셀 (.xlsx, 선택)", type=["xlsx", "xlsm"])

        st.header("2. 기준값 설정")
        abs_th = Decimal(str(st.number_input("시산표 급변 금액 기준(원)", value=20000000, step=5000000)))
        pct_th = Decimal(str(st.number_input("시산표 급변 증감률(%)", value=30.0, step=5.0)))
        high_amt = Decimal(str(st.number_input("원장 고액 거래 기준(원)", value=20000000, step=5000000)))
        fye_month = int(st.selectbox("결산월", options=list(range(1, 13)), index=11))

        run_btn = st.button("점검 실행", type="primary", use_container_width=True)

    if run_btn or "audited_done" not in st.session_state:
        entries = load_gl_from_file_obj(gl_file) if gl_file is not None else build_sample_entries()
        tb_rows = load_tb_from_file_obj(tb_file) if tb_file is not None else build_sample_tb()
        base_name = gl_file.name.rsplit(".", 1)[0] if gl_file is not None else "샘플원장"

        audited = run_audit_checks(entries, high_amount_threshold=high_amt, fiscal_year_end_month=fye_month)
        compared_tb = compare_trial_balance(tb_rows, abs_threshold=abs_th, pct_threshold=pct_th)
        summary_rows = build_account_summary_rows(audited, compared_tb)
        report_bytes = export_audit_report_bytes(audited, compared_tb)

        st.session_state["audited_done"] = True
        st.session_state["audited"] = audited
        st.session_state["summary_rows"] = summary_rows
        st.session_state["report_bytes"] = report_bytes
        st.session_state["report_name"] = f"{base_name}_감사검토리포트.xlsx"

    audited = st.session_state["audited"]
    summary_rows = st.session_state["summary_rows"]

    c1, c2, c3 = st.columns(3)
    c1.metric("전체 전표", f"{len(audited):,}건")
    c2.metric("이상 플래그 전표", f"{sum(1 for e in audited if e.flags):,}건")
    c3.metric("우선/급변 확인 계정", f"{sum(1 for r in summary_rows if r[0] != '정상'):,}개")

    st.download_button(
        label="엑셀 리포트(.xlsx) 다운로드",
        data=st.session_state["report_bytes"],
        file_name=st.session_state["report_name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    summary_headers = [
        "검토우선순위", "계정코드", "계정과목",
        "전기금액", "당기금액", "증감액", "증감률(%)", "시산표급변플래그",
        "원장총전표수", "원장차변합계", "원장대변합계",
        "이상전표수", "이상전표차변합계", "이상전표대변합계", "원장이상플래그내역",
    ]
    st.subheader("계정별 종합 검토")
    st.dataframe([dict(zip(summary_headers, row)) for row in summary_rows], use_container_width=True, hide_index=True)

    st.subheader("이상 거래 발췌")
    flagged_list = [
        {
            "원본행": e.row_num, "전기일": e.posting_date or "", "전표번호": e.voucher_no,
            "계정과목": e.account_name, "상대계정": e.counter_account,
            "차변": float(e.debit), "대변": float(e.credit), "적요": e.description,
            "작성자": e.prepared_by, "승인자": e.approved_by,
            "이상플래그": ", ".join(e.flags), "검토메모": " | ".join(e.notes),
        }
        for e in audited if e.flags
    ]
    st.dataframe(flagged_list, use_container_width=True, hide_index=True)


if __name__ == "__main__":
    main()
