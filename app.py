from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation
import io
import math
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
    vendor_name: str = ""
    account_no: str = ""
    debit: Decimal = Decimal("0")
    credit: Decimal = Decimal("0")
    description: str = ""
    prepared_by: str = ""
    approved_by: str = ""
    flags: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    risk_score: int = 0
    risk_grade: str = "낮음"
    group_id: str = ""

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


def _extract_vendor_from_text(desc: str, acct: str, counter: str) -> str:
    m = re.search(r"\(([^()]{2,25})\)", desc)
    if m:
        return m.group(1).strip()
    m_bracket = re.search(r"\[([^\[\]]{2,25})\]", desc)
    if m_bracket:
        return m_bracket.group(1).strip()
    for kw in ("특수관계", "계열사", "자회사", "모회사"):
        if kw in f"{acct} {counter} {desc}":
            return f"{kw}거래처"
    return "미지정거래처"


def _extract_bank_acct(desc: str, acct: str, counter: str, raw_acct_no: str) -> str:
    if raw_acct_no.strip():
        return raw_acct_no.strip()
    combined = f"{acct} {counter} {desc}"
    m_num = re.search(r"(\d{2,6}-\d{2,6}-\d{2,8})", combined)
    if m_num:
        return m_num.group(1)
    for b in ("국민", "신한", "우리", "하나", "기업", "농협", "SC", "카카오뱅크", "토스뱅크"):
        if b in combined:
            return f"{b}계좌"
    if any(k in combined for k in ("보통예금", "당좌예금", "현금", "단기금융")):
        return f"{acct or counter or '현금성'}계좌"
    return ""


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
    col_vendor = _find_col(headers, ("거래처", "vendor", "partner", "고객"))
    col_acct_no = _find_col(headers, ("계좌", "bank"))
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
        acct_name = str(row_map.get(col_acct) or "미분류계정").strip()
        counter_acct = str(row_map.get(col_counter) or "").strip()
        desc = str(row_map.get(col_desc) or "").strip()
        raw_vendor = str(row_map.get(col_vendor) or "").strip()
        vendor = raw_vendor or _extract_vendor_from_text(desc, acct_name, counter_acct)
        raw_bank = str(row_map.get(col_acct_no) or "").strip()
        bank_acct = _extract_bank_acct(desc, acct_name, counter_acct, raw_bank)

        entries.append(
            JournalEntry(
                row_num=idx,
                posting_date=d_str,
                posting_dt=dt_obj,
                voucher_no=str(row_map.get(col_voucher) or f"ROW-{idx}").strip(),
                account_name=acct_name,
                counter_account=counter_acct,
                vendor_name=vendor,
                account_no=bank_acct,
                debit=parse_dec(row_map.get(col_debit) if col_debit else 0),
                credit=parse_dec(row_map.get(col_credit) if col_credit else 0),
                description=desc,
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
        (2, "2026-11-03 10:15:00", "V-001", "보통예금", "매출채권", "대한정밀(주)", "국민 110-204-881201", "15000000", "0", "거래처 대금 회수 (대한정밀(주))", "김민수", "이부장"),
        (3, "2026-11-07 14:20:00", "V-002", "여비교통비", "보통예금", "KTX/출장", "국민 110-204-881201", "125000", "0", "출장 교통비 정산", "김민수", "이부장"),
        (4, "2026-11-08 23:45:00", "V-003", "가지급금", "현금", "박준호(임원)", "", "9999000", "0", "심야 현금 가지급 (박준호)", "박준호", "박준호"),
        (5, "2026-11-10 09:30:00", "V-003R", "가지급금", "현금", "박준호(임원)", "", "0", "9999000", "심야 현금 가지급 취소·역분개 (박준호)", "박준호", "이부장"),
        (6, "2026-12-30 22:10:00", "V-004", "대손상각비", "대손충당금", "한빛상사", "", "32000000", "0", "기말 대손충당금 추가 설정 (한빛상사)", "박준호", "이부장"),
        (7, "2026-12-31 18:05:00", "V-005", "퇴직급여충당부채", "퇴직급여", "사내충당", "", "0", "18500000", "기말 충당부채 환입 조정", "최지현", "최지현"),
        (8, "2026-12-31 20:30:00", "V-006", "특수관계자대여금", "보통예금", "에이치텍(특수관계)", "신한 140-009-552190", "45000000", "0", "특수관계사 단기 자금 대여 (에이치텍)", "박준호", "이부장"),
        (9, "2026-12-31 21:00:00", "V-007", "재고자산평가손실", "재고자산평가충당금", "내부재고", "", "12000000", "0", "연말 재고 평가손실 계상", "김민수", "이부장"),
        (10, "2026-12-31 21:15:00", "V-008", "보통예금", "단기금융상품", "내부자금이체", "신한 140-009-552190", "45000000", "0", "계좌 간 자금 이동 (신한→국민 연계)", "박준호", "이부장"),
    ]
    result: list[JournalEntry] = []
    for row_num, d_raw, v_no, acct, counter, vendor, bank, dr, cr, desc, prep, appr in raw_items:
        d_str, dt_obj = parse_dt(d_raw)
        result.append(
            JournalEntry(
                row_num=row_num,
                posting_date=d_str,
                posting_dt=dt_obj,
                voucher_no=v_no,
                account_name=acct,
                counter_account=counter,
                vendor_name=vendor,
                account_no=bank,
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


def _mean_std_float(vals: list[float]) -> tuple[float, float]:
    if not vals:
        return 0.0, 0.0
    m = sum(vals) / len(vals)
    if len(vals) < 2:
        return m, 0.0
    var = sum((x - m) ** 2 for x in vals) / (len(vals) - 1)
    return m, math.sqrt(var)


def run_audit_checks(
    entries: list[JournalEntry],
    high_amount_threshold: Decimal = Decimal("20000000"),
    fiscal_year_end_month: int = 12,
    z_threshold: float = 1.8,
) -> list[JournalEntry]:
    high_risk_accounts = ("가지급금", "가수금", "단기대여금", "특수관계자", "미수금", "선급금", "현금")
    reserve_accounts = ("충당금", "충당부채", "대손상각", "평가손실", "감액손실", "퇴직급여충당")
    related_party_keywords = ("특수관계", "계열사", "자회사", "모회사", "지배기업", "종속기업", "임원", "주주")
    closing_keywords = ("결산", "마감", "수정", "환입", "평가", "충당", "이연", "발생", "미지급", "선수")
    non_routine_keywords = ("소송", "배상", "합의", "자산매각", "처분손실", "처분이익", "손상차손", "자문료", "컨설팅")
    reversal_keywords = ("취소", "역분개", "정정", "환입", "반제", "상계")

    acct_totals: dict[str, Decimal] = defaultdict(Decimal)
    acct_counts: Counter[str] = Counter()
    reserve_month_end_counts: Counter[str] = Counter()
    acct_amounts: dict[str, list[float]] = defaultdict(list)

    for e in entries:
        acct_totals[e.account_name] += e.abs_amount
        acct_counts[e.account_name] += 1
        if e.abs_amount > 0:
            acct_amounts[e.account_name].append(float(e.abs_amount))
        if e.posting_dt and is_month_end(e.posting_dt) and any(rk in e.account_name for rk in reserve_accounts):
            reserve_month_end_counts[e.account_name] += 1

    dup_counter: Counter[tuple[str | None, str, Decimal]] = Counter(
        (e.posting_date, e.account_name, e.abs_amount) for e in entries if e.abs_amount > 0
    )

    # 2단계: 취소·역분개 쌍 탐지(동일 계정/금액/거래처 + 반대 차/대변 또는 역분개 적요)
    matched_rev_indices: set[int] = set()
    for i, e1 in enumerate(entries):
        if e1.abs_amount <= 0:
            continue
        for j, e2 in enumerate(entries):
            if i == j or e2.abs_amount <= 0:
                continue
            opposite_side = (e1.debit > 0 and e2.credit > 0) or (e1.credit > 0 and e2.debit > 0)
            same_key = (e1.account_name == e2.account_name) and (e1.abs_amount == e2.abs_amount)
            has_rev_kw = any(rk in f"{e1.description} {e2.description}" for rk in reversal_keywords)
            if opposite_side and same_key and (has_rev_kw or i < j):
                e1.flag("REVERSAL_PAIR", f"역분개/상계 의심 쌍(연계 행:{e2.row_num}, 전표:{e2.voucher_no})")
                matched_rev_indices.add(i)
                break

    for e in entries:
        combined_text = f"{e.account_name} {e.counter_account} {e.vendor_name} {e.description}"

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

        # 3단계: 통계적 이상치 탐지(계정별 평균/표준편차 기반 Z-score 및 평균 대비 배수)
        vals = acct_amounts.get(e.account_name, [])
        mean_v, std_v = _mean_std_float(vals)
        cur_v = float(e.abs_amount)
        if len(vals) >= 3 and std_v > 0:
            z_score = (cur_v - mean_v) / std_v
            if abs(z_score) >= z_threshold:
                e.flag("STAT_OUTLIER_Z", f"계정 평균 대비 통계 이상치(Z={z_score:+.2f}, 평균 {mean_v:,.0f}원)")
        elif mean_v > 0 and cur_v >= mean_v * 2.5 and cur_v >= float(high_amount_threshold) * 0.5:
            e.flag("PATTERN_SURGE", f"계정 기준선 대비 급증({cur_v / mean_v:.1f}배, 기준 {mean_v:,.0f}원)")

    # 위험점수 산출 및 의심 거래 자동 그룹화
    severity_weights = {
        "SAME_MAKER_APPROVER": 25,
        "NEGATIVE_AMOUNT": 25,
        "RELATED_PARTY_TX": 25,
        "FYE_RESERVE_BOOKING": 20,
        "REVERSAL_PAIR": 18,
        "HIGH_RISK_ACCOUNT": 18,
        "LARGE_AMOUNT": 15,
        "FYE_CLOSING_WINDOW": 15,
        "OFF_HOURS": 12,
        "WEEKEND_POSTING": 10,
        "STAT_OUTLIER_Z": 15,
        "PATTERN_SURGE": 15,
        "DUPLICATE_CANDIDATE": 15,
        "NON_ROUTINE_TX": 12,
    }
    group_counter: Counter[str] = Counter()
    for e in entries:
        score = sum(severity_weights.get(code, 8) for code in e.flags)
        e.risk_score = min(score, 100)
        if e.risk_score >= 50:
            e.risk_grade = "높음"
        elif e.risk_score >= 25:
            e.risk_grade = "보통"
        else:
            e.risk_grade = "낮음"

        if e.flags:
            month_tag = e.posting_date[:7] if e.posting_date else "일자미상"
            key_actor = e.vendor_name if e.vendor_name and e.vendor_name != "미지정거래처" else (e.prepared_by or e.account_name)
            e.group_id = f"GRP-{month_tag}-{key_actor}"
            group_counter[e.group_id] += 1
        else:
            e.group_id = ""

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


def build_monthly_summary_rows(entries: list[JournalEntry]) -> list[dict[str, Any]]:
    by_month: dict[str, dict[str, Any]] = defaultdict(
        lambda: {"건수": 0, "차변합계": 0.0, "대변합계": 0.0, "이상건수": 0, "최고위험점수": 0}
    )
    for e in entries:
        m = e.posting_date[:7] if e.posting_date else "일자미상"
        d = by_month[m]
        d["건수"] += 1
        d["차변합계"] += float(e.debit)
        d["대변합계"] += float(e.credit)
        if e.flags:
            d["이상건수"] += 1
        if e.risk_score > d["최고위험점수"]:
            d["최고위험점수"] = e.risk_score

    return [
        {
            "월": m,
            "총전표수": v["건수"],
            "이상전표수": v["이상건수"],
            "차변합계": v["차변합계"],
            "대변합계": v["대변합계"],
            "순액(차-대)": v["차변합계"] - v["대변합계"],
            "최고위험점수": v["최고위험점수"],
        }
        for m, v in sorted(by_month.items())
    ]


def build_vendor_flow_rows(entries: list[JournalEntry]) -> list[dict[str, Any]]:
    stats: dict[str, dict[str, Any]] = defaultdict(
        lambda: {"건수": 0, "차변": 0.0, "대변": 0.0, "이상건수": 0, "최대점수": 0, "계정목록": set()}
    )
    for e in entries:
        v = e.vendor_name or "미지정거래처"
        s = stats[v]
        s["건수"] += 1
        s["차변"] += float(e.debit)
        s["대변"] += float(e.credit)
        if e.flags:
            s["이상건수"] += 1
        if e.risk_score > s["최대점수"]:
            s["최대점수"] = e.risk_score
        s["계정목록"].add(e.account_name)

    rows = []
    for v, s in stats.items():
        gross = s["차변"] + s["대변"]
        vendor_risk = min(100, s["최대점수"] + (10 if s["이상건수"] >= 2 else 0))
        rows.append({
            "거래처": v,
            "전표수": s["건수"],
            "이상건수": s["이상건수"],
            "차변합계": s["차변"],
            "대변합계": s["대변"],
            "순이동액(차-대)": s["차변"] - s["대변"],
            "총거래규모": gross,
            "위험점수": vendor_risk,
            "관련계정": ", ".join(sorted(s["계정목록"])),
        })
    rows.sort(key=lambda r: (-r["위험점수"], -r["총거래규모"]))
    return rows


def build_employee_flow_rows(entries: list[JournalEntry]) -> list[dict[str, Any]]:
    stats: dict[str, dict[str, Any]] = defaultdict(
        lambda: {"작성건수": 0, "승인건수": 0, "동일결재건수": 0, "금액합계": 0.0, "이상건수": 0, "최대점수": 0}
    )
    for e in entries:
        prep = e.prepared_by or "미기재"
        appr = e.approved_by or "미기재"
        stats[prep]["작성건수"] += 1
        stats[prep]["금액합계"] += float(e.abs_amount)
        if e.flags:
            stats[prep]["이상건수"] += 1
        if e.risk_score > stats[prep]["최대점수"]:
            stats[prep]["최대점수"] = e.risk_score

        if appr != "미기재":
            stats[appr]["승인건수"] += 1
        if e.prepared_by and e.approved_by and e.prepared_by == e.approved_by:
            stats[prep]["동일결재건수"] += 1

    rows = []
    for emp, s in stats.items():
        emp_risk = min(100, s["최대점수"] + s["동일결재건수"] * 15)
        rows.append({
            "임직원": emp,
            "작성전표수": s["작성건수"],
            "승인전표수": s["승인건수"],
            "작성=승인건수": s["동일결재건수"],
            "이상전표수": s["이상건수"],
            "거래규모합계": s["금액합계"],
            "위험점수": emp_risk,
        })
    rows.sort(key=lambda r: (-r["위험점수"], -r["거래규모합계"]))
    return rows


def build_account_transfer_rows(entries: list[JournalEntry]) -> list[dict[str, Any]]:
    edges: dict[tuple[str, str, str], dict[str, Any]] = defaultdict(
        lambda: {"건수": 0, "금액합계": 0.0, "이상건수": 0}
    )
    for e in entries:
        src = e.account_no or e.account_name
        dst = e.counter_account or "미지정상대계정"
        key = (src, dst, e.vendor_name)
        edges[key]["건수"] += 1
        edges[key]["금액합계"] += float(e.abs_amount)
        if e.flags:
            edges[key]["이상건수"] += 1

    rows = [
        {
            "출발계좌/계정": src,
            "도착상대계정": dst,
            "연계거래처": vendor,
            "이동건수": v["건수"],
            "이상건수": v["이상건수"],
            "자금규모": v["금액합계"],
        }
        for (src, dst, vendor), v in edges.items()
    ]
    rows.sort(key=lambda r: (-r["이상건수"], -r["자금규모"]))
    return rows


def build_group_summary_rows(entries: list[JournalEntry]) -> list[dict[str, Any]]:
    groups: dict[str, dict[str, Any]] = defaultdict(
        lambda: {"건수": 0, "금액합계": 0.0, "최대점수": 0, "플래그": Counter(), "전표번호": []}
    )
    for e in entries:
        if not e.group_id:
            continue
        g = groups[e.group_id]
        g["건수"] += 1
        g["금액합계"] += float(e.abs_amount)
        if e.risk_score > g["최대점수"]:
            g["최대점수"] = e.risk_score
        g["전표번호"].append(e.voucher_no)
        for code in e.flags:
            g["플래그"][code] += 1

    rows = [
        {
            "의심그룹ID": gid,
            "전표수": g["건수"],
            "최대위험점수": g["최대점수"],
            "관련금액합계": g["금액합계"],
            "주요플래그": ", ".join(f"{k}({v})" for k, v in g["플래그"].most_common()),
            "대상전표": ", ".join(g["전표번호"][:8]),
        }
        for gid, g in groups.items()
    ]
    rows.sort(key=lambda r: (-r["최대위험점수"], -r["관련금액합계"]))
    return rows


def generate_investigation_draft(
    entries: list[JournalEntry],
    group_rows: list[dict[str, Any]],
    selected_group_id: str | None = None,
) -> str:
    flagged = [e for e in entries if e.flags]
    if selected_group_id:
        target_entries = [e for e in flagged if e.group_id == selected_group_id]
        title_scope = f"선택 그룹({selected_group_id})"
    else:
        target_entries = flagged
        title_scope = "전체 의심 거래 그룹"

    total_amt = sum(float(e.abs_amount) for e in target_entries)
    max_score = max((e.risk_score for e in target_entries), default=0)
    flag_freq = Counter(code for e in target_entries for code in e.flags)

    lines = [
        f"# 회계감사 이상거래 조사보고서 초안 — {title_scope}",
        "",
        "## 1. 조사 개요 및 위험 요약",
        f"- 검토 대상 의심 전표 수: **{len(target_entries)}건**",
        f"- 관련 거래 금액 합계: **{total_amt:,.0f}원**",
        f"- 최고 위험점수: **{max_score} / 100점**",
        f"- 의심 그룹 수: **{len(group_rows)}개**",
        "",
        "## 2. 주요 탐지 징후(규칙 + 통계 이상치)",
    ]
    if flag_freq:
        for code, cnt in flag_freq.most_common():
            lines.append(f"- `{code}`: {cnt}건 탐지")
    else:
        lines.append("- 특이 플래그가 탐지되지 않았습니다.")

    lines.extend(["", "## 3. 자금 흐름 및 주요 의심 전표 내역"])
    for e in sorted(target_entries, key=lambda x: (-x.risk_score, -float(x.abs_amount)))[:15]:
        flow_txt = f"{e.account_name} → {e.counter_account or '미지정'}"
        if e.account_no:
            flow_txt += f" ({e.account_no})"
        lines.append(
            f"- **[{e.voucher_no}]** {e.posting_date or '-'} | {flow_txt} | 거래처: {e.vendor_name} | "
            f"차변 {float(e.debit):,.0f}원 / 대변 {float(e.credit):,.0f}원 | 위험점수 {e.risk_score}점 | "
            f"적요: {e.description} | 사유: {', '.join(e.notes[:2])}"
        )

    lines.extend([
        "",
        "## 4. 현장 확인 및 증빙 요청 사항(초안)",
        "- 고위험 계정·특수관계자·기말 결산 조정 전표의 내부 품의서, 계약서, 세금계산서 및 실제 입출금 증빙 대사",
        "- 작성자·승인자 동일(직무분리 미흡) 및 심야·주말 전기 전표의 업무 필요성 소명 청취",
        "- 취소·역분개 쌍 및 계좌 간 이동 자금의 실질 귀속처와 자금 회수 여부 확인",
    ])
    return "\n".join(lines)


def build_account_summary_rows(entries: list[JournalEntry], tb_rows: list[TrialBalanceRow]) -> list[list[Any]]:
    tb_by_acct = {r.account_name: r for r in tb_rows}
    gl_total_cnt: Counter[str] = Counter()
    gl_dr_sum: dict[str, Decimal] = defaultdict(Decimal)
    gl_cr_sum: dict[str, Decimal] = defaultdict(Decimal)
    gl_flag_cnt: Counter[str] = Counter()
    gl_flag_dr: dict[str, Decimal] = defaultdict(Decimal)
    gl_flag_cr: dict[str, Decimal] = defaultdict(Decimal)
    gl_flag_codes: dict[str, Counter[str]] = defaultdict(Counter)
    acct_max_risk: Counter[str] = Counter()

    for e in entries:
        acct = e.account_name
        gl_total_cnt[acct] += 1
        gl_dr_sum[acct] += e.debit
        gl_cr_sum[acct] += e.credit
        if e.risk_score > acct_max_risk[acct]:
            acct_max_risk[acct] = e.risk_score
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
            acct_max_risk[acct],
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
    summary_rows.sort(key=lambda r: (rank.get(r[0], 9), -int(r[3]), -abs(float(r[6]))))
    return summary_rows


def _style_sheet(
    ws: Any,
    currency_cols: set[int] | None = None,
    percent_cols: set[int] | None = None,
    highlight_row_fn: Any = None,
    high_priority_row_fn: Any = None,
) -> None:
    currency_cols = currency_cols or set()
    percent_cols = percent_cols or set()
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="맑은 고딕", size=10, color="111111")
    warn_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    alert_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    alert_font = Font(name="맑은 고딕", size=10, bold=True, color="9C0006")
    ws.freeze_panes = "A2"

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_idx in range(2, ws.max_row + 1):
        r_fill = None
        r_font = body_font
        if high_priority_row_fn and high_priority_row_fn(row_idx):
            r_fill = alert_fill
            r_font = alert_font
        elif highlight_row_fn and highlight_row_fn(row_idx):
            r_fill = warn_fill

        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = r_font
            if r_fill is not None:
                cell.fill = r_fill
            if col_idx in currency_cols and isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0;-#,##0;0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx in percent_cols and isinstance(cell.value, (int, float)):
                cell.number_format = "+0.0;-0.0;0.0"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0.0
        for r in range(1, ws.max_row + 1):
            val = ws.cell(row=r, column=col_idx).value
            if val is None:
                continue
            if col_idx in currency_cols and isinstance(val, (int, float)):
                disp = f"{val:,.0f}"
            elif col_idx in percent_cols and isinstance(val, (int, float)):
                disp = f"{val:+.1f}"
            else:
                disp = str(val)
            w_len = sum(1.8 if ord(ch) > 127 else 1.0 for ch in disp)
            if w_len > max_len:
                max_len = w_len
        ws.column_dimensions[col_letter].width = min(max(max_len + 3.5, 10.0), 55.0)


def export_audit_report_bytes(entries: list[JournalEntry], tb_rows: list[TrialBalanceRow]) -> bytes:
    wb = Workbook()

    ws_acct = wb.active
    ws_acct.title = "계정별종합검토"
    ws_acct.append([
        "검토우선순위", "계정코드", "계정과목", "최고위험점수",
        "전기금액", "당기금액", "증감액", "증감률(%)", "시산표급변플래그",
        "원장총전표수", "원장차변합계", "원장대변합계",
        "이상전표수", "이상전표차변합계", "이상전표대변합계", "원장이상플래그내역",
    ])
    for row in build_account_summary_rows(entries, tb_rows):
        ws_acct.append(row)
    _style_sheet(
        ws_acct,
        currency_cols={5, 6, 7, 11, 12, 14, 15},
        percent_cols={8},
        high_priority_row_fn=lambda r: str(ws_acct.cell(row=r, column=1).value or "").startswith("우선검토"),
        highlight_row_fn=lambda r: str(ws_acct.cell(row=r, column=1).value or "") != "정상",
    )

    ws_flag = wb.create_sheet(title="이상거래발췌")
    ws_flag.append([
        "원본행", "전기일", "전표번호", "위험점수", "위험등급", "의심그룹",
        "계정과목", "상대계정", "거래처", "계좌", "차변", "대변",
        "적요", "작성자", "승인자", "이상플래그", "검토메모",
    ])
    for e in entries:
        if e.flags:
            ws_flag.append([
                e.row_num, e.posting_date or "", e.voucher_no, e.risk_score, e.risk_grade, e.group_id,
                e.account_name, e.counter_account, e.vendor_name, e.account_no,
                float(e.debit), float(e.credit), e.description, e.prepared_by, e.approved_by,
                ", ".join(e.flags), " | ".join(e.notes),
            ])
    _style_sheet(
        ws_flag,
        currency_cols={11, 12},
        high_priority_row_fn=lambda r: (ws_flag.cell(row=r, column=4).value or 0) >= 50,
        highlight_row_fn=lambda r: (ws_flag.cell(row=r, column=4).value or 0) >= 25,
    )

    ws_flow = wb.create_sheet(title="자금흐름분석")
    ws_flow.append(["출발계좌/계정", "도착상대계정", "연계거래처", "이동건수", "이상건수", "자금규모"])
    for r in build_account_transfer_rows(entries):
        ws_flow.append([r["출발계좌/계정"], r["도착상대계정"], r["연계거래처"], r["이동건수"], r["이상건수"], r["자금규모"]])
    _style_sheet(
        ws_flow,
        currency_cols={6},
        high_priority_row_fn=lambda r: (ws_flow.cell(row=r, column=5).value or 0) >= 1,
    )

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def main() -> None:
    st.set_page_config(page_title="회계감사 GL·TB 지능형 점검", layout="wide")
    st.title("회계감사 원장(GL)·시산표(TB) 지능형 이상 점검")
    st.caption("1단계(계정·월별·엑셀보고서) · 2단계(거래처·임직원·계좌·역분개·네트워크) · 3단계(통계이상치·위험점수·그룹화·조사초안)")

    with st.sidebar:
        st.header("1. 엑셀 파일 선택")
        gl_file = st.file_uploader("원장(GL) 엑셀 (.xlsx)", type=["xlsx", "xlsm"])
        tb_file = st.file_uploader("시산표(TB) 엑셀 (.xlsx, 선택)", type=["xlsx", "xlsm"])

        st.header("2. 규칙·통계 기준값")
        abs_th = Decimal(str(st.number_input("시산표 급변 금액 기준(원)", value=20000000, step=5000000)))
        pct_th = Decimal(str(st.number_input("시산표 급변 증감률(%)", value=30.0, step=5.0)))
        high_amt = Decimal(str(st.number_input("원장 고액 거래 기준(원)", value=20000000, step=5000000)))
        z_th = float(st.number_input("통계 이상치 Z-score 기준", value=1.8, step=0.2, min_value=0.5))
        fye_month = int(st.selectbox("결산월", options=list(range(1, 13)), index=11))

        run_btn = st.button("통합 점검 실행", type="primary", use_container_width=True)

    if run_btn or "audited_done" not in st.session_state:
        entries = load_gl_from_file_obj(gl_file) if gl_file is not None else build_sample_entries()
        tb_rows = load_tb_from_file_obj(tb_file) if tb_file is not None else build_sample_tb()
        base_name = gl_file.name.rsplit(".", 1)[0] if gl_file is not None else "샘플원장"

        audited = run_audit_checks(
            entries,
            high_amount_threshold=high_amt,
            fiscal_year_end_month=fye_month,
            z_threshold=z_th,
        )
        compared_tb = compare_trial_balance(tb_rows, abs_threshold=abs_th, pct_threshold=pct_th)
        summary_rows = build_account_summary_rows(audited, compared_tb)
        report_bytes = export_audit_report_bytes(audited, compared_tb)

        st.session_state["audited_done"] = True
        st.session_state["audited"] = audited
        st.session_state["summary_rows"] = summary_rows
        st.session_state["report_bytes"] = report_bytes
        st.session_state["report_name"] = f"{base_name}_감사검토리포트.xlsx"

    audited: list[JournalEntry] = st.session_state["audited"]
    summary_rows = st.session_state["summary_rows"]
    flagged_entries = [e for e in audited if e.flags]
    group_rows = build_group_summary_rows(audited)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("전체 원장 전표", f"{len(audited):,}건")
    c2.metric("이상 플래그 전표", f"{len(flagged_entries):,}건")
    c3.metric("고위험(50점↑) 전표", f"{sum(1 for e in flagged_entries if e.risk_score >= 50):,}건")
    c4.metric("의심 거래 그룹", f"{len(group_rows):,}개")

    st.download_button(
        label="통합 엑셀 리포트(.xlsx) 다운로드",
        data=st.session_state["report_bytes"],
        file_name=st.session_state["report_name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    t1, t2, t3, t4, t5 = st.tabs([
        "1단계: 계정·월별 검토",
        "2단계: 거래처·임직원 흐름",
        "2단계: 계좌·역분개·네트워크",
        "3단계: 위험점수·의심그룹",
        "3단계: 조사보고서 초안",
    ])

    with t1:
        st.subheader("계정별 종합 검토")
        summary_headers = [
            "검토우선순위", "계정코드", "계정과목", "최고위험점수",
            "전기금액", "당기금액", "증감액", "증감률(%)", "시산표급변플래그",
            "원장총전표수", "원장차변합계", "원장대변합계",
            "이상전표수", "이상전표차변합계", "이상전표대변합계", "원장이상플래그내역",
        ]
        st.dataframe([dict(zip(summary_headers, row)) for row in summary_rows], use_container_width=True, hide_index=True)

        st.subheader("월별 추이 및 이상 집계")
        st.dataframe(build_monthly_summary_rows(audited), use_container_width=True, hide_index=True)

    with t2:
        st.subheader("거래처별 입출금 및 위험 분석")
        st.dataframe(build_vendor_flow_rows(audited), use_container_width=True, hide_index=True)

        st.subheader("임직원 관련 거래 및 결재 추적")
        st.dataframe(build_employee_flow_rows(audited), use_container_width=True, hide_index=True)

    with t3:
        st.subheader("계좌·상대계정 간 자금 이동 및 네트워크 흐름")
        transfer_rows = build_account_transfer_rows(audited)
        st.dataframe(transfer_rows, use_container_width=True, hide_index=True)

        if transfer_rows:
            st.markdown("**자금 이동 경로 요약(출발 → 도착 [거래처] : 금액)**")
            for tr in transfer_rows:
                badge = "🔴 이상연계" if tr["이상건수"] > 0 else "⚪ 일반"
                st.write(
                    f"- {badge} `{tr['출발계좌/계정']}` ──▶ `{tr['도착상대계정']}` "
                    f"[{tr['연계거래처']}] : **{tr['자금규모']:,.0f}원** ({tr['이동건수']}건, 이상 {tr['이상건수']}건)"
                )

        st.subheader("취소·역분개 추적 전표")
        rev_rows = [
            {
                "원본행": e.row_num, "전기일": e.posting_date or "", "전표번호": e.voucher_no,
                "계정과목": e.account_name, "거래처": e.vendor_name,
                "차변": float(e.debit), "대변": float(e.credit),
                "적요": e.description, "검토메모": " | ".join(n for n in e.notes if "REVERSAL_PAIR" in n or "환입" in n),
            }
            for e in audited if "REVERSAL_PAIR" in e.flags or "RESERVE_REVERSAL" in e.flags
        ]
        st.dataframe(rev_rows, use_container_width=True, hide_index=True)

    with t4:
        st.subheader("의심 거래 자동 그룹화")
        st.dataframe(group_rows, use_container_width=True, hide_index=True)

        st.subheader("이상 거래 발췌(위험점수·통계 이상치 반영)")
        grade_filter = st.multiselect("위험등급 필터", options=["높음", "보통", "낮음"], default=["높음", "보통", "낮음"])
        detail_rows = [
            {
                "원본행": e.row_num, "전기일": e.posting_date or "", "전표번호": e.voucher_no,
                "위험점수": e.risk_score, "위험등급": e.risk_grade, "의심그룹": e.group_id,
                "계정과목": e.account_name, "상대계정": e.counter_account,
                "거래처": e.vendor_name, "계좌": e.account_no,
                "차변": float(e.debit), "대변": float(e.credit),
                "적요": e.description, "작성자": e.prepared_by, "승인자": e.approved_by,
                "이상플래그": ", ".join(e.flags), "검토메모": " | ".join(e.notes),
            }
            for e in flagged_entries if e.risk_grade in grade_filter
        ]
        st.dataframe(detail_rows, use_container_width=True, hide_index=True)

    with t5:
        st.subheader("조사보고서 초안 자동 작성")
        group_options = ["전체 의심 거래"] + [g["의심그룹ID"] for g in group_rows]
        chosen = st.selectbox("보고서 생성 범위 선택", options=group_options)
        selected_gid = None if chosen == "전체 의심 거래" else chosen
        draft_md = generate_investigation_draft(audited, group_rows, selected_group_id=selected_gid)

        st.download_button(
            label="조사보고서 초안(.md) 다운로드",
            data=draft_md.encode("utf-8"),
            file_name=f"{st.session_state['report_name'].replace('.xlsx', '')}_조사보고서초안.md",
            mime="text/markdown",
        )
        st.markdown(draft_md)


if __name__ == "__main__":
    main()
