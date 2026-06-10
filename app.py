from __future__ import annotations

import io
import re
from collections import Counter
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st


APP_NAME = "업무보고 요약 도우미"
STATUS_OPTIONS = ["미진행", "진행중", "완료", "보류", "확인 필요"]

SAMPLE_MEMO = """김민수: 견적서 초안 작성 진행중, 금요일까지 공유
이서연: 고객 문의 답변 완료
박지훈: 재고 현황 확인 필요, 담당자 확인 필요
최유진: 다음 주 회의 자료 준비 미진행, 6월 14일까지
홍길동: 세금계산서 발행 보류, 승인 대기"""


def find_logo_file() -> Path | None:
    keywords = ("logo", "로고", "brand", "icon")
    image_exts = {".png", ".jpg", ".jpeg", ".webp"}
    for path in Path(".").rglob("*"):
        if not path.is_file() or path.suffix.lower() not in image_exts:
            continue
        lowered_name = path.name.lower()
        if any(keyword in lowered_name for keyword in keywords):
            return path
    return None


def load_local_text_sample() -> str:
    candidates = []
    for pattern in ("*.txt", "*.md"):
        candidates.extend(Path(".").rglob(pattern))

    for path in candidates:
        if path.name.lower() in {"readme.md", "requirements.txt"}:
            continue
        try:
            content = path.read_text(encoding="utf-8").strip()
        except UnicodeDecodeError:
            try:
                content = path.read_text(encoding="cp949").strip()
            except Exception:
                continue
        except Exception:
            continue
        if content:
            return content
    return SAMPLE_MEMO


def load_local_table_sample() -> pd.DataFrame:
    for path in list(Path(".").rglob("*.csv")) + list(Path(".").rglob("*.xlsx")) + list(Path(".").rglob("*.xls")):
        try:
            if path.suffix.lower() == ".csv":
                return pd.read_csv(path)
            return pd.read_excel(path)
        except Exception:
            continue
    return pd.DataFrame(
        [
            {"담당자": "김민수", "업무": "견적서 초안 작성", "상태": "진행중", "마감일": "금요일"},
            {"담당자": "이서연", "업무": "고객 문의 답변", "상태": "완료", "마감일": "오늘"},
            {"담당자": "박지훈", "업무": "재고 현황 확인", "상태": "확인 필요", "마감일": "확인 필요"},
            {"담당자": "최유진", "업무": "다음 주 회의 자료 준비", "상태": "미진행", "마감일": "6월 14일"},
            {"담당자": "홍길동", "업무": "세금계산서 발행", "상태": "보류", "마감일": "승인 대기"},
        ]
    )


def parse_uploaded_file(uploaded_file) -> tuple[str, pd.DataFrame | None]:
    if uploaded_file is None:
        return "", None

    name = uploaded_file.name.lower()
    try:
        if name.endswith(".csv"):
            df = pd.read_csv(uploaded_file)
            return df.to_csv(index=False), df
        if name.endswith((".xlsx", ".xls")):
            df = pd.read_excel(uploaded_file)
            return df.to_csv(index=False), df
        if name.endswith((".txt", ".md")):
            bytes_data = uploaded_file.read()
            try:
                return bytes_data.decode("utf-8"), None
            except UnicodeDecodeError:
                return bytes_data.decode("cp949"), None
    except Exception as exc:
        st.warning(f"파일을 읽지 못했습니다. 샘플 데이터로 계속 진행합니다. ({exc})")
    return "", None


def detect_status(text: str) -> str:
    lowered = text.lower()
    if any(word in lowered for word in ("완료", "끝", "마무리", "done")):
        return "완료"
    if any(word in lowered for word in ("진행중", "진행 중", "작업중", "처리중", "doing")):
        return "진행중"
    if any(word in lowered for word in ("보류", "대기", "hold")):
        return "보류"
    if any(word in lowered for word in ("미진행", "시작 전", "예정", "todo")):
        return "미진행"
    return "확인 필요"


def extract_owner(line: str) -> str:
    match = re.match(r"^\s*([가-힣A-Za-z0-9_ ]{2,12})\s*[:：,-]", line)
    if match:
        return match.group(1).strip()
    return "확인 필요"


def extract_due(line: str) -> str:
    patterns = [
        r"(\d{1,2}월\s*\d{1,2}일)",
        r"(\d{4}[-./]\d{1,2}[-./]\d{1,2})",
        r"(오늘|내일|이번 주|다음 주|금요일|목요일|수요일|화요일|월요일|주말)",
        r"(\d{1,2}일까지)",
    ]
    for pattern in patterns:
        match = re.search(pattern, line)
        if match:
            return match.group(1)
    return "확인 필요"


def clean_task(line: str, owner: str) -> str:
    task = line.strip("-• \t")
    if owner != "확인 필요":
        task = re.sub(rf"^\s*{re.escape(owner)}\s*[:：,-]\s*", "", task)
    for status in STATUS_OPTIONS:
        task = task.replace(status, "")
    task = re.sub(r"\s+", " ", task).strip(" ,.-")
    return task or "내용 확인 필요"


def parse_memo_to_tasks(memo: str) -> pd.DataFrame:
    rows = []
    for raw_line in memo.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        owner = extract_owner(line)
        status = detect_status(line)
        due = extract_due(line)
        task = clean_task(line, owner)
        rows.append({"담당자": owner, "업무": task, "상태": status, "마감일": due})

    if not rows:
        return pd.DataFrame(columns=["담당자", "업무", "상태", "마감일"])
    return pd.DataFrame(rows)


def normalize_table(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df

    columns = {str(col).strip(): col for col in df.columns}

    def first_matching(names: list[str]) -> str | None:
        for normalized, original in columns.items():
            if any(name in normalized for name in names):
                return original
        return None

    owner_col = first_matching(["담당", "이름", "작성자", "owner"])
    task_col = first_matching(["업무", "내용", "할일", "task", "일"])
    status_col = first_matching(["상태", "진행", "status"])
    due_col = first_matching(["마감", "기한", "일정", "due", "날짜"])

    normalized = pd.DataFrame()
    normalized["담당자"] = df[owner_col].fillna("확인 필요") if owner_col else "확인 필요"
    normalized["업무"] = df[task_col].fillna("내용 확인 필요") if task_col else df.astype(str).agg(" / ".join, axis=1)
    normalized["상태"] = df[status_col].fillna("확인 필요") if status_col else normalized["업무"].map(detect_status)
    normalized["마감일"] = df[due_col].fillna("확인 필요") if due_col else normalized["업무"].map(extract_due)
    return normalized.astype(str)


def build_report(tasks: pd.DataFrame) -> str:
    if tasks.empty:
        return "입력된 업무가 없습니다. 회의 메모나 업무 목록을 입력해 주세요."

    status_counts = Counter(tasks["상태"])
    owner_counts = Counter(tasks["담당자"])
    needs_check = tasks[
        (tasks["상태"].isin(["확인 필요", "미진행", "보류"]))
        | (tasks["담당자"] == "확인 필요")
        | (tasks["마감일"] == "확인 필요")
    ]

    lines = [
        f"# {APP_NAME} 결과",
        "",
        f"생성일: {date.today().isoformat()}",
        "",
        "## 1. 전체 요약",
        f"- 총 업무 수: {len(tasks)}건",
        f"- 완료: {status_counts.get('완료', 0)}건",
        f"- 진행중: {status_counts.get('진행중', 0)}건",
        f"- 미진행/보류/확인 필요: {status_counts.get('미진행', 0) + status_counts.get('보류', 0) + status_counts.get('확인 필요', 0)}건",
        "",
        "## 2. 담당자별 업무 수",
    ]
    for owner, count in owner_counts.items():
        lines.append(f"- {owner}: {count}건")

    lines.extend(["", "## 3. 할 일 목록"])
    for index, row in tasks.iterrows():
        lines.append(
            f"- [{row['상태']}] {row['업무']} / 담당자: {row['담당자']} / 마감일: {row['마감일']}"
        )

    lines.extend(["", "## 4. 확인 필요 사항"])
    if needs_check.empty:
        lines.append("- 현재 기준으로 별도 확인 필요 항목이 없습니다.")
    else:
        for _, row in needs_check.iterrows():
            lines.append(f"- {row['업무']} ({row['담당자']}, {row['상태']}, {row['마감일']})")

    lines.extend(
        [
            "",
            "## 5. 사람이 마지막으로 확인할 부분",
            "- 담당자 이름과 마감일이 실제와 맞는지 확인하세요.",
            "- 완료로 표시된 업무가 실제로 끝났는지 확인하세요.",
            "- 확인 필요 항목은 회의 후 바로 담당자에게 확인하세요.",
            "- 개인정보나 민감한 내용이 포함되어 있으면 공유 전에 삭제하세요.",
        ]
    )
    return "\n".join(lines)


def generate_result_basic(memo: str, uploaded_df: pd.DataFrame | None) -> tuple[pd.DataFrame, str]:
    if uploaded_df is not None and not uploaded_df.empty:
        tasks = normalize_table(uploaded_df)
    else:
        tasks = parse_memo_to_tasks(memo)
    report = build_report(tasks)
    return tasks, report


def convert_df_to_csv_bytes(df: pd.DataFrame) -> bytes:
    return df.to_csv(index=False).encode("utf-8-sig")


st.set_page_config(page_title=APP_NAME, page_icon="✅", layout="wide")

logo = find_logo_file()
if logo:
    st.image(str(logo), width=120)

st.title(APP_NAME)
st.caption("회의 메모나 업무 목록을 입력하면 할 일, 진행현황, 확인 필요 사항을 한눈에 정리합니다.")

with st.sidebar:
    st.header("사용 방법")
    st.write("1. 샘플을 불러오거나 메모를 직접 입력합니다.")
    st.write("2. 필요하면 CSV, Excel, TXT 파일을 올립니다.")
    st.write("3. 결과 생성 버튼을 누릅니다.")
    st.write("4. 결과를 복사하거나 다운로드합니다.")
    st.divider()
    st.info("외부 AI API 없이 규칙 기반으로 작동합니다.")

uploaded_file = st.file_uploader(
    "CSV, Excel, TXT 파일이 있으면 올려 주세요.",
    type=["csv", "xlsx", "xls", "txt", "md"],
)
uploaded_text, uploaded_df = parse_uploaded_file(uploaded_file)

if "memo" not in st.session_state:
    st.session_state.memo = uploaded_text or load_local_text_sample()

col_sample, col_clear = st.columns([1, 1])
with col_sample:
    if st.button("샘플 데이터 넣기", width="stretch"):
        st.session_state.memo = SAMPLE_MEMO
with col_clear:
    if st.button("입력 내용 비우기", width="stretch"):
        st.session_state.memo = ""

memo = st.text_area(
    "회의 메모 또는 업무 목록",
    key="memo",
    height=220,
    placeholder="예: 김민수: 견적서 초안 작성 진행중, 금요일까지 공유",
)

if uploaded_text and uploaded_df is None:
    st.success("업로드한 텍스트 파일 내용을 입력 자료로 사용할 수 있습니다.")
    if st.button("업로드한 텍스트를 입력창에 넣기"):
        st.session_state.memo = uploaded_text
        st.rerun()

if uploaded_df is not None:
    st.subheader("업로드 파일 미리보기")
    st.dataframe(uploaded_df.head(20), width="stretch")

if st.button("결과 생성", type="primary", width="stretch"):
    if not memo.strip() and uploaded_df is None:
        st.warning("회의 메모나 업무 목록을 입력하거나 파일을 업로드해 주세요.")
    else:
        tasks_df, report_text = generate_result_basic(memo, uploaded_df)
        st.session_state.tasks_df = tasks_df
        st.session_state.report_text = report_text

if "tasks_df" in st.session_state and "report_text" in st.session_state:
    tasks_df = st.session_state.tasks_df
    report_text = st.session_state.report_text

    st.subheader("진행현황표")
    st.dataframe(tasks_df, width="stretch")

    if not tasks_df.empty:
        status_summary = tasks_df["상태"].value_counts().rename_axis("상태").reset_index(name="건수")
        st.subheader("상태별 요약")
        st.bar_chart(status_summary, x="상태", y="건수")

    st.subheader("복사용 결과")
    st.text_area("결과 내용", report_text, height=360)

    col_txt, col_csv = st.columns(2)
    with col_txt:
        st.download_button(
            "TXT 결과 다운로드",
            data=report_text.encode("utf-8-sig"),
            file_name="업무보고_요약_결과.txt",
            mime="text/plain",
            width="stretch",
        )
    with col_csv:
        st.download_button(
            "CSV 진행현황표 다운로드",
            data=convert_df_to_csv_bytes(tasks_df),
            file_name="업무_진행현황표.csv",
            mime="text/csv",
            width="stretch",
        )
