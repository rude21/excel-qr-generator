"""엑셀 파일에서 URL 목록을 읽는 모듈."""

from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook


@dataclass(frozen=True)
class UrlEntry:
    """엑셀에서 읽은 URL 항목."""
    row_number: int
    label: str
    url: str


def read_urls_from_excel(file_path: str) -> tuple[list[UrlEntry], list[str]]:
    """엑셀 파일에서 URL 목록을 읽어 반환한다.

    A열 = 번호/라벨, B열 = URL 형식을 기대한다.
    A열이 비어있으면 행 번호를 라벨로 사용한다.

    Args:
        file_path: 엑셀 파일 경로

    Returns:
        (URL 항목 리스트, 경고 메시지 리스트) 튜플

    Raises:
        FileNotFoundError: 파일이 존재하지 않을 때
        ValueError: 지원하지 않는 파일 형식일 때
    """
    path = Path(file_path)

    if not path.exists():
        raise FileNotFoundError(f"파일을 찾을 수 없습니다: {file_path}")

    suffix = path.suffix.lower()
    if suffix == '.xls':
        raise ValueError(
            ".xls (Excel 97-2003) 형식은 지원하지 않습니다.\n"
            ".xlsx 형식으로 변환 후 다시 시도해주세요."
        )
    if suffix != '.xlsx':
        raise ValueError(f"지원하지 않는 파일 형식입니다: {suffix}\n.xlsx 파일을 선택해주세요.")

    entries: list[UrlEntry] = []
    warnings: list[str] = []
    max_rows = 10_000

    wb = None
    try:
        wb = load_workbook(filename=str(path), read_only=True, data_only=True)
        ws = wb.active

        if ws is None:
            raise ValueError("엑셀 파일에 시트가 없습니다.")

        seen_urls: set[str] = set()

        for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_col=2, values_only=True), start=1):
            if row_idx > max_rows:
                warnings.append(f"최대 {max_rows}행까지만 처리합니다.")
                break

            if len(row) < 2:
                continue

            label_cell, url_cell = row[0], row[1]

            # URL이 비어있으면 스킵
            if url_cell is None or str(url_cell).strip() == '':
                continue

            url = str(url_cell).strip()
            label = str(label_cell).strip() if label_cell is not None else str(row_idx)

            # 헤더 행 감지 (첫 번째 행이 "번호", "URL" 등이면 스킵)
            if row_idx == 1 and _is_header(label, url):
                continue

            # 중복 URL 경고
            if url in seen_urls:
                warnings.append(f"행 {row_idx}: 중복 URL - {url}")
            seen_urls.add(url)

            entries.append(UrlEntry(
                row_number=row_idx,
                label=label,
                url=url,
            ))

    except Exception as e:
        if isinstance(e, (FileNotFoundError, ValueError)):
            raise
        raise ValueError(f"엑셀 파일을 읽는 중 오류가 발생했습니다: {e}")
    finally:
        if wb is not None:
            wb.close()

    if not entries:
        warnings.append("엑셀 파일에서 URL을 찾을 수 없습니다.")

    return entries, warnings


def _is_header(label: str, url: str) -> bool:
    """첫 번째 행이 헤더인지 판별한다."""
    header_keywords = {'번호', '순번', 'no', 'num', 'number', '#', 'id', '순서'}
    url_keywords = {'url', '주소', 'address', 'link', '링크', '사이트', 'website'}

    label_lower = label.lower()
    url_lower = url.lower()

    return label_lower in header_keywords or url_lower in url_keywords
