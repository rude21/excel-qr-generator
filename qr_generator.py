"""QR 코드 이미지 생성 모듈."""

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Optional

import qrcode
from qrcode.constants import ERROR_CORRECT_H
from PIL import Image

from excel_reader import UrlEntry
from url_utils import normalize_url, is_valid_url

_WINDOWS_RESERVED = frozenset({
    'CON', 'PRN', 'AUX', 'NUL',
    *(f'COM{i}' for i in range(1, 10)),
    *(f'LPT{i}' for i in range(1, 10)),
})


@dataclass(frozen=True)
class GenerationResult:
    """QR 코드 생성 결과."""
    label: str
    url: str
    file_path: str
    success: bool
    error_message: str = ''


def generate_qr_image(
    url: str,
    output_path: str,
    size: int = 500,
) -> None:
    """단일 URL에 대한 QR 코드 이미지를 생성한다.

    Args:
        url: QR 코드에 인코딩할 URL
        output_path: 저장할 파일 경로
        size: 이미지 크기 (가로=세로, 기본 500px)

    Raises:
        ValueError: URL이 유효하지 않을 때
        IOError: 파일 저장에 실패할 때
    """
    normalized = normalize_url(url)

    qr = qrcode.QRCode(
        version=None,  # 자동 결정
        error_correction=ERROR_CORRECT_H,
        box_size=10,
        border=4,
    )
    qr.add_data(normalized)
    qr.make(fit=True)

    img = qr.make_image(fill_color='black', back_color='white')

    # 정확히 500x500으로 리사이즈
    if img.size != (size, size):
        pil_img = img.get_image()
        pil_img = pil_img.resize((size, size), Image.LANCZOS)
        pil_img.save(output_path, 'PNG')
    else:
        img.save(output_path)


def generate_qr_batch(
    entries: list[UrlEntry],
    output_dir: str,
    size: int = 500,
    progress_callback: Optional[Callable[[int, int], None]] = None,
) -> list[GenerationResult]:
    """여러 URL에 대한 QR 코드를 일괄 생성한다.

    Args:
        entries: UrlEntry 리스트
        output_dir: 출력 디렉토리 경로
        size: 이미지 크기 (기본 500px)
        progress_callback: 진행률 콜백 함수 (current, total) -> None

    Returns:
        GenerationResult 리스트
    """
    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)

    results: list[GenerationResult] = []
    total = len(entries)

    for idx, entry in enumerate(entries):
        # 파일명: QR_라벨_순번.png (파일명에 사용 불가능한 문자 제거)
        safe_label = _sanitize_filename(entry.label)
        filename = f"QR_{safe_label}_{idx + 1}.png"
        file_path = str(output_path / filename)

        if not is_valid_url(entry.url):
            results.append(GenerationResult(
                label=entry.label,
                url=entry.url,
                file_path=file_path,
                success=False,
                error_message=f"유효하지 않은 URL: {entry.url}",
            ))
        else:
            try:
                generate_qr_image(entry.url, file_path, size)
                results.append(GenerationResult(
                    label=entry.label,
                    url=entry.url,
                    file_path=file_path,
                    success=True,
                ))
            except Exception as e:
                results.append(GenerationResult(
                    label=entry.label,
                    url=entry.url,
                    file_path=file_path,
                    success=False,
                    error_message=str(e),
                ))

        if progress_callback:
            progress_callback(idx + 1, total)

    return results


def _sanitize_filename(name: str, max_length: int = 100) -> str:
    """파일명에 사용할 수 없는 문자를 제거한다."""
    sanitized = re.sub(r'[<>:"/\\|?*]', '_', name).strip('. ')
    if sanitized.upper() in _WINDOWS_RESERVED:
        sanitized = f"_{sanitized}"
    return sanitized[:max_length] if sanitized else 'unnamed'
