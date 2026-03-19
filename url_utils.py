"""URL 유효성 검사 및 인코딩 유틸리티."""

import logging
from urllib.parse import urlparse, quote, unquote, urlunparse
import re

logger = logging.getLogger(__name__)


def is_valid_url(url: str) -> bool:
    """URL 형식이 유효한지 검사한다.

    Args:
        url: 검사할 URL 문자열

    Returns:
        유효하면 True, 아니면 False
    """
    if not url or not url.strip():
        return False

    url = url.strip()

    # scheme이 없으면 https:// 붙여서 검사
    if not re.match(r'^https?://', url, re.IGNORECASE):
        url = 'https://' + url

    try:
        parsed = urlparse(url)
        return bool(parsed.scheme and parsed.netloc)
    except Exception:
        return False


def normalize_url(url: str) -> str:
    """한글/UTF-8 URL을 QR 코드에 적합한 형태로 정규화한다.

    한글 도메인(IDN)과 한글 경로를 모두 처리한다.

    Args:
        url: 정규화할 URL 문자열

    Returns:
        정규화된 URL 문자열
    """
    url = url.strip()

    # scheme이 없으면 https:// 추가
    if not re.match(r'^https?://', url, re.IGNORECASE):
        url = 'https://' + url

    try:
        parsed = urlparse(url)

        # 한글 도메인 → punycode 변환 (IDN)
        hostname = parsed.hostname or ''
        try:
            encoded_host = hostname.encode('idna').decode('ascii')
        except (UnicodeError, UnicodeDecodeError):
            encoded_host = hostname

        # 포트 번호 유지
        if parsed.port:
            netloc = f"{encoded_host}:{parsed.port}"
        else:
            netloc = encoded_host

        # 경로 인코딩 (이미 인코딩된 부분은 유지)
        path = parsed.path
        decoded_path = unquote(path)
        encoded_path = quote(decoded_path, safe="/:@!$&'()*+,;-._~")

        # 쿼리 인코딩
        query = parsed.query
        if query:
            decoded_query = unquote(query)
            encoded_query = quote(decoded_query, safe="=&:@!$'()*+,;-._~")
        else:
            encoded_query = ''

        # fragment 인코딩
        fragment = parsed.fragment
        if fragment:
            decoded_fragment = unquote(fragment)
            encoded_fragment = quote(decoded_fragment, safe=":@!$&'()*+,;-._~")
        else:
            encoded_fragment = ''

        return urlunparse((
            parsed.scheme,
            netloc,
            encoded_path,
            parsed.params,
            encoded_query,
            encoded_fragment,
        ))
    except Exception as e:
        logger.warning("URL 정규화 실패 '%s': %s", url, e)
        return url
