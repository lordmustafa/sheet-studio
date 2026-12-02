"""Smart Microsoft Excel link resolver and downloader.

Supports:
- OneDrive Personal links (1drv.ms, onedrive.live.com)
- SharePoint & OneDrive for Business links (*.sharepoint.com)
- Microsoft Graph API authenticated downloads (private Excel Online files)
- Direct .xlsx / .xlsm / .xls / .csv URLs
- Google Sheets links (auto-exported as .xlsx)
"""

from __future__ import annotations

import asyncio
import base64
import ipaddress
import os
import re
import socket
from dataclasses import dataclass
from typing import Optional
from urllib.parse import parse_qs, unquote, urlencode, urlparse, urlunparse

import httpx

MAX_DOWNLOAD_BYTES = 50 * 1024 * 1024  # 50 MB
# Set SHEETSTUDIO_ALLOW_PRIVATE_URLS=1 to allow fetching from LAN / localhost (trusted setups only)
ALLOW_PRIVATE_ENV = "SHEETSTUDIO_ALLOW_PRIVATE_URLS"

XLSX_MAGIC = b"PK\x03\x04"
XLSX_EMPTY_MAGIC = b"PK\x05\x06"
XLS_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

DEFAULT_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36"
    ),
    "Accept": "*/*",
}


class ExcelFetchError(Exception):
    """Structured error raised when fetching an Excel link fails."""

    def __init__(
        self,
        message: str,
        code: str = "FETCH_ERROR",
        hint_ar: str = "",
        hint_en: str = "",
        status_code: int = 400,
    ) -> None:
        super().__init__(message)
        self.message = message
        self.code = code
        self.hint_ar = hint_ar
        self.hint_en = hint_en
        self.status_code = status_code


@dataclass
class FetchedWorkbook:
    """Result of downloading an Excel file from a URL."""

    content: bytes
    filename: str
    file_format: str  # "xlsx" | "xls" | "csv"
    source_url: str
    resolved_url: str
    provider: str  # "onedrive" | "sharepoint" | "graph" | "google_sheets" | "direct"
    graph_drive_id: Optional[str] = None
    graph_item_id: Optional[str] = None


# --- SSRF protection & download size cap ---


def _ip_is_blocked(ip: "ipaddress._BaseAddress") -> bool:
    if isinstance(ip, ipaddress.IPv6Address) and ip.ipv4_mapped:
        ip = ip.ipv4_mapped
    return bool(
        ip.is_private
        or ip.is_loopback
        or ip.is_link_local
        or ip.is_multicast
        or ip.is_reserved
        or ip.is_unspecified
        or (isinstance(ip, ipaddress.IPv4Address) and ip in ipaddress.ip_network("100.64.0.0/10"))
    )


def _private_urls_allowed() -> bool:
    return os.environ.get(ALLOW_PRIVATE_ENV, "").strip().lower() in ("1", "true", "yes")


def _blocked_target_error(host: str) -> ExcelFetchError:
    return ExcelFetchError(
        f"Refusing to fetch from private, loopback or link-local address: {host}",
        code="BLOCKED_URL",
        hint_ar="لا يُسمح بجلب الملفات من عناوين الشبكة المحلية أو الداخلية. استخدم رابطاً عاماً (OneDrive / SharePoint / Google Sheets) أو ارفع الملف مباشرة.",
        hint_en="Links to private, loopback or link-local network addresses are blocked. Use a public link or upload the file directly.",
        status_code=400,
    )


async def assert_public_host(host: str) -> None:
    """Raise ExcelFetchError if `host` is (or resolves to) a private/loopback/link-local address."""
    if _private_urls_allowed():
        return
    clean = (host or "").strip().strip("[]").rstrip(".").lower()
    if not clean:
        raise _blocked_target_error(host)
    if clean == "localhost" or clean.endswith(".localhost") or clean.endswith(".local") or clean.endswith(".internal"):
        raise _blocked_target_error(host)
    try:
        literal = ipaddress.ip_address(clean)
    except ValueError:
        literal = None
    if literal is not None:
        if _ip_is_blocked(literal):
            raise _blocked_target_error(host)
        return
    try:
        infos = await asyncio.get_running_loop().getaddrinfo(clean, None, type=socket.SOCK_STREAM)
    except (socket.gaierror, OSError):
        return  # unresolvable -> the HTTP request itself will fail with a network error
    for info in infos:
        try:
            addr = ipaddress.ip_address(info[4][0].split("%", 1)[0])
        except ValueError:
            continue
        if _ip_is_blocked(addr):
            raise _blocked_target_error(host)


async def _ssrf_request_hook(request: httpx.Request) -> None:
    """httpx event hook: runs before EVERY request, including each redirect hop."""
    await assert_public_host(request.url.host)


def _too_large_error() -> ExcelFetchError:
    mb = MAX_DOWNLOAD_BYTES // (1024 * 1024)
    return ExcelFetchError(
        f"Remote file exceeds the {mb} MB download limit.",
        code="FILE_TOO_LARGE",
        hint_ar=f"حجم الملف يتجاوز الحد الأقصى المسموح ({mb} ميغابايت).",
        hint_en=f"The file is larger than the maximum allowed size ({mb} MB).",
        status_code=413,
    )


async def _get_capped(client: httpx.AsyncClient, url: str, **kwargs: object) -> httpx.Response:
    """GET with a streaming size cap; returns a fully-read Response (body <= MAX_DOWNLOAD_BYTES)."""
    async with client.stream("GET", url, **kwargs) as resp:  # type: ignore[arg-type]
        declared = resp.headers.get("content-length")
        if declared and declared.isdigit() and int(declared) > MAX_DOWNLOAD_BYTES:
            raise _too_large_error()
        chunks: list[bytes] = []
        total = 0
        async for chunk in resp.aiter_bytes():
            total += len(chunk)
            if total > MAX_DOWNLOAD_BYTES:
                raise _too_large_error()
            chunks.append(chunk)
        headers = [(k, v) for k, v in resp.headers.multi_items() if k.lower() not in ("content-encoding", "content-length", "transfer-encoding")]
        return httpx.Response(
            status_code=resp.status_code,
            headers=headers,
            content=b"".join(chunks),
            request=resp.request,
        )


def encode_sharing_url(url: str) -> str:
    """Encode a sharing URL into the OneDrive / MS Graph `u!<base64url>` share token."""
    raw = base64.urlsafe_b64encode(url.strip().encode("utf-8")).decode("ascii")
    return "u!" + raw.rstrip("=")


def detect_provider(url: str) -> str:
    parsed = urlparse(url.strip())
    host = (parsed.netloc or "").lower()
    if "sharepoint.com" in host or "sharepoint-df.com" in host:
        return "sharepoint"
    if (
        "1drv.ms" in host
        or "onedrive.live.com" in host
        or "onedrive.com" in host
        or "excel.cloud.microsoft" in host
        or "office.com" in host
    ):
        return "onedrive"
    if "docs.google.com" in host and "/spreadsheets/" in parsed.path:
        return "google_sheets"
    return "direct"


def _add_query_param(url: str, key: str, value: str) -> str:
    parsed = urlparse(url)
    params = parse_qs(parsed.query, keep_blank_values=True)
    params[key] = [value]
    new_query = urlencode(params, doseq=True)
    return urlunparse(parsed._replace(query=new_query))


def _extract_filename(response: httpx.Response, fallback_url: str, fmt: str) -> str:
    cd = response.headers.get("content-disposition", "")
    # RFC 5987 filename*=UTF-8''...
    m_star = re.search(r"filename\*\s*=\s*(?:UTF-8''|utf-8'')([^;\r\n]+)", cd)
    if m_star:
        name = unquote(m_star.group(1).strip().strip('"'))
        if name:
            return name
    m = re.search(r'filename\s*=\s*"?([^";\r\n]+)"?', cd)
    if m:
        name = unquote(m.group(1).strip())
        if name:
            return name

    parsed = urlparse(str(response.url) or fallback_url)
    leaf = unquote(parsed.path.rsplit("/", 1)[-1]).strip()
    if leaf and "." in leaf and len(leaf) <= 120 and not leaf.endswith(".aspx"):
        return leaf
    return f"workbook.{fmt}"


def _detect_format(data: bytes, content_type: str, url: str) -> Optional[str]:
    if not data:
        return None
    if data.startswith(XLSX_MAGIC) or data.startswith(XLSX_EMPTY_MAGIC):
        return "xlsx"
    if data.startswith(XLS_MAGIC):
        return "xls"

    # Reject HTML pages (login walls, error pages, viewer shells)
    head = data[:1024].lstrip().lower()
    if (
        head.startswith(b"<!doctype html")
        or head.startswith(b"<html")
        or b"<head>" in head
        or b"login.microsoftonline.com" in head
        or b"signin" in head and b"<script" in head
    ):
        return None

    ct = (content_type or "").lower()
    path = urlparse(url).path.lower()
    if "csv" in ct or path.endswith(".csv"):
        try:
            data[:2048].decode("utf-8-sig")
            return "csv"
        except UnicodeDecodeError:
            return None
    return None


def _looks_like_auth_wall(response: httpx.Response) -> bool:
    if response.status_code in (401, 403):
        return True
    final_url = str(response.url).lower()
    if any(
        token in final_url
        for token in (
            "login.microsoftonline.com",
            "login.live.com",
            "/_layouts/15/authenticate",
            "/_forms/default.aspx",
            "signin",
            "accessdenied",
        )
    ):
        return True
    ct = response.headers.get("content-type", "").lower()
    if "html" in ct:
        snippet = response.content[:4096].lower()
        if any(
            kw in snippet
            for kw in (
                b"login.microsoftonline.com",
                b"sign in to your account",
                b"microsoft account",
                b"access denied",
                b"onedrive",
                b"sharepoint",
            )
        ):
            return True
    return False


def build_candidate_urls(url: str) -> list[tuple[str, str]]:
    """Return ordered list of (strategy_name, candidate_download_url)."""
    clean_url = url.strip()
    provider = detect_provider(clean_url)
    candidates: list[tuple[str, str]] = []

    if provider == "onedrive":
        # 1) Official OneDrive Shares API (works for 1drv.ms and onedrive.live.com public shares)
        share_id = encode_sharing_url(clean_url)
        candidates.append(
            ("onedrive_shares_api", f"https://api.onedrive.com/v1.0/shares/{share_id}/root/content")
        )
        # 2) Direct download param on original URL
        candidates.append(("onedrive_download_param", _add_query_param(clean_url, "download", "1")))
        # 3) If onedrive.live.com with resid, construct /download endpoint
        parsed = urlparse(clean_url)
        qs = parse_qs(parsed.query)
        resid = (qs.get("resid") or qs.get("id") or [None])[0]
        authkey = (qs.get("authkey") or [None])[0]
        if resid:
            dl_params = {"resid": resid}
            if authkey:
                dl_params["authkey"] = authkey
            candidates.append(
                ("onedrive_resid_download", f"https://onedrive.live.com/download?{urlencode(dl_params)}")
            )

    elif provider == "sharepoint":
        # 1) Modern SharePoint sharing link with download=1
        candidates.append(("sharepoint_download_param", _add_query_param(clean_url, "download", "1")))
        # 2) Clean query params except download=1 (sometimes ?e=xxx&web=1 forces viewer)
        parsed = urlparse(clean_url)
        qs = parse_qs(parsed.query)
        qs.pop("web", None)
        qs["download"] = ["1"]
        candidates.append(
            ("sharepoint_clean_download", urlunparse(parsed._replace(query=urlencode(qs, doseq=True))))
        )
        # 3) OneDrive Shares API fallback
        share_id = encode_sharing_url(clean_url)
        candidates.append(
            ("sharepoint_shares_api", f"https://api.onedrive.com/v1.0/shares/{share_id}/root/content")
        )

    elif provider == "google_sheets":
        m = re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]+)", clean_url)
        if m:
            sheet_id = m.group(1)
            candidates.append(
                (
                    "google_sheets_xlsx",
                    f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx",
                )
            )
        candidates.append(("direct", clean_url))

    else:
        candidates.append(("direct", clean_url))
        if "download=1" not in clean_url:
            candidates.append(("direct_download_param", _add_query_param(clean_url, "download", "1")))

    # Deduplicate while preserving order
    seen: set[str] = set()
    unique: list[tuple[str, str]] = []
    for name, cand in candidates:
        if cand not in seen:
            seen.add(cand)
            unique.append((name, cand))
    return unique


async def fetch_via_ms_graph(url: str, access_token: str, timeout: float = 30.0) -> FetchedWorkbook:
    """Download a private or public OneDrive/SharePoint Excel file via Microsoft Graph API."""
    share_id = encode_sharing_url(url)
    headers = {
        "Authorization": f"Bearer {access_token.strip()}",
        "Accept": "application/json",
    }
    async with httpx.AsyncClient(
        follow_redirects=True,
        timeout=timeout,
        event_hooks={"request": [_ssrf_request_hook]},
    ) as client:
        # Step 1: Fetch DriveItem metadata (filename, driveId, itemId)
        meta_url = f"https://graph.microsoft.com/v1.0/shares/{share_id}/driveItem"
        meta_resp = await _get_capped(client, meta_url, headers=headers)
        if meta_resp.status_code in (401, 403):
            raise ExcelFetchError(
                "Microsoft Graph authentication failed or lacks Files.Read permission.",
                code="AUTH_REQUIRED",
                hint_ar="انتهت صلاحية جلسة مايكروسوفت أو لا تملك صلاحية قراءة الملف. أعد تسجيل الدخول بحساب مايكروسوفت.",
                hint_en="Microsoft token expired or lacks Files.Read permission. Please sign in again.",
                status_code=401,
            )
        if meta_resp.status_code >= 400:
            raise ExcelFetchError(
                f"Microsoft Graph error ({meta_resp.status_code}): {meta_resp.text[:200]}",
                code="GRAPH_ERROR",
                hint_ar="تعذر الوصول إلى الملف عبر Microsoft Graph. تأكد من صحة الرابط ومن أن حسابك يملك صلاحية الوصول إليه.",
                hint_en="Could not access the file via Microsoft Graph. Verify the link and permissions.",
                status_code=400,
            )
        meta = meta_resp.json()
        filename = meta.get("name") or "workbook.xlsx"
        drive_id = (meta.get("parentReference") or {}).get("driveId")
        item_id = meta.get("id")

        # Step 2: Download raw Excel binary content
        content_url = f"https://graph.microsoft.com/v1.0/shares/{share_id}/driveItem/content"
        content_resp = await _get_capped(
            client,
            content_url,
            headers={"Authorization": f"Bearer {access_token.strip()}"},
        )
        if content_resp.status_code >= 400:
            raise ExcelFetchError(
                f"Failed to download file content from Graph ({content_resp.status_code}).",
                code="GRAPH_ERROR",
                hint_ar="تعذر تحميل محتوى ملف الإكسل من مايكروسوفت.",
                hint_en="Failed to download the Excel binary content from Microsoft Graph.",
                status_code=400,
            )
        fmt = _detect_format(content_resp.content, content_resp.headers.get("content-type", ""), filename)
        if not fmt:
            raise ExcelFetchError(
                "Downloaded Graph file is not a valid Excel or CSV file.",
                code="INVALID_FORMAT",
                hint_ar="الملف المرتبط بالرابط ليس ملف إكسل صالحاً (.xlsx / .xls / .csv).",
                hint_en="The linked file is not a valid Excel (.xlsx/.xls) or CSV file.",
                status_code=400,
            )

        return FetchedWorkbook(
            content=content_resp.content,
            filename=filename,
            file_format=fmt,
            source_url=url,
            resolved_url=content_url,
            provider="graph",
            graph_drive_id=drive_id,
            graph_item_id=item_id,
        )


async def fetch_excel_from_url(
    url: str,
    access_token: Optional[str] = None,
    timeout: float = 35.0,
) -> FetchedWorkbook:
    """Resolve and download a Microsoft Excel (or compatible) link."""
    clean_url = (url or "").strip()
    if not clean_url:
        raise ExcelFetchError(
            "URL is empty.",
            code="INVALID_URL",
            hint_ar="يرجى إدخال رابط ملف مايكروسوفت إكسل أولاً.",
            hint_en="Please enter a Microsoft Excel link first.",
            status_code=400,
        )

    parsed = urlparse(clean_url)
    if parsed.scheme not in ("http", "https") or not parsed.netloc:
        raise ExcelFetchError(
            "Invalid URL format.",
            code="INVALID_URL",
            hint_ar="الرابط غير صالح. يجب أن يبدأ بـ https:// مثل رابط OneDrive أو SharePoint.",
            hint_en="Invalid URL. It must start with https:// (e.g., OneDrive or SharePoint link).",
            status_code=400,
        )

    # SSRF guard: reject private / loopback / link-local targets before any network I/O
    await assert_public_host(parsed.hostname or "")

    provider = detect_provider(clean_url)

    # If user is signed in with Microsoft Graph and URL is Microsoft-hosted, try Graph first!
    if access_token and provider in ("onedrive", "sharepoint"):
        return await fetch_via_ms_graph(clean_url, access_token=access_token, timeout=timeout)

    candidates = build_candidate_urls(clean_url)
    saw_auth_wall = False
    last_error = ""

    async with httpx.AsyncClient(
        follow_redirects=True,
        timeout=timeout,
        headers=DEFAULT_HEADERS,
        event_hooks={"request": [_ssrf_request_hook]},
    ) as client:
        # For 1drv.ms short links, also try resolving the redirect to discover resid/authkey
        if "1drv.ms" in parsed.netloc.lower():
            try:
                probe = await _get_capped(client, clean_url, follow_redirects=True)
                final = str(probe.url)
                if "onedrive.live.com" in final.lower():
                    f_parsed = urlparse(final)
                    f_qs = parse_qs(f_parsed.query)
                    resid = (f_qs.get("resid") or f_qs.get("id") or [None])[0]
                    authkey = (f_qs.get("authkey") or [None])[0]
                    if resid:
                        dl_params = {"resid": resid}
                        if authkey:
                            dl_params["authkey"] = authkey
                        extra = f"https://onedrive.live.com/download?{urlencode(dl_params)}"
                        if all(c[1] != extra for c in candidates):
                            candidates.append(("onedrive_resolved_resid", extra))
            except (httpx.HTTPError, ExcelFetchError):
                pass

        for _strategy, candidate_url in candidates:
            try:
                resp = await _get_capped(client, candidate_url)
            except ExcelFetchError as exc:
                if exc.code in ("BLOCKED_URL", "FILE_TOO_LARGE"):
                    raise
                last_error = exc.message
                continue
            except httpx.TimeoutException:
                last_error = "Connection timed out while downloading the Excel file."
                continue
            except httpx.HTTPError as exc:
                last_error = f"Network error: {exc}"
                continue

            if resp.status_code == 200:
                fmt = _detect_format(resp.content, resp.headers.get("content-type", ""), str(resp.url))
                if fmt:
                    filename = _extract_filename(resp, clean_url, fmt)
                    return FetchedWorkbook(
                        content=resp.content,
                        filename=filename,
                        file_format=fmt,
                        source_url=clean_url,
                        resolved_url=str(resp.url),
                        provider=provider,
                    )

            if _looks_like_auth_wall(resp):
                saw_auth_wall = True
            else:
                last_error = f"HTTP {resp.status_code} ({resp.headers.get('content-type', 'unknown')})"

    if saw_auth_wall:
        raise ExcelFetchError(
            "This Microsoft Excel link requires sign-in or public sharing permission.",
            code="AUTH_REQUIRED",
            hint_ar=(
                "هذا الملف خاص ويطلب تسجيل دخول مايكروسوفت. لديك 3 حلول سهلة:\n"
                "1) من داخل Excel Online / OneDrive / SharePoint اضغط مشاركة (Share) واجعل الصلاحية «أي شخص لديه الرابط» (Anyone with the link).\n"
                "2) أو اضغط زر «حساب مايكروسوفت» بالأعلى لتسجيل الدخول وقراءة الملفات الخاصة مباشرة.\n"
                "3) أو ارفع ملف الإكسل مباشرة من جهازك."
            ),
            hint_en=(
                "This Excel link is private and requires Microsoft authentication. You can:\n"
                "1) Set the file sharing in OneDrive/SharePoint to 'Anyone with the link can view'.\n"
                "2) Click 'Microsoft Sign-In' in the top bar to authenticate via Microsoft Graph.\n"
                "3) Or upload the .xlsx file directly from your computer."
            ),
            status_code=403,
        )

    raise ExcelFetchError(
        last_error or "Could not download a valid Excel file from this link.",
        code="FETCH_ERROR",
        hint_ar=(
            "تعذر قراءة ملف إكسل من هذا الرابط. تأكد من أن الرابط يشير إلى ملف Excel صالح (.xlsx / .xls / .csv) "
            "وأن لديك اتصالاً بالإنترنت."
        ),
        hint_en=(
            "Could not fetch a valid Excel file from this URL. Make sure the link points to a valid "
            "Excel (.xlsx/.xls/.csv) file and that you have internet access."
        ),
        status_code=400,
    )
