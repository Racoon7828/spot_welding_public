# -*- coding: utf-8 -*-
"""Windows용 Tesseract OCR 설치 확인 / 다운로드 / 설치 프로그램 실행.

중요
====
- OCR할 도면/사양표 이미지를 외부로 보내지 않는다.
- 인터넷은 Tesseract Windows 설치파일을 받을 때만 사용한다.
- Windows용 최신 Tesseract는 공식 tesseract-ocr 프로젝트에서 최신
  공식 installer를 직접 배포하지 않으므로, 공식 Tesseract 문서가
  안내하는 UB Mannheim Windows installer를 사용한다.
- 설치는 완전 무인(silent) 강제 설치가 아니라 installer를 실행하고,
  Windows UAC/설치 확인은 사용자가 직접 승인하는 방식이다.

기본 설치파일:
    tesseract-ocr-w64-setup-5.5.0.20241111.exe

설치 위치 기본값:
    C:\\Program Files\\Tesseract-OCR\\tesseract.exe
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
import urllib.request
import winreg
from dataclasses import dataclass
from typing import Callable, Optional, Tuple

# Windows 인증서 저장소의 ASN1 손상 오류 방지 패치
try:
    import ssl
    import certifi
    _orig_load_default_certs = ssl.SSLContext.load_default_certs

    def _safe_load_default_certs(self, purpose=ssl.Purpose.SERVER_AUTH):
        try:
            _orig_load_default_certs(self, purpose)
        except Exception:
            try:
                self.load_verify_locations(cafile=certifi.where())
            except Exception:
                pass

    ssl.SSLContext.load_default_certs = _safe_load_default_certs
except Exception:
    pass

INDEX_URL = "https://digi.bib.uni-mannheim.de/tesseract/"

FALLBACK_INSTALLER_FILENAME = "tesseract-ocr-w64-setup-5.4.0.20240606.exe"
FALLBACK_INSTALLER_URL = INDEX_URL + FALLBACK_INSTALLER_FILENAME

STANDARD_EXE_PATHS = (
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
)


@dataclass(frozen=True)
class TesseractStatus:
    installed: bool
    executable: str = ""
    version: str = ""
    detail: str = ""


def _version_of(executable: str) -> Tuple[str, str]:
    try:
        proc = subprocess.run(
            [executable, "--version"],
            capture_output=True,
            text=True,
            timeout=10,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        output = (proc.stdout or proc.stderr or "").strip()
        first = output.splitlines()[0] if output else ""
        return first, output
    except Exception as e:
        return "", str(e)


def _registry_candidates():
    """설치 프로그램이 등록한 경로가 있으면 후보에 추가."""
    candidates = []

    registry_locations = (
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Tesseract-OCR"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Tesseract-OCR"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Tesseract-OCR"),
    )

    for hive, key_path in registry_locations:
        try:
            with winreg.OpenKey(hive, key_path) as key:
                for value_name in ("Path", "InstallDir", ""):
                    try:
                        value, _ = winreg.QueryValueEx(key, value_name)
                    except OSError:
                        continue
                    if value:
                        exe = os.path.join(str(value), "tesseract.exe")
                        candidates.append(exe)
        except OSError:
            continue

    return candidates


def find_tesseract() -> TesseractStatus:
    """PATH / 환경변수 / Program Files / Registry 순서로 Tesseract 탐색."""
    explicit = os.environ.get("TESSERACT_CMD", "").strip()

    candidates = []
    if explicit:
        candidates.append(explicit)

    path_hit = shutil.which("tesseract")
    if path_hit:
        candidates.append(path_hit)

    _repo_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    candidates.append(os.path.join(_repo_root, "vendor", "tesseract-ocr", "tesseract.exe"))

    candidates.extend(STANDARD_EXE_PATHS)
    candidates.extend(_registry_candidates())

    seen = set()
    for path in candidates:
        if not path:
            continue

        path = os.path.abspath(path)
        key = path.lower()
        if key in seen:
            continue
        seen.add(key)

        if not os.path.isfile(path):
            continue

        version, detail = _version_of(path)
        if version:
            return TesseractStatus(
                installed=True,
                executable=path,
                version=version,
                detail=detail,
            )

    return TesseractStatus(
        installed=False,
        detail=(
            "Tesseract OCR을 찾지 못했습니다. "
            "Program Files 기본 설치경로, PATH, Registry, "
            "TESSERACT_CMD를 확인했습니다."
        ),
    )


def installer_cache_dir(app_base: Optional[str] = None) -> str:
    """설치파일을 저장할 로컬 캐시 폴더."""
    if app_base:
        base = os.path.abspath(app_base)
        folder = os.path.join(base, "_installer_cache")
    else:
        folder = os.path.join(
            tempfile.gettempdir(),
            "spot_welding_tesseract_installer",
        )

    os.makedirs(folder, exist_ok=True)
    return folder


def installer_local_path(
    app_base: Optional[str] = None,
    filename: Optional[str] = None,
) -> str:
    filename = filename or FALLBACK_INSTALLER_FILENAME
    return os.path.join(
        installer_cache_dir(app_base),
        filename,
    )


def _stable_installer_sort_key(filename: str):
    lower = filename.lower()
    if any(tag in lower for tag in ("alpha", "beta", "-rc", "dev")):
        return None

    m = re.search(
        r"tesseract-ocr-w64-setup-(?:v)?"
        r"(\d+)\.(\d+)\.(\d+)"
        r"(?:[.\-]([0-9]{8}))?",
        filename,
        flags=re.IGNORECASE,
    )
    if not m:
        return None

    major, minor, patch = map(int, m.group(1, 2, 3))
    date = int(m.group(4) or 0)
    return (major, minor, patch, date)


def discover_latest_installer():
    """UB Mannheim index에서 현재 실제 존재하는 최신 64비트 안정판을 찾는다."""
    request = urllib.request.Request(
        INDEX_URL,
        headers={"User-Agent": "spot-welding-tesseract-installer/1.1"},
    )

    try:
        with urllib.request.urlopen(request, timeout=20) as response:
            html = response.read().decode("utf-8", errors="ignore")

        names = re.findall(
            r'href=["\']([^"\']*tesseract-ocr-w64-setup-[^"\']+?\.exe)["\']',
            html,
            flags=re.IGNORECASE,
        )

        candidates = []
        for href in names:
            filename = os.path.basename(href)
            key = _stable_installer_sort_key(filename)
            if key is not None:
                candidates.append((key, filename))

        if candidates:
            _, filename = max(candidates, key=lambda item: item[0])
            return filename, INDEX_URL + filename, True

    except Exception:
        pass

    return (
        FALLBACK_INSTALLER_FILENAME,
        FALLBACK_INSTALLER_URL,
        False,
    )


EXPECTED_SIGNER_HINT = "Mannheim"   # 서명자 주체(Subject)에 이게 들어있어야 한다

# Get-AuthenticodeSignature가 줄 수 있는 상태값(PowerShell
# [System.Management.Automation.SignatureStatus] 확인함): Valid, UnknownError,
# NotSigned, HashMismatch, NotTrusted, NotSupportedFileFormat, Incompatible.
# 서명 자체가 없거나(NotSigned) 파일 내용이 서명과 안 맞으면(HashMismatch)
# 또는 서명된 실행파일 형식 자체가 아니면(NotSupportedFileFormat/Incompatible) -
# 이건 확실한 변조/위조 신호라 무조건 거부한다.
_SIG_HARD_FAIL_STATUSES = {"NotSigned", "HashMismatch", "NotSupportedFileFormat", "Incompatible"}


def _verify_installer_signature(path: str) -> Tuple[bool, str]:
    """다운받은 설치파일의 Windows Authenticode 서명을 확인한다.

    파일 크기만으로는(기존 검증) 그럴듯한 크기의 가짜 exe를 못 걸러낸다 -
    Windows 내장 서명 검증을 추가로 쓴다(새 패키지 설치 불필요, PowerShell만
    씀). 실제로 지금 배포 중인 최신 안정판(tesseract-ocr-w64-setup-
    5.4.0.20240606.exe)으로 직접 확인해보니, 서명 자체(Universität Mannheim,
    GEANT Code Signing CA 4 발급)는 있지만 그 인증서가 2023-12-10에 만료돼
    있어서 Status가 'Valid'가 아니라 'UnknownError'로 나온다 - 그래서 상태값
    하나로만 통과/거부를 가르면 지금 받아지는 정상 파일까지 매번 막히게 된다.
    그래서 확실한 위조 신호(위 _SIG_HARD_FAIL_STATUSES)만 거부하고, 그 외
    상태(인증서 만료 등 포함)에서는 서명자 이름이 예상한 발급처와 맞는지로
    판단한다. Subject 문자열의 특수문자(ä 등)는 콘솔 코드페이지 때문에
    깨질 수 있어 순수 ASCII 부분(EXPECTED_SIGNER_HINT)만 확인한다.

    반환: (통과 여부, 사람이 읽을 메시지). 검증 자체가 실패하면(PowerShell
    없음 등) 이 기능이 없던 예전보다 나빠지지 않게 통과시키되 사유를 남긴다.
    """
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             f"$s = Get-AuthenticodeSignature -LiteralPath '{path}'; "
             "Write-Output ($s.Status.ToString() + '|' + $s.SignerCertificate.Subject)"],
            capture_output=True, text=True, timeout=30,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        output = (proc.stdout or "").strip()
        status, _, subject = output.partition("|")
        if not status:
            return True, "서명 상태를 확인하지 못해 검증을 건너뜁니다."

        if status in _SIG_HARD_FAIL_STATUSES:
            return False, f"서명 검증 실패({status}) - 변조되었을 가능성이 있습니다."

        if EXPECTED_SIGNER_HINT not in subject:
            return False, f"예상하지 못한 서명자입니다: {subject or '(없음)'}"

        return True, f"서명 확인됨(상태: {status}, 서명자: {subject})"
    except Exception as e:
        return True, f"서명 확인 중 오류라 건너뜁니다: {e}"


def download_installer(
    destination: str,
    progress_callback: Optional[Callable[[int, int], None]] = None,
    download_url: Optional[str] = None,
) -> str:
    """UB Mannheim installer를 로컬로 다운로드.

    progress_callback(done_bytes, total_bytes)
    """
    os.makedirs(os.path.dirname(destination), exist_ok=True)

    download_url = download_url or FALLBACK_INSTALLER_URL

    request = urllib.request.Request(
        download_url,
        headers={
            "User-Agent": "spot-welding-tesseract-installer/1.0",
        },
    )

    temp_path = destination + ".part"

    try:
        with urllib.request.urlopen(request, timeout=30) as response:
            total = int(response.headers.get("Content-Length") or 0)
            done = 0

            with open(temp_path, "wb") as f:
                while True:
                    chunk = response.read(1024 * 1024)
                    if not chunk:
                        break

                    f.write(chunk)
                    done += len(chunk)

                    if progress_callback:
                        progress_callback(done, total)

        # 비정상 HTML 오류 페이지 등을 exe로 실행하지 않도록 최소 크기 검증.
        size = os.path.getsize(temp_path)
        if size < 5 * 1024 * 1024:
            raise RuntimeError(
                f"다운로드 파일 크기가 비정상적으로 작습니다: {size:,} bytes"
            )

        sig_ok, sig_detail = _verify_installer_signature(temp_path)
        if not sig_ok:
            raise RuntimeError(f"설치파일 서명 검증에 실패했습니다: {sig_detail}")

        os.replace(temp_path, destination)
        return destination

    except Exception:
        try:
            if os.path.exists(temp_path):
                os.remove(temp_path)
        except OSError:
            pass
        raise


def launch_installer(installer_path: str) -> None:
    """설치 프로그램 실행.

    관리자 권한이 필요하면 Windows가 UAC 확인창을 띄운다.
    silent option은 강제하지 않는다.
    """
    if not os.path.isfile(installer_path):
        raise FileNotFoundError(installer_path)

    # os.startfile은 Windows에서 일반 더블클릭과 같은 방식으로 실행.
    os.startfile(installer_path)
