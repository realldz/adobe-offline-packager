#!/usr/bin/env python3
"""
Universal Adobe Offline Packager for Windows (adobe_packager.py)

Supports ANY Adobe Creative Cloud HD application and ANY available version:
  - Zero external Python dependencies (uses Python 3.10+ standard library only).
  - Queries Adobe's official v4/v5/v6 catalog XML and Application.json APIs.
  - Resolves dependencies accurately by (SAPCode, BaseVersion) so older and newer
    app versions never collide or download mismatched dependency branches.
  - Fixes version-tuple comparison and Premiere/AME Speech-to-Text pack filtering.
  - Auto-discovers and caches official ACCC support packages (AdobePIM.dll + packages/)
    and auto-bootstraps genuine Adobe-signed Set-up.exe (v4.7.0.400, Authenticode Valid)
    + HTML UI resources if installer_template/ is missing.
  - Supports 'list', 'build' (download + package), 'repack' (offline from cached products),
    'verify' (Authenticode + XML + payload size check), and interactive wizard mode.
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
import random
import re
import shutil
import string
import subprocess
import sys
import time
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from collections import OrderedDict
from pathlib import Path

SCRIPT_VERSION = "2.1.0"

ADOBE_PRODUCTS_XML_URL = (
    "https://prod-rel-ffc-ccm.oobesaas.adobe.com/adobe-ffc-external/core/"
    "v{url_version}/products/all?channel=ccm&channel=sti&platform={platforms}&productType=Desktop&_type=xml"
)
ADOBE_APP_JSON_URL = "https://cdn-ffc.oobesaas.adobe.com/core/v3/applications"
ADOBE_DIRECT_LINKS_PAGE = (
    "https://helpx.adobe.com/download-install/apps/download-install-apps/"
    "creative-cloud-apps/download-creative-cloud-desktop-app-using-direct-links.html"
)
FALLBACK_ACCC_URL = (
    "https://ccmdls.adobe.com/AdobeProducts/StandaloneBuilds/ACCC/ESD/"
    "6.11.0/478.6/win64/ACCCx6_11_0_478_6.zip"
)
ACCC_URL_TEMPLATE = (
    "https://ccmdls.adobe.com/AdobeProducts/StandaloneBuilds/ACCC/ESD/"
    "{main_ver}/{build_ver}/{platform}/ACCCx{underscored_ver}.zip"
)
TEMPLATE_SETUP_ZIP_URL = (
    "https://raw.githubusercontent.com/ckamte/adobe-packager-windows/main/Set-up_v4.7.0.400.zip"
)
TEMPLATE_REPO_ZIP_URL = (
    "https://codeload.github.com/ckamte/adobe-packager-windows/zip/refs/heads/main"
)

SETUP_PRESETS: OrderedDict[str, dict[str, str | bool]] = OrderedDict(
    [
        (
            "v4.7.0.400",
            {
                "aliases": "4.7,4.7.0.400,default",
                "archive": "Set-up_v4.7.0.400.zip",
                "url": "https://raw.githubusercontent.com/ckamte/adobe-packager-windows/main/Set-up_v4.7.0.400.zip",
                "signed": True,
                "ui_engine": "Classic Win32 MSHTML (AtlAxWin140 - no Edge WebView2 needed) + --silent=1 headless",
                "desc": "Recommended: 100% genuine Adobe-signed (Valid), no AppInfo.json gate, no Edge WebView2 dependency",
            },
        ),
        (
            "v5.2.0.436",
            {
                "aliases": "5.2,5.2.0.436",
                "archive": "Set-up_v5.2.0.436.zip",
                "url": "https://raw.githubusercontent.com/ckamte/adobe-packager-windows/main/Set-up_v5.2.0.436.zip",
                "signed": False,
                "ui_engine": "Classic Win32 MSHTML + --silent=1 headless",
                "desc": "Community patched v5.2 bootstrapper (modified signature)",
            },
        ),
        (
            "v6.1.0.587",
            {
                "aliases": "6.1,6.1.0.587",
                "archive": "Set-up_v6.1.0.587.zip",
                "url": "https://raw.githubusercontent.com/ckamte/adobe-packager-windows/main/Set-up_v6.1.0.587.zip",
                "signed": False,
                "ui_engine": "Classic Win32 MSHTML + --silent=1 headless",
                "desc": "Community patched v6.1 bootstrapper (modified signature)",
            },
        ),
        (
            "v6.3.0.207",
            {
                "aliases": "6.3,6.3.0.207",
                "archive": "Set-up_6-3-0-207.rar",
                "url": "https://raw.githubusercontent.com/ckamte/adobe-packager-windows/main/Set-up_6-3-0-207.rar",
                "signed": False,
                "ui_engine": "Classic Win32 MSHTML + --silent=1 headless",
                "desc": "Community patched v6.3 bootstrapper (RAR archive, modified signature)",
            },
        ),
        (
            "v6.5.0.348",
            {
                "aliases": "6.5,6.5.0.348",
                "archive": "Set-up_6-5-0-348.rar",
                "url": "https://raw.githubusercontent.com/ckamte/adobe-packager-windows/main/Set-up_6-5-0-348.rar",
                "signed": False,
                "ui_engine": "Classic Win32 MSHTML + --silent=1 headless",
                "desc": "Community patched v6.5 bootstrapper (RAR archive, unsigned)",
            },
        ),
    ]
)

ICON_SIZES = ("20x19", "32x32", "44x42", "64x64", "88x84", "176x168")
CATALOG_ICON_FALLBACK_MAP = {
    "20x19": ("24x24", "32x32"),
    "32x32": ("32x32", "24x24"),
    "44x42": ("48x48", "64x64"),
    "64x64": ("64x64", "48x48"),
    "88x84": ("96x96", "64x64"),
    "176x168": ("192x192", "96x96"),
}


def make_adobe_headers(auth_token: str | None = None) -> dict[str, str]:
    cookie = "fg=" + "".join(random.choices(string.ascii_uppercase + string.digits, k=26)) + "======"
    headers = {
        "X-Adobe-App-Id": "accc-hdcore-desktop",
        "User-Agent": "Adobe Application Manager 2.0",
        "X-Api-Key": "CC_HD_ESD_1_0",
        "Cookie": cookie,
    }
    if auth_token:
        headers["Authorization"] = auth_token
    return headers


ADOBE_DL_HEADERS = {"User-Agent": "Creative Cloud"}


# ---------------------------------------------------------------------------
# Networking & Progress Helpers
# ---------------------------------------------------------------------------

def format_bytes(num: float) -> str:
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if abs(num) < 1024.0:
            return f"{num:6.1f} {unit}"
        num /= 1024.0
    return f"{num:.1f} PB"


def http_get_bytes(url: str, headers: dict[str, str], timeout: int = 30, retries: int = 3) -> bytes:
    last_err: Exception | None = None
    for attempt in range(1, retries + 1):
        try:
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return resp.read()
        except Exception as exc:
            last_err = exc
            if attempt < retries:
                time.sleep(1.5 * attempt)
    raise RuntimeError(f"GET failed for {url}: {last_err}") from last_err


def http_head_length(url: str, headers: dict[str, str], timeout: int = 20) -> int:
    req = urllib.request.Request(url, method="HEAD", headers=headers)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return int(resp.headers.get("Content-Length", "0") or "0")


def download_file_resumable(
    url: str,
    dest: Path,
    headers: dict[str, str],
    expected_size: int = 0,
    skip_existing: bool = True,
    retries: int = 4,
) -> Path:
    dest.parent.mkdir(parents=True, exist_ok=True)
    if expected_size <= 0:
        try:
            expected_size = http_head_length(url, ADOBE_DL_HEADERS)
        except Exception:
            expected_size = 0

    if skip_existing and dest.is_file() and expected_size > 0 and dest.stat().st_size == expected_size:
        print(f"  [SKIP] {dest.name} ({format_bytes(expected_size).strip()})")
        return dest

    part_path = dest.with_suffix(dest.suffix + ".part")
    for attempt in range(1, retries + 1):
        try:
            resume_pos = part_path.stat().st_size if part_path.is_file() else 0
            if expected_size > 0 and resume_pos > expected_size:
                part_path.unlink()
                resume_pos = 0

            req_headers = dict(headers)
            if resume_pos > 0:
                req_headers["Range"] = f"bytes={resume_pos}-"

            req = urllib.request.Request(url, headers=req_headers)
            with urllib.request.urlopen(req, timeout=60) as resp:
                status = getattr(resp, "status", 200)
                if resume_pos > 0 and status != 206:
                    resume_pos = 0
                content_len = int(resp.headers.get("Content-Length", "0") or "0")
                total = (resume_pos + content_len) if content_len > 0 else expected_size

                mode = "ab" if resume_pos > 0 else "wb"
                downloaded = resume_pos
                last_print = 0.0
                t0 = time.monotonic()
                with part_path.open(mode) as fh:
                    while True:
                        chunk = resp.read(256 * 1024)
                        if not chunk:
                            break
                        fh.write(chunk)
                        downloaded += len(chunk)
                        now = time.monotonic()
                        if now - last_print >= 0.25:
                            elapsed = max(now - t0, 0.001)
                            speed = (downloaded - resume_pos) / elapsed
                            pct = f"{downloaded * 100 / total:5.1f}%" if total > 0 else "  ... "
                            sys.stdout.write(
                                f"\r  [DOWN] {dest.name[:42]:42s} {pct} "
                                f"({format_bytes(downloaded).strip()}/{format_bytes(total).strip() if total else '?'}) "
                                f"@ {format_bytes(speed).strip()}/s   "
                            )
                            sys.stdout.flush()
                            last_print = now

            if expected_size > 0 and part_path.stat().st_size != expected_size:
                raise IOError(f"Incomplete download: got {part_path.stat().st_size}, expected {expected_size}")

            if dest.exists():
                dest.unlink()
            part_path.replace(dest)
            sys.stdout.write(f"\r  [ OK ] {dest.name} ({format_bytes(dest.stat().st_size).strip()})" + " " * 30 + "\n")
            sys.stdout.flush()
            return dest
        except Exception as exc:
            sys.stdout.write("\n")
            print(f"  [WARN] Attempt {attempt}/{retries} failed for {dest.name}: {exc}")
            if attempt == retries:
                raise
            time.sleep(2 * attempt)
    return dest


# ---------------------------------------------------------------------------
# Version & Condition Evaluation (Bug-fixed vs ccdl-win.py)
# ---------------------------------------------------------------------------

def parse_version_tuple(ver_str: str) -> tuple[int, ...]:
    parts: list[int] = []
    for token in re.split(r"[._-]", ver_str.strip()):
        digits = re.match(r"(\d+)", token)
        parts.append(int(digits.group(1)) if digits else 0)
    return tuple(parts)


def compare_versions(lhs: str, rhs: str, op_str: str) -> bool:
    lt = parse_version_tuple(lhs)
    rt = parse_version_tuple(rhs)
    max_len = max(len(lt), len(rt))
    lt_pad = lt + (0,) * (max_len - len(lt))
    rt_pad = rt + (0,) * (max_len - len(rt))
    ops = {
        "==": lt_pad == rt_pad,
        "!=": lt_pad != rt_pad,
        "<=": lt_pad <= rt_pad,
        ">=": lt_pad >= rt_pad,
        "<": lt_pad < rt_pad,
        ">": lt_pad > rt_pad,
    }
    return ops[op_str]


def eval_single_condition(expr: str, os_proc: str, os_ver: str, langs: list[str]) -> bool:
    for op_str in ("==", "!=", "<=", ">=", "<", ">"):
        if op_str in expr:
            left, right = [x.strip() for x in expr.split(op_str, 1)]
            if "OSProcessorFamily" in left:
                return (os_proc == right) if op_str == "==" else (os_proc != right)
            if "OSVersion" in left:
                return compare_versions(os_ver, right, op_str)
            if "installLanguage" in left:
                if "all" in langs or "mul" in langs:
                    return True
                return (right in langs) if op_str == "==" else (right not in langs)
            return True
    return True


def eval_condition(cond_str: str, os_proc: str, os_ver: str, langs: list[str]) -> bool:
    if "||" in cond_str:
        return any(eval_single_condition(part, os_proc, os_ver, langs) for part in cond_str.split("||"))
    if "&&" in cond_str:
        return all(eval_single_condition(part, os_proc, os_ver, langs) for part in cond_str.split("&&"))
    return eval_single_condition(cond_str, os_proc, os_ver, langs)


def is_speech_pack_allowed(pkg_name: str, langs: list[str], all_speech_packs: bool) -> bool:
    if "-esl_lp_" not in pkg_name:
        return True
    if all_speech_packs or "all" in langs or "mul" in langs:
        return True
    _, lp_code = pkg_name.split("-esl_lp_", 1)
    lp_code = lp_code.lower()
    for lang in langs:
        if "_" in lang:
            primary = lang.split("_", 1)[0].lower()
            if primary == lp_code:
                return True
            if primary == "zh" and lp_code in ("cmn", "yue"):
                return True
    return False


def filter_language_metadata(obj: dict | list, langs: list[str]) -> dict | list:
    if "all" in langs or "mul" in langs:
        return obj
    if isinstance(obj, dict):
        out = {}
        for k, v in obj.items():
            if k == "Language" and isinstance(v, list):
                filtered = [
                    lc for lc in v
                    if isinstance(lc, dict) and (lc.get("locale") in langs or lc.get("locale") == "mul")
                ]
                out[k] = filtered if filtered else v
            else:
                out[k] = filter_language_metadata(v, langs)
        return out
    if isinstance(obj, list):
        return [filter_language_metadata(item, langs) for item in obj]
    return obj


def filter_app_json(
    app_json: dict,
    langs: list[str],
    platform: str,
    target_os: str,
    all_speech_packs: bool = False,
) -> tuple[dict, list[dict]]:
    data = json.loads(json.dumps(app_json))
    data = filter_language_metadata(data, langs)
    os_proc = "32-bit" if platform == "win32" else "64-bit"

    kept_pkgs: list[dict] = []
    for pkg in data.get("Packages", {}).get("Package", []):
        pkg_name = pkg.get("PackageName", "")
        if not is_speech_pack_allowed(pkg_name, langs, all_speech_packs):
            continue
        cond = pkg.get("Condition")
        if cond and not eval_condition(cond, os_proc, target_os, langs):
            continue
        kept_pkgs.append(pkg)

    data["Packages"]["Package"] = kept_pkgs

    if "Modules" in data and "Module" in data["Modules"]:
        kept_names = {p["PackageName"] for p in kept_pkgs}
        kept_modules = []
        for mod in data["Modules"]["Module"]:
            refs = mod.get("ReferencePackages", {}).get("ReferencePackage", [])
            if any(r in kept_names for r in refs):
                kept_modules.append(mod)
        data["Modules"]["Module"] = kept_modules

    return data, kept_pkgs


# ---------------------------------------------------------------------------
# Catalog Parsing & Dependency Resolution
# ---------------------------------------------------------------------------

def fetch_catalog(
    url_version: str,
    req_platform: str,
    headers: dict[str, str],
    cache_xml: Path | None = None,
    refresh_catalog: bool = False,
) -> dict:
    platforms_param = f"{req_platform},win32" if req_platform == "win64" else req_platform
    allowed_platforms = [req_platform, "win32"] if req_platform == "win64" else [req_platform]

    if cache_xml and cache_xml.is_file() and not refresh_catalog:
        age_hours = (time.time() - cache_xml.stat().st_mtime) / 3600.0
        if age_hours < 12:
            print(f"[INFO] Using cached Adobe catalog ({cache_xml.name}, {age_hours:.1f}h old)")
            xml_root = ET.parse(cache_xml).getroot()
        else:
            xml_root = None
    else:
        xml_root = None

    if xml_root is None:
        url = ADOBE_PRODUCTS_XML_URL.format(url_version=url_version, platforms=platforms_param)
        print(f"[INFO] Downloading Adobe product catalog (v{url_version}, {platforms_param})...")
        raw_xml = http_get_bytes(url, headers, timeout=45)
        if cache_xml:
            cache_xml.parent.mkdir(parents=True, exist_ok=True)
            cache_xml.write_bytes(raw_xml)
        xml_root = ET.fromstring(raw_xml)

    cdn_secure = xml_root.findtext(".//cdn/secure") or "https://ccmdls.adobe.com"
    apps: dict[str, dict] = {}
    deps: dict[str, list[dict]] = {}

    for channel in xml_root.findall(".//channel"):
        ch_name = channel.attrib.get("name", "")
        is_app = ch_name == "ccm"

        for prod in channel.findall("./products/product"):
            sap = prod.get("id", "")
            disp_name = prod.findtext("displayName") or sap
            icons = {
                ic.get("size", ""): ic.text
                for ic in prod.findall("./productIcons/icon")
                if ic.text
            }

            for plat in prod.findall("./platforms/platform"):
                plat_id = plat.attrib.get("id", "")
                if plat_id not in allowed_platforms:
                    continue
                if is_app and plat_id != req_platform:
                    continue

                if not (
                    plat.findall("./languageSet[@packageType='hdPackage']")
                    or plat.findall("./languageSet[@packageType='application']")
                ):
                    continue

                for ls in plat.findall("languageSet"):
                    prod_ver = ls.get("productVersion") or ls.findtext(".//appVersion")
                    base_ver = ls.get("baseVersion") or ls.findtext("baseVersion") or ""
                    build_guid = ls.get("buildGuid")
                    manifest_url = ls.findtext(".//manifestURL")

                    if not prod_ver:
                        continue

                    locales = [loc.get("name") for loc in ls.findall("locales/locale") if loc.get("name")]
                    if locales == ["mul"]:
                        tut_langs = []
                        for ce in prod.findall("./custom-data/custom-entry"):
                            ekey = ce.get("key", "")
                            if "tutorialsPage_" in ekey:
                                tl = ekey.split("_", 1)[1]
                                if tl != "mul":
                                    tut_langs.append(tl)
                        if tut_langs:
                            locales = tut_langs

                    entry = {
                        "sapCode": sap,
                        "displayName": disp_name,
                        "appPlatform": plat_id,
                        "productVersion": prod_ver,
                        "baseVersion": base_ver,
                        "supportedLanguages": locales or ["en_US"],
                        "buildGuid": build_guid,
                        "manifestURL": manifest_url,
                        "icons": icons,
                    }

                    if is_app:
                        if sap not in apps:
                            apps[sap] = {
                                "sapCode": sap,
                                "displayName": disp_name,
                                "versions": OrderedDict(),
                            }
                        if build_guid or manifest_url:
                            apps[sap]["versions"][prod_ver] = entry
                    else:
                        deps.setdefault(sap, []).append(entry)

    return {"cdn": cdn_secure, "apps": apps, "deps": deps}


def resolve_dependency_entry(catalog_deps: dict[str, list[dict]], dep_sap: str, req_base_ver: str, req_platform: str) -> dict:
    candidates = catalog_deps.get(dep_sap, [])
    if not candidates:
        raise KeyError(f"Dependency '{dep_sap}' not found in Adobe catalog.")

    # Prefer exact BaseVersion match + matching platform (win64 before win32), then highest productVersion
    exact = [c for c in candidates if req_base_ver and c.get("baseVersion") == req_base_ver and c.get("buildGuid")]
    pool = exact if exact else [c for c in candidates if c.get("buildGuid")]
    if not pool:
        raise RuntimeError(f"No valid buildGuid found for dependency {dep_sap} (baseVersion={req_base_ver})")

    pool.sort(
        key=lambda c: (
            1 if c["appPlatform"] == req_platform else 0,
            parse_version_tuple(c["productVersion"]),
        ),
        reverse=True,
    )
    return pool[0]


# ---------------------------------------------------------------------------
# Template & ACCC Auto-Provisioning + Signature Verification
# ---------------------------------------------------------------------------

def verify_authenticode(file_path: Path) -> tuple[bool, str]:
    cmd = (
        f"$s = Get-AuthenticodeSignature -LiteralPath '{file_path}'; "
        f"$ver = (Get-Item -LiteralPath '{file_path}').VersionInfo.FileVersion; "
        f"$subj = if ($s.SignerCertificate) {{ $s.SignerCertificate.Subject }} else {{ '' }}; "
        f"Write-Output \"$($s.Status)|$ver|$subj\""
    )
    out = subprocess.check_output(
        ["powershell", "-NoProfile", "-Command", cmd],
        text=True,
        stderr=subprocess.STDOUT,
    ).strip()
    parts = out.split("|", 2)
    status = parts[0] if len(parts) > 0 else "Unknown"
    fver = parts[1] if len(parts) > 1 else "?"
    subj = parts[2] if len(parts) > 2 else ""
    is_ok = status == "Valid" and "Adobe" in subj
    return is_ok, f"{status} (FileVersion={fver}, Subject={subj or 'None'})"


def inspect_setup_binary(setup_path: Path) -> dict:
    raw = setup_path.read_bytes()
    has_appinfo_gate = ("The AppInfo.json file is missing".encode("utf-16le") in raw)
    has_webview2 = ("EBWebView".encode("utf-16le") in raw)
    has_mshtml = ("AtlAxWin140".encode("utf-16le") in raw)
    has_silent = ("ViewMediatorSilent".encode("utf-16le") in raw)
    has_adobenet_gate = ("Adobe Setup is not Authorized".encode("utf-16le") in raw)
    sig_ok, sig_detail = verify_authenticode(setup_path)
    ui_engine = "Edge WebView2 (EBWebView)" if has_webview2 else ("Classic Win32 MSHTML (AtlAxWin140)" if has_mshtml else "CLI/Unknown")
    return {
        "path": setup_path,
        "sig_ok": sig_ok,
        "sig_detail": sig_detail,
        "has_appinfo_gate": has_appinfo_gate,
        "has_adobenet_gate": has_adobenet_gate,
        "has_webview2": has_webview2,
        "has_silent": has_silent,
        "ui_engine": ui_engine,
    }


def extract_archive_single_exe(archive_path: Path, dest_dir: Path) -> Path:
    dest_dir.mkdir(parents=True, exist_ok=True)
    if archive_path.suffix.lower() == ".zip":
        with zipfile.ZipFile(archive_path, "r") as zf:
            zf.extract("Set-up.exe", dest_dir)
        return dest_dir / "Set-up.exe"

    # For .rar presets, try 7-Zip, WinRAR/UnRAR, or Windows 11 bsdtar (tar.exe supports RAR5)
    extractors = [
        [r"C:\Program Files\7-Zip\7z.exe", "x", "-y", f"-o{dest_dir}", str(archive_path)],
        [r"C:\Program Files\WinRAR\UnRAR.exe", "x", "-y", str(archive_path), str(dest_dir) + "\\"],
        ["tar", "-xf", str(archive_path), "-C", str(dest_dir)],
    ]
    for cmd in extractors:
        exe = cmd[0]
        if exe == "tar" or Path(exe).is_file():
            res = subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            if res.returncode == 0 and (dest_dir / "Set-up.exe").is_file():
                return dest_dir / "Set-up.exe"
    raise RuntimeError(f"Could not extract {archive_path.name}. Install 7-Zip or choose a .zip preset (v4.7/v5.2/v6.1).")


def resolve_setup_executable(
    setup_spec: str | None,
    template_dir: Path,
    allow_unsigned_setup: bool = False,
) -> dict:
    spec = (setup_spec or "v4.7.0.400").strip()

    # 1. Check if spec matches a built-in preset name or alias
    matched_preset_key: str | None = None
    for key, meta in SETUP_PRESETS.items():
        aliases = [a.strip().lower() for a in str(meta["aliases"]).split(",")]
        if spec.lower() == key.lower() or spec.lower() in aliases:
            matched_preset_key = key
            break

    if matched_preset_key == "v4.7.0.400" and (template_dir / "Set-up.exe").is_file():
        setup_path = template_dir / "Set-up.exe"
        is_preset_unsigned = False
    elif matched_preset_key is not None:
        meta = SETUP_PRESETS[matched_preset_key]
        preset_dir = template_dir / "setups" / matched_preset_key
        setup_path = preset_dir / "Set-up.exe"
        if not setup_path.is_file():
            arc_path = preset_dir / str(meta["archive"])
            print(f"[INFO] Downloading Set-up.exe preset '{matched_preset_key}' ({meta['archive']})...")
            download_file_resumable(str(meta["url"]), arc_path, {"User-Agent": "Mozilla/5.0"}, skip_existing=True)
            extract_archive_single_exe(arc_path, preset_dir)
            arc_path.unlink(missing_ok=True)
        is_preset_unsigned = not bool(meta["signed"])
    else:
        custom_path = Path(spec).expanduser().resolve()
        if not custom_path.is_file():
            avail = ", ".join(SETUP_PRESETS.keys())
            raise FileNotFoundError(
                f"Custom installer '{spec}' not found. Pass a valid file path or a preset ({avail})."
            )
        setup_path = custom_path
        is_preset_unsigned = False

    info = inspect_setup_binary(setup_path)
    print(f"[SETUP] Selected installer : {setup_path}")
    print(f"[SETUP] Signature          : {info['sig_detail']}")
    print(f"[SETUP] UI Engine          : {info['ui_engine']} | Headless --silent=1: {info['has_silent']}")

    if info["has_adobenet_gate"]:
        raise RuntimeError(
            f"{setup_path.name} is internal HDSetup CLI (requires ADOBENET domain/IPC pipe) and cannot run standalone. "
            f"Use Bootstrapper Set-up.exe (e.g. --setup v4.7.0.400) instead."
        )
    if info["has_appinfo_gate"]:
        raise RuntimeError(
            f"{setup_path.name} enforces Adobe Admin Console RSA-3072 AppInfo.json verification and WILL fail with "
            f"'Installer is corrupt' on CDN packages! Use --setup v4.7.0.400 (Adobe-signed) or one of v5.2/v6.1/v6.3/v6.5."
        )
    if not info["sig_ok"] and not (allow_unsigned_setup or is_preset_unsigned):
        raise RuntimeError(
            f"Custom Set-up.exe signature is not valid ({info['sig_detail']}). "
            f"Pass --allow-unsigned-setup if you intentionally want to use a modified Set-up.exe."
        )
    if not info["sig_ok"]:
        print("  [WARN] Using modified/unsigned Set-up.exe preset/binary; strict signature check on Set-up.exe will be relaxed.")

    return info


def build_accc_url_from_version(ver_str: str, platform: str = "win64") -> str:
    parts = ver_str.strip().split(".")
    if len(parts) < 4:
        raise ValueError(f"ACCC version must have at least 4 parts (e.g. 6.11.0.478.6 or 6.8.1.856), got: {ver_str}")
    main_ver = ".".join(parts[:3])
    build_ver = ".".join(parts[3:])
    underscored = "_".join(parts)
    return ACCC_URL_TEMPLATE.format(
        main_ver=main_ver, build_ver=build_ver, platform=platform, underscored_ver=underscored
    )


def ensure_installer_template(template_dir: Path) -> Path:
    setup_exe = template_dir / "Set-up.exe"
    single_cfg = template_dir / "single_resources" / "Config.xml"
    suite_cfg = template_dir / "suite_resources" / "Config.xml"

    if setup_exe.is_file() and single_cfg.is_file() and suite_cfg.is_file():
        ok, detail = verify_authenticode(setup_exe)
        if not ok:
            raise RuntimeError(f"Template Set-up.exe failed Authenticode check: {detail}")
        return template_dir

    print("[INFO] Bootstrapping installer_template (Adobe-signed Set-up.exe v4.7.0.400 + UI resources)...")
    template_dir.mkdir(parents=True, exist_ok=True)
    tmp_setup_zip = template_dir / "_setup_v47.zip"
    tmp_repo_zip = template_dir / "_repo.zip"

    download_file_resumable(TEMPLATE_SETUP_ZIP_URL, tmp_setup_zip, {"User-Agent": "Mozilla/5.0"}, skip_existing=False)
    with zipfile.ZipFile(tmp_setup_zip) as zf:
        zf.extract("Set-up.exe", template_dir)
    tmp_setup_zip.unlink(missing_ok=True)

    ok, detail = verify_authenticode(setup_exe)
    if not ok:
        setup_exe.unlink(missing_ok=True)
        raise RuntimeError(f"Downloaded Set-up.exe failed Adobe Authenticode verification: {detail}")
    print(f"  [SIGN] Verified Set-up.exe signature: {detail}")

    download_file_resumable(TEMPLATE_REPO_ZIP_URL, tmp_repo_zip, {"User-Agent": "Mozilla/5.0"}, skip_existing=False)
    with zipfile.ZipFile(tmp_repo_zip) as zf:
        for zi in zf.infolist():
            if zi.is_dir():
                continue
            parts = zi.filename.split("/", 1)
            if len(parts) < 2:
                continue
            rel = parts[1]
            if rel.startswith("resources/"):
                dst = template_dir / "single_resources" / rel[len("resources/"):]
                dst.parent.mkdir(parents=True, exist_ok=True)
                dst.write_bytes(zf.read(zi))
            elif rel.startswith("suite_installer/resources/"):
                dst = template_dir / "suite_resources" / rel[len("suite_installer/resources/"):]
                dst.parent.mkdir(parents=True, exist_ok=True)
                dst.write_bytes(zf.read(zi))
    tmp_repo_zip.unlink(missing_ok=True)
    return template_dir


def discover_latest_accc_url() -> str:
    try:
        req = urllib.request.Request(ADOBE_DIRECT_LINKS_PAGE, headers={"User-Agent": "Python-urllib/3.12"})
        with urllib.request.urlopen(req, timeout=12) as resp:
            html = resp.read().decode("utf-8", errors="replace")
        links = re.findall(
            r"https://ccmdls\.adobe\.com/AdobeProducts/StandaloneBuilds/ACCC/ESD/[^\s\"'<>]+win64[^\s\"'<>]+\.zip",
            html,
        )
        if links:
            return links[0]
    except Exception:
        pass
    return FALLBACK_ACCC_URL


def ensure_accc_support(
    cache_dir: Path,
    accc_zip_override: Path | None = None,
    accc_version_override: str | None = None,
) -> Path:
    tag = accc_version_override.replace(".", "_") if accc_version_override else (
        accc_zip_override.stem if accc_zip_override else "default"
    )
    support_dir = cache_dir / f"accc_support_{tag}"
    app_info = support_dir / "packages" / "ApplicationInfo.xml"
    pim_dll = support_dir / "resources" / "AdobePIM.dll"

    if app_info.is_file() and pim_dll.is_file():
        ok, _ = verify_authenticode(pim_dll)
        if ok:
            return support_dir

    zip_path: Path | None = None
    if accc_zip_override and accc_zip_override.is_file():
        zip_path = accc_zip_override
    elif accc_version_override:
        url = build_accc_url_from_version(accc_version_override)
        fname = url.rsplit("/", 1)[-1]
        zip_path = cache_dir / fname
        print(f"[INFO] Downloading requested ACCC version {accc_version_override}: {fname}")
        download_file_resumable(url, zip_path, ADOBE_DL_HEADERS, skip_existing=True)
    else:
        existing_zips = sorted(cache_dir.glob("ACCCx*.zip"), key=lambda p: p.stat().st_mtime, reverse=True)
        if existing_zips:
            zip_path = existing_zips[0]

    if zip_path is None:
        url = discover_latest_accc_url()
        fname = url.rsplit("/", 1)[-1]
        zip_path = cache_dir / fname
        print(f"[INFO] Downloading official Adobe Creative Cloud support archive: {fname}")
        download_file_resumable(url, zip_path, ADOBE_DL_HEADERS, skip_existing=True)

    print(f"[INFO] Extracting ACCC support files from {zip_path.name}...")
    if support_dir.exists():
        shutil.rmtree(support_dir)
    support_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(zip_path, "r") as zf:
        for zi in zf.infolist():
            if zi.filename.startswith("packages/") or zi.filename.startswith("resources/"):
                zf.extract(zi, support_dir)

    ok, detail = verify_authenticode(pim_dll)
    if not ok:
        raise RuntimeError(f"AdobePIM.dll failed Authenticode check: {detail}")
    return support_dir


# ---------------------------------------------------------------------------
# Product & Dependency Downloading
# ---------------------------------------------------------------------------

def write_driver_xml(
    app_json: dict,
    out_xml: Path,
    langs: list[str],
    app_esd_dir: str,
    dep_esd_map: dict[str, str],
) -> None:
    driver_info = ET.Element("DriverInfo")
    prod_info = ET.SubElement(driver_info, "ProductInfo")
    raw_name = str(app_json.get("Name", app_json["SAPCode"]))
    full_name = raw_name if raw_name.startswith("Adobe ") else f"Adobe {raw_name}"

    for k, v in {
        "Name": full_name,
        "SAPCode": app_json["SAPCode"],
        "CodexVersion": app_json["CodexVersion"],
        "BaseVersion": app_json["BaseVersion"],
        "Platform": app_json["Platform"],
        "EsdDirectory": app_esd_dir,
    }.items():
        ET.SubElement(prod_info, k).text = str(v)

    dep_list = app_json.get("Dependencies", {}).get("Dependency", [])
    if dep_list:
        deps_el = ET.SubElement(prod_info, "Dependencies")
        for d in dep_list:
            dep_sap = d["SAPCode"]
            dep_el = ET.SubElement(deps_el, "Dependency")
            ET.SubElement(dep_el, "SAPCode").text = dep_sap
            ET.SubElement(dep_el, "BaseVersion").text = str(d["BaseVersion"])
            ET.SubElement(dep_el, "EsdDirectory").text = dep_esd_map.get(dep_sap, f"./{dep_sap}")

    if "IsNonCCProduct" in app_json and "IsNglEnabled" in app_json:
        ET.SubElement(prod_info, "IsNonCCProduct").text = str(app_json["IsNonCCProduct"])
        ET.SubElement(prod_info, "IsNglEnabled").text = str("NglLicensingInfo" in app_json)

    lang_root = ET.SubElement(prod_info, "SupportedLanguages")
    avail_locs = app_json.get("SupportedLanguages", {}).get("Language", [])
    if langs[0] not in ("mul", "all"):
        for lg in langs:
            el = ET.SubElement(lang_root, "Language")
            el.set("locale", lg)
    elif avail_locs and avail_locs[0].get("locale") != "mul":
        for lc in avail_locs:
            el = ET.SubElement(lang_root, "Language")
            el.set("locale", lc["locale"])
    else:
        el = ET.SubElement(lang_root, "Language")
        el.set("locale", "en_US")

    if "MinimumSupportedClientVersion" in app_json and "HDBuilderVersion" in app_json:
        ET.SubElement(prod_info, "MinimumSupportedClientVersion").text = str(app_json["MinimumSupportedClientVersion"])
        ET.SubElement(prod_info, "HDBuilderVersion").text = str(app_json["HDBuilderVersion"])

    if app_json.get("SAPCode") == "LTRM":
        req_info = ET.SubElement(driver_info, "RequestInfo")
        ET.SubElement(req_info, "IsEnterpriseDeployment").text = "true"

    tree = ET.ElementTree(driver_info)
    ET.indent(tree, space="    ", level=0)
    out_xml.parent.mkdir(parents=True, exist_ok=True)
    tree.write(out_xml, encoding="utf-8", xml_declaration=True)


def fetch_app_json(build_guid: str, headers: dict[str, str]) -> dict:
    req_hdrs = dict(headers)
    req_hdrs["x-adobe-build-guid"] = build_guid
    raw = http_get_bytes(ADOBE_APP_JSON_URL, req_hdrs, timeout=30)
    return json.loads(raw.decode("utf-8"))


def download_hd_product_to_cache(
    prod_entry: dict,
    catalog: dict,
    langs: list[str],
    platform: str,
    target_os: str,
    cache_products_dir: Path,
    headers: dict[str, str],
    skip_existing: bool = True,
    all_speech_packs: bool = False,
) -> dict:
    """
    Downloads a main HD application and all of its BaseVersion-matched dependencies
    into versioned cache folders under cache_products_dir, returning a manifest dict.
    """
    sap = prod_entry["sapCode"]
    ver = prod_entry["productVersion"]
    app_cache_dir = cache_products_dir / f"{sap}_{ver}"
    app_cache_dir.mkdir(parents=True, exist_ok=True)

    print(f"\n=== Preparing {prod_entry['displayName']} ({sap} {ver}) ===")
    raw_json = fetch_app_json(prod_entry["buildGuid"], headers)
    filtered_json, pkgs = filter_app_json(raw_json, langs, platform, target_os, all_speech_packs)
    (app_cache_dir / "Application.json").write_text(json.dumps(filtered_json), encoding="utf-8")

    cdn = filtered_json["Cdn"]["Secure"]
    core_cnt = sum(1 for p in pkgs if p.get("Type") == "core")
    print(f"[INFO] {sap} {ver}: {core_cnt} core + {len(pkgs) - core_cnt} non-core payload(s)")

    for pkg in pkgs:
        url = cdn + pkg["Path"]
        fname = Path(pkg["Path"]).name
        expected = int(pkg.get("DownloadSize", 0) or 0)
        download_file_resumable(url, app_cache_dir / fname, headers, expected_size=expected, skip_existing=skip_existing)

    resolved_deps: list[dict] = []
    for dep in filtered_json.get("Dependencies", {}).get("Dependency", []):
        dep_sap = dep["SAPCode"]
        dep_base = str(dep["BaseVersion"])
        dep_entry = resolve_dependency_entry(catalog["deps"], dep_sap, dep_base, platform)
        dep_ver = dep_entry["productVersion"]
        dep_cache_dir = cache_products_dir / f"{dep_sap}_{dep_base}_{dep_ver}"
        dep_cache_dir.mkdir(parents=True, exist_ok=True)

        print(f"  -> Dependency {dep_sap} (BaseVersion {dep_base} -> {dep_ver}, {dep_entry['appPlatform']})")
        dep_raw_json = fetch_app_json(dep_entry["buildGuid"], headers)
        dep_filtered_json, dep_pkgs = filter_app_json(dep_raw_json, langs, dep_entry["appPlatform"], target_os, all_speech_packs)
        (dep_cache_dir / "Application.json").write_text(json.dumps(dep_filtered_json), encoding="utf-8")

        dep_cdn = dep_filtered_json["Cdn"]["Secure"]
        for dpkg in dep_pkgs:
            durl = dep_cdn + dpkg["Path"]
            dfname = Path(dpkg["Path"]).name
            dexpected = int(dpkg.get("DownloadSize", 0) or 0)
            download_file_resumable(durl, dep_cache_dir / dfname, headers, expected_size=dexpected, skip_existing=skip_existing)

        resolved_deps.append(
            {
                "sapCode": dep_sap,
                "baseVersion": dep_base,
                "productVersion": dep_ver,
                "cacheDir": dep_cache_dir,
            }
        )

    return {
        "sapCode": sap,
        "displayName": prod_entry["displayName"],
        "productVersion": ver,
        "codexVersion": filtered_json.get("CodexVersion", ver),
        "baseVersion": filtered_json.get("BaseVersion", ""),
        "platform": filtered_json.get("Platform", platform),
        "langs": langs,
        "cacheDir": app_cache_dir,
        "appJson": filtered_json,
        "dependencies": resolved_deps,
        "icons": prod_entry.get("icons", {}),
    }


def download_acrobat_standalone(prod_entry: dict, catalog_cdn: str, out_dir: Path, headers: dict[str, str], skip_existing: bool) -> Path:
    manifest_url = catalog_cdn + prod_entry["manifestURL"]
    raw_xml = http_get_bytes(manifest_url, headers)
    manifest = ET.fromstring(raw_xml)
    full_asset = None
    for asset in manifest.findall("./asset_list/asset"):
        if asset.find(".//baseVersion") is None:
            full_asset = asset
            break
    if full_asset is None:
        assets = manifest.findall("./asset_list/asset")
        if not assets:
            raise RuntimeError("No Acrobat assets found in manifest.xml")
        full_asset = assets[0]

    asset_path = full_asset.findtext("./asset_path") or ""
    asset_size = int(full_asset.findtext("./asset_size") or "0")
    dest = out_dir / f"Adobe_APRO_{prod_entry['productVersion']}_{prod_entry['appPlatform']}" / Path(asset_path).name
    print(f"\n=== Downloading Adobe Acrobat Full Installer ({dest.name}) ===")
    return download_file_resumable(asset_path, dest, ADOBE_DL_HEADERS, expected_size=asset_size, skip_existing=skip_existing)


# ---------------------------------------------------------------------------
# Installer Assembly (Single & Suite) + Verification
# ---------------------------------------------------------------------------

def link_or_copy(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    if dst.exists():
        dst.unlink()
    try:
        os.link(src, dst)
    except OSError:
        shutil.copy2(src, dst)


def link_tree(src: Path, dst: Path) -> None:
    for path in sorted(src.rglob("*")):
        target = dst / path.relative_to(src)
        if path.is_dir():
            target.mkdir(parents=True, exist_ok=True)
        else:
            link_or_copy(path, target)


def calc_extract_size(app_json: dict) -> str:
    pkgs = app_json.get("Packages", {}).get("Package", [])
    return str(sum(int(p.get("ExtractSize", 0) or 0) for p in pkgs))


def write_sha256sums(folder: Path) -> int:
    files = sorted(p for p in folder.rglob("*") if p.is_file() and p.name != "SHA256SUMS.txt")
    with (folder / "SHA256SUMS.txt").open("w", encoding="utf-8", newline="\n") as out:
        for path in files:
            with path.open("rb") as stream:
                digest = hashlib.file_digest(stream, "sha256").hexdigest()
            out.write(f"{digest}  {path.relative_to(folder).as_posix()}\n")
    return len(files) + 1


def pack_zip_stored(folder: Path, zip_path: Path) -> Path:
    if zip_path.exists():
        zip_path.unlink()
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_STORED, allowZip64=True) as zf:
        for path in sorted(p for p in folder.rglob("*") if p.is_file()):
            zf.write(path, path.relative_to(folder).as_posix())
    return zip_path


def ensure_suite_icons_for_app(icons_dir: Path, sap_code: str, catalog_icons: dict[str, str]) -> str:
    prefix = sap_code.lower()
    if all((icons_dir / f"{prefix}{sz}.png").is_file() for sz in ICON_SIZES):
        return prefix

    # Try downloading from Adobe catalog icon URLs if available
    if catalog_icons:
        ok_all = True
        for target_sz in ICON_SIZES:
            dst = icons_dir / f"{prefix}{target_sz}.png"
            if dst.is_file():
                continue
            candidates = CATALOG_ICON_FALLBACK_MAP.get(target_sz, ())
            chosen_url = next((catalog_icons[c] for c in candidates if c in catalog_icons), None)
            if not chosen_url:
                chosen_url = next(iter(catalog_icons.values()), None)
            if chosen_url:
                try:
                    raw = http_get_bytes(chosen_url, {"User-Agent": "Creative Cloud"}, timeout=15)
                    dst.write_bytes(raw)
                except Exception:
                    ok_all = False
            else:
                ok_all = False
        if ok_all and all((icons_dir / f"{prefix}{sz}.png").is_file() for sz in ICON_SIZES):
            return prefix

    return "cloud"


def assemble_single_package(
    app_manifest: dict,
    out_root: Path,
    template_dir: Path,
    setup_info: dict,
    accc_support_dir: Path,
    create_zip: bool = True,
) -> Path:
    sap = app_manifest["sapCode"]
    ver = app_manifest["productVersion"]
    plat = app_manifest["platform"]
    pkg_name = f"Adobe_{sap}_{ver}_{plat}"
    out_dir = out_root / pkg_name

    if out_dir.exists():
        shutil.rmtree(out_dir)
    out_dir.mkdir(parents=True)

    print(f"\n[BUILD] Assembling single installer: {pkg_name}")
    shutil.copy2(setup_info["path"], out_dir / "Set-up.exe")
    link_tree(accc_support_dir / "packages", out_dir / "packages")
    link_tree(accc_support_dir / "resources", out_dir / "resources")
    link_tree(template_dir / "single_resources", out_dir / "resources")

    prods_dir = out_dir / "products"
    link_tree(app_manifest["cacheDir"], prods_dir / sap)

    dep_esd_map: dict[str, str] = {}
    for dep in app_manifest["dependencies"]:
        dsap = dep["sapCode"]
        link_tree(dep["cacheDir"], prods_dir / dsap)
        dep_esd_map[dsap] = f"./{dsap}"

    write_driver_xml(
        app_json=app_manifest["appJson"],
        out_xml=prods_dir / "Driver.xml",
        langs=app_manifest["langs"],
        app_esd_dir=f"./{sap}",
        dep_esd_map=dep_esd_map,
    )

    sig_check_block = ""
    if setup_info["sig_ok"]:
        sig_check_block = """$sig = Get-AuthenticodeSignature -LiteralPath $setup
if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'Adobe') {
    throw "Invalid Authenticode signature on Set-up.exe: $($sig.Status)"
}
"""

    ps_script = f"""param(
    [switch]$Silent,
    [string]$InstallDir = '',
    [string]$InstallLanguage = ''
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$setup = Join-Path $root 'Set-up.exe'
{sig_check_block}if (-not (Test-Path -LiteralPath (Join-Path $root 'packages\\ApplicationInfo.xml'))) {{
    throw 'Missing packages\\ApplicationInfo.xml'
}}
if (-not (Test-Path -LiteralPath (Join-Path $root 'products\\Driver.xml'))) {{
    throw 'Missing products\\Driver.xml'
}}
$setupArgs = @()
if ($Silent) {{ $setupArgs += '--silent=1' }}
if ($InstallDir) {{ $setupArgs += "--installDir=`"$InstallDir`"" }}
if ($InstallLanguage) {{ $setupArgs += "--installLanguage=$InstallLanguage" }}
if ($setupArgs.Count -gt 0) {{
    $p = Start-Process -FilePath $setup -ArgumentList ($setupArgs -join ' ') -WorkingDirectory $root -Wait -PassThru
}} else {{
    $p = Start-Process -FilePath $setup -WorkingDirectory $root -Wait -PassThru
}}
if ($p.ExitCode -ne 0) {{
    throw "Adobe installer exited with code $($p.ExitCode)"
}}
"""
    (out_dir / "Install.ps1").write_text(ps_script, encoding="utf-8", newline="\r\n")

    silent_ps = """param(
    [string]$InstallDir = '',
    [string]$InstallLanguage = ''
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
& (Join-Path $root 'Install.ps1') -Silent -InstallDir $InstallDir -InstallLanguage $InstallLanguage
"""
    (out_dir / "Install-Silent.ps1").write_text(silent_ps, encoding="utf-8", newline="\r\n")

    readme = f"""Adobe {app_manifest['displayName']} {ver} ({plat}, Offline Installer)

How to install:
  1. Extract the entire archive to a local folder (do NOT run directly inside WinRAR/7-Zip/Explorer preview).
  2. GUI mode: Double-click Set-up.exe (or run Install.ps1 in PowerShell).
  3. Headless / No-WebView mode (for machines with old/broken WebView or stripped IE/MSHTML):
     Run Install-Silent.ps1 in PowerShell (or: Set-up.exe --silent=1).

Installer details:
  - Set-up.exe UI engine : {setup_info['ui_engine']}
  - Set-up.exe signature : {setup_info['sig_detail']}
  - Activation still requires a valid Adobe account/subscription.
"""
    (out_dir / "README.txt").write_text(readme, encoding="utf-8", newline="\r\n")
    total_files = write_sha256sums(out_dir)

    verify_installer_folder(out_dir, require_valid_setup_sig=setup_info["sig_ok"])
    if create_zip:
        zip_path = out_root / f"{pkg_name}.zip"
        print(f"[ZIP] Packing {zip_path.name} ({total_files} files)...")
        pack_zip_stored(out_dir, zip_path)
        print(f"[DONE] {zip_path} ({format_bytes(zip_path.stat().st_size).strip()})")
    return out_dir


def assemble_suite_package(
    app_manifests: list[dict],
    out_root: Path,
    template_dir: Path,
    setup_info: dict,
    accc_support_dir: Path,
    suite_name: str | None = None,
    create_zip: bool = True,
) -> Path:
    codes_slug = "_".join(f"{m['sapCode']}_{m['productVersion']}" for m in app_manifests)
    if len(codes_slug) > 60:
        codes_slug = "_".join(m["sapCode"] for m in app_manifests) + "_Suite"
    pkg_name = f"Adobe_Suite_{codes_slug}_Win64"
    out_dir = out_root / pkg_name

    if out_dir.exists():
        shutil.rmtree(out_dir)
    out_dir.mkdir(parents=True)

    print(f"\n[BUILD] Assembling combined Suite installer: {pkg_name}")
    shutil.copy2(setup_info["path"], out_dir / "Set-up.exe")
    link_tree(accc_support_dir / "packages", out_dir / "packages")
    link_tree(accc_support_dir / "resources", out_dir / "resources")
    link_tree(template_dir / "single_resources", out_dir / "resources")
    link_tree(template_dir / "suite_resources", out_dir / "resources")
    shutil.copy2(template_dir / "suite_resources" / "Config.xml", out_dir / "resources" / "Config.suite.xml")
    shutil.copy2(template_dir / "single_resources" / "Config.xml", out_dir / "resources" / "Config.single.xml")

    prods_dir = out_dir / "products"
    prods_dir.mkdir(parents=True, exist_ok=True)

    # Detect if multiple versions of same SAPCode or multiple BaseVersions of same dependency exist
    app_sap_counts: dict[str, int] = {}
    dep_base_versions: dict[str, set[str]] = {}
    for m in app_manifests:
        app_sap_counts[m["sapCode"]] = app_sap_counts.get(m["sapCode"], 0) + 1
        for d in m["dependencies"]:
            dep_base_versions.setdefault(d["sapCode"], set()).add(d["baseVersion"])

    suite_el = ET.Element("SuiteInfo")
    ET.SubElement(suite_el, "SuiteName").text = suite_name or (
        "Adobe " + " + ".join(f"{m['displayName']} {m['codexVersion']}" for m in app_manifests)
    )
    ET.SubElement(suite_el, "CodexVersion").text = app_manifests[0]["codexVersion"]
    sup_langs_el = ET.SubElement(suite_el, "SupportedLanguages")
    for flag in ("IsNonCCSuite", "IsAAMRequired", "IsCCDRequired"):
        ET.SubElement(suite_el, flag).text = "false"

    def attach_icons(parent: ET.Element, icon_prefix: str) -> None:
        ic_node = ET.SubElement(parent, "Icons")
        for sz in ICON_SIZES:
            sz_el = ET.SubElement(ic_node, f"Size{sz}")
            ET.SubElement(sz_el, "path").text = f"./resources/icons/{icon_prefix}{sz}.png"

    attach_icons(suite_el, "cloud")
    prod_infos_el = ET.SubElement(suite_el, "ProductInfos")
    all_locales: list[str] = []
    icons_dir = out_dir / "resources" / "icons"

    for m in app_manifests:
        sap = m["sapCode"]
        ver = m["productVersion"]
        app_folder_name = f"{sap}_{ver}" if app_sap_counts[sap] > 1 else sap
        link_tree(m["cacheDir"], prods_dir / app_folder_name)

        dep_esd_map: dict[str, str] = {}
        for d in m["dependencies"]:
            dsap = d["sapCode"]
            dbase = d["baseVersion"]
            dep_folder_name = f"{dsap}_{dbase}" if len(dep_base_versions[dsap]) > 1 else dsap
            if not (prods_dir / dep_folder_name / "Application.json").is_file():
                link_tree(d["cacheDir"], prods_dir / dep_folder_name)
            dep_esd_map[dsap] = f"./{dep_folder_name}"

        # Also generate standalone {app_folder_name}-Driver.xml + Install-{app_folder_name}.ps1
        driver_name = f"{app_folder_name}-Driver.xml"
        write_driver_xml(
            app_json=m["appJson"],
            out_xml=prods_dir / driver_name,
            langs=m["langs"],
            app_esd_dir=f"./{app_folder_name}",
            dep_esd_map=dep_esd_map,
        )

        # Add ProductInfo to SuiteInfo.xml
        aj = m["appJson"]
        p_el = ET.SubElement(prod_infos_el, "ProductInfo")
        disp = (
            aj.get("AddRemoveInfo", {}).get("DisplayName", {}).get("Language", [{}])[0].get("value")
            or f"Adobe {m['displayName']}"
        )
        if app_sap_counts[sap] > 1:
            disp = f"{disp} ({ver})"
        ET.SubElement(p_el, "Name").text = disp
        ET.SubElement(p_el, "InstallerType").text = "HD"
        ET.SubElement(p_el, "IsSelected").text = "true"
        ET.SubElement(p_el, "HideProductLaunch").text = "true"
        icon_prefix = ensure_suite_icons_for_app(icons_dir, sap, m.get("icons", {}))
        attach_icons(p_el, icon_prefix)

        ins_el = ET.SubElement(p_el, "InstallData")
        hd_el = ET.SubElement(ins_el, "HDData")
        for k, v in {
            "SAPCode": sap,
            "CodexVersion": aj.get("CodexVersion", ver),
            "BaseVersion": aj.get("BaseVersion", ""),
            "Platform": aj.get("Platform", "win64"),
            "EsdDirectory": f"./{app_folder_name}",
            "InstallSize": calc_extract_size(aj),
        }.items():
            ET.SubElement(hd_el, k).text = str(v)

        for lc in aj.get("SupportedLanguages", {}).get("Language", []):
            loc = lc.get("locale")
            if loc and loc != "mul" and loc not in all_locales:
                all_locales.append(loc)
        for lg in m["langs"]:
            if lg not in ("mul", "all") and lg not in all_locales:
                all_locales.append(lg)

        if m["dependencies"]:
            deps_el = ET.SubElement(hd_el, "Dependencies")
            for d in m["dependencies"]:
                dsap = d["sapCode"]
                dep_aj = json.loads((d["cacheDir"] / "Application.json").read_text(encoding="utf-8"))
                d_el = ET.SubElement(deps_el, "Dependency")
                for k, v in {
                    "SAPCode": dsap,
                    "BaseVersion": d["baseVersion"],
                    "EsdDirectory": dep_esd_map[dsap],
                    "InstallSize": calc_extract_size(dep_aj) or "0",
                }.items():
                    ET.SubElement(d_el, k).text = str(v)

        if sap == "LTRM":
            req_el = ET.SubElement(ins_el, "RequestInfo")
            ET.SubElement(req_el, "IsEnterpriseDeployment").text = "true"

        single_ps = f"""param(
    [switch]$Silent,
    [string]$InstallDir = '',
    [string]$InstallLanguage = ''
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$setup = Join-Path $root 'Set-up.exe'
$suiteXml = Join-Path $root 'products\\SuiteInfo.xml'
$suiteBak = Join-Path $root 'products\\SuiteInfo.xml.bak'
$driverXml = Join-Path $root 'products\\Driver.xml'
if (Test-Path -LiteralPath $suiteXml) {{ Move-Item -LiteralPath $suiteXml -Destination $suiteBak -Force }}
Copy-Item -LiteralPath (Join-Path $root 'products\\{driver_name}') -Destination $driverXml -Force
Copy-Item -LiteralPath (Join-Path $root 'resources\\Config.single.xml') -Destination (Join-Path $root 'resources\\Config.xml') -Force
try {{
    $setupArgs = @()
    if ($Silent) {{ $setupArgs += '--silent=1' }}
    if ($InstallDir) {{ $setupArgs += "--installDir=`"$InstallDir`"" }}
    if ($InstallLanguage) {{ $setupArgs += "--installLanguage=$InstallLanguage" }}
    if ($setupArgs.Count -gt 0) {{
        $p = Start-Process -FilePath $setup -ArgumentList ($setupArgs -join ' ') -WorkingDirectory $root -Wait -PassThru
    }} else {{
        $p = Start-Process -FilePath $setup -WorkingDirectory $root -Wait -PassThru
    }}
    if ($p.ExitCode -ne 0) {{ throw "Adobe {app_folder_name} installer exited with code $($p.ExitCode)" }}
}} finally {{
    if (Test-Path -LiteralPath $driverXml) {{ Remove-Item -LiteralPath $driverXml -Force }}
    if (Test-Path -LiteralPath $suiteBak) {{ Move-Item -LiteralPath $suiteBak -Destination $suiteXml -Force }}
    Copy-Item -LiteralPath (Join-Path $root 'resources\\Config.suite.xml') -Destination (Join-Path $root 'resources\\Config.xml') -Force
}}
"""
        (out_dir / f"Install-{app_folder_name}.ps1").write_text(single_ps, encoding="utf-8", newline="\r\n")

    for loc in (all_locales or ["en_US"]):
        ET.SubElement(sup_langs_el, "Locale").text = loc

    tree = ET.ElementTree(suite_el)
    ET.indent(tree, space="    ", level=0)
    with io.open(prods_dir / "SuiteInfo.xml", "wb") as fh:
        fh.write(b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n')
        tree.write(fh, encoding="utf-8", xml_declaration=False)

    suite_ps = """param(
    [switch]$Silent,
    [string]$InstallDir = '',
    [string]$InstallLanguage = ''
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$setup = Join-Path $root 'Set-up.exe'
$driver = Join-Path $root 'products\\Driver.xml'
if (Test-Path -LiteralPath $driver) { Remove-Item -LiteralPath $driver -Force }
Copy-Item -LiteralPath (Join-Path $root 'resources\\Config.suite.xml') -Destination (Join-Path $root 'resources\\Config.xml') -Force
$setupArgs = @()
if ($Silent) { $setupArgs += '--silent=1' }
if ($InstallDir) { $setupArgs += "--installDir=`"$InstallDir`"" }
if ($InstallLanguage) { $setupArgs += "--installLanguage=$InstallLanguage" }
if ($setupArgs.Count -gt 0) {
    $p = Start-Process -FilePath $setup -ArgumentList ($setupArgs -join ' ') -WorkingDirectory $root -Wait -PassThru
} else {
    $p = Start-Process -FilePath $setup -WorkingDirectory $root -Wait -PassThru
}
if ($p.ExitCode -ne 0) { throw "Adobe Suite installer exited with code $($p.ExitCode)" }
"""
    (out_dir / "Install-Suite.ps1").write_text(suite_ps, encoding="utf-8", newline="\r\n")

    suite_silent_ps = """param(
    [string]$InstallDir = '',
    [string]$InstallLanguage = ''
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
& (Join-Path $root 'Install-Suite.ps1') -Silent -InstallDir $InstallDir -InstallLanguage $InstallLanguage
"""
    (out_dir / "Install-Silent.ps1").write_text(suite_silent_ps, encoding="utf-8", newline="\r\n")

    app_lines = "\n".join(f"  - {m['displayName']} ({m['sapCode']} {m['productVersion']})" for m in app_manifests)
    readme = f"""Adobe Offline Suite Installer

Included applications:
{app_lines}

How to install:
  1. Extract the entire archive to a local folder (do NOT run from inside WinRAR/7-Zip/Explorer preview).
  2. GUI mode: Double-click Set-up.exe (or run Install-Suite.ps1),
     OR run Install-<SAPCode>.ps1 in PowerShell to install an individual app.
  3. Headless / No-WebView mode (for machines with old/broken WebView or stripped IE/MSHTML):
     Run Install-Silent.ps1 in PowerShell (or Install-<SAPCode>.ps1 -Silent / Set-up.exe --silent=1).

Installer details:
  - Set-up.exe UI engine : {setup_info['ui_engine']}
  - Set-up.exe signature : {setup_info['sig_detail']}
"""
    (out_dir / "README.txt").write_text(readme, encoding="utf-8", newline="\r\n")
    total_files = write_sha256sums(out_dir)

    verify_installer_folder(out_dir, require_valid_setup_sig=setup_info["sig_ok"])
    if create_zip:
        zip_path = out_root / f"{pkg_name}.zip"
        print(f"[ZIP] Packing {zip_path.name} ({total_files} files)...")
        pack_zip_stored(out_dir, zip_path)
        print(f"[DONE] {zip_path} ({format_bytes(zip_path.stat().st_size).strip()})")
    return out_dir


def verify_installer_folder(folder: Path, require_valid_setup_sig: bool = True) -> None:
    setup_exe = folder / "Set-up.exe"
    pim_dll = folder / "resources" / "AdobePIM.dll"
    app_info_xml = folder / "packages" / "ApplicationInfo.xml"
    config_xml = folder / "resources" / "Config.xml"
    carousel_html = folder / "resources" / "carousel" / "index.html"

    for req_file in (setup_exe, pim_dll, app_info_xml, config_xml, carousel_html):
        if not req_file.is_file():
            raise RuntimeError(f"[VERIFY FAIL] Missing required file: {req_file}")

    if list(folder.rglob("dxgidebug.dll")):
        raise RuntimeError(f"[VERIFY FAIL] Forbidden DXGIDebug.dll found inside {folder}")

    pim_ok, pim_detail = verify_authenticode(pim_dll)
    if not pim_ok:
        raise RuntimeError(f"[VERIFY FAIL] Authenticode invalid on AdobePIM.dll: {pim_detail}")

    setup_info = inspect_setup_binary(setup_exe)
    if setup_info["has_appinfo_gate"] and not (folder / "resources" / "AppInfo.json").is_file():
        raise RuntimeError(
            f"[VERIFY FAIL] {setup_exe.name} requires Admin Console resources/AppInfo.json which is missing!"
        )
    if require_valid_setup_sig and not setup_info["sig_ok"]:
        raise RuntimeError(f"[VERIFY FAIL] Authenticode invalid on Set-up.exe: {setup_info['sig_detail']}")

    ET.parse(app_info_xml)
    ET.parse(config_xml)

    suite_xml = folder / "products" / "SuiteInfo.xml"
    driver_xml = folder / "products" / "Driver.xml"
    if not suite_xml.is_file() and not driver_xml.is_file():
        raise RuntimeError("[VERIFY FAIL] Neither products/SuiteInfo.xml nor products/Driver.xml exists")

    esd_dirs: list[str] = []
    if suite_xml.is_file():
        st_root = ET.parse(suite_xml).getroot()
        esd_dirs.extend(el.text for el in st_root.findall(".//EsdDirectory") if el.text)
        for ic in st_root.findall(".//Icons//path"):
            if not ic.text or not (folder / ic.text).resolve().is_file():
                raise RuntimeError(f"[VERIFY FAIL] Missing Suite icon: {ic.text}")
    if driver_xml.is_file():
        drv_root = ET.parse(driver_xml).getroot()
        esd_dirs.extend(el.text for el in drv_root.findall(".//EsdDirectory") if el.text)

    checked_dirs: set[Path] = set()
    for esd in esd_dirs:
        pdir = (folder / "products" / esd).resolve()
        if pdir in checked_dirs:
            continue
        checked_dirs.add(pdir)
        aj_path = pdir / "Application.json"
        if not aj_path.is_file():
            raise RuntimeError(f"[VERIFY FAIL] Missing Application.json in {pdir}")
        aj = json.loads(aj_path.read_text(encoding="utf-8"))
        for pkg in aj.get("Packages", {}).get("Package", []):
            fn = Path(pkg["Path"]).name
            fp = pdir / fn
            expected = int(pkg.get("DownloadSize", 0) or 0)
            if not fp.is_file():
                raise RuntimeError(f"[VERIFY FAIL] Missing payload {pdir.name}/{fn}")
            if expected > 0 and fp.stat().st_size != expected:
                raise RuntimeError(
                    f"[VERIFY FAIL] Size mismatch on {pdir.name}/{fn}: got {fp.stat().st_size}, expected {expected}"
                )

    print(f"  [VERIFY OK] {folder.name}: Authenticode Valid, XML manifests & {len(checked_dirs)} ESD payload dir(s) intact.")


# ---------------------------------------------------------------------------
# Offline Repack from Existing products/ Directory
# ---------------------------------------------------------------------------

def load_manifests_from_products_dir(products_dir: Path, filter_codes: list[str] | None = None) -> list[dict]:
    discovered_apps: list[dict] = []
    all_dirs: dict[str, Path] = {d.name: d for d in sorted(products_dir.iterdir()) if d.is_dir() and (d / "Application.json").is_file()}

    for name, d in all_dirs.items():
        aj = json.loads((d / "Application.json").read_text(encoding="utf-8"))
        if not aj.get("AddRemoveInfo") or aj.get("IsSTI") is not False:
            continue
        sap = aj["SAPCode"]
        if filter_codes and sap.upper() not in filter_codes and name.upper() not in filter_codes:
            continue

        deps = []
        for dep in aj.get("Dependencies", {}).get("Dependency", []):
            dsap = dep["SAPCode"]
            dbase = str(dep["BaseVersion"])
            # Match either {dsap}_{dbase}* or {dsap}
            candidates = [
                cand_dir for cand_name, cand_dir in all_dirs.items()
                if cand_name == dsap or cand_name.startswith(f"{dsap}_{dbase}")
            ]
            if not candidates:
                raise RuntimeError(f"Missing dependency directory for {dsap} (BaseVersion {dbase}) in {products_dir}")
            dep_dir = candidates[0]
            dep_aj = json.loads((dep_dir / "Application.json").read_text(encoding="utf-8"))
            deps.append(
                {
                    "sapCode": dsap,
                    "baseVersion": dbase,
                    "productVersion": dep_aj.get("ProductVersion", dbase),
                    "cacheDir": dep_dir,
                }
            )

        avail_langs = [
            lc["locale"]
            for lc in aj.get("SupportedLanguages", {}).get("Language", [])
            if lc.get("locale") and lc.get("locale") != "mul"
        ] or ["en_US"]

        disp = (
            aj.get("AddRemoveInfo", {}).get("DisplayName", {}).get("Language", [{}])[0].get("value", sap)
            .removeprefix("Adobe ")
        )
        discovered_apps.append(
            {
                "sapCode": sap,
                "displayName": disp,
                "productVersion": aj.get("ProductVersion", aj.get("CodexVersion", "1.0")),
                "codexVersion": aj.get("CodexVersion", "1.0"),
                "baseVersion": aj.get("BaseVersion", ""),
                "platform": aj.get("Platform", "win64"),
                "langs": avail_langs,
                "cacheDir": d,
                "appJson": aj,
                "dependencies": deps,
                "icons": {},
            }
        )
    return discovered_apps


# ---------------------------------------------------------------------------
# Spec Parsing & Interactive Wizard
# ---------------------------------------------------------------------------

def flatten_tokens(val: str | list[str] | None) -> str:
    if val is None:
        return ""
    if isinstance(val, list):
        return ",".join(val)
    return val


def parse_app_specs(spec_val: str | list[str], default_version: str | None = None) -> list[tuple[str, str | None]]:
    """
    Parses '-s PHSP,AEFT=26.5.3.9,AME@26.5.3.4' or list tokens into [('PHSP', None), ...].
    """
    spec_str = flatten_tokens(spec_val)
    specs: list[tuple[str, str | None]] = []
    for raw in spec_str.split(","):
        token = raw.strip()
        if not token:
            continue
        if "=" in token:
            code, ver = token.split("=", 1)
            specs.append((code.strip().upper(), ver.strip() or None))
        elif "@" in token:
            code, ver = token.split("@", 1)
            specs.append((code.strip().upper(), ver.strip() or None))
        else:
            specs.append((token.upper(), default_version))
    return specs


def select_version_from_catalog(app_info: dict, requested_ver: str | None) -> dict:
    versions: OrderedDict = app_info["versions"]
    if not versions:
        raise RuntimeError(f"No downloadable versions found for {app_info['sapCode']}")

    if requested_ver and requested_ver.lower() != "latest":
        if requested_ver in versions:
            return versions[requested_ver]
        # Prefix match fallback (e.g., '-s AEFT=26.5.3' matching '26.5.3.9')
        prefix_matches = [v for k, v in versions.items() if k.startswith(requested_ver)]
        if prefix_matches:
            return prefix_matches[0]
        avail = ", ".join(versions.keys())
        raise KeyError(f"Version '{requested_ver}' not found for {app_info['sapCode']}. Available: {avail}")

    # First item in catalog XML for a product/platform is the newest release; verify by sorting just in case
    best_key = max(versions.keys(), key=parse_version_tuple)
    return versions[best_key]


def run_interactive_wizard(base_dir: Path) -> argparse.Namespace:
    print("=" * 68)
    print(f"  Universal Adobe Offline Packager v{SCRIPT_VERSION} (Interactive Mode)")
    print("=" * 68)
    platform = (input("Platform [win64/winarm64/win32] (Enter = win64): ").strip() or "win64").lower()
    headers = make_adobe_headers()
    cache_dir = base_dir / "cache"
    catalog = fetch_catalog("6", platform, headers, cache_xml=cache_dir / f"catalog_v6_{platform}.xml")

    print("\nAvailable Adobe Creative Cloud Applications:")
    print("-" * 68)
    for sap in sorted(catalog["apps"].keys()):
        app = catalog["apps"][sap]
        if not app["versions"]:
            continue
        latest = select_version_from_catalog(app, None)["productVersion"]
        print(f"  [{sap:8s}] {app['displayName']:36s} (latest: {latest})")
    print("-" * 68)

    raw_spec = input("\nEnter SAP code(s), e.g. PHSP or AEFT=26.5.3.9,AME: ").strip()
    if not raw_spec:
        sys.exit("No application selected.")

    specs = parse_app_specs(raw_spec)
    resolved_tokens: list[str] = []
    for sap, ver in specs:
        if sap not in catalog["apps"]:
            sys.exit(f"Unknown SAP code: {sap}")
        if ver is None:
            vkeys = list(catalog["apps"][sap]["versions"].keys())
            print(f"\nVersions for {sap} ({catalog['apps'][sap]['displayName']}): {', '.join(vkeys[:12])}")
            chosen = input(f"Desired version for {sap} (Enter = latest [{vkeys[0]}]): ").strip()
            ver = chosen or None
        resolved_tokens.append(f"{sap}={ver}" if ver else sap)

    lang = input("\nInstall language(s) (Enter = en_US, or e.g. en_US,ja_JP / all): ").strip() or "en_US"
    default_mode = "both" if len(resolved_tokens) > 1 else "single"
    mode = (input(f"Package mode [single/suite/both] (Enter = {default_mode}): ").strip() or default_mode).lower()
    print("\nInstaller (Set-up.exe) choices:")
    for k, meta in SETUP_PRESETS.items():
        print(f"  [{k:10s}] {meta['desc']}")
    setup_choice = input("Choose Set-up.exe preset or custom .exe path (Enter = v4.7.0.400): ").strip() or "v4.7.0.400"
    zip_ans = (input("Create .zip archive(s) in addition to extracted folder(s)? [Y/n]: ").strip() or "y").lower()

    return argparse.Namespace(
        command="build",
        sap=",".join(resolved_tokens),
        version=None,
        lang=lang,
        platform=platform,
        url_version="6",
        target_os="10.0.26100",
        mode=mode,
        setup=setup_choice,
        allow_unsigned_setup=False,
        accc_version=None,
        zip=(zip_ans in ("y", "yes")),
        all_speech_packs=False,
        output_dir=str(base_dir / "dist"),
        cache_dir=str(cache_dir),
        template_dir=str(base_dir / "installer_template"),
        accc_zip=None,
        auth=None,
        refresh_catalog=False,
        suite_name=None,
    )


# ---------------------------------------------------------------------------
# CLI Entrypoint
# ---------------------------------------------------------------------------

def build_arg_parser(base_dir: Path) -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Universal Adobe Offline Packager (any Creative Cloud app, version & Set-up.exe)"
    )
    sub = parser.add_subparsers(dest="command")

    # 0. setups
    sub.add_parser("setups", help="List built-in Set-up.exe installer presets, UI engines, and silent mode info")

    # 1. list
    p_list = sub.add_parser("list", help="List available Adobe apps and versions from Adobe CDN")
    p_list.add_argument("-s", "--sap", nargs="+", help="Optional SAP code(s) to list all versions/languages")
    p_list.add_argument("-p", "--platform", default="win64", choices=("win64", "win32", "winarm64"))
    p_list.add_argument("-u", "--url-version", default="6", choices=("4", "5", "6"))
    p_list.add_argument("--cache-dir", default=str(base_dir / "cache"))
    p_list.add_argument("--refresh-catalog", action="store_true")
    p_list.add_argument("-A", "--auth", default=None)

    # 2. build
    p_build = sub.add_parser("build", help="Download from Adobe CDN and assemble working offline installer(s)")
    p_build.add_argument(
        "-s", "--sap", nargs="+", required=True,
        help="App specs, e.g. 'PHSP' or 'AEFT=26.5.3.9,AME=26.5.3.4' or 'ILST IDSN'",
    )
    p_build.add_argument("-v", "--version", default=None, help="Default version if not specified inline in --sap")
    p_build.add_argument("-l", "--lang", nargs="+", default=["en_US"], help="Locales (e.g. en_US) or 'all'")
    p_build.add_argument("-p", "--platform", default="win64", choices=("win64", "win32", "winarm64"))
    p_build.add_argument("-u", "--url-version", default="6", choices=("4", "5", "6"))
    p_build.add_argument("--target-os", default="10.0.26100", help="OS build used when evaluating package Conditions")
    p_build.add_argument(
        "-m", "--mode", default="auto", choices=("auto", "single", "suite", "both"),
        help="'single' (one installer per app), 'suite' (combined installer), 'both', or 'auto'",
    )
    p_build.add_argument(
        "--setup", default="v4.7.0.400",
        help="Installer Set-up.exe preset (v4.7.0.400, v5.2.0.436, v6.1.0.587, v6.3.0.207, v6.5.0.348) or custom .exe path",
    )
    p_build.add_argument(
        "--allow-unsigned-setup", action="store_true",
        help="Allow using a custom Set-up.exe whose Authenticode signature was modified/removed",
    )
    p_build.add_argument("--accc-version", default=None, help="Optional specific ACCC version (e.g. 6.8.1.856 or 6.11.0.478.6)")
    p_build.add_argument("--zip", dest="zip", action="store_true", default=True, help="Create .zip archive(s) (default)")
    p_build.add_argument("--no-zip", dest="zip", action="store_false", help="Skip creating .zip archive(s) (instant folder build)")
    p_build.add_argument("--all-speech-packs", action="store_true", help="Include all Premiere/AME speech language packs")
    p_build.add_argument("-o", "--output-dir", default=str(base_dir / "dist"))
    p_build.add_argument("--cache-dir", default=str(base_dir / "cache"))
    p_build.add_argument("--template-dir", default=str(base_dir / "installer_template"))
    p_build.add_argument("--accc-zip", default=None, help="Optional path to cached ACCCx*.zip")
    p_build.add_argument("--suite-name", default=None, help="Custom display name for Suite installer")
    p_build.add_argument("--refresh-catalog", action="store_true")
    p_build.add_argument("-A", "--auth", default=None, help="Optional Bearer token")

    # 3. repack
    p_repack = sub.add_parser("repack", help="Assemble offline installer(s) from an existing downloaded products/ folder")
    p_repack.add_argument("--products-dir", required=True, help="Path to existing products/ directory")
    p_repack.add_argument("-s", "--sap", nargs="+", default=None, help="Optional SAP codes to include (default: all apps)")
    p_repack.add_argument("-m", "--mode", default="auto", choices=("auto", "single", "suite", "both"))
    p_repack.add_argument(
        "--setup", default="v4.7.0.400",
        help="Installer Set-up.exe preset (v4.7.0.400, v5.2.0.436, v6.1.0.587, v6.3.0.207, v6.5.0.348) or custom .exe path",
    )
    p_repack.add_argument("--allow-unsigned-setup", action="store_true")
    p_repack.add_argument("--accc-version", default=None, help="Optional specific ACCC version (e.g. 6.8.1.856)")
    p_repack.add_argument("--zip", dest="zip", action="store_true", default=True)
    p_repack.add_argument("--no-zip", dest="zip", action="store_false")
    p_repack.add_argument("-o", "--output-dir", default=str(base_dir / "dist"))
    p_repack.add_argument("--cache-dir", default=str(base_dir / "cache"))
    p_repack.add_argument("--template-dir", default=str(base_dir / "installer_template"))
    p_repack.add_argument("--accc-zip", default=None, help="Optional path to existing ACCCx*.zip")
    p_repack.add_argument("--suite-name", default=None)

    # 4. verify
    p_verify = sub.add_parser("verify", help="Verify an assembled offline installer folder")
    p_verify.add_argument("target", nargs="+", help="Path(s) to assembled installer directory")
    p_verify.add_argument("--allow-unsigned-setup", action="store_true", help="Allow modified/unsigned Set-up.exe")

    return parser


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    parser = build_arg_parser(base_dir)
    args = run_interactive_wizard(base_dir) if len(sys.argv) == 1 else parser.parse_args()

    if args.command == "setups":
        print("\nAvailable Set-up.exe Installer Presets (--setup <preset_or_custom_exe_path>):")
        print("-" * 88)
        for key, meta in SETUP_PRESETS.items():
            sig_tag = "Adobe Signed (Valid)" if meta["signed"] else "Modified/Unsigned"
            print(f"  {key:12s} | {sig_tag:20s} | aliases: {meta['aliases']}")
            print(f"               | UI: {meta['ui_engine']}")
            print(f"               | {meta['desc']}\n")
        print("Tip for machines with old/broken WebView or stripped IE/MSHTML:")
        print("  - v4.7.0.400 uses Win32 MSHTML (AtlAxWin140), so it NEVER requires Edge WebView2.")
        print("  - Every generated package also includes 'Install-Silent.ps1' (Set-up.exe --silent=1),")
        print("    which runs ViewMediatorSilent in 100% headless mode without ANY WebView or MSHTML UI.")
        return

    if args.command == "list":
        headers = make_adobe_headers(args.auth)
        cache_dir = Path(args.cache_dir)
        catalog = fetch_catalog(
            args.url_version,
            args.platform,
            headers,
            cache_xml=cache_dir / f"catalog_v{args.url_version}_{args.platform}.xml",
            refresh_catalog=args.refresh_catalog,
        )
        if args.sap:
            for code in [c.strip().upper() for c in flatten_tokens(args.sap).split(",") if c.strip()]:
                app = catalog["apps"].get(code)
                if not app:
                    print(f"[WARN] Unknown SAP code: {code}")
                    continue
                print(f"\n=== {code}: {app['displayName']} ({len(app['versions'])} versions) ===")
                for ver, info in app["versions"].items():
                    langs_preview = ", ".join(info["supportedLanguages"][:10])
                    if len(info["supportedLanguages"]) > 10:
                        langs_preview += ", ..."
                    print(f"  {ver:14s} | {info['appPlatform']:8s} | langs: {langs_preview}")
        else:
            print(f"\n{'SAP':10s} | {'Application Name':38s} | {'Latest':14s} | {'Count'}")
            print("-" * 76)
            for sap in sorted(catalog["apps"].keys()):
                app = catalog["apps"][sap]
                if not app["versions"]:
                    continue
                latest = select_version_from_catalog(app, None)["productVersion"]
                print(f"{sap:10s} | {app['displayName']:38s} | {latest:14s} | {len(app['versions'])}")
        return

    if args.command == "verify":
        for t in args.target:
            verify_installer_folder(Path(t).resolve(), require_valid_setup_sig=not args.allow_unsigned_setup)
        return

    if args.command == "repack":
        products_dir = Path(args.products_dir).resolve()
        cache_dir = Path(args.cache_dir).resolve()
        out_dir = Path(args.output_dir).resolve()
        template_dir = ensure_installer_template(Path(args.template_dir).resolve())
        setup_info = resolve_setup_executable(args.setup, template_dir, allow_unsigned_setup=args.allow_unsigned_setup)
        accc_zip = Path(args.accc_zip).resolve() if args.accc_zip else None
        accc_support = ensure_accc_support(
            cache_dir, accc_zip_override=accc_zip, accc_version_override=args.accc_version
        )

        filter_codes = [c.strip().upper() for c in flatten_tokens(args.sap).split(",") if c.strip()] if args.sap else None
        manifests = load_manifests_from_products_dir(products_dir, filter_codes)
        if not manifests:
            sys.exit(f"No matching main applications found in {products_dir}")

        mode = args.mode
        if mode == "auto":
            mode = "both" if len(manifests) > 1 else "single"

        if mode in ("single", "both"):
            for m in manifests:
                assemble_single_package(m, out_dir, template_dir, setup_info, accc_support, create_zip=args.zip)
        if mode in ("suite", "both") and len(manifests) >= 1:
            assemble_suite_package(
                manifests, out_dir, template_dir, setup_info, accc_support, suite_name=args.suite_name, create_zip=args.zip
            )
        return

    if args.command == "build":
        headers = make_adobe_headers(args.auth)
        cache_dir = Path(args.cache_dir).resolve()
        out_dir = Path(args.output_dir).resolve()
        out_dir.mkdir(parents=True, exist_ok=True)

        catalog = fetch_catalog(
            args.url_version,
            args.platform,
            headers,
            cache_xml=cache_dir / f"catalog_v{args.url_version}_{args.platform}.xml",
            refresh_catalog=args.refresh_catalog,
        )
        specs = parse_app_specs(args.sap, args.version)
        langs = [l.strip() for l in flatten_tokens(args.lang).split(",") if l.strip()] or ["en_US"]

        hd_specs: list[dict] = []
        for sap, req_ver in specs:
            if sap not in catalog["apps"]:
                avail = ", ".join(sorted(catalog["apps"].keys()))
                sys.exit(f"SAP code '{sap}' not available for {args.platform}. Available: {avail}")
            prod_entry = select_version_from_catalog(catalog["apps"][sap], req_ver)
            if sap == "APRO":
                download_acrobat_standalone(prod_entry, catalog["cdn"], out_dir, headers, skip_existing=True)
            else:
                hd_specs.append(prod_entry)

        if not hd_specs:
            return

        template_dir = ensure_installer_template(Path(args.template_dir).resolve())
        setup_info = resolve_setup_executable(args.setup, template_dir, allow_unsigned_setup=args.allow_unsigned_setup)
        accc_zip = Path(args.accc_zip).resolve() if args.accc_zip else None
        accc_support = ensure_accc_support(
            cache_dir, accc_zip_override=accc_zip, accc_version_override=args.accc_version
        )

        manifests: list[dict] = []
        for prod_entry in hd_specs:
            m = download_hd_product_to_cache(
                prod_entry=prod_entry,
                catalog=catalog,
                langs=langs,
                platform=args.platform,
                target_os=args.target_os,
                cache_products_dir=cache_dir / "products",
                headers=headers,
                skip_existing=True,
                all_speech_packs=args.all_speech_packs,
            )
            manifests.append(m)

        mode = args.mode
        if mode == "auto":
            mode = "both" if len(manifests) > 1 else "single"

        if mode in ("single", "both"):
            for m in manifests:
                assemble_single_package(m, out_dir, template_dir, setup_info, accc_support, create_zip=args.zip)
        if mode in ("suite", "both"):
            assemble_suite_package(
                manifests, out_dir, template_dir, setup_info, accc_support, suite_name=args.suite_name, create_zip=args.zip
            )

        print("\n[SUCCESS] All requested offline installer packages have been built and verified.")


if __name__ == "__main__":
    main()
