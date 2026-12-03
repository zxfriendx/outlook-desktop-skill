"""Tell classic Outlook (OUTLOOK.EXE, Win32, COM) from new Outlook (olk.exe, WebView2).

Only *classic* Outlook has a COM object model. New Outlook for Windows is a
packaged web app (``Microsoft.OutlookForWindows``) with no COM, VBA, MAPI or
PST support; automating it means Microsoft Graph or an Office.js web add-in.
Both can be installed side by side, which is common on Microsoft 365 machines.

``detect()`` gathers facts from the registry, the file system and the process
list; ``assess()`` is the pure decision logic (unit-tested with fake facts).
"""

from __future__ import annotations

import os
import subprocess
import sys
from dataclasses import asdict, dataclass, field
from typing import Callable, List, Optional

from .constants import PROG_ID

OUTLOOK_CLSID = "{0006F03A-0000-0000-C000-000000000046}"
NEW_OUTLOOK_PACKAGE = "Microsoft.OutlookForWindows"

_PREFS = r"Software\Microsoft\Office\16.0\Outlook\Preferences"
_POLICY_PREFS = r"Software\Policies\Microsoft\Office\16.0\Outlook\Preferences"
_GENERAL = r"Software\Microsoft\Office\16.0\Outlook\Options\General"
_SECURITY = r"Software\Microsoft\Office\16.0\Outlook\Security"
_POLICY_SECURITY = r"Software\Policies\Microsoft\Office\16.0\Outlook\Security"
_C2R = r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
_APPX_REPO = (r"Software\Classes\Local Settings\Software\Microsoft\Windows"
              r"\CurrentVersion\AppModel\Repository\Packages")


@dataclass
class Facts:
    """Raw observations about the machine. Every field may be unknown (None)."""

    platform: str = sys.platform
    classic_exe: Optional[str] = None        # COM LocalServer32 for Outlook.Application
    classic_exe_exists: bool = False
    office_version: Optional[str] = None     # Click-to-Run VersionToReport
    office_platform: Optional[str] = None    # x86 / x64 (bitness matters for MAPI, not COM)
    new_outlook_package: Optional[str] = None
    use_new_outlook: Optional[int] = None    # HKCU ...\Preferences\UseNewOutlook
    migration_policy: Optional[int] = None   # HKCU Policies ...\NewOutlookMigrationUserSetting
    hide_toggle: Optional[int] = None        # ...\Options\General\HideNewOutlookToggle
    object_model_guard: Optional[int] = None  # HKLM ...\Security\ObjectModelGuard
    guard_policy: dict = field(default_factory=dict)  # HKCU Policies ...\Security values
    running: List[str] = field(default_factory=list)  # 'outlook.exe', 'olk.exe'


@dataclass
class Assessment:
    classic_installed: bool
    new_installed: bool
    com_available: bool
    toggle_redirects_to_new: bool
    running_classic: bool
    running_new: bool
    warnings: List[str]
    facts: Facts

    def to_dict(self) -> dict:
        d = asdict(self)
        return d


def assess(f: Facts) -> Assessment:
    classic = bool(f.classic_exe and f.classic_exe_exists)
    new = bool(f.new_outlook_package)
    running = {p.lower() for p in f.running}
    warn: List[str] = []
    if f.platform != "win32":
        warn.append("Not Windows: the Outlook COM object model is Windows-only.")
    if not classic:
        if new:
            warn.append(
                "Only new Outlook (olk.exe) is installed. It has no COM object model; "
                "install classic Outlook (Microsoft 365 Apps) or use Microsoft Graph instead.")
        else:
            warn.append("Classic Outlook is not installed (Outlook.Application is not registered).")
    redirect = f.use_new_outlook == 1 or f.migration_policy == 1
    if classic and redirect:
        warn.append(
            "The 'new Outlook' toggle/migration policy is on, so starting Outlook from the UI "
            "opens new Outlook. COM automation still starts classic OUTLOOK.EXE, but it may "
            "not be the client the user actually reads mail in, so its stores can be stale.")
    if "olk.exe" in running and "outlook.exe" not in running and classic:
        warn.append("New Outlook is running; classic Outlook will be started headless for COM. "
                    "Data comes from classic's own profile/cache, not from new Outlook.")
    if f.object_model_guard == 2 or f.guard_policy:
        pass  # informational only, surfaced in facts
    if f.guard_policy.get("AdminSecurityMode") == 3 and any(
            f.guard_policy.get(k) == 0 for k in ("PromptOOMSend", "PromptOOMAddressBookAccess",
                                                  "PromptOOMAddressInformationAccess")):
        warn.append("Group Policy sets the Object Model Guard to *automatically deny* some calls; "
                    "sending mail or reading addresses will fail with E_ABORT.")
    return Assessment(
        classic_installed=classic,
        new_installed=new,
        com_available=classic and f.platform == "win32",
        toggle_redirects_to_new=redirect,
        running_classic="outlook.exe" in running,
        running_new="olk.exe" in running,
        warnings=warn,
        facts=f,
    )


# --------------------------------------------------------------------------- gathering


def _reg(hive: str, path: str, name: str = "") -> Optional[object]:
    try:
        import winreg  # noqa: WPS433
    except ImportError:  # pragma: no cover - non-Windows
        return None
    root = {"HKCU": winreg.HKEY_CURRENT_USER, "HKLM": winreg.HKEY_LOCAL_MACHINE,
            "HKCR": winreg.HKEY_CLASSES_ROOT}[hive]
    try:
        with winreg.OpenKey(root, path) as key:
            return winreg.QueryValueEx(key, name)[0]
    except OSError:
        return None


def _reg_values(hive: str, path: str) -> dict:
    try:
        import winreg  # noqa: WPS433
    except ImportError:  # pragma: no cover
        return {}
    root = {"HKCU": winreg.HKEY_CURRENT_USER, "HKLM": winreg.HKEY_LOCAL_MACHINE}[hive]
    out = {}
    try:
        with winreg.OpenKey(root, path) as key:
            i = 0
            while True:
                try:
                    name, value, _ = winreg.EnumValue(key, i)
                except OSError:
                    break
                out[name] = value
                i += 1
    except OSError:
        pass
    return out


def _reg_subkeys(hive: str, path: str) -> List[str]:
    try:
        import winreg  # noqa: WPS433
    except ImportError:  # pragma: no cover
        return []
    root = {"HKCU": winreg.HKEY_CURRENT_USER, "HKLM": winreg.HKEY_LOCAL_MACHINE}[hive]
    names = []
    try:
        with winreg.OpenKey(root, path) as key:
            i = 0
            while True:
                try:
                    names.append(winreg.EnumKey(key, i))
                except OSError:
                    break
                i += 1
    except OSError:
        pass
    return names


def _running(names=("outlook.exe", "olk.exe")) -> List[str]:
    try:
        out = subprocess.run(["tasklist", "/FO", "CSV", "/NH"], capture_output=True, text=True,
                             timeout=15).stdout.lower()
    except Exception:
        return []
    return [n for n in names if f'"{n}"' in out]


def _as_int(v) -> Optional[int]:
    try:
        return int(v) if v is not None else None
    except (TypeError, ValueError):
        return None


def gather(running: Callable[[], List[str]] = _running) -> Facts:
    f = Facts()
    if sys.platform != "win32":
        return f
    exe = _reg("HKCR", rf"CLSID\{OUTLOOK_CLSID}\LocalServer32")
    if isinstance(exe, str):
        exe = exe.split(" /")[0].strip().strip('"')
        f.classic_exe = exe
        f.classic_exe_exists = os.path.exists(exe)
    f.office_version = _reg("HKLM", _C2R, "VersionToReport")
    f.office_platform = _reg("HKLM", _C2R, "Platform")
    pkgs = [k for k in _reg_subkeys("HKCU", _APPX_REPO) if k.startswith(NEW_OUTLOOK_PACKAGE + "_")]
    f.new_outlook_package = sorted(pkgs)[-1] if pkgs else None
    f.use_new_outlook = _as_int(_reg("HKCU", _PREFS, "UseNewOutlook"))
    f.migration_policy = _as_int(_reg("HKCU", _POLICY_PREFS, "NewOutlookMigrationUserSetting"))
    f.hide_toggle = _as_int(_reg("HKCU", _GENERAL, "HideNewOutlookToggle"))
    f.object_model_guard = _as_int(_reg("HKLM", _SECURITY, "ObjectModelGuard"))
    f.guard_policy = {k: v for k, v in _reg_values("HKCU", _POLICY_SECURITY).items()
                      if k.startswith(("PromptOOM", "AdminSecurityMode", "ObjectModelGuard"))}
    f.running = running()
    return f


def detect() -> Assessment:
    return assess(gather())


__all__ = ["Facts", "Assessment", "assess", "gather", "detect", "PROG_ID"]
