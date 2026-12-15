"""
Primitivas de sistema Windows: Registro, processos ativos, COM e tratamento de HRESULT.
"""

import ctypes
from ctypes import wintypes
from pathlib import Path
import re
import subprocess
import sys
from typing import Any, List, Optional, Set

try:
    import winreg
except ImportError:  # pragma: no cover - fallback fora do Windows
    winreg = None  # type: ignore[assignment]

try:
    import pythoncom
    import win32com.client as win32
except ImportError:  # pragma: no cover
    pythoncom = None  # type: ignore[assignment]
    win32 = None  # type: ignore[assignment]

from core.diagnostico.models import _VERSOES_OFFICE


def _resolver_hook(nome_publico: str, padrao: Any, nome_legado: str = "") -> Any:
    """Resolve dependências via pacote core.diagnostico para honrar patch.object(diag_mod, ...)."""
    pkg = sys.modules.get("core.diagnostico")
    if pkg is not None:
        if nome_legado:
            cand_leg = getattr(pkg, nome_legado, None)
            if cand_leg is not None and cand_leg is not padrao:
                return cand_leg
        cand_pub = getattr(pkg, nome_publico, None)
        if cand_pub is not None and cand_pub is not padrao:
            return cand_pub
    return padrao


def _ler_valor_registro(raiz_reg: Any, subchave: str, nome_valor: Optional[str] = None) -> Any:
    """Lê um valor do Registro do Windows de forma segura; retorna None se ausente."""
    if winreg is None:
        return None
    for view_flag in (0, getattr(winreg, "KEY_WOW64_64KEY", 0), getattr(winreg, "KEY_WOW64_32KEY", 0)):
        try:
            acesso = winreg.KEY_READ | view_flag
            with winreg.OpenKey(raiz_reg, subchave, 0, acesso) as key:
                val, _tipo = winreg.QueryValueEx(key, nome_valor)
                return val
        except OSError:
            continue
    return None


def _listar_subchaves_registro(raiz_reg: Any, subchave: str) -> List[str]:
    """Lista nomes de subchaves no Registro do Windows; retorna lista vazia se não existir."""
    if winreg is None:
        return []
    nomes: List[str] = []
    try:
        with winreg.OpenKey(raiz_reg, subchave, 0, winreg.KEY_READ) as key:
            idx = 0
            while True:
                try:
                    nomes.append(winreg.EnumKey(key, idx))
                    idx += 1
                except OSError:
                    break
    except OSError:
        return []
    return nomes


def _progid_registrado(progid: str) -> bool:
    """Verifica se o ProgID COM (ex.: 'PowerPoint.Application') possui CLSID registrado."""
    if winreg is None:
        return False
    clsid = _ler_valor_registro(winreg.HKEY_CLASSES_ROOT, f"{progid}\\CLSID", None)
    return bool(clsid)


def _localizar_executavel_office(nome_exe: str) -> Optional[Path]:
    """Procura o executável em App Paths do Registro (64/32 bits e HKCU/HKLM)."""
    if winreg is None:
        return None
    sub = f"SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\{nome_exe}"
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        val = _ler_valor_registro(hive, sub, None)
        if val:
            limpo = str(val).strip().strip('"')
            if limpo:
                p = Path(limpo)
                if p.exists():
                    return p
    return None


def _abrir_executavel_office(exe_path: Path) -> bool:
    """Inicia o executável do Office como processo interativo normal (sem -Embedding)."""
    try:
        subprocess.Popen([str(exe_path)], close_fds=True)
        return True
    except Exception:
        return False


class _PROCESSENTRY32W(ctypes.Structure):
    _fields_ = [
        ("dwSize", wintypes.DWORD),
        ("cntUsage", wintypes.DWORD),
        ("th32ProcessID", wintypes.DWORD),
        ("th32DefaultHeapID", ctypes.c_size_t),
        ("th32ModuleID", wintypes.DWORD),
        ("cntThreads", wintypes.DWORD),
        ("th32ParentProcessID", wintypes.DWORD),
        ("pcPriClassBase", ctypes.c_long),
        ("dwFlags", wintypes.DWORD),
        ("szExeFile", wintypes.WCHAR * 260),
    ]


def listar_processos_em_execucao() -> Set[str]:
    """Retorna conjunto de nomes de executáveis em execução (em minúsculas) no Windows."""
    if sys.platform != "win32":
        return set()

    ativos: Set[str] = set()
    try:
        k32 = ctypes.windll.kernel32
        snap = k32.CreateToolhelp32Snapshot(0x00000002, 0)  # TH32CS_SNAPPROCESS
        invalid_handle = ctypes.c_void_p(-1).value
        if snap and snap != invalid_handle:
            try:
                entry = _PROCESSENTRY32W()
                entry.dwSize = ctypes.sizeof(_PROCESSENTRY32W)
                ok = k32.Process32FirstW(snap, ctypes.byref(entry))
                while ok:
                    if entry.szExeFile:
                        ativos.add(Path(entry.szExeFile).name.lower())
                    ok = k32.Process32NextW(snap, ctypes.byref(entry))
            finally:
                k32.CloseHandle(snap)
        return ativos
    except Exception:
        pass

    try:
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        res = subprocess.run(
            ["tasklist", "/FO", "CSV", "/NH"],
            capture_output=True,
            text=True,
            timeout=3,
            creationflags=flags,
        )
        for linha in res.stdout.splitlines():
            m = re.match(r'^"([^"]+)"', linha.strip())
            if m:
                ativos.add(m.group(1).strip().lower())
    except Exception:
        pass
    return ativos


_listar_processos_em_execucao = listar_processos_em_execucao


def novo_outlook_ativado_registro() -> bool:
    """Detecta se a preferência do Office 'UseNewOutlook' está marcada para o usuário atual."""
    if winreg is None:
        return False
    for ver in _VERSOES_OFFICE:
        val = _ler_valor_registro(
            winreg.HKEY_CURRENT_USER,
            f"Software\\Microsoft\\Office\\{ver}\\Outlook\\Preferences",
            "UseNewOutlook",
        )
        if val in (1, "1", True):
            return True
    return False


_novo_outlook_ativado_registro = novo_outlook_ativado_registro


def _listar_perfis_mapi_outlook() -> List[str]:
    """Lista perfis configurados do Outlook Clássico no Registro do usuário."""
    if winreg is None:
        return []
    perfis: List[str] = []
    chaves_base = [f"Software\\Microsoft\\Office\\{ver}\\Outlook\\Profiles" for ver in _VERSOES_OFFICE]
    chaves_base.append("Software\\Microsoft\\Windows NT\\CurrentVersion\\Windows Messaging Subsystem\\Profiles")
    for ch in chaves_base:
        for nome in _listar_subchaves_registro(winreg.HKEY_CURRENT_USER, ch):
            if nome not in perfis:
                perfis.append(nome)
    return perfis


def _inicializar_com_se_preciso() -> bool:
    """Inicializa COM na thread atual se ainda não houver sido inicializado."""
    if pythoncom is None:
        return False
    try:
        pythoncom.CoInitialize()
        return True
    except Exception:
        return False


def _finalizar_com_seguro(inicializado: bool) -> None:
    if inicializado and pythoncom is not None:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def _extrair_hresult_texto(exc: Exception) -> str:
    texto = str(exc or "")
    hresult = getattr(exc, "hresult", None)
    if hresult is None and hasattr(exc, "args") and exc.args:
        if isinstance(exc.args[0], int):
            hresult = exc.args[0]
    if isinstance(hresult, int):
        return f"{hresult} {texto}".lower()
    return texto.lower()
