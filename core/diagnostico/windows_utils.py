"""
Primitivas de sistema Windows: Registro, processos ativos, COM e tratamento de HRESULT.
"""

import ctypes
from ctypes import wintypes
from pathlib import Path
import re
import subprocess
import sys
from typing import Any, Dict, List, Optional, Set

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

_REGEX_EMAIL_PERFIL = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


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


def _abrir_executavel_office(exe_path: Path, *, minimizado: bool = True) -> bool:
    """Inicia o executável do Office como processo interativo normal (sem -Embedding)."""
    try:
        kwargs: dict = {"close_fds": True}
        if minimizado and sys.platform == "win32":
            si = subprocess.STARTUPINFO()
            si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            si.wShowWindow = 7  # SW_SHOWMINNOACTIVE: inicia minimizado sem roubar foco
            kwargs["startupinfo"] = si
        subprocess.Popen([str(exe_path)], **kwargs)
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


def _listar_pids_processo(nome_exe: str) -> Set[int]:
    """Retorna os PIDs ativos no Windows correspondentes ao nome de executável informado."""
    if sys.platform != "win32":
        return set()
    alvo = str(nome_exe or "").strip().lower()
    if not alvo:
        return set()
    pids: Set[int] = set()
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
                    if entry.szExeFile and Path(entry.szExeFile).name.lower() == alvo:
                        pids.add(int(entry.th32ProcessID))
                    ok = k32.Process32NextW(snap, ctypes.byref(entry))
            finally:
                k32.CloseHandle(snap)
    except Exception:
        return set()
    return pids


def _encerrar_pids(pids: Set[int]) -> None:
    """Encerra apenas os PIDs informados e aguarda a saída do processo no Windows."""
    if sys.platform != "win32" or not pids:
        return
    try:
        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        k32.OpenProcess.restype = wintypes.HANDLE
        k32.TerminateProcess.argtypes = [wintypes.HANDLE, wintypes.UINT]
        k32.TerminateProcess.restype = wintypes.BOOL
        k32.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
        k32.WaitForSingleObject.restype = wintypes.DWORD
        k32.CloseHandle.argtypes = [wintypes.HANDLE]
        k32.CloseHandle.restype = wintypes.BOOL

        for pid in pids:
            handle = None
            try:
                handle = k32.OpenProcess(0x00100001, False, int(pid))  # PROCESS_TERMINATE | SYNCHRONIZE
                if handle:
                    k32.TerminateProcess(handle, 1)
                    k32.WaitForSingleObject(handle, 3000)
            except Exception:
                pass
            finally:
                if handle:
                    try:
                        k32.CloseHandle(handle)
                    except Exception:
                        pass
    except Exception:
        pass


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


def _decodificar_valor_reg_texto(val: Any) -> str:
    """Decodifica strings ou binários UTF-16LE/UTF-8 vindos de propriedades MAPI no Registro."""
    if isinstance(val, str):
        return val.strip().rstrip("\x00").strip()
    if isinstance(val, (bytes, bytearray)):
        bruto = bytes(val)
        if len(bruto) >= 2 and len(bruto) % 2 == 0:
            try:
                txt = bruto.decode("utf-16-le").rstrip("\x00").strip()
                if txt and all(c.isprintable() for c in txt):
                    return txt
            except Exception:
                pass
        return bruto.decode("utf-8", errors="ignore").rstrip("\x00").strip()
    return ""


def _listar_valores_registro(raiz_reg: Any, subchave: str) -> Dict[str, Any]:
    """Lê todos os valores de uma subchave do Registro em minúsculas; retorna {} se ausente."""
    if winreg is None:
        return {}
    valores: Dict[str, Any] = {}
    try:
        with winreg.OpenKey(raiz_reg, subchave, 0, winreg.KEY_READ) as key:
            idx = 0
            while True:
                try:
                    nome, val, _tipo = winreg.EnumValue(key, idx)
                    valores[str(nome).lower()] = val
                    idx += 1
                except OSError:
                    break
    except OSError:
        return {}
    return valores


def _listar_contas_perfil_mapi_outlook() -> List[str]:
    """Descobre contas de e-mail configuradas no perfil MAPI do Outlook Clássico via Registro."""
    if winreg is None:
        return []

    contas: List[str] = []
    vistos: Set[str] = set()
    raizes = [
        (f"Software\\Microsoft\\Office\\{ver}\\Outlook", f"Software\\Microsoft\\Office\\{ver}\\Outlook\\Profiles")
        for ver in _VERSOES_OFFICE
    ]
    raizes.append(
        (
            "Software\\Microsoft\\Windows NT\\CurrentVersion\\Windows Messaging Subsystem",
            "Software\\Microsoft\\Windows NT\\CurrentVersion\\Windows Messaging Subsystem\\Profiles",
        )
    )

    for base_out, base_profs in raizes:
        default_prof = _ler_valor_registro(winreg.HKEY_CURRENT_USER, base_out, "DefaultProfile")
        perfis: List[str] = []
        if isinstance(default_prof, str) and default_prof.strip():
            perfis.append(default_prof.strip())
        for nome_prof in _listar_subchaves_registro(winreg.HKEY_CURRENT_USER, base_profs):
            if nome_prof not in perfis:
                perfis.append(nome_prof)

        for prof in perfis:
            acc_root = f"{base_profs}\\{prof}\\9375CFF0413111d3B88A00104B2A6676"
            for sub in _listar_subchaves_registro(winreg.HKEY_CURRENT_USER, acc_root):
                vals = _listar_valores_registro(winreg.HKEY_CURRENT_USER, f"{acc_root}\\{sub}")
                if not vals:
                    continue
                svc = _decodificar_valor_reg_texto(vals.get("service name", "")).upper()
                if svc == "CONTAB":
                    continue
                email = _decodificar_valor_reg_texto(vals.get("email", ""))
                acc_name = _decodificar_valor_reg_texto(vals.get("account name", ""))
                tem_evidencia = bool(
                    email
                    or svc in ("MSEMS", "INTERSTOR", "IMAIL", "EAS")
                    or any(k in vals for k in ("delivery store entryid", "smtp server", "imap server", "pop3 server"))
                )
                if not tem_evidencia:
                    continue
                cand = email if _REGEX_EMAIL_PERFIL.match(email) else (acc_name if _REGEX_EMAIL_PERFIL.match(acc_name) else "")
                if cand and cand.lower() not in vistos:
                    vistos.add(cand.lower())
                    contas.append(cand)

    return contas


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
