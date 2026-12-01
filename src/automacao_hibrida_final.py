import os
import sys
import warnings

# Define STA (Single-Threaded Apartment) antes de qualquer importação do pywinauto/comtypes
if not hasattr(sys, "coinit_flags"):
    sys.coinit_flags = 2
warnings.filterwarnings("ignore", message=".*Apply externally defined coinit_flags.*")

import re
import time
import shutil
import socket
import subprocess
import ctypes
import logging
import threading
from typing import Optional, Callable
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from PIL import Image

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pyautogui
pyautogui.FAILSAFE = False
from pywinauto import Desktop
from pywinauto.keyboard import send_keys
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

try:
    from src.certificados import consultar_certificados_instalados_windows
except ImportError:
    from certificados import consultar_certificados_instalados_windows

# ==============================================================================
# CONFIGURAÇÕES E CAMINHOS
# ==============================================================================
URL_LOGIN = "https://det.sit.trabalho.gov.br/login"
URL_SERVICOS = "https://det.sit.trabalho.gov.br/servicos"

# Limite seguro de caminho absoluto no Windows (abaixo do MAX_PATH de 260 caracteres)
MAX_PATH_SEGURO = 245

# Tempo máximo de espera (em segundos) para estabilização/loading do portal DET
TIMEOUT_LOADING_DET_S = 60.0

# Classificação explícita de status: somente falhas técnicas alimentam o circuit breaker
STATUS_FALHA_TECNICA = {"FALHA_SISTEMA", "SESSAO_EXPIRADA"}
STATUS_NEGOCIO_NAO_TECNICO = {
    "SEM_PROCURACAO",
    "CNPJ_RECUSADO_DET",
    "CNPJ_IGUAL_USUARIO_LOGADO",
    "PRIMEIRO_ACESSO_CADASTRO",
    "CERTIFICADO_NAO_INSTALADO",
    "CERTIFICADO_EXPIRADO",
}

# ModoTeste = True: considera notificações com data <= hoje (testes).
# Em produção, trocar para False (data >= hoje).
MODO_TESTE = False

# Diretório base padrão para depuração e caminhos de fallback
BASE_DIR = Path.cwd()

# Configurações do Chrome Real e Porta CDP
CHROME_PATH = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
CHROME_USER_DATA = Path(os.environ["LOCALAPPDATA"]) / "Google" / "Chrome" / "User Data_RoboSocietario"
CDP_PORT = 9222

# Delays para acompanhamento visual do usuário (0.5s entre ações)
DELAY_ENTRE_ACOES_S = 0.5
DELAY_SLOW_MO_MS = 500

def obter_caminho_recurso(caminho_relativo: str) -> Path:
    """
    Retorna o caminho absoluto do recurso, compatível com execução direta (Python),
    PyInstaller em modo diretório (_internal / pasta do executável) ou modo temporário (_MEIPASS).
    """
    if getattr(sys, "frozen", False):
        base_meipass = getattr(sys, "_MEIPASS", None)
        if base_meipass:
            c = Path(base_meipass) / caminho_relativo
            if c.exists():
                return c

        exe_dir = Path(sys.executable).resolve().parent
        c_exe = exe_dir / caminho_relativo
        if c_exe.exists():
            return c_exe

        c_internal = exe_dir / "_internal" / caminho_relativo
        if c_internal.exists():
            return c_internal

    script_dir = Path(__file__).resolve().parent
    if (script_dir / caminho_relativo).exists():
        return script_dir / caminho_relativo
    if (script_dir.parent / caminho_relativo).exists():
        return script_dir.parent / caminho_relativo

    return script_dir.parent / caminho_relativo


def sanitizar_nome_pasta(cert_nome: str, max_len: int = 35) -> str:
    """
    Sanitiza um texto para uso seguro como nome de pasta/arquivo no Windows,
    removendo caracteres inválidos (\\/*?:"<>|) e limitando o tamanho.
    """
    if not cert_nome:
        return "Sem_Identificacao"
    nome_limpo = re.sub(r'[\\/*?:"<>|]', "_", str(cert_nome).strip())
    nome_limpo = re.sub(r"\s+", " ", nome_limpo)
    nome_limpo = re.sub(r"_+", "_", nome_limpo).strip(" ._")
    if not nome_limpo:
        return "Sem_Identificacao"
    return nome_limpo[:max_len].strip(" ._") or "Sem_Identificacao"


def montar_nome_pasta_com_cnpj(nome: str, cnpj: str = "", max_nome: int = 20) -> str:
    """
    Monta o nome curto de pasta no padrão '<NomeCurto até 20 chars>_<CNPJ>' (máx. 35 chars),
    mantendo legibilidade, evitando colisão entre filiais e prevenindo estouro de MAX_PATH.
    Também aceita strings de certificado no formato 'RAZAO SOCIAL:CNPJ'.
    """
    texto_nome = str(nome or "").strip()
    doc_bruto = str(cnpj or "").strip()

    if not doc_bruto and ":" in texto_nome:
        parte_esq, parte_dir = texto_nome.rsplit(":", 1)
        digitos_dir = re.sub(r"\D", "", parte_dir)
        if len(digitos_dir) in (11, 14):
            texto_nome = parte_esq.strip()
            doc_bruto = digitos_dir

    doc_limpo = re.sub(r"\D", "", doc_bruto)
    if not doc_limpo and doc_bruto:
        doc_limpo = sanitizar_nome_pasta(doc_bruto, max_len=14)

    nome_curto = ""
    if texto_nome:
        nome_sanit = re.sub(r'[\\/*?:"<>|]', " ", texto_nome)
        nome_sanit = re.sub(r"\s+", " ", nome_sanit).strip(" ._")
        nome_curto = nome_sanit[:max_nome].strip(" ._")

    if nome_curto and doc_limpo:
        return f"{nome_curto}_{doc_limpo}"
    if doc_limpo:
        return doc_limpo[:35]
    if nome_curto:
        return sanitizar_nome_pasta(texto_nome, max_len=35)
    return "Sem_Identificacao"


def garantir_caminho_seguro(
    caminho: Path,
    limite_total: int = MAX_PATH_SEGURO,
    evitar_sobrescrita: bool = False,
) -> Path:
    """
    Garante que o caminho absoluto de qualquer arquivo individual (print ou PDF baixado)
    não ultrapasse `limite_total` caracteres (abaixo do MAX_PATH=260 do Windows),
    truncando automaticamente o nome do arquivo preservando a extensão.
    """
    caminho_abs = Path(os.path.abspath(str(caminho)))
    caminho_abs.parent.mkdir(parents=True, exist_ok=True)

    parent_str = str(caminho_abs.parent)
    suffix = caminho_abs.suffix
    stem_limpo = re.sub(r'[\\/*?:"<>|]', "_", caminho_abs.stem).strip(" .") or "arquivo"

    espaco_stem = limite_total - len(parent_str) - 1 - len(suffix)
    if espaco_stem < 1:
        espaco_stem = 1

    def _construir_com_sufixo(base_stem: str, tag: str = "") -> Path:
        disp = max(1, espaco_stem - len(tag))
        parte = base_stem[:disp].rstrip(" ._") or "arq"
        return caminho_abs.parent / f"{parte}{tag}{suffix}"

    candidato = _construir_com_sufixo(stem_limpo)
    if evitar_sobrescrita and candidato.exists():
        for idx in range(2, 1000):
            cand_alt = _construir_com_sufixo(stem_limpo, f"_{idx}")
            if not cand_alt.exists():
                candidato = cand_alt
                break

    return candidato


def extrair_documento_certificado(cert_nome: str) -> str:
    """
    Extrai o CNPJ (14 dígitos) ou CPF (11 dígitos) de uma string de certificado.
    """
    if not cert_nome:
        return ""
    texto = str(cert_nome).strip()
    if ":" in texto:
        parte_doc = re.sub(r"\D", "", texto.rsplit(":", 1)[1])
        if len(parte_doc) in (11, 14):
            return parte_doc
    match_cnpj = re.search(r"(?<!\d)(\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2})(?!\d)", texto)
    if match_cnpj:
        digitos = re.sub(r"\D", "", match_cnpj.group(1))
        if len(digitos) == 14:
            return digitos
    match_cpf = re.search(r"(?<!\d)(\d{3}\.?\d{3}\.?\d{3}-?\d{2})(?!\d)", texto)
    if match_cpf:
        digitos = re.sub(r"\D", "", match_cpf.group(1))
        if len(digitos) == 11:
            return digitos
    return ""


def extrair_cnpj_certificado(cert_nome: str) -> str:
    """
    Extrai o CNPJ (14 dígitos) de uma string de certificado, ex.:
    'FALAVINHA NEXT ASSESSORIA EMPRESARIAL LTDA:20791304000121' -> '20791304000121'.
    """
    doc = extrair_documento_certificado(cert_nome)
    return doc if len(doc) == 14 else ""


def eh_cnpj_do_certificado(cnpj_item: str, cert_nome: str) -> bool:
    """
    Retorna True se o documento informado coincidir com o CNPJ/CPF titular do certificado.
    Tolera CNPJs que perderam zeros à esquerda no Excel (ex.: 13 dígitos -> zfill(14)).
    """
    doc_cert = extrair_documento_certificado(cert_nome)
    if not doc_cert:
        return False
    doc_item = re.sub(r"\D", "", str(cnpj_item or ""))
    if not doc_item:
        return False
    if len(doc_cert) == 14:
        if len(doc_item) == 14:
            return doc_item == doc_cert
        if 1 <= len(doc_item) < 14 and len(doc_item) != 11:
            return doc_item.zfill(14) == doc_cert
        return False
    if len(doc_cert) == 11:
        return doc_item.zfill(11) == doc_cert if len(doc_item) <= 11 else False
    return False


def priorizar_proprio_certificado_no_grupo(lista_cnpjs: list[str], cert_nome: str) -> list[str]:
    """
    Reordena os CNPJs do grupo para que o CNPJ titular do certificado venha primeiro,
    aproveitando o estado inicial 'Meu Perfil' logo após o login no DET.
    """
    return sorted(lista_cnpjs, key=lambda doc: 0 if eh_cnpj_do_certificado(doc, cert_nome) else 1)


def resolver_certificado_windows(
    cert_alvo: str,
    certs_instalados: list[dict],
) -> tuple[str, Optional[dict]]:
    """
    Resolve um certificado informado na planilha contra a lista de certificados instalados
    no repositório do Windows (CurrentUser\\My), priorizando sempre certificados VALIDOS
    sobre EXPIRADOS quando houver renovação instalada lado a lado.

    Retorna:
      - ("PADRAO", None) se `cert_alvo` estiver vazio;
      - ("VALIDO", cert_dict) se encontrado e válido;
      - ("EXPIRADO", cert_dict) se encontrado somente expirado;
      - ("NAO_INSTALADO", None) se não localizado no repositório.
    """
    termo = str(cert_alvo or "").strip()
    if not termo:
        return "PADRAO", None

    doc_busca = extrair_documento_certificado(termo)
    termo_norm = re.sub(r"\s+", " ", termo).strip().lower()
    razao_busca = re.sub(r"\s+", " ", termo.rsplit(":", 1)[0]).strip().lower() if ":" in termo else termo_norm

    def _corresponde(c: dict) -> bool:
        c_doc = re.sub(r"\D", "", str(c.get("documento") or ""))
        c_nome = re.sub(r"\s+", " ", str(c.get("nome_completo") or "")).strip().lower()
        c_razao = re.sub(r"\s+", " ", str(c.get("razao_social") or "")).strip().lower()

        if doc_busca and c_doc:
            if doc_busca == c_doc:
                return True
            if len(doc_busca) == len(c_doc) and doc_busca != c_doc:
                return False

        if termo_norm and (termo_norm == c_nome or termo_norm == c_razao):
            return True

        if not doc_busca and len(razao_busca) >= 4:
            if razao_busca in c_razao or razao_busca in c_nome:
                return True

        return False

    validos = [c for c in certs_instalados if str(c.get("status", "")).upper() == "VALIDO"]
    expirados = [c for c in certs_instalados if str(c.get("status", "")).upper() != "VALIDO"]

    for c in validos:
        if _corresponde(c):
            return "VALIDO", c

    for c in expirados:
        if _corresponde(c):
            return "EXPIRADO", c

    return "NAO_INSTALADO", None


# Imagens de referência para o login físico via PyAutoGUI (procura em assets/ e fallback)
_caminho_assets = obter_caminho_recurso("assets/capturasDeTela")
if _caminho_assets.exists():
    IMG_DIR = _caminho_assets
else:
    IMG_DIR = obter_caminho_recurso("capturasDeTela")

IMG_GOVBR = IMG_DIR / "EntrarComGov.png"
IMG_CERT = IMG_DIR / "SeuCertificadoDigital.png"
IMG_OK = IMG_DIR / "Ok.png"
IMG_CAPTCHA_AVANCAR = IMG_DIR / "CaptchaAvancar.png"
IMG_CAPTCHA_HAND = IMG_DIR / "CaptchaHand.png"
IMG_DEBUG_ERRO = IMG_DIR / "debug_tela_erro.png"


class CaptchaDetectadoException(Exception):
    """Exceção levantada quando um desafio hCaptcha é detectado durante o login gov.br."""
    pass


class VerificacaoDuasEtapasException(Exception):
    """Exceção levantada quando a tela de Verificação em duas etapas (2FA) do gov.br é detectada."""
    pass

# ==============================================================================
# LOGGER DA APLICAÇÃO (RoboSocietario)
# ==============================================================================
logger = logging.getLogger("RoboSocietario")


def log_etapa(item_id: str, etapa: str, msg: str):
    logger.info(f"[{item_id}] [{etapa}] {msg}")


# ==============================================================================
# FUNÇÕES DE SISTEMA OPERACIONAL (PORTAS, CHROME E PYAUTOGUI)
# ==============================================================================
def porta_em_uso(porta: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        return s.connect_ex(("127.0.0.1", porta)) == 0


def matar_processos_chrome_automacao():
    """
    Encerra de forma forçada e definitiva todos os processos do Chrome vinculados
    à automação (porta 9222 ou pasta User Data_RoboSocietario), matando a árvore
    completa de processos para evitar processos zumbis sem afetar o Chrome pessoal do usuário.
    """
    global CHROME_PROC

    # 1. Se temos a referência do subprocess.Popen, encerra a árvore inteira via taskkill /F /T
    if CHROME_PROC is not None:
        try:
            pid = CHROME_PROC.pid
            subprocess.run(
                ["taskkill", "/F", "/T", "/PID", str(pid)],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=5,
            )
        except Exception:
            pass
        CHROME_PROC = None

    # 2. Encerra qualquer processo escutando na porta CDP (9222)
    try:
        resultado = subprocess.run(
            ["netstat", "-ano", "-p", "tcp"],
            capture_output=True,
            text=True,
            timeout=5,
        )
        pids_para_matar = set()
        for linha in resultado.stdout.splitlines():
            partes = linha.strip().split()
            if len(partes) >= 5 and f":{CDP_PORT}" in partes[1] and "LISTENING" in partes:
                pid_str = partes[-1]
                if pid_str.isdigit() and int(pid_str) > 0:
                    pids_para_matar.add(pid_str)
        for p_id in pids_para_matar:
            subprocess.run(
                ["taskkill", "/F", "/T", "/PID", p_id],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=5,
            )
    except Exception:
        pass

    # 3. Como garantia adicional, encerra processos chrome.exe associados ao perfil 'User Data_RoboSocietario'
    try:
        ps_cmd = (
            "& { Get-CimInstance Win32_Process | "
            "Where-Object { $_.Name -eq 'chrome.exe' -and $_.CommandLine -like '*User Data_RoboSocietario*' } | "
            "ForEach-Object { Stop-Process -Id $_.ProcessId -Force } }"
        )
        subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_cmd],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=6,
        )
    except Exception:
        pass


def liberar_porta_se_ocupada():
    """Fecha processos órfãos na porta CDP para garantir uma inicialização limpa."""
    if porta_em_uso(CDP_PORT):
        logger.info(f"[SISTEMA] Porta {CDP_PORT} em uso. Encerrando processos anteriores do Chrome...")
        matar_processos_chrome_automacao()
        time.sleep(1)


CHROME_PROC: Optional[subprocess.Popen] = None


def iniciar_chrome_hibrido():
    """
    Inicia o executável oficial do Google Chrome com perfil persistente e porta CDP.
    O Playwright NÃO é conectado durante a inicialização, evitando qualquer flag ou
    sinalização de automação no gov.br.
    """
    global CHROME_PROC
    CHROME_USER_DATA.mkdir(parents=True, exist_ok=True)
    cmd = [
        CHROME_PATH,
        f"--remote-debugging-port={CDP_PORT}",
        f"--user-data-dir={CHROME_USER_DATA}",
        "--start-maximized",
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-blink-features=AutomationControlled",
        URL_LOGIN,
    ]
    CHROME_PROC = subprocess.Popen(cmd)
    for _ in range(20):
        if porta_em_uso(CDP_PORT):
            break
        time.sleep(0.5)


def focar_janela_segura(win, *args, **kwargs):
    """
    Garante foco e primeiro plano na janela alvo de forma limpa e confiável,
    superando as restrições de Foreground Lock / Focus-Stealing do Windows
    (mesmo em execuções de 2ª rodada ou via Agendador de Tarefas), utilizando
    SwitchToThisWindow e permissões de thread cruzadas.
    """
    try:
        hwnd = win.handle if hasattr(win, "handle") else int(win)
        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32

        # 1. Se estiver minimizada, restaura
        if user32.IsIconic(hwnd):
            user32.ShowWindow(hwnd, 9)  # SW_RESTORE

        # 2. Conecta as threads do Windows (primeiro plano, janela alvo e processo da automação)
        h_fore = user32.GetForegroundWindow()
        target_thread = user32.GetWindowThreadProcessId(hwnd, None)
        fore_thread = user32.GetWindowThreadProcessId(h_fore, None) if h_fore else 0
        app_thread = kernel32.GetCurrentThreadId()

        attached_fore = False
        attached_app = False

        if fore_thread and target_thread and fore_thread != target_thread:
            attached_fore = bool(user32.AttachThreadInput(fore_thread, target_thread, True))
        if app_thread and target_thread and app_thread != target_thread:
            attached_app = bool(user32.AttachThreadInput(app_thread, target_thread, True))

        try:
            # Pulso rápido de ALT para resetar o bloqueio de roubo de foco (ForegroundLockTimeout)
            user32.keybd_event(0x12, 0, 0, 0)
            user32.keybd_event(0x12, 0, 2, 0)

            # SwitchToThisWindow com fAltTab=True simula o Alt-Tab nativo diretamente para a janela alvo
            user32.SwitchToThisWindow(hwnd, True)
            user32.BringWindowToTop(hwnd)
            user32.SetForegroundWindow(hwnd)
        finally:
            if attached_fore:
                user32.AttachThreadInput(fore_thread, target_thread, False)
            if attached_app:
                user32.AttachThreadInput(app_thread, target_thread, False)

        time.sleep(0.5)
    except Exception:
        pass


def obter_janela_chrome(timeout_segundos: int = 30):
    """Localiza exclusivamente a janela principal do Google Chrome aberta."""
    desktop = Desktop(backend="uia")
    fim = time.time() + timeout_segundos
    while time.time() < fim:
        try:
            for win in desktop.windows():
                txt = win.window_text()
                cls = win.class_name()
                txt_lower = txt.lower()
                # Ignora expressamente Antigravity, VS Code, Edge e Agendador de Tarefas
                if any(ignorar in txt_lower for ignorar in [
                    "antigravity", "visual studio code", "vscode", "microsoft edge", "msedge",
                    "agendador de tarefas", "task scheduler"
                ]):
                    continue
                # Identifica exclusivamente a janela do Google Chrome oficial
                if cls == "Chrome_WidgetWin_1" and ("google chrome" in txt_lower or txt_lower.endswith("chrome")):
                    focar_janela_segura(win)
                    return win
        except Exception:
            pass
        time.sleep(0.8)
    raise TimeoutError("Janela do Google Chrome não encontrada dentro do tempo limite.")


def clicar_robusto(pos_x: int, pos_y: int):
    """Move o mouse e dispara um clique físico completo e deliberado (mouseDown + mouseUp)."""
    pyautogui.moveTo(pos_x, pos_y, duration=0.6)
    time.sleep(0.25)
    pyautogui.mouseDown()
    time.sleep(0.2)
    pyautogui.mouseUp()
    time.sleep(0.2)


def localizar_imagem(caminho_imagem: Path, confidence: float = 0.8):
    """Localiza o centro da imagem na tela com tolerância a ClearType (grayscale)."""
    if not caminho_imagem.exists():
        return None

    try:
        pos = pyautogui.locateCenterOnScreen(str(caminho_imagem), confidence=confidence, grayscale=True)
        if pos:
            return pos
    except Exception:
        pass

    try:
        pos = pyautogui.locateCenterOnScreen(str(caminho_imagem), confidence=max(0.65, confidence - 0.1), grayscale=True)
        if pos:
            return pos
    except Exception:
        pass

    return None


def detectar_presenca_captcha() -> bool:
    """
    Verifica se o desafio hCaptcha surgiu na tela após clicar em 'Seu certificado digital'
    (ou durante a autenticação gov.br).
    Utiliza 3 métodos complementares com validação rigorosa para evitar falsos positivos:
    1. Detecção cromática por contagem de pixels na cor turquesa/teal (#028490) do hCaptcha.
    2. Correspondência de imagem PyAutoGUI (ícone da mãozinha ou botão 'Avançar' com validação cruzada).
    3. Inspeção UIA no Windows procurando por termos explícitos do desafio hCaptcha.
    """
    teal_count = 0
    # 1. Detecção cromática via screenshot (instantânea e imune a variações de texto)
    try:
        shot = pyautogui.screenshot()
        w, h = shot.size
        # Foca na região central da tela onde o card flutuante do hCaptcha é renderizado
        box = (int(w * 0.15), int(h * 0.05), int(w * 0.85), int(h * 0.95))
        cropped = shot.crop(box)
        for p in cropped.get_flattened_data():
            # R < 40, 95 < G < 155, 110 < B < 170 (cor sólida da barra superior do hCaptcha)
            if p[0] < 40 and 95 < p[1] < 155 and 110 < p[2] < 170:
                teal_count += 1
                if teal_count >= 1500:
                    logger.warning(
                        f"[CAPTCHA] Desafio hCaptcha detectado por padrão cromático ({teal_count} pixels turquesa identificados)!"
                    )
                    return True
    except Exception as e_cor:
        logger.debug(f"Erro na checagem cromática de captcha: {e_cor}")

    # 2. Correspondência de imagem (ícone de acessibilidade do hCaptcha ou botão Avançar validado)
    try:
        # Ícone de acessibilidade exclusivo do widget hCaptcha (mãozinha)
        if IMG_CAPTCHA_HAND.exists():
            pos_hand = pyautogui.locateCenterOnScreen(str(IMG_CAPTCHA_HAND), confidence=0.85)
            if pos_hand:
                logger.warning(f"[CAPTCHA] Desafio hCaptcha detectado pelo ícone da mãozinha em ({pos_hand.x}, {pos_hand.y})!")
                return True

        # O botão 'Avançar' só confirma captcha se tiver alta fidelidade E comprovação visual (cor turquesa)
        if IMG_CAPTCHA_AVANCAR.exists():
            pos_avancar = pyautogui.locateCenterOnScreen(str(IMG_CAPTCHA_AVANCAR), confidence=0.85)
            if pos_avancar:
                if teal_count >= 300:
                    logger.warning(
                        f"[CAPTCHA] Desafio hCaptcha detectado pelo botão 'Avançar' em ({pos_avancar.x}, {pos_avancar.y}) "
                        f"confirmado por {teal_count} pixels turquesa!"
                    )
                    return True
                else:
                    logger.debug(
                        f"Botão semelhante a 'Avançar' em ({pos_avancar.x}, {pos_avancar.y}) ignorado por falta de indícios cromáticos do hCaptcha."
                    )
    except Exception as e_img:
        logger.debug(f"Erro na checagem por imagem de captcha: {e_img}")

    # 3. Fallback UIA no Windows procurando por termos inequívocos do desafio
    try:
        desktop = Desktop(backend="uia")
        for win in desktop.windows():
            titulo = win.window_text().lower()
            if any(ignorar in titulo for ignorar in [
                "antigravity", "visual studio code", "vscode", "microsoft edge", "msedge",
                "agendador de tarefas", "task scheduler"
            ]):
                continue
            if any(k in titulo for k in ["gov.br", "acesse sua conta"]):
                for desc in win.descendants():
                    txt = (desc.window_text() or desc.element_info.name or "").lower()
                    if any(term in txt for term in ["clique nos itens", "clique em cada", "hcaptcha", "desafio"]):
                        logger.warning(f"[CAPTCHA] Desafio hCaptcha detectado via UIA pelo texto: '{txt}'!")
                        return True
    except Exception:
        pass

    return False


def detectar_presenca_2fa_uia() -> bool:
    """
    Verifica via UIA no Windows se a tela de Verificação em duas etapas (2FA) do gov.br está visível.
    """
    try:
        desktop = Desktop(backend="uia")
        for win in desktop.windows():
            titulo = win.window_text().lower()
            if any(ignorar in titulo for ignorar in [
                "antigravity", "visual studio code", "vscode", "microsoft edge", "msedge",
                "agendador de tarefas", "task scheduler"
            ]):
                continue
            if any(k in titulo for k in ["gov.br", "acesse sua conta", "chrome"]):
                for desc in win.children():
                    txt = (desc.window_text() or desc.element_info.name or "").lower()
                    if any(term in txt for term in [
                        "verificação em duas etapas", "verificacao em duas etapas",
                        "duas etapas", "código de acesso", "codigo de acesso",
                        "gerar código de acesso", "gerar codigo de acesso", "confirme sua identidade"
                    ]):
                        logger.warning(f"[2FA] Tela de Verificação em duas etapas detectada via UIA: '{txt}'!")
                        return True
    except Exception:
        pass
    return False


def detectar_verificacao_duas_etapas_playwright(page) -> bool:
    """
    Verifica se a página atual do gov.br está exibindo a tela de 'Verificação em duas etapas' (2FA).
    Detecta via avaliação direta de texto no DOM (instantâneo), seletores e HTML raw.
    """
    try:
        if page.is_closed():
            return False

        url_atual = ""
        try:
            url_atual = page.url.lower()
        except Exception:
            pass

        # 1. Avaliação rápida de texto visível no DOM via JavaScript (em milissegundos)
        try:
            texto_dom = page.evaluate("() => document.body ? document.body.innerText.toLowerCase() : ''")
        except Exception:
            texto_dom = ""

        termos_chave_2fa = [
            "confirme sua identidade com a verificação em duas etapas",
            "confirme sua identidade com a verificacao em duas etapas",
            "verificação em duas etapas",
            "verificacao em duas etapas",
            "gerar código de acesso",
            "gerar codigo de acesso",
            "não solicitar verificação em duas etapas",
            "nao solicitar verificacao em duas etapas",
        ]

        if any(t in texto_dom for t in termos_chave_2fa):
            logger.warning("[2FA] Tela de Verificação em duas etapas detectada via texto do DOM no Playwright!")
            return True

        if ("código de acesso" in texto_dom or "codigo de acesso" in texto_dom) and \
           any(k in url_atual for k in ["sso.acesso.gov.br", "acesso.gov.br", "login", "duasetapas"]):
            logger.warning("[2FA] Campo de código de acesso em URL gov.br detectado!")
            return True

        # 2. Seletor Playwright direto se estiver em URL de autenticação
        eh_url_auth = any(k in url_atual for k in ["sso.acesso.gov.br", "acesso.gov.br", "duasetapas", "login"])
        if eh_url_auth:
            seletores_2fa = [
                "h1:has-text('Confirme sua identidade')",
                "text=Confirme sua identidade com a Verificação em duas etapas",
                "text=Verificação em duas etapas",
                "input[placeholder*='código de acesso' i]",
                "input[placeholder*='codigo de acesso' i]",
                "button:has-text('Confirmar')",
            ]
            for sel in seletores_2fa:
                try:
                    if page.locator(sel).first.is_visible(timeout=150):
                        logger.warning(f"[2FA] Elemento de 2FA detectado via seletor '{sel}' no Playwright!")
                        return True
                except Exception:
                    pass

        # 3. Fallback de HTML raw
        try:
            conteudo = page.content().lower()
            if ("verificação em duas etapas" in conteudo or "verificacao em duas etapas" in conteudo) and \
               ("código de acesso" in conteudo or "codigo de acesso" in conteudo or "aplicativo gov.br" in conteudo):
                logger.warning("[2FA] Tela de 2FA detectada via HTML raw no Playwright!")
                return True
        except Exception:
            pass

    except Exception as e:
        logger.debug(f"Erro ao verificar tela de 2FA no Playwright: {e}")

    return False


def verificar_2fa_em_todas_paginas(context) -> tuple[bool, Optional[any]]:
    """Verifica se alguma das abas abertas no contexto exibe a tela de 2FA."""
    try:
        for p in context.pages:
            if not p.is_closed() and detectar_verificacao_duas_etapas_playwright(p):
                return True, p
    except Exception:
        pass
    return False, None


def _chrome_automacao_ativo() -> bool:
    """Verifica se o processo ou alguma janela do Chrome da automação ainda está aberta."""
    if CHROME_PROC is not None:
        try:
            if CHROME_PROC.poll() is None:
                return True
        except Exception:
            pass
    try:
        desktop = Desktop(backend="uia")
        for win in desktop.windows():
            titulo = (win.window_text() or "").lower()
            if not titulo or any(ignorar in titulo for ignorar in [
                "antigravity", "visual studio code", "vscode", "microsoft edge", "msedge",
                "agendador de tarefas", "task scheduler"
            ]):
                continue
            if win.class_name() == "Chrome_WidgetWin_1":
                return True
    except Exception:
        pass
    return False


def _janela_popup_certificado_visivel() -> bool:
    """Verifica via UIA se o popup nativo de seleção de certificado está visível."""
    try:
        desktop = Desktop(backend="uia")
        for win in desktop.windows():
            titulo = (win.window_text() or "").lower()
            if not titulo or any(ignorar in titulo for ignorar in [
                "antigravity", "visual studio code", "vscode", "microsoft edge", "msedge",
                "agendador de tarefas", "task scheduler"
            ]):
                continue
            palavras_chave = [
                "selecionar um certificado", "selecione um certificado",
                "segurança do windows", "windows security",
            ]
            if any(k in titulo for k in palavras_chave):
                return True
            if any(k in titulo for k in ["gov.br", "acesse sua conta", "certificado"]):
                if win.descendants(control_type="Button", title="OK") and win.descendants(control_type="ListItem"):
                    return True
    except Exception:
        pass
    return False


def aguardar_resolucao_captcha_usuario(
    contexto_etapa: str = "",
    timeout_segundos: int = 600,
    stop_event: Optional[threading.Event] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    item_atual: int = 0,
    total_itens: int = 0,
) -> bool:
    """
    Aguarda o usuário preencher/resolver manualmente o desafio hCaptcha na janela do Chrome
    sem fechar o navegador, retomando a automação assim que o desafio for concluído.
    """
    logger.warning("=" * 80)
    logger.warning(f"[CAPTCHA] Desafio hCaptcha detectado ({contexto_etapa or 'login gov.br'})!")
    logger.warning("[CAPTCHA] A janela permanecerá aberta. Por favor, preencha o captcha no navegador para continuar...")
    logger.warning("=" * 80)

    if progress_callback:
        try:
            progress_callback(
                item_atual,
                total_itens,
                "Captcha detectado! Preencha o captcha no navegador para continuar...",
            )
        except Exception:
            pass

    try:
        import winsound
        winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
    except Exception:
        pass

    fim = time.time() + timeout_segundos
    ausencias_consecutivas = 0
    ultimo_aviso = time.time()

    while time.time() < fim:
        if stop_event and stop_event.is_set():
            logger.warning("[CAPTCHA] Aguardo interrompido por solicitação de parada.")
            return False

        if not _chrome_automacao_ativo():
            logger.warning("[CAPTCHA] Janela do Chrome foi fechada durante a espera do captcha.")
            return False

        if _janela_chrome_ja_no_det() or _janela_popup_certificado_visivel() or detectar_presenca_2fa_uia():
            logger.info("[CAPTCHA] Fluxo avançou após resolução do captcha! Retomando automação...")
            time.sleep(1.0)
            return True

        if not detectar_presenca_captcha():
            ausencias_consecutivas += 1
            if ausencias_consecutivas >= 3:
                logger.info("[CAPTCHA] Desafio hCaptcha resolvido pelo usuário! Continuando automação...")
                time.sleep(1.0)
                return True
        else:
            ausencias_consecutivas = 0

        if time.time() - ultimo_aviso >= 20:
            restante = int(fim - time.time())
            logger.info(f"[CAPTCHA] Aguardando preenchimento do captcha pelo usuário... ({restante}s restantes)")
            ultimo_aviso = time.time()

        time.sleep(1.0)

    logger.error(f"[CAPTCHA] Tempo limite ({timeout_segundos}s) esgotado aguardando resolução do captcha pelo usuário.")
    return False


def clicar_botao_govbr_garantido(
    timeout_segundos: int = 25,
    stop_event: Optional[threading.Event] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    item_atual: int = 0,
    total_itens: int = 0,
) -> bool:
    """
    Localiza e clica no botão 'Entrar com gov.br', garantindo que o clique
    realmente acionou a transição de tela.
    """
    fim = time.time() + timeout_segundos
    while time.time() < fim:
        if stop_event and stop_event.is_set():
            return False

        if detectar_presenca_captcha():
            if not aguardar_resolucao_captcha_usuario(
                contexto_etapa="antes de clicar em 'Entrar com gov.br'",
                stop_event=stop_event,
                progress_callback=progress_callback,
                item_atual=item_atual,
                total_itens=total_itens,
            ):
                raise CaptchaDetectadoException("Captcha não resolvido na tela inicial.")
            fim = time.time() + timeout_segundos
            continue

        pos = localizar_imagem(IMG_GOVBR, confidence=0.8)
        if pos:
            logger.info(f"[FASE 1 - SO] 'Entrar com gov.br' localizado em ({pos.x}, {pos.y}). Clicando...")
            clicar_robusto(pos.x, pos.y)
            time.sleep(2)

            # Verifica se o botão sumiu (indicando navegação iniciada)
            if not localizar_imagem(IMG_GOVBR, confidence=0.8):
                logger.info("[FASE 1 - SO] Botão 'Entrar com gov.br' clicado com sucesso!")
                return True
            else:
                logger.info("[FASE 1 - SO] Tentando segundo clique de ativação...")
                clicar_robusto(pos.x, pos.y)
                time.sleep(2)
                return True
        time.sleep(0.8)

    return False


def rolar_pagina_para_baixo_total():
    """
    Posiciona o mouse no centro da tela e rola a página completamente para baixo,
    garantindo que opções no rodapé (como 'Seu certificado digital') fiquem visíveis.
    """
    try:
        largura, altura = pyautogui.size()
        pyautogui.moveTo(largura // 2, altura // 2, duration=0.2)
        time.sleep(0.2)
        logger.info("[FASE 1 - SO] Realizando scroll para descer a página completamente...")
        for _ in range(5):
            pyautogui.scroll(-1000)
            time.sleep(0.1)
        time.sleep(0.5)
    except Exception as e:
        logger.warning(f"[FASE 1 - SO] Erro ao rolar a página para baixo: {e}")


def _janela_chrome_ja_no_det() -> bool:
    """
    Verifica via UIA se a janela do Chrome já está no portal DET
    (ex.: redirecionamento automático por cookie/sessão após clicar em 'Entrar com gov.br'),
    evitando que a FASE 1 role a tela do DET procurando o botão do gov.br.
    """
    try:
        desktop = Desktop(backend="uia")
        for win in desktop.windows():
            titulo = (win.window_text() or "").lower()
            if not titulo or any(ignorar in titulo for ignorar in [
                "antigravity", "visual studio code", "vscode", "microsoft edge", "msedge",
                "agendador de tarefas", "task scheduler"
            ]):
                continue
            cls = win.class_name()
            if cls == "Chrome_WidgetWin_1" and (
                "domicílio eletrônico" in titulo
                or "domicilio eletronico" in titulo
                or "det.sit.trabalho" in titulo
            ) and "gov.br" not in titulo and "acesse sua conta" not in titulo:
                return True
    except Exception:
        pass
    return False


def clicar_botao_certificado_garantido(
    timeout_segundos: int = 30,
    stop_event: Optional[threading.Event] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    item_atual: int = 0,
    total_itens: int = 0,
):
    """
    Aguarda e clica em 'Seu certificado digital' na tela do sso.acesso.gov.br.
    Necessariamente desce a tela toda antes de localizar e clicar na imagem do print.
    Se o navegador já tiver sido redirecionado ao DET, retorna 'JA_NO_DET' sem rolar a página.
    Se detectar captcha, aguarda o usuário preencher/resolver manualmente na tela aberta e retoma o fluxo.
    """
    logger.info(f"[FASE 1 - SO] Preparando tela para 'Seu certificado digital' (timeout={timeout_segundos}s)...")

    # Aguarda renderização inicial da página do gov.br
    time.sleep(1.5)

    if _janela_chrome_ja_no_det():
        logger.info("[FASE 1 - SO] Navegador já redirecionado para o portal DET; pulando seleção na tela do gov.br.")
        return "JA_NO_DET"

    # Scroll obrigatório para descer a tela completamente ANTES de procurar o botão
    rolar_pagina_para_baixo_total()

    fim = time.time() + timeout_segundos
    tentativa = 0

    while time.time() < fim:
        if stop_event and stop_event.is_set():
            return False

        tentativa += 1

        if _janela_chrome_ja_no_det():
            logger.info("[FASE 1 - SO] Navegador já redirecionado para o portal DET; encerrando busca no gov.br.")
            return "JA_NO_DET"

        if detectar_presenca_captcha():
            if not aguardar_resolucao_captcha_usuario(
                contexto_etapa="antes de selecionar certificado",
                stop_event=stop_event,
                progress_callback=progress_callback,
                item_atual=item_atual,
                total_itens=total_itens,
            ):
                raise CaptchaDetectadoException("hCaptcha não resolvido na tela do gov.br antes de selecionar certificado.")
            if _janela_chrome_ja_no_det():
                return "JA_NO_DET"
            if detectar_presenca_2fa_uia():
                raise VerificacaoDuasEtapasException("Tela de Verificação em duas etapas (2FA) detectada após captcha.")
            if _janela_popup_certificado_visivel():
                return True
            fim = time.time() + timeout_segundos
            tentativa = 0
            rolar_pagina_para_baixo_total()
            continue

        if detectar_presenca_2fa_uia():
            raise VerificacaoDuasEtapasException("Tela de Verificação em duas etapas (2FA) detectada na tela do gov.br.")

        pos = localizar_imagem(IMG_CERT, confidence=0.75)
        if pos:
            logger.info(f"[FASE 1 - SO] 'Seu certificado digital' ENCONTRADO em ({pos.x}, {pos.y})! Clicando...")
            clicar_robusto(pos.x, pos.y)
            # Delay estendido para dar tempo ao Windows/Chrome de carregar a lista de certificados
            time.sleep(2.5)
            if detectar_presenca_captcha():
                if not aguardar_resolucao_captcha_usuario(
                    contexto_etapa="após clicar em 'Seu certificado digital'",
                    stop_event=stop_event,
                    progress_callback=progress_callback,
                    item_atual=item_atual,
                    total_itens=total_itens,
                ):
                    raise CaptchaDetectadoException("hCaptcha não resolvido após clicar em 'Seu certificado digital'.")
                # Aguarda brevemente para ver se o popup ou o DET abriu automaticamente após o captcha
                for _ in range(8):
                    if _janela_chrome_ja_no_det():
                        return "JA_NO_DET"
                    if detectar_presenca_2fa_uia():
                        raise VerificacaoDuasEtapasException("Tela de Verificação em duas etapas (2FA) detectada após captcha.")
                    if _janela_popup_certificado_visivel():
                        return True
                    time.sleep(0.5)
                # Se o botão 'Seu certificado digital' ainda estiver visível, tenta clicar novamente
                if localizar_imagem(IMG_CERT, confidence=0.75):
                    fim = time.time() + timeout_segundos
                    tentativa = 0
                    continue
            return True

        # Troca a verificação anterior: reforça o scroll para descer tudo caso a página ainda não tenha atingido o rodapé
        if tentativa % 5 == 0:
            if _janela_chrome_ja_no_det():
                logger.info("[FASE 1 - SO] Navegador já redirecionado para o portal DET; encerrando scroll.")
                return "JA_NO_DET"
            logger.info(f"[FASE 1 - SO] Reforçando descida total da página (tentativa {tentativa})...")
            rolar_pagina_para_baixo_total()

        time.sleep(0.8)

    # Se falhar, salva captura para diagnóstico
    logger.warning(f"[FASE 1 - SO] 'Seu certificado digital' não foi localizado em {timeout_segundos}s.")
    try:
        pyautogui.screenshot(str(IMG_DEBUG_ERRO))
        logger.info(f"[DIAGNÓSTICO] Screenshot da tela salvo em: {IMG_DEBUG_ERRO.name}")
    except Exception:
        pass

    return False


def confirmar_popup_certificado(
    timeout_segundos: int = 25,
    stop_event: Optional[threading.Event] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    item_atual: int = 0,
    total_itens: int = 0,
) -> bool:
    """
    Aguarda o popup nativo de seleção de certificado e clica em OK.
    Tenta por visão computacional (PyAutoGUI) e conta com fallbacks via UIA e ENTER.
    """
    logger.info("[FASE 1 - SO] Aguardando popup de seleção de certificado...")
    time.sleep(1.0)  # Delay para estabilização do popup na tela
    fim = time.time() + timeout_segundos
    tentativa = 0

    while time.time() < fim:
        if stop_event and stop_event.is_set():
            return False

        tentativa += 1

        if _janela_chrome_ja_no_det():
            logger.info("[FASE 1 - SO] Navegador já no DET durante confirmação do certificado.")
            return True

        if detectar_presenca_captcha():
            if not aguardar_resolucao_captcha_usuario(
                contexto_etapa="durante confirmação do popup de certificado",
                stop_event=stop_event,
                progress_callback=progress_callback,
                item_atual=item_atual,
                total_itens=total_itens,
            ):
                raise CaptchaDetectadoException("hCaptcha não resolvido durante confirmação do popup de certificado.")
            fim = time.time() + timeout_segundos
            tentativa = 0
            continue

        # 1. Tenta por imagem (PyAutoGUI)
        pos_ok = localizar_imagem(IMG_OK, confidence=0.7)
        if pos_ok:
            logger.info(f"[FASE 1 - SO] Botão 'OK' do certificado encontrado em ({pos_ok.x}, {pos_ok.y})!")
            time.sleep(0.5)  # Delay antes do clique
            clicar_robusto(pos_ok.x, pos_ok.y)
            time.sleep(2.0)
            return True

        # 2. Fallback: via UIA nativo do Windows
        try:
            desktop = Desktop(backend="uia")
            for win in desktop.windows():
                titulo = win.window_text().lower()
                if any(ignorar in titulo for ignorar in [
                    "antigravity", "visual studio code", "vscode", "microsoft edge", "msedge",
                    "agendador de tarefas", "task scheduler"
                ]):
                    continue
                palavras_chave = [
                    "gov.br", "acesse sua conta", "selecionar um certificado",
                    "certificado", "segurança do windows", "windows security", "segurança"
                ]
                if any(k in titulo for k in palavras_chave):
                    btns_ok = win.descendants(control_type="Button", title="OK")
                    if btns_ok:
                        logger.info("[FASE 1 - SO] Botão 'OK' do certificado acionado via UIA!")
                        try:
                            focar_janela_segura(win)
                        except Exception:
                            pass
                        time.sleep(0.5)
                        btns_ok[0].click_input()
                        time.sleep(2.0)
                        return True
        except Exception:
            pass

        # A cada 4 tentativas (~3s), tenta focar a janela do certificado e enviar ENTER
        if tentativa % 4 == 0:
            logger.info("[FASE 1 - SO] Tentando confirmação intermediária com ENTER no popup...")
            try:
                desktop = Desktop(backend="uia")
                for win in desktop.windows():
                    titulo = win.window_text().lower()
                    if any(ignorar in titulo for ignorar in [
                        "antigravity", "visual studio code", "vscode", "microsoft edge", "msedge",
                        "agendador de tarefas", "task scheduler"
                    ]):
                        continue
                    if any(k in titulo for k in ["certificado", "segurança", "gov.br"]):
                        focar_janela_segura(win)
                        break
            except Exception:
                pass
            time.sleep(0.5)
            send_keys("{ENTER}")
            time.sleep(1.5)

        time.sleep(0.8)

    # 3. Fallback final: Enviar ENTER
    logger.info("[FASE 1 - SO] Enviando tecla ENTER para confirmar certificado...")
    time.sleep(0.8)
    send_keys("{ENTER}")
    time.sleep(2.0)
    return True


def selecionar_e_confirmar_certificado(
    termo_busca: str = "",
    timeout_segundos: int = 25,
    stop_event: Optional[threading.Event] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    item_atual: int = 0,
    total_itens: int = 0,
) -> bool:
    """
    Localiza o popup nativo de certificado do Chrome, seleciona o certificado desejado
    pelo nome completo, CNPJ ou termo fornecido (suporta busca e rolagem para listas longas),
    salva screenshot de diagnóstico e confirma com OK/ENTER.
    """
    termo_str = str(termo_busca or "").strip()
    logger.info(f"[FASE 1 - SO] Aguardando popup de certificado para selecionar: '{termo_str or 'Padrão'}'...")
    time.sleep(1.0)
    fim = time.time() + timeout_segundos
    tentativa = 0

    # Extrai CNPJ (14 dígitos) ou CPF (11 dígitos) do termo de busca se presente
    cnpj_busca = extrair_documento_certificado(termo_str)

    while time.time() < fim:
        if stop_event and stop_event.is_set():
            return False

        tentativa += 1

        if _janela_chrome_ja_no_det():
            logger.info("[CERTIFICADO] Navegador já redirecionado ao DET.")
            return True

        if detectar_presenca_captcha():
            if not aguardar_resolucao_captcha_usuario(
                contexto_etapa="durante aguardo do popup de certificado",
                stop_event=stop_event,
                progress_callback=progress_callback,
                item_atual=item_atual,
                total_itens=total_itens,
            ):
                raise CaptchaDetectadoException("hCaptcha não resolvido durante o aguardo do popup de certificado.")
            if _janela_chrome_ja_no_det():
                logger.info("[CERTIFICADO] Sessão já redirecionada ao DET após resolução do captcha.")
                return True
            if detectar_presenca_2fa_uia():
                raise VerificacaoDuasEtapasException("Tela de Verificação em duas etapas (2FA) detectada após captcha.")
            fim = time.time() + timeout_segundos
            tentativa = 0
            continue

        if detectar_presenca_2fa_uia():
            raise VerificacaoDuasEtapasException("Tela de Verificação em duas etapas (2FA) detectada.")

        try:
            desktop = Desktop(backend="uia")
            janela_cert = None
            for win in desktop.windows():
                titulo = win.window_text().lower()
                if any(ignorar in titulo for ignorar in [
                    "antigravity", "visual studio code", "vscode", "microsoft edge", "msedge",
                    "agendador de tarefas", "task scheduler"
                ]):
                    continue
                palavras_chave = [
                    "gov.br", "acesse sua conta", "selecionar um certificado",
                    "selecione um certificado", "certificado", "segurança do windows", "windows security", "segurança"
                ]
                if any(k in titulo for k in palavras_chave):
                    janela_cert = win
                    break

            if janela_cert:
                focar_janela_segura(janela_cert)
                logger.info(f"[CERTIFICADO] Janela de certificado localizada: '{janela_cert.window_text()}'")

                if not termo_str:
                    logger.info("[CERTIFICADO] Nenhum certificado específico informado na planilha; mantendo seleção padrão.")
                else:
                    item_alvo = None

                    tipos_permitidos_uia = {"ListItem", "DataItem", "TreeItem", "Text", "TableItem"}
                    termo_norm = re.sub(r"\s+", " ", termo_str).strip().lower()
                    razao_termo = (
                        re.sub(r"\s+", " ", termo_str.rsplit(":", 1)[0]).strip().lower()
                        if ":" in termo_str
                        else termo_norm
                    )

                    def buscar_item_na_arvore():
                        for el in janela_cert.descendants():
                            try:
                                ctrl_type = getattr(el.element_info, "control_type", "") or ""
                                if ctrl_type and ctrl_type not in tipos_permitidos_uia:
                                    continue
                                nome = el.window_text() or el.element_info.name or ""
                                nome_limpo = nome.strip()
                                if len(nome_limpo) < 4:
                                    continue
                                nome_norm = re.sub(r"\s+", " ", nome_limpo).lower()
                                nome_digitos = re.sub(r"\D", "", nome_limpo)
                                # Critério A: CNPJ/CPF exato contido no item do certificado
                                if cnpj_busca:
                                    if cnpj_busca in nome_digitos:
                                        return el
                                    continue
                                # Critério B: termo completo ou razão social contidos no item (sem match reverso perigoso)
                                if len(termo_norm) >= 4 and termo_norm in nome_norm:
                                    return el
                                if len(razao_termo) >= 4 and razao_termo in nome_norm:
                                    return el
                            except Exception:
                                pass
                        return None

                    item_alvo = buscar_item_na_arvore()

                    # Se não encontrou de imediato, pode ser uma lista longa com muitos certificados instalados
                    if not item_alvo:
                        logger.info(f"[CERTIFICADO] Certificado '{termo_str}' não visível de imediato. Percorrendo lista com rolagem (seta para baixo)...")
                        send_keys("{HOME}")
                        time.sleep(0.4)
                        for passo in range(50):  # Suporta até 50 certificados
                            item_alvo = buscar_item_na_arvore()
                            if item_alvo:
                                logger.info(f"[CERTIFICADO] Certificado localizado após rolagem no passo {passo + 1}!")
                                break
                            send_keys("{DOWN}")
                            time.sleep(0.15)

                    if item_alvo:
                        logger.info(f"[CERTIFICADO] Item correspondente encontrado via UIA: '{item_alvo.window_text()}'! Clicando...")
                        try:
                            item_alvo.click_input()
                            time.sleep(0.8)
                        except Exception as e_click:
                            logger.warning(f"[CERTIFICADO] Falha no click_input direto: {e_click}. Tentando via ENTER...")
                    else:
                        logger.error(
                            f"[CERTIFICADO] ERRO: Certificado '{termo_str}' NÃO foi localizado no Windows (verificados até 50 itens). "
                            "Cancelando seleção para evitar login com certificado incorreto."
                        )
                        try:
                            btns_cancelar = janela_cert.descendants(control_type="Button", title="Cancelar")
                            if btns_cancelar:
                                btns_cancelar[0].click_input()
                            else:
                                send_keys("{ESC}")
                        except Exception:
                            send_keys("{ESC}")
                        time.sleep(1.5)
                        return False

                # Confirma clicando no botão OK via UIA ou Imagem
                btns_ok = janela_cert.descendants(control_type="Button", title="OK")
                if btns_ok:
                    logger.info("[CERTIFICADO] Clicando no botão 'OK' via UIA...")
                    time.sleep(0.5)
                    btns_ok[0].click_input()
                    time.sleep(2.0)
                    return True

                pos_ok = localizar_imagem(IMG_OK, confidence=0.7)
                if pos_ok:
                    logger.info(f"[CERTIFICADO] Clicando no botão 'OK' via imagem ({pos_ok.x}, {pos_ok.y})...")
                    time.sleep(0.5)
                    clicar_robusto(pos_ok.x, pos_ok.y)
                    time.sleep(2.0)
                    return True

                logger.info("[CERTIFICADO] Confirmando via tecla ENTER...")
                time.sleep(0.5)
                send_keys("{ENTER}")
                time.sleep(2.0)
                return True
            elif tentativa % 6 == 0:
                # Se a janela do popup ainda não abriu, verifica se o botão 'Seu certificado digital' reapareceu após um captcha
                pos_cert_re = localizar_imagem(IMG_CERT, confidence=0.75)
                if pos_cert_re:
                    logger.info("[CERTIFICADO] Botão 'Seu certificado digital' detectado na tela; clicando novamente para abrir o popup...")
                    clicar_robusto(pos_cert_re.x, pos_cert_re.y)
                    time.sleep(2.0)

        except Exception as e:
            logger.warning(f"[CERTIFICADO] Tentativa {tentativa} falhou: {e}")

        time.sleep(0.8)

    # Fallback final se o loop acima esgotar
    if termo_str:
        logger.error(f"[CERTIFICADO] Timeout ao aguardar popup para seleção do certificado '{termo_str}'. Abortando.")
        return False

    logger.info("[FASE 1 - SO] Fallback: chamando confirmar_popup_certificado padrão...")
    return confirmar_popup_certificado(
        timeout_segundos=10,
        stop_event=stop_event,
        progress_callback=progress_callback,
        item_atual=item_atual,
        total_itens=total_itens,
    )


def fechar_navegador(browser=None, context=None, page=None):
    """
    Fecha a janela do Chrome real e encerra todas as conexões
    de forma limpa e garantida, seja via Playwright, CDP, UIA ou processo.
    """
    global CHROME_PROC

    # 1. Encerramento gracioso via Playwright / CDP se ativos
    try:
        if context and page and not page.is_closed():
            cdp = context.new_cdp_session(page)
            cdp.send("Browser.close")
            time.sleep(0.5)
    except Exception:
        pass

    try:
        if browser:
            browser.close()
            time.sleep(0.3)
    except Exception:
        pass

    # 2. Encerramento forçado e definitivo de todos os processos da automação (árvore completa)
    matar_processos_chrome_automacao()

    # 3. Encerramento via fechamento de janela UIA se ainda existir resíduo
    try:
        desktop = Desktop(backend="uia")
        for win in desktop.windows():
            cls = win.class_name()
            txt = win.window_text()
            txt_lower = txt.lower()
            if any(ignorar in txt_lower for ignorar in [
                "antigravity", "visual studio code", "vscode", "microsoft edge", "msedge",
                "agendador de tarefas", "task scheduler"
            ]):
                continue
            if cls == "Chrome_WidgetWin_1" and ("google chrome" in txt_lower or txt_lower.endswith("chrome")):
                win.close()
    except Exception:
        pass

    # Aguarda liberação completa da porta CDP
    for _ in range(6):
        if not porta_em_uso(CDP_PORT):
            break
        time.sleep(0.5)

    time.sleep(0.5)


def limpar_ou_criar_pasta(caminho: Path):
    if not caminho.exists():
        caminho.mkdir(parents=True, exist_ok=True)
    else:
        for item in caminho.iterdir():
            try:
                if item.is_file() or item.is_symlink():
                    item.unlink()
                elif item.is_dir():
                    shutil.rmtree(item)
            except Exception as e:
                logger.warning(f"[LIMPEZA] Não foi possível limpar {item}: {e}")


def remover_pastas_vazias_do_item(pasta_item: Path):
    """Replica a limpeza de subpastas vazias e da pasta principal do item."""
    for sub in ["CaixaPostal", "Notificacao", "ArquivosBaixados"]:
        sub_path = pasta_item / sub
        if sub_path.exists() and not any(sub_path.iterdir()):
            try:
                sub_path.rmdir()
            except OSError:
                pass

    if pasta_item.exists() and not any(pasta_item.iterdir()):
        try:
            pasta_item.rmdir()
        except OSError:
            pass


def obter_data_criacao(item: Path) -> datetime:
    """
    Retorna a data de criação do arquivo ou pasta.
    Tenta primeiro interpretar o timestamp no nome (ex: 23-10-2026_11-44-10 ou log_execucao_2026-10-23_11-44-10.txt),
    e como fallback utiliza a data de criação/modificação do sistema de arquivos.
    """
    nome = item.stem
    padroes = [
        r"(\d{2}-\d{2}-\d{4}_\d{2}-\d{2}-\d{2})",  # 23-10-2026_11-44-10
        r"(\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2})",  # 2026-10-23_11-44-10
    ]
    for padrao in padroes:
        m = re.search(padrao, nome)
        if m:
            texto_data = m.group(1)
            for fmt in ("%d-%m-%Y_%H-%M-%S", "%Y-%m-%d_%H-%M-%S"):
                try:
                    return datetime.strptime(texto_data, fmt)
                except ValueError:
                    pass

    stat = item.stat()
    timestamp = getattr(stat, "st_birthtime", None) or stat.st_ctime
    return datetime.fromtimestamp(timestamp)


def executar_rotatividade_antigos(pasta: Path, eh_pasta: bool, min_itens: int = 10, limite_dias: int = 60):
    """
    Sempre que houver pelo menos `min_itens` (10 itens) na pasta,
    exclui os itens mais antigos caso sua data de criação seja 60 dias ou mais anterior à data atual.
    """
    if not pasta.exists():
        return

    try:
        if eh_pasta:
            itens = [p for p in pasta.iterdir() if p.is_dir()]
        else:
            itens = [f for f in pasta.iterdir() if f.is_file() and f.suffix.lower() in (".txt", ".xlsx")]

        if len(itens) < min_itens:
            return

        itens_com_data = []
        for it in itens:
            try:
                dt = obter_data_criacao(it)
                itens_com_data.append((it, dt))
            except Exception:
                pass

        # Ordena do mais antigo para o mais recente
        itens_com_data.sort(key=lambda x: x[1])

        agora = datetime.now()
        removidos = 0

        for it, dt in itens_com_data:
            dias_idade = (agora - dt).days
            if dias_idade >= limite_dias:
                try:
                    if eh_pasta:
                        shutil.rmtree(it)
                        logger.info(f"[LIMPEZA HISTÓRICO] Pasta de capturas antiga removida: {it.name} ({dias_idade} dias de criação).")
                    else:
                        it.unlink()
                        logger.info(f"[LIMPEZA HISTÓRICO] Arquivo de log antigo removido: {it.name} ({dias_idade} dias de criação).")
                    removidos += 1
                except Exception as e_del:
                    logger.warning(f"[LIMPEZA HISTÓRICO] Não foi possível remover {it.name}: {e_del}")

        if removidos > 0:
            logger.info(f"[LIMPEZA HISTÓRICO] Total de {removidos} item(ns) com mais de {limite_dias} dias removido(s) de '{pasta.name}'.")
    except Exception as e:
        logger.warning(f"[LIMPEZA HISTÓRICO] Erro ao verificar rotatividade em '{pasta}': {e}")


def exibir_alerta_planilha_inexistente(caminho_criado: Path):
    logger.warning("=" * 70)
    logger.warning("[PLANILHA] A Planilha de referência para consulta de CNPJs não existia.")
    logger.warning(f"[PLANILHA] A planilha modelo foi criada automaticamente no caminho: {caminho_criado}")
    logger.warning("[PLANILHA] Por favor, preencha com os CNPJs na coluna 'CNPJ' e o certificado na coluna 'Certificado', e execute o robô novamente.")
    logger.warning("=" * 70)


def efetuar_logout_det(page):
    """Efetua logout na sessão atual do DET clicando no botão Sair e confirmando."""
    if not page:
        return
    try:
        if page.is_closed():
            return
        time.sleep(DELAY_ENTRE_ACOES_S)
        logger.info("[LOGOUT] Efetuando logout no sistema DET...")

        btn_sair = page.locator("br-button:has-text('Sair'), button:has-text('Sair'), a:has-text('Sair')").first
        if not btn_sair.is_visible():
            btn_sair = page.get_by_text(re.compile(r"^\s*Sair\s*$", re.IGNORECASE)).first

        if btn_sair.is_visible():
            time.sleep(DELAY_ENTRE_ACOES_S)
            btn_sair.click()
            logger.info("[LOGOUT] Clique no botão 'Sair' realizado.")
            time.sleep(DELAY_ENTRE_ACOES_S)

            btn_confirmar = page.locator("button:has-text('Sim'), button:has-text('Confirmar'), br-button:has-text('Sim')").first
            try:
                if btn_confirmar.is_visible(timeout=2500):
                    btn_confirmar.click()
                    time.sleep(DELAY_ENTRE_ACOES_S)
            except Exception:
                pass

            time.sleep(1.5)
        else:
            logger.info("[LOGOUT] Botão 'Sair' não localizado no cabeçalho.")
    except Exception as e:
        logger.warning(f"[LOGOUT] Aviso durante tentativa de logout: {e}")


def sessao_det_expirada(page) -> bool:
    """
    Verifica se a sessão autenticada no DET/Gov.br foi encerrada ou expirou
    (página fechada, redirecionamento para /login ou acesso.gov.br, ou aviso explícito de sessão expirada).
    """
    if not page:
        return True
    try:
        if page.is_closed():
            return True

        url_atual = (page.url or "").lower()
        if "/login" in url_atual or "acesso.gov.br" in url_atual:
            return True

        # Se o botão de login do Gov.br ficou visível na tela atual, a sessão não está mais ativa
        try:
            btn_govbr = page.locator(
                "button:has-text('Entrar com gov.br'), a:has-text('Entrar com gov.br')"
            ).first
            if btn_govbr.count() > 0 and btn_govbr.is_visible():
                return True
        except Exception:
            pass

        # Se não está na tela de serviços autenticada e há texto explícito de expiração
        try:
            card_cp = page.locator(".cardListItem:has(span.title:has-text('CAIXA POSTAL'))")
            if card_cp.count() > 0 and card_cp.first.is_visible():
                return False
        except Exception:
            pass

        tem_aviso_expirada = page.evaluate("""() => {
            const txt = (document.body && document.body.innerText ? document.body.innerText : '').toLowerCase();
            return (
                txt.includes('sessão expirada') ||
                txt.includes('sessao expirada') ||
                txt.includes('sua sessão expirou') ||
                txt.includes('sua sessao expirou') ||
                txt.includes('tempo de sessão esgotado') ||
                txt.includes('tempo de sessao esgotado') ||
                txt.includes('efetue o login novamente') ||
                txt.includes('faça login novamente') ||
                txt.includes('faca login novamente')
            );
        }""")
        return bool(tem_aviso_expirada)
    except Exception as e:
        msg = str(e).lower()
        if any(termo in msg for termo in ("target closed", "has been closed", "browser closed", "session closed")):
            return True
        return False


def rolar_pagina_para_o_topo(page, seletor_topo: Optional[str] = None):
    """
    Rola a página da web completamente para o topo (scroll 0, 0),
    garantindo que cabeçalho, abas e elementos superiores fiquem visíveis.
    Se um seletor de topo for informado, também posiciona o elemento no topo.
    Suporta tanto a janela principal (window/document) quanto contêineres Angular com scroll interno.
    """
    try:
        if seletor_topo:
            loc = page.locator(seletor_topo).first
            if loc.count() > 0 and loc.is_visible():
                loc.evaluate("el => el.scrollIntoView({ block: 'start', inline: 'nearest' })")
    except Exception:
        pass

    try:
        page.evaluate("""() => {
            window.scrollTo(0, 0);
            if (document.documentElement) document.documentElement.scrollTop = 0;
            if (document.body) document.body.scrollTop = 0;
            const scrollables = document.querySelectorAll('main, .main-content, app-root, .container, [class*="scroll"], [class*="content"]');
            scrollables.forEach(el => {
                if (el.scrollTop) el.scrollTop = 0;
            });
        }""")
    except Exception:
        pass


def posicionar_titulo_caixa_postal_no_topo(page):
    """
    Posiciona o título grande 'Caixa Postal' diretamente no topo da área visível
    (sem rolar antes para o topo absoluto da página, evitando sobe-e-desce na tela).
    """
    try:
        loc_titulo = page.locator(
            "h1:has-text('Caixa Postal'), "
            "h2:has-text('Caixa Postal'), "
            "[role='heading']:has-text('Caixa Postal')"
        ).first
        if loc_titulo.count() > 0 and loc_titulo.is_visible():
            loc_titulo.evaluate("""el => {
                const rect = el.getBoundingClientRect();
                if (Math.abs(rect.top) > 4) {
                    el.scrollIntoView({ block: 'start', inline: 'nearest' });
                }
            }""")
            return
    except Exception:
        pass
    rolar_pagina_para_o_topo(page)


def _limpar_tooltips_e_cursor(page, espera_s: float = 0.3):
    try:
        page.mouse.move(0, 0)
        time.sleep(espera_s)
        page.evaluate("""() => {
            const tooltips = document.querySelectorAll('.tooltip, [role="tooltip"], br-tooltip, .br-tooltip, div[class*="tooltip"], div[class*="popover"]');
            tooltips.forEach(t => t.remove());
        }""")
    except Exception:
        pass


def _detectar_seletor_matriz_filiais(page) -> bool:
    """Identifica se a tela da Caixa Postal exibe a seleção entre Matriz e Filiais."""
    try:
        loc_matriz = page.get_by_text("Matriz", exact=True).first
        loc_filiais = page.get_by_text("Filiais", exact=True).first
        if not (
            loc_matriz.count() > 0
            and loc_matriz.is_visible()
            and loc_filiais.count() > 0
            and loc_filiais.is_visible()
        ):
            return False

        loc_seletor = page.get_by_text("Selecione um perfil para exibir as mensagens", exact=False).first
        if loc_seletor.count() > 0 and loc_seletor.is_visible():
            return True

        radios = page.locator("input[type='radio'], [role='radio'], .br-radio")
        return radios.count() >= 2
    except Exception:
        return False


def _selecionar_perfil_caixa_postal(page, item_id: str, opcao: str) -> bool:
    """Seleciona a opção 'Matriz' ou 'Filiais' na tela da Caixa Postal."""
    try:
        loc_radio = page.get_by_role("radio", name=opcao, exact=True).first
        if loc_radio.count() > 0:
            try:
                if loc_radio.is_checked():
                    return True
            except Exception:
                pass

        candidatos = [
            page.locator(f"label:has-text('{opcao}')").first,
            page.get_by_text(opcao, exact=True).first,
            loc_radio,
        ]
        for cand in candidatos:
            try:
                if cand.count() > 0 and cand.is_visible():
                    cand.click()
                    log_etapa(item_id, "Caixa Postal", f"Perfil '{opcao}' selecionado.")
                    time.sleep(2)
                    return True
            except Exception:
                continue

        if loc_radio.count() > 0:
            loc_radio.click(force=True)
            log_etapa(item_id, "Caixa Postal", f"Perfil '{opcao}' selecionado.")
            time.sleep(2)
            return True
    except Exception as e:
        logger.warning(f"[{item_id}] [CAIXA POSTAL] Falha ao selecionar '{opcao}': {e}")
    return False


def _tem_aviso_caixa_postal_vazia(page) -> bool:
    """Detecta o banner amarelo informando que não consta nenhuma mensagem na Caixa Postal."""
    try:
        loc_aviso = page.get_by_text(
            re.compile(r"n[ãa]o\s+consta\s+nenhuma\s+mensagem\s+em\s+sua\s+caixa\s+postal", re.I)
        ).first
        return loc_aviso.count() > 0 and loc_aviso.is_visible()
    except Exception:
        return False


def _capturar_caixa_postal_fluxo(
    page,
    item_id: str,
    pasta_caixa_postal: Path,
    prefixo_arquivo: str = "",
    rotulo_log: str = "",
    etapa_ref: Optional[list[str]] = None,
):
    """
    Executa a captura da Caixa Postal com o título 'Caixa Postal' posicionado no topo da tela:
    - Se aparecer o aviso amarelo de nenhuma mensagem, tira apenas 1 print e não clica no filtro.
    - Caso contrário, tira o print exibindo todas, clica em 'Exibir apenas não lidas' e tira o 2º print.
    - Nomes de arquivo curtos e sem data repetida (a data/hora já está na pasta da execução),
      sempre validados por `garantir_caminho_seguro`.
    """
    sufixo_log = f" [{rotulo_log}]" if rotulo_log else ""
    doc_arquivo = re.sub(r"\D", "", str(item_id or "")) or sanitizar_nome_pasta(item_id, max_len=14)

    def _set_etapa(nova_etapa: str) -> str:
        if etapa_ref is not None and len(etapa_ref) > 0:
            etapa_ref[0] = nova_etapa
        return nova_etapa

    # Garante que o filtro esteja exibindo TODAS antes de verificar/capturar (útil ao trocar de Matriz para Filiais)
    btn_exibir_todas = page.locator(
        "span:has-text('Exibir todas'), a:has-text('Exibir todas'), button:has-text('Exibir todas')"
    )
    try:
        if btn_exibir_todas.count() > 0 and btn_exibir_todas.first.is_visible():
            btn_exibir_todas.first.click()
            log_etapa(item_id, "Caixa Postal", f"Filtro ajustado para 'Exibir todas'{sufixo_log}.")
            time.sleep(2)
    except Exception:
        pass

    # Se o aviso amarelo de Caixa Postal vazia estiver na tela, tira apenas 1 print e encerra
    if _tem_aviso_caixa_postal_vazia(page):
        etapa = _set_etapa(f"Tirando print único da Caixa Postal (sem mensagens){sufixo_log}")
        posicionar_titulo_caixa_postal_no_topo(page)
        _limpar_tooltips_e_cursor(page, espera_s=0.3)
        time.sleep(0.2)

        caminho_print_unico = garantir_caminho_seguro(
            pasta_caixa_postal / f"{doc_arquivo}_{prefixo_arquivo}p1_sem_msg.jpg"
        )
        page.screenshot(path=str(caminho_print_unico), type="jpeg")
        log_etapa(
            item_id,
            etapa,
            f"Aviso amarelo detectado (nenhuma mensagem). Print único realizado sem filtrar não lidas{sufixo_log}: {caminho_print_unico.name}",
        )
        time.sleep(DELAY_ENTRE_ACOES_S)
        return

    # 1. Print ANTES de clicar em 'Exibir apenas não lidas' (visão geral / todas)
    etapa = _set_etapa(f"Tirando print da Caixa Postal antes do filtro{sufixo_log}")
    posicionar_titulo_caixa_postal_no_topo(page)
    _limpar_tooltips_e_cursor(page, espera_s=0.3)
    time.sleep(0.2)

    caminho_print_antes = garantir_caminho_seguro(
        pasta_caixa_postal / f"{doc_arquivo}_{prefixo_arquivo}p1_todas.jpg"
    )
    page.screenshot(path=str(caminho_print_antes), type="jpeg")
    log_etapa(item_id, etapa, f"Print da Caixa Postal (antes do filtro / todas){sufixo_log} realizado com sucesso: {caminho_print_antes.name}")
    time.sleep(DELAY_ENTRE_ACOES_S)

    # 2. Clica em 'Exibir apenas não lidas'
    etapa = _set_etapa(f"Filtrando por mensagens não lidas{sufixo_log}")
    loc_nao_lidas_filtro = page.locator(
        "span:has-text('Exibir apenas não lidas'), "
        "a:has-text('Exibir apenas não lidas'), "
        "button:has-text('Exibir apenas não lidas')"
    ).first

    clicou_filtro = False
    try:
        loc_nao_lidas_filtro.wait_for(state="visible", timeout=8000)
        time.sleep(0.3)
        loc_nao_lidas_filtro.click()
        clicou_filtro = True
        log_etapa(item_id, etapa, f"Filtro 'Exibir apenas não lidas' acionado com sucesso{sufixo_log}.")
        time.sleep(2)
    except Exception:
        try:
            btn_fallback = page.get_by_text("Exibir apenas não lidas", exact=False).first
            if btn_fallback.is_visible():
                btn_fallback.click()
                clicou_filtro = True
                log_etapa(item_id, etapa, f"Filtro 'Exibir apenas não lidas' acionado via get_by_text{sufixo_log}.")
                time.sleep(2)
        except Exception:
            pass

    if clicou_filtro:
        try:
            page.mouse.move(0, 0)
        except Exception:
            pass
    else:
        if btn_exibir_todas.count() > 0 and btn_exibir_todas.first.is_visible():
            log_etapa(item_id, etapa, f"Filtro de não lidas já está ativo ('Exibir todas' presente){sufixo_log}.")
        else:
            log_etapa(item_id, etapa, f"Aviso: opção 'Exibir apenas não lidas' não foi localizada{sufixo_log}.")

    # 3. Depois de filtrar: verifica se há mensagens não lidas na tela
    etapa = _set_etapa(f"Tirando print da Caixa Postal após o filtro{sufixo_log}")
    time.sleep(0.5)

    loc_nao_lidas = page.locator(
        ".linha.nao-lida, "
        ".linha:has(i.fa-envelope.active), "
        ".linha:has(i.fa-envelope), "
        "i.fa-envelope.active, "
        "div[class*='nao-lida']"
    )
    loc_contador_aba = page.get_by_text(re.compile(r"Caixa de Entrada\s*\([1-9]\d*\)", re.I))
    linhas_tabela = page.locator(".tabela.mensagens .linha, .tabela .linha")
    msg_vazio = (
        page.locator(".empty-row")
        .or_(page.get_by_text(re.compile(r"nenhum registro|nenhuma mensagem|não há mensagens", re.I)))
    )

    tem_msg_nao_lida = False
    try:
        if loc_nao_lidas.count() > 0 and loc_nao_lidas.first.is_visible():
            tem_msg_nao_lida = True
        elif loc_contador_aba.count() > 0 and loc_contador_aba.first.is_visible():
            tem_msg_nao_lida = True
        else:
            filtro_ativo = btn_exibir_todas.count() > 0 and btn_exibir_todas.first.is_visible()
            tabela_tem_linhas = linhas_tabela.count() > 0 and linhas_tabela.first.is_visible()
            tabela_vazia = msg_vazio.count() > 0 and msg_vazio.first.is_visible()

            if (filtro_ativo or clicou_filtro) and tabela_tem_linhas and not tabela_vazia:
                tem_msg_nao_lida = True
            else:
                try:
                    loc_nao_lidas.first.wait_for(state="visible", timeout=3000)
                    tem_msg_nao_lida = True
                except PlaywrightTimeoutError:
                    tem_msg_nao_lida = False
    except Exception as e:
        logger.warning(f"[{item_id}] [CAIXA POSTAL] Erro ao verificar mensagens não lidas{sufixo_log}: {e}")
        tem_msg_nao_lida = False

    time.sleep(DELAY_ENTRE_ACOES_S)
    posicionar_titulo_caixa_postal_no_topo(page)
    _limpar_tooltips_e_cursor(page, espera_s=0.6)
    time.sleep(0.2)

    caminho_print_depois = garantir_caminho_seguro(
        pasta_caixa_postal / f"{doc_arquivo}_{prefixo_arquivo}p2_nao_lidas.jpg"
    )
    page.screenshot(path=str(caminho_print_depois), type="jpeg")
    if tem_msg_nao_lida:
        log_etapa(item_id, etapa, f"Print da Caixa Postal (após filtro / não lidas encontradas){sufixo_log} realizado com sucesso: {caminho_print_depois.name}")
    else:
        log_etapa(item_id, etapa, f"Print da Caixa Postal (após filtro / sem não lidas){sufixo_log} realizado com sucesso: {caminho_print_depois.name}")
    time.sleep(DELAY_ENTRE_ACOES_S)


def _loading_det_ativo(page) -> bool:
    """
    Verifica sem rolar a página se o overlay de carregamento do DET
    (<app-loading><div class="modal">... ou .br-loading) está visível e bloqueando cliques.
    Não considera o host <app-loading> vazio como ativo quando o modal interno já sumiu.
    """
    try:
        if not page or page.is_closed():
            return False
        return bool(page.evaluate("""() => {
            const visivel = (el) => {
                const style = window.getComputedStyle(el);
                if (!style || style.display === 'none' || style.visibility === 'hidden') return false;
                if (parseFloat(style.opacity || '1') <= 0.05) return false;
                if (style.pointerEvents === 'none') return false;
                const rect = el.getBoundingClientRect();
                return rect.width > 0 && rect.height > 0;
            };

            const overlays = document.querySelectorAll('app-loading .modal, app-loading .br-loading, .br-loading');
            for (const el of overlays) {
                if (visivel(el)) {
                    return true;
                }
            }

            const host = document.querySelector('app-loading');
            if (host && visivel(host)) {
                const centro = document.elementFromPoint(window.innerWidth / 2, window.innerHeight / 2);
                if (centro && host.contains(centro)) {
                    return true;
                }
            }
            return false;
        }"""))
    except Exception:
        return False


def _aguardar_loading_det(
    page,
    item_id: str,
    contexto: str = "",
    timeout_s: float = TIMEOUT_LOADING_DET_S,
    stop_event: Optional[threading.Event] = None,
) -> bool:
    """
    Aguarda silenciosamente (sem rolar a tela) o overlay <app-loading> do DET desaparecer,
    suportando até `timeout_s` segundos (padrão 60s) em períodos de instabilidade.
    Quando não há loading ativo, retorna imediatamente sem sleeps desnecessários.
    """
    inicio = time.time()
    ultimo_log = 0.0
    ultima_checagem_sessao = 0.0
    viu_loading = False

    while True:
        if stop_event and stop_event.is_set():
            return False

        if not _loading_det_ativo(page):
            if not viu_loading:
                return True
            time.sleep(0.15)
            if not _loading_det_ativo(page):
                return True

        viu_loading = True
        decorrido = time.time() - inicio
        if decorrido >= timeout_s:
            logger.warning(
                f"[{item_id}] [INSTABILIDADE] Portal DET permaneceu em carregamento ({contexto or 'loading'}) "
                f"por {int(timeout_s)}s."
            )
            return False

        if decorrido - ultima_checagem_sessao >= 2.0:
            ultima_checagem_sessao = decorrido
            if sessao_det_expirada(page):
                return False

        if decorrido >= 10.0 and (decorrido - ultimo_log) >= 15.0:
            ultimo_log = decorrido
            logger.info(
                f"[{item_id}] [AGUARDE] Portal DET carregando ({contexto or 'aguardando resposta'})... "
                f"{int(decorrido)}s/{int(timeout_s)}s"
            )

        time.sleep(0.4)


def _clicar_elemento_estavel(
    page,
    locator,
    item_id: str,
    nome_elemento: str,
    timeout_visivel_ms: int = 60000,
    timeout_loading_s: float = TIMEOUT_LOADING_DET_S,
    stop_event: Optional[threading.Event] = None,
):
    """
    Aguarda o fim de qualquer <app-loading> (até 60s por padrão) sem ficar subindo/descendo a página,
    verifica visibilidade, só rola uma única vez se o elemento estiver fora da área visível
    (ex.: monitores menores) e dispara o clique com timeout curto por tentativa para não prender 15s.
    """
    if not _aguardar_loading_det(
        page, item_id, f"antes de clicar em {nome_elemento}", timeout_s=timeout_loading_s, stop_event=stop_event
    ):
        raise TimeoutError(
            f"Portal DET permaneceu carregando por {int(timeout_loading_s)}s antes de '{nome_elemento}'."
        )

    locator.wait_for(state="visible", timeout=timeout_visivel_ms)

    # Só rola a página se o elemento realmente estiver fora da viewport atual
    try:
        fora_da_tela = locator.evaluate("""el => {
            const r = el.getBoundingClientRect();
            const vh = window.innerHeight || document.documentElement.clientHeight;
            const vw = window.innerWidth || document.documentElement.clientWidth;
            return r.top < 0 || r.bottom > vh || r.left < 0 || r.right > vw;
        }""")
        if fora_da_tela:
            locator.evaluate("el => el.scrollIntoView({ block: 'center', inline: 'nearest' })")
            time.sleep(0.2)
    except Exception:
        pass

    timeouts_clique = (3000, 8000, 12000)
    for tentativa_clique, click_timeout in enumerate(timeouts_clique):
        if tentativa_clique > 0:
            if not _aguardar_loading_det(
                page, item_id, f"estabilizando {nome_elemento}", timeout_s=timeout_loading_s, stop_event=stop_event
            ):
                raise TimeoutError(
                    f"Portal DET permaneceu carregando por {int(timeout_loading_s)}s ao clicar em '{nome_elemento}'."
                )
        try:
            locator.click(timeout=click_timeout)
            return
        except Exception as e_click:
            msg_err = str(e_click).lower()
            eh_transitorio = any(
                k in msg_err
                for k in ("app-loading", "intercepts pointer events", "detached", "timeout")
            )
            if tentativa_clique < len(timeouts_clique) - 1 and eh_transitorio:
                logger.info(
                    f"[{item_id}] [AGUARDE] '{nome_elemento}' ainda estabilizando; aguardando fim do carregamento..."
                )
                continue
            raise


def _obter_container_modal_trocar_perfil(page):
    """Retorna o locator do modal 'Trocar Perfil' quando aberto, ou None."""
    seletores_modal = [
        "div.br-modal:has-text('Trocar Perfil')",
        ".modal-content:has-text('Trocar Perfil')",
        "[role='dialog']:has-text('Trocar Perfil')",
        ".br-modal-content:has-text('Trocar Perfil')",
        ".modal:has-text('Trocar Perfil')",
    ]
    for sel in seletores_modal:
        try:
            loc = page.locator(sel).first
            if loc.count() > 0 and loc.is_visible():
                return loc
        except Exception:
            pass
    return None


def _modal_trocar_perfil_visivel(page) -> bool:
    """Verifica se o modal 'Trocar Perfil' continua aberto na tela."""
    if _obter_container_modal_trocar_perfil(page) is not None:
        return True
    try:
        titulo = page.get_by_text("Trocar Perfil", exact=True).first
        btn_sel = page.locator("button:has-text('Selecionar')").first
        return (
            titulo.count() > 0
            and titulo.is_visible()
            and btn_sel.count() > 0
            and btn_sel.is_visible()
        )
    except Exception:
        return False


def _fechar_modal_trocar_perfil(page):
    """Fecha o modal 'Trocar Perfil' via botão Cancelar, com fallback no botão fechar (×) ou ESC."""
    try:
        modal = _obter_container_modal_trocar_perfil(page)
        escopo = modal if modal is not None else page

        btn_cancelar = escopo.locator("button:has-text('Cancelar')").first
        if btn_cancelar.count() > 0 and btn_cancelar.is_visible():
            time.sleep(DELAY_ENTRE_ACOES_S)
            btn_cancelar.click()
            fim = time.time() + 3.0
            while time.time() < fim:
                if not _modal_trocar_perfil_visivel(page):
                    time.sleep(DELAY_ENTRE_ACOES_S)
                    return
                time.sleep(0.2)

        if _modal_trocar_perfil_visivel(page):
            btn_fechar = escopo.locator(
                "button.close, .br-modal-header button, button[aria-label*='Fechar' i], "
                "button:has(i.fa-times), button:has(i.fa-xmark)"
            ).first
            if btn_fechar.count() > 0 and btn_fechar.is_visible():
                btn_fechar.click()
                time.sleep(0.6)

        if _modal_trocar_perfil_visivel(page):
            page.keyboard.press("Escape")
            time.sleep(0.5)
    except Exception as e:
        logger.debug(f"[TROCAR PERFIL] Aviso ao fechar modal: {e}")


def _selecionar_opcao_dropdown_perfil(page, modo: str, perfil_ref: list) -> bool:
    """
    Seleciona explicitamente o perfil no dropdown do modal 'Trocar Perfil':
    - modo='PROCURADOR': seleciona 'Procurador' pelo texto exato no painel do ng-select.
    - modo='PROPRIO': seleciona o perfil próprio ('Empregador' / 'Meu Perfil' / titular).
    Evita a dessincronização por contagem cega de ArrowDown após Cancelar.
    """
    modal = _obter_container_modal_trocar_perfil(page)
    escopo = modal if modal is not None else page

    dropdown_perfil = escopo.locator("ng-select, .br-select, span.ng-arrow-wrapper").first
    dropdown_perfil.wait_for(state="visible", timeout=10000)
    dropdown_perfil.click()
    time.sleep(DELAY_ENTRE_ACOES_S)

    if modo == "PROCURADOR":
        padrao = re.compile(r"^\s*procurador\s*$", re.IGNORECASE)
        padrao_parcial = re.compile(r"procurador", re.IGNORECASE)
    else:
        padrao = re.compile(r"^\s*(empregador|meu\s+perfil|titular|pr[oó]prio)\s*$", re.IGNORECASE)
        padrao_parcial = re.compile(r"(empregador|meu\s+perfil|titular|contribuinte)", re.IGNORECASE)

    # 1. Tenta clicar diretamente na opção visível no painel do dropdown (ng-dropdown-panel fica no body)
    opcoes = page.locator(".ng-dropdown-panel .ng-option, [role='option'], .br-list .br-item")
    try:
        qtd = opcoes.count()
        melhor_fallback = None
        for i in range(qtd):
            op = opcoes.nth(i)
            if not op.is_visible():
                continue
            txt = (op.inner_text() or "").strip()
            if not txt:
                continue
            if padrao.search(txt):
                op.click()
                time.sleep(DELAY_ENTRE_ACOES_S)
                return True
            if melhor_fallback is None and padrao_parcial.search(txt):
                melhor_fallback = op
        if melhor_fallback is not None:
            melhor_fallback.click()
            time.sleep(DELAY_ENTRE_ACOES_S)
            return True
        # No modo PROPRIO, se existir uma opção visível diferente de Procurador, usa a primeira
        if modo == "PROPRIO":
            for i in range(qtd):
                op = opcoes.nth(i)
                if not op.is_visible():
                    continue
                txt = (op.inner_text() or "").strip()
                if txt and "procurador" not in txt.lower():
                    op.click()
                    time.sleep(DELAY_ENTRE_ACOES_S)
                    return True
    except Exception as e:
        logger.debug(f"[TROCAR PERFIL] Aviso ao ler opções do dropdown ({modo}): {e}")

    # 2. Fallback via busca digitada no ng-select (somente PROCURADOR) ou teclado legado
    if modo == "PROCURADOR":
        try:
            combo = escopo.locator("ng-select input, input[role='combobox']").first
            if combo.count() > 0 and combo.is_visible():
                combo.fill("Procurador")
                time.sleep(0.4)
                page.keyboard.press("Enter")
                time.sleep(DELAY_ENTRE_ACOES_S)
                return True
        except Exception:
            pass

        passos = 1 if perfil_ref[0] == 0 else 2
        for _ in range(passos):
            page.keyboard.press("ArrowDown")
            time.sleep(DELAY_ENTRE_ACOES_S)
        page.keyboard.press("Enter")
        time.sleep(DELAY_ENTRE_ACOES_S)
        return True

    return False


def _preencher_campo_empregador_modal(page, item_id: str):
    """Localiza o campo 'Empregador a ser Representado' dentro do modal e digita o CNPJ/CPF."""
    modal = _obter_container_modal_trocar_perfil(page)
    escopo = modal if modal is not None else page

    seletores_input = [
        "input[formcontrolname*='empregador' i]",
        "input[formcontrolname*='cnpj' i]",
        "input[formcontrolname*='ni' i]",
        "input[placeholder*='CNPJ' i]",
        "input[placeholder*='Empregador' i]",
        "input:not([role='combobox']):not([type='hidden']):not([type='checkbox']):not([type='radio'])",
    ]
    for sel in seletores_input:
        try:
            candidatos = escopo.locator(sel)
            for idx in range(candidatos.count() - 1, -1, -1):
                inp = candidatos.nth(idx)
                if inp.is_visible() and inp.is_enabled():
                    inp.click()
                    time.sleep(0.2)
                    try:
                        inp.fill("")
                    except Exception:
                        page.keyboard.press("Control+A")
                        page.keyboard.press("Backspace")
                    time.sleep(0.2)
                    page.keyboard.type(item_id, delay=100)
                    time.sleep(DELAY_ENTRE_ACOES_S)
                    return
        except Exception:
            continue

    # Fallback via Tab (comportamento legado)
    page.keyboard.press("Tab")
    time.sleep(DELAY_ENTRE_ACOES_S)
    page.keyboard.press("Control+A")
    page.keyboard.press("Backspace")
    page.keyboard.type(item_id, delay=100)
    time.sleep(DELAY_ENTRE_ACOES_S)


def _limpar_texto_alerta_det(texto: str) -> str:
    """
    Remove ruídos de cabeçalho/rodapé do componente br-message ou do modal 'Trocar Perfil'
    (ex.: 'Trocar Perfil', 'Mensagem de Erro', 'Fechar', 'Perfil (Obrigatório)...'),
    preservando exatamente a mensagem de validação retornada pelo DET.
    """
    limpo = re.sub(r"\s+", " ", str(texto or "")).strip()
    if not limpo:
        return ""

    # Se veio do texto inteiro do modal, recorta apenas o trecho do alerta
    m_modal = re.search(
        r"(?:Mensagem de Erro\s+)?(.+?)(?:\s+Fechar\b|\s+Perfil\s*\(Obrigat[oó]rio\)|$)",
        limpo,
        re.IGNORECASE,
    )
    if m_modal and ("perfil (obrigat" in limpo.lower() or "trocar perfil" in limpo.lower()):
        limpo = m_modal.group(1).strip()

    limpo = re.sub(r"^Trocar\s+Perfil\s+", "", limpo, flags=re.IGNORECASE).strip()
    limpo = re.sub(r"^Mensagem\s+de\s+Erro\s+", "", limpo, flags=re.IGNORECASE).strip()
    limpo = re.sub(r"\s+Fechar$", "", limpo, flags=re.IGNORECASE).strip()
    return limpo


def _ler_mensagem_erro_modal_trocar_perfil(page) -> tuple[Optional[str], str]:
    """
    Inspeciona alertas/mensagens de validação exclusivamente dentro do modal 'Trocar Perfil'
    (ou em componentes de alerta visíveis) e classifica o retorno do DET.
    Usa leitura direta via JS no navegador real para evitar dezenas de chamadas IPC por tick.
    """
    textos_alerta: list[str] = []

    try:
        res_js = page.evaluate("""() => {
            const visivel = (el) => {
                if (!el) return false;
                const s = window.getComputedStyle(el);
                if (!s || s.display === 'none' || s.visibility === 'hidden') return false;
                const r = el.getBoundingClientRect();
                return r.width > 0 && r.height > 0;
            };
            const modalSels = [
                'div.br-modal', '.modal-content', '[role="dialog"]', '.br-modal-content', '.modal'
            ];
            let modal = null;
            for (const s of modalSels) {
                const cand = Array.from(document.querySelectorAll(s)).find(
                    el => visivel(el) && (el.innerText || '').includes('Trocar Perfil')
                );
                if (cand) { modal = cand; break; }
            }
            if (!modal) return { usado: true, textos: [] };

            const alertSels = [
                '.br-message .content', '.br-message .message-body', '.br-message.danger',
                '.br-message.is-danger', '.br-message', 'br-message', '.feedback.danger',
                '.invalid-feedback', '[role="alert"]', '.alert-danger', '.message-body', '.feedback'
            ];
            const textos = [];
            for (const s of alertSels) {
                for (const el of modal.querySelectorAll(s)) {
                    if (visivel(el)) {
                        const t = (el.innerText || '').trim();
                        if (t && !textos.includes(t)) textos.push(t);
                    }
                }
            }
            if (!textos.length) {
                const tModal = (modal.innerText || '').trim();
                if (tModal) textos.push(tModal);
            }
            return { usado: true, textos };
        }""")
        if isinstance(res_js, dict) and res_js.get("usado"):
            for raw in res_js.get("textos") or []:
                txt = _limpar_texto_alerta_det(raw)
                if txt and txt not in textos_alerta:
                    textos_alerta.append(txt)
    except Exception:
        pass

    if not textos_alerta:
        modal = _obter_container_modal_trocar_perfil(page)
        escopo = modal if modal is not None else page

        seletores_alerta = [
            ".br-message .content",
            ".br-message .message-body",
            ".br-message.danger",
            ".br-message.is-danger",
            ".br-message",
            "br-message",
            ".feedback.danger",
            ".invalid-feedback",
            "[role='alert']",
            ".alert-danger",
            ".message-body",
            ".feedback",
        ]
        for sel in seletores_alerta:
            try:
                locs = escopo.locator(sel)
                for i in range(locs.count()):
                    el = locs.nth(i)
                    if el.is_visible():
                        txt = _limpar_texto_alerta_det(el.inner_text() or "")
                        if txt and txt not in textos_alerta:
                            textos_alerta.append(txt)
            except Exception:
                pass

        if not textos_alerta and modal is not None:
            try:
                txt_modal = _limpar_texto_alerta_det(modal.inner_text() or "")
                if txt_modal:
                    textos_alerta.append(txt_modal)
            except Exception:
                pass

    padrao_proprio = re.compile(
        r"(cnpj|cpf)?\s*deve\s+ser\s+diferente\s+do\s+usu[aá]rio\s+logado",
        re.IGNORECASE,
    )
    padrao_invalido = re.compile(r"(cnpj|cpf)\s+inv[aá]lido", re.IGNORECASE)
    padrao_sem_proc = re.compile(
        r"(n[ãa]o\s+existe\s+procura[çc][ãa]o|sem\s+procura[çc][ãa]o|procura[çc][ãa]o|"
        r"v[íi]nculo|n[ãa]o\s+encontrado|n[ãa]o\s+autorizado|perfil\s+n[ãa]o)",
        re.IGNORECASE,
    )

    for txt in textos_alerta:
        if padrao_proprio.search(txt):
            return "PROPRIO_USUARIO", txt
    for txt in textos_alerta:
        if padrao_invalido.search(txt):
            return "CNPJ_RECUSADO_DET", txt
    for txt in textos_alerta:
        if padrao_sem_proc.search(txt):
            return "SEM_PROCURACAO", txt

    return None, ""


def _aguardar_resultado_trocar_perfil(page, timeout_s: float = 8.0) -> tuple[str, str]:
    """
    Aguarda ativamente (sem sleep fixo de 2s) a resposta do DET após clicar em 'Selecionar'
    no modal 'Trocar Perfil', encerrando assim que o modal fechar ou surgir alerta de validação.
    """
    inicio = time.time()
    while time.time() - inicio < timeout_s:
        codigo_erro, texto_erro = _ler_mensagem_erro_modal_trocar_perfil(page)
        if codigo_erro:
            return codigo_erro, texto_erro

        if not _modal_trocar_perfil_visivel(page):
            time.sleep(0.35)
            if not _modal_trocar_perfil_visivel(page):
                return "SUCESSO", ""

        time.sleep(0.25)

    codigo_erro, texto_erro = _ler_mensagem_erro_modal_trocar_perfil(page)
    if codigo_erro:
        return codigo_erro, texto_erro

    return "TIMEOUT", "Tempo limite aguardando resposta ao trocar perfil no DET"


MSG_PADRAO_PRIMEIRO_ACESSO = (
    "Ao acessar o sistema pela primeira vez, é necessário cadastrar a frase de segurança "
    "e, pelo menos, um e-mail para prosseguir."
)


def _detectar_primeiro_acesso_cadastro(page) -> tuple[bool, str]:
    """
    Detecta quando o portal DET redireciona para '/cadastro' (Dados Cadastrais)
    exigindo frase de segurança e e-mail no primeiro acesso do empregador.
    """
    try:
        if page is None or page.is_closed():
            return False, ""
        url_atual = (page.url or "").lower()
    except Exception:
        return False, ""

    eh_url_cadastro = "/cadastro" in url_atual
    try:
        info_dom = page.evaluate(
            """() => {
                const body = document.body ? (document.body.innerText || '') : '';
                const alertas = Array.from(document.querySelectorAll(
                    '.br-message, .alert, [role="alert"], .mensagem, .warning'
                )).map(el => (el.innerText || '').trim()).filter(Boolean);
                return { body, alertas };
            }"""
        )
    except Exception:
        info_dom = {}

    if not isinstance(info_dom, dict):
        info_dom = {}

    body_texto = str(info_dom.get("body") or "")
    body_lower = body_texto.lower()
    alertas = [str(a).strip() for a in (info_dom.get("alertas") or []) if str(a).strip()]

    termos_primeiro_acesso = (
        "ao acessar o sistema pela primeira vez",
        "cadastrar a frase de segurança",
        "frase de segurança e, pelo menos, um e-mail",
    )
    tem_banner = any(t in body_lower for t in termos_primeiro_acesso)
    tem_dados_cadastrais = (
        "dados cadastrais" in body_lower and "frase de segurança" in body_lower
    )

    if not (eh_url_cadastro or tem_banner or tem_dados_cadastrais):
        return False, ""

    for alerta in alertas:
        alerta_limpo = _limpar_texto_alerta_det(alerta)
        alerta_lower = alerta_limpo.lower()
        if any(t in alerta_lower for t in termos_primeiro_acesso):
            return True, alerta_limpo

    for linha in body_texto.splitlines():
        linha_limpa = _limpar_texto_alerta_det(linha)
        if any(t in linha_limpa.lower() for t in termos_primeiro_acesso):
            return True, linha_limpa

    return True, MSG_PADRAO_PRIMEIRO_ACESSO


def _limpar_prints_erro_item(pasta_item: Optional[Path]) -> int:
    """Remove capturas de erro anteriores (`erro_*`) na pasta do CNPJ para evitar prints duplicados."""
    if not pasta_item or not pasta_item.exists():
        return 0
    removidos = 0
    for arq in list(pasta_item.iterdir()):
        try:
            if arq.is_file() and arq.name.lower().startswith("erro_") and arq.suffix.lower() in {".jpg", ".jpeg", ".png"}:
                arq.unlink()
                removidos += 1
        except Exception:
            pass
    return removidos


def _capturar_print_primeiro_acesso(
    page,
    item_id: str,
    nome_empresa: str,
    screenshots_dir: Path,
) -> Optional[Path]:
    """Captura exatamente 1 print limpo da tela '/cadastro' (primeiro acesso) na pasta do CNPJ."""
    try:
        pasta_item = screenshots_dir / montar_nome_pasta_com_cnpj(nome_empresa, item_id)
        pasta_item.mkdir(parents=True, exist_ok=True)
        _limpar_prints_erro_item(pasta_item)
        rolar_pagina_para_o_topo(page)
        _limpar_tooltips_e_cursor(page, espera_s=0.15)
        doc_arquivo = re.sub(r"\D", "", str(item_id or "")) or sanitizar_nome_pasta(item_id, max_len=14)
        caminho_print = garantir_caminho_seguro(pasta_item / f"{doc_arquivo}_primeiro_acesso.jpg")
        page.screenshot(path=str(caminho_print), type="jpeg")
        logger.info(f"[{item_id}] [COMPROVANTE] Print único de primeiro acesso (/cadastro) salvo em: {caminho_print.name}")
        return caminho_print
    except Exception as e:
        logger.warning(f"[{item_id}] [COMPROVANTE] Falha ao salvar print de primeiro acesso: {e}")
        return None


def _finalizar_primeiro_acesso_cadastro(
    page,
    item_id: str,
    nome_empresa: str,
    screenshots_dir: Path,
    detalhe_cadastro: str = "",
) -> tuple[bool, str, str]:
    """Registra o bloqueio de primeiro acesso (/cadastro), salva 1 print e pula o CNPJ."""
    detalhe_final = (detalhe_cadastro or MSG_PADRAO_PRIMEIRO_ACESSO).strip()
    _capturar_print_primeiro_acesso(page, item_id, nome_empresa, screenshots_dir)
    logger.warning(
        f"[{item_id}] [CADASTRO] Primeiro acesso pendente no DET (/cadastro): {detalhe_final} "
        "CNPJ pulado sem contabilizar falha técnica."
    )
    return False, "PRIMEIRO_ACESSO_CADASTRO", detalhe_final


def processar_item_det(
    page,
    item_id: str,
    idx_item: int,
    total_itens: int,
    screenshots_dir: Path,
    hoje_date,
    perfil_ref: list,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    stop_event: Optional[threading.Event] = None,
    nome_empresa = "",
    eh_proprio_certificado: bool = False,
) -> tuple[bool, str, str]:
    """
    Processa um único CNPJ dentro de uma sessão autenticada do DET:
    1. Troca de perfil para o procurador e digita o CNPJ.
    2. Valida se o CNPJ é aceito ou se há vínculo/procuração.
    3. Abre Caixa Postal, aplica filtro de não lidas e tira prints.
    4. Abre Notificações, confere datas, tira prints e baixa anexos.
    5. Retorna à tela de Serviços.
    """
    etapa_ref = ["Início"]
    etapa = "Início"
    pasta_item: Optional[Path] = None
    doc_arquivo = re.sub(r"\D", "", str(item_id or "")) or sanitizar_nome_pasta(item_id, max_len=14)

    def _marcar_etapa(nova: str) -> str:
        nonlocal etapa
        etapa = nova
        etapa_ref[0] = nova
        return nova

    try:
        _marcar_etapa("Lendo o item da planilha")
        log_etapa(item_id, etapa, "Iniciando o processamento do item")

        if sessao_det_expirada(page):
            logger.warning(f"[{item_id}] [SESSÃO] Sessão do DET/Gov.br expirada ou encerrada antes de iniciar o item.")
            return False, "SESSAO_EXPIRADA", "Sessão do DET/Gov.br expirada ou fechada"

        _marcar_etapa("Aguardando a tela de serviços")
        if not _aguardar_loading_det(
            page, item_id, "tela de Serviços", timeout_s=TIMEOUT_LOADING_DET_S, stop_event=stop_event
        ):
            if sessao_det_expirada(page):
                return False, "SESSAO_EXPIRADA", "Sessão do DET/Gov.br expirada durante carregamento de Serviços"
            primeiro_acesso, detalhe_cad = _detectar_primeiro_acesso_cadastro(page)
            if primeiro_acesso:
                return _finalizar_primeiro_acesso_cadastro(
                    page, item_id, nome_empresa, screenshots_dir, detalhe_cad
                )
            raise TimeoutError(f"Tela de Serviços permaneceu em carregamento por {int(TIMEOUT_LOADING_DET_S)}s.")
        primeiro_acesso, detalhe_cad = _detectar_primeiro_acesso_cadastro(page)
        if primeiro_acesso:
            return _finalizar_primeiro_acesso_cadastro(
                page, item_id, nome_empresa, screenshots_dir, detalhe_cad
            )
        page.locator(".cardListItem:has(span.title:has-text('CAIXA POSTAL'))").wait_for(state="visible", timeout=60000)
        time.sleep(DELAY_ENTRE_ACOES_S)
        rolar_pagina_para_o_topo(page)

        if eh_proprio_certificado and perfil_ref[0] == 0:
            _marcar_etapa("Mantendo perfil próprio do certificado")
            log_etapa(
                item_id,
                etapa,
                "CNPJ coincide com o titular do certificado; mantendo 'Meu Perfil' sem acessar 'Trocar Perfil'.",
            )
        elif eh_proprio_certificado and perfil_ref[0] > 0:
            _marcar_etapa("Retornando ao perfil próprio do certificado")
            btn_trocar_perfil = page.locator("button:has-text('Trocar Perfil')").first
            _clicar_elemento_estavel(
                page, btn_trocar_perfil, item_id, "Trocar Perfil", timeout_visivel_ms=60000, stop_event=stop_event
            )
            time.sleep(1.5)

            if _selecionar_opcao_dropdown_perfil(page, "PROPRIO", perfil_ref):
                modal_atual = _obter_container_modal_trocar_perfil(page)
                escopo_btn = modal_atual if modal_atual is not None else page
                escopo_btn.locator("button:has-text('Selecionar')").first.click()
                res_proprio, msg_proprio = _aguardar_resultado_trocar_perfil(page, timeout_s=15.0)
                if res_proprio == "SUCESSO":
                    perfil_ref[0] = 0
                    log_etapa(item_id, etapa, "Perfil retornado para o titular do certificado com sucesso.")
                    _aguardar_loading_det(
                        page, item_id, "retornando ao perfil próprio", timeout_s=TIMEOUT_LOADING_DET_S, stop_event=stop_event
                    )
                    primeiro_acesso, detalhe_cad = _detectar_primeiro_acesso_cadastro(page)
                    if primeiro_acesso:
                        return _finalizar_primeiro_acesso_cadastro(
                            page, item_id, nome_empresa, screenshots_dir, detalhe_cad
                        )
                else:
                    _fechar_modal_trocar_perfil(page)
                    logger.warning(f"[{item_id}] [VALIDAÇÃO] Não foi possível retornar ao perfil próprio: {msg_proprio}")
                    return False, "CNPJ_IGUAL_USUARIO_LOGADO", msg_proprio or "Não foi possível retornar ao perfil próprio"
            else:
                _fechar_modal_trocar_perfil(page)
                return False, "CNPJ_IGUAL_USUARIO_LOGADO", "Opção de perfil próprio não localizada no modal Trocar Perfil"
        else:
            _marcar_etapa("Trocando de perfil")
            btn_trocar_perfil = page.locator("button:has-text('Trocar Perfil')").first
            _clicar_elemento_estavel(
                page, btn_trocar_perfil, item_id, "Trocar Perfil", timeout_visivel_ms=60000, stop_event=stop_event
            )
            time.sleep(1.5)

            _selecionar_opcao_dropdown_perfil(page, "PROCURADOR", perfil_ref)
            _preencher_campo_empregador_modal(page, item_id)

            _marcar_etapa("Selecionando o perfil e validando CNPJ")
            modal_atual = _obter_container_modal_trocar_perfil(page)
            escopo_btn = modal_atual if modal_atual is not None else page
            escopo_btn.locator("button:has-text('Selecionar')").first.click()

            res_perfil, msg_det = _aguardar_resultado_trocar_perfil(page, timeout_s=15.0)

            if res_perfil == "SUCESSO":
                perfil_ref[0] = 1
                if not _aguardar_loading_det(
                    page, item_id, "aplicando troca de perfil", timeout_s=TIMEOUT_LOADING_DET_S, stop_event=stop_event
                ):
                    if sessao_det_expirada(page):
                        return False, "SESSAO_EXPIRADA", "Sessão expirada após troca de perfil"
                    primeiro_acesso, detalhe_cad = _detectar_primeiro_acesso_cadastro(page)
                    if primeiro_acesso:
                        return _finalizar_primeiro_acesso_cadastro(
                            page, item_id, nome_empresa, screenshots_dir, detalhe_cad
                        )
                    raise TimeoutError(
                        f"Portal DET permaneceu em carregamento por {int(TIMEOUT_LOADING_DET_S)}s após trocar perfil."
                    )
                # Verifica imediatamente após troca de perfil se DET redirecionou para /cadastro (primeiro acesso)
                card_cp_check = page.locator(".cardListItem:has(span.title:has-text('CAIXA POSTAL'))")
                if not card_cp_check.is_visible():
                    for _ in range(4):
                        primeiro_acesso, detalhe_cad = _detectar_primeiro_acesso_cadastro(page)
                        if primeiro_acesso:
                            return _finalizar_primeiro_acesso_cadastro(
                                page, item_id, nome_empresa, screenshots_dir, detalhe_cad
                            )
                        if card_cp_check.is_visible():
                            break
                        time.sleep(0.25)
            elif res_perfil == "PROPRIO_USUARIO":
                if perfil_ref[0] == 0:
                    logger.info(
                        f"[{item_id}] [VALIDAÇÃO] DET informou '{msg_det}'. "
                        "Sessão já está no perfil próprio; fechando modal e prosseguindo normalmente."
                    )
                    _fechar_modal_trocar_perfil(page)
                else:
                    logger.info(
                        f"[{item_id}] [VALIDAÇÃO] DET informou '{msg_det}'. "
                        "Alternando modal para o perfil próprio do certificado..."
                    )
                    trocou_para_proprio = False
                    if _selecionar_opcao_dropdown_perfil(page, "PROPRIO", perfil_ref):
                        modal_atual = _obter_container_modal_trocar_perfil(page)
                        escopo_btn = modal_atual if modal_atual is not None else page
                        escopo_btn.locator("button:has-text('Selecionar')").first.click()
                        res_p2, _ = _aguardar_resultado_trocar_perfil(page, timeout_s=15.0)
                        if res_p2 == "SUCESSO":
                            perfil_ref[0] = 0
                            trocou_para_proprio = True
                            log_etapa(item_id, etapa, "Alternado para perfil próprio com sucesso; prosseguindo com capturas.")
                            _aguardar_loading_det(
                                page, item_id, "alternando para perfil próprio", timeout_s=TIMEOUT_LOADING_DET_S, stop_event=stop_event
                            )
                    if not trocou_para_proprio:
                        _fechar_modal_trocar_perfil(page)
                        logger.warning(f"[{item_id}] [VALIDAÇÃO] {msg_det} (não foi possível alternar para perfil próprio).")
                        return False, "CNPJ_IGUAL_USUARIO_LOGADO", msg_det or "CNPJ deve ser diferente do usuário logado"
            elif res_perfil == "CNPJ_RECUSADO_DET":
                _fechar_modal_trocar_perfil(page)
                detalhe_msg = msg_det or "DET indicou CNPJ inválido"
                logger.warning(f"[{item_id}] [VALIDAÇÃO] CNPJ recusado pelo DET ({detalhe_msg}), item ignorado.")
                if progress_callback:
                    progress_callback(idx_item, total_itens, f"Item {idx_item}/{total_itens} inválido no DET")
                return False, "CNPJ_RECUSADO_DET", detalhe_msg
            elif res_perfil == "SEM_PROCURACAO":
                _fechar_modal_trocar_perfil(page)
                detalhe_msg = msg_det or "Não foi encontrado procurador/vínculo no DET"
                logger.warning(f"[{item_id}] [VALIDAÇÃO] Sem procuração ou vínculo no DET: {detalhe_msg}")
                if progress_callback:
                    progress_callback(idx_item, total_itens, f"Item {idx_item}/{total_itens} sem procuração")
                return False, "SEM_PROCURACAO", detalhe_msg
            else:
                _fechar_modal_trocar_perfil(page)
                logger.error(f"[{item_id}] [VALIDAÇÃO] Falha ao aguardar confirmação de Trocar Perfil: {msg_det}")
                return False, "FALHA_SISTEMA", msg_det or "Tempo limite aguardando confirmação de Trocar Perfil"

        # Criação de pastas do item no padrão '<NomeCurto até 20 chars>_<CNPJ>' (máx. 35 chars)
        _marcar_etapa("Criando a pasta do item")
        nome_pasta = montar_nome_pasta_com_cnpj(nome_empresa, item_id)
        pasta_item = screenshots_dir / nome_pasta
        pasta_caixa_postal = pasta_item / "CaixaPostal"
        pasta_notificacao = pasta_item / "Notificacao"
        pasta_arquivos_baixados = pasta_item / "ArquivosBaixados"

        pasta_caixa_postal.mkdir(parents=True, exist_ok=True)
        pasta_notificacao.mkdir(parents=True, exist_ok=True)
        pasta_arquivos_baixados.mkdir(parents=True, exist_ok=True)

        # --- CAIXA POSTAL ---
        _marcar_etapa("Abrindo a Caixa Postal")
        card_cp = page.locator(".cardListItem:has(span.title:has-text('CAIXA POSTAL'))")
        _clicar_elemento_estavel(
            page, card_cp, item_id, "CAIXA POSTAL", timeout_visivel_ms=60000, stop_event=stop_event
        )
        _aguardar_loading_det(
            page, item_id, "carregando Caixa Postal", timeout_s=TIMEOUT_LOADING_DET_S, stop_event=stop_event
        )
        time.sleep(1.5)

        # Aguarda a tela da Caixa Postal carregar
        try:
            page.locator("h1:has-text('Caixa Postal'), h2:has-text('Caixa Postal'), [role='heading']:has-text('Caixa Postal'), span:has-text('Caixa de Entrada')").first.wait_for(state="visible", timeout=15000)
        except Exception:
            pass
        time.sleep(DELAY_ENTRE_ACOES_S)

        if _detectar_seletor_matriz_filiais(page):
            log_etapa(item_id, "Caixa Postal", "Seletor Matriz/Filiais detectado; capturando prints para Matriz e Filiais.")
            _selecionar_perfil_caixa_postal(page, item_id, "Matriz")
            _capturar_caixa_postal_fluxo(
                page=page,
                item_id=item_id,
                pasta_caixa_postal=pasta_caixa_postal,
                prefixo_arquivo="matriz_",
                rotulo_log="Matriz",
                etapa_ref=etapa_ref,
            )
            if _selecionar_perfil_caixa_postal(page, item_id, "Filiais"):
                _capturar_caixa_postal_fluxo(
                    page=page,
                    item_id=item_id,
                    pasta_caixa_postal=pasta_caixa_postal,
                    prefixo_arquivo="filiais_",
                    rotulo_log="Filiais",
                    etapa_ref=etapa_ref,
                )
        else:
            _capturar_caixa_postal_fluxo(
                page=page,
                item_id=item_id,
                pasta_caixa_postal=pasta_caixa_postal,
                etapa_ref=etapa_ref,
            )

        # Limpa etapa auxiliar da Caixa Postal para que as etapas seguintes usem `etapa` diretamente
        etapa_ref[0] = ""

        # Volta para a tela de Serviços
        time.sleep(DELAY_ENTRE_ACOES_S)
        btn_voltar = page.locator("a:has-text('Serviços'), button:has-text('Voltar'), i.fa-arrow-left, i.fa-home").first
        if btn_voltar.is_visible():
            btn_voltar.click()
        else:
            page.goto(URL_SERVICOS, timeout=60000)
        time.sleep(DELAY_ENTRE_ACOES_S)
        rolar_pagina_para_o_topo(page)

        # --- NOTIFICAÇÃO ---
        etapa = "Abrindo a tela de Notificação"
        card_notificacao = page.locator(".cardListItem:has(span.title:has-text('NOTIFICAÇÃO'))")
        _clicar_elemento_estavel(
            page, card_notificacao, item_id, "NOTIFICAÇÃO", timeout_visivel_ms=60000, stop_event=stop_event
        )
        _aguardar_loading_det(
            page, item_id, "carregando Notificações", timeout_s=TIMEOUT_LOADING_DET_S, stop_event=stop_event
        )
        time.sleep(DELAY_ENTRE_ACOES_S)

        etapa = "Verificando tela de Notificações"
        linhas_notif = page.locator("ngx-datatable datatable-row-wrapper")
        locator_sem_notif = page.locator(
            "text=/nenhuma notifica[çc][ãa]o encontrada/i, "
            ".empty-row:has-text('Nenhuma notificação encontrada'), "
            "div:has-text('Nenhuma notificação encontrada')"
        )

        tem_notificacoes = False
        sem_notificacoes = False

        inicio_espera = time.time()
        while time.time() - inicio_espera < 12:
            if stop_event and stop_event.is_set():
                break

            # 1. Verifica se surgiu a mensagem 'Nenhuma notificação encontrada'
            try:
                if locator_sem_notif.count() > 0 and locator_sem_notif.first.is_visible():
                    sem_notificacoes = True
                    break
            except Exception:
                pass

            try:
                tem_texto = page.evaluate("""() => {
                    const txt = (document.body.innerText || '').toLowerCase();
                    return txt.includes('nenhuma notificação encontrada') || txt.includes('nenhuma notificacao encontrada');
                }""")
                if tem_texto:
                    sem_notificacoes = True
                    break
            except Exception:
                pass

            # 2. Verifica se surgiram linhas na tabela de notificações
            try:
                if linhas_notif.count() > 0 and linhas_notif.first.is_visible():
                    tem_notificacoes = True
                    break
            except Exception:
                pass

            time.sleep(0.4)

        # Se esgotou o tempo de espera sem definir claramente:
        if not tem_notificacoes and not sem_notificacoes:
            try:
                tem_texto = page.evaluate("""() => {
                    const txt = (document.body.innerText || '').toLowerCase();
                    return txt.includes('nenhuma notificação encontrada') || txt.includes('nenhuma notificacao encontrada');
                }""")
                if tem_texto:
                    sem_notificacoes = True
                elif linhas_notif.count() > 0:
                    tem_notificacoes = True
                else:
                    sem_notificacoes = True
            except Exception:
                sem_notificacoes = True

        if sem_notificacoes:
            etapa = "Tirando print da tela de Notificações (Sem Notificações)"
            log_etapa(
                item_id,
                etapa,
                "Texto 'Nenhuma notificação encontrada' identificado. Tirando print único comprobatório sem rolagens adicionais.",
            )

            # Posiciona no topo
            rolar_pagina_para_o_topo(page)
            time.sleep(DELAY_ENTRE_ACOES_S)

            try:
                page.mouse.move(0, 0)
                time.sleep(0.3)
                page.evaluate("""() => {
                    const tooltips = document.querySelectorAll('.tooltip, [role="tooltip"], br-tooltip, .br-tooltip, div[class*="tooltip"], div[class*="popover"]');
                    tooltips.forEach(t => t.remove());

                    // Em telas menores, ajusta o scroll minimamente para que a mensagem apareça sem esconder o cabeçalho
                    const el = Array.from(document.querySelectorAll('*')).find(e => 
                        e.children.length === 0 && e.innerText && 
                        (e.innerText.toLowerCase().includes('nenhuma notificação encontrada') || e.innerText.toLowerCase().includes('nenhuma notificacao encontrada'))
                    );
                    if (el) {
                        const rect = el.getBoundingClientRect();
                        if (rect.bottom > window.innerHeight) {
                            window.scrollBy(0, Math.min(rect.bottom - window.innerHeight + 30, 200));
                        }
                    }
                }""")
            except Exception:
                pass

            caminho_print_1 = garantir_caminho_seguro(pasta_notificacao / f"{doc_arquivo}_p1.jpg")
            page.screenshot(path=str(caminho_print_1), type="jpeg")
            log_etapa(
                item_id,
                etapa,
                f"Print único da tela de Notificação ('Nenhuma notificação encontrada') realizado com sucesso: {caminho_print_1.name}",
            )
            time.sleep(DELAY_ENTRE_ACOES_S)

        elif tem_notificacoes and linhas_notif.count() > 0:
            etapa = "Lendo a lista de notificações"
            qtd_linhas = linhas_notif.count()
            log_etapa(
                item_id,
                etapa,
                f"Lista de notificações lida: {qtd_linhas} linha(s) extraída(s). Data de hoje considerada: {hoje_date.strftime('%d/%m/%Y')}",
            )

            dados_linhas = []
            existe_notificacao_valida = False

            for idx in range(qtd_linhas):
                row_loc = linhas_notif.nth(idx)

                texto_data = ""
                todas_celulas = row_loc.locator("datatable-body-cell").all()
                for cell in todas_celulas:
                    c_txt = cell.inner_text().strip()
                    m = re.search(r"\b(\d{2}/\d{2}/\d{2,4})\b", c_txt)
                    if m:
                        texto_data = m.group(1)
                        break

                if not texto_data and len(todas_celulas) > 5:
                    try:
                        texto_data = todas_celulas[5].inner_text().strip()
                    except Exception:
                        pass

                data_notif = None
                valida = False
                for fmt in ("%d/%m/%Y", "%d/%m/%y"):
                    try:
                        data_notif = datetime.strptime(texto_data, fmt).date()
                        break
                    except ValueError:
                        pass

                if data_notif:
                    valida = (data_notif <= hoje_date) if MODO_TESTE else (data_notif >= hoje_date)

                if valida:
                    existe_notificacao_valida = True
                dados_linhas.append((idx, texto_data, valida))

            # --- CAPTURA DE PRINTS DE TELA DE NOTIFICAÇÕES (PARTE 1: TOPO | PARTE 2: TABELA/RODAPÉ) ---
            etapa = "Tirando prints da tela de Notificações"
            linhas_ja_capturadas = set()

            # 1. Primeiro print: Tela inicial no topo (mostrando dados do Empregador, Usuário e filtros)
            rolar_pagina_para_o_topo(page)
            time.sleep(DELAY_ENTRE_ACOES_S)

            try:
                page.mouse.move(0, 0)
                time.sleep(0.3)
                page.evaluate("""() => {
                    const tooltips = document.querySelectorAll('.tooltip, [role="tooltip"], br-tooltip, .br-tooltip, div[class*="tooltip"], div[class*="popover"]');
                    tooltips.forEach(t => t.remove());
                }""")
            except Exception:
                pass

            caminho_print_1 = garantir_caminho_seguro(pasta_notificacao / f"{doc_arquivo}_p1.jpg")
            page.screenshot(path=str(caminho_print_1), type="jpeg")
            log_etapa(
                item_id,
                etapa,
                f"Print #1 da tela inteira (topo com identificação do Empregador) realizado com sucesso ({caminho_print_1.name}).",
            )
            time.sleep(DELAY_ENTRE_ACOES_S)

            # 2. Segundo print: Rola até a tabela de notificações para posicioná-la no topo/centro
            try:
                topo_notif = page.locator("h1:has-text('Notificações'), h2:has-text('Notificações'), h3:has-text('Notificações'), ngx-datatable").first
                if topo_notif.count() > 0 and topo_notif.is_visible():
                    topo_notif.evaluate("el => el.scrollIntoView({ block: 'start' })")
                elif linhas_notif.count() > 0:
                    linhas_notif.first.evaluate("el => el.scrollIntoView({ block: 'start' })")
                else:
                    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            except Exception:
                try:
                    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                except Exception:
                    pass

            time.sleep(DELAY_ENTRE_ACOES_S)

            try:
                page.mouse.move(0, 0)
                time.sleep(0.3)
                page.evaluate("""() => {
                    const tooltips = document.querySelectorAll('.tooltip, [role="tooltip"], br-tooltip, .br-tooltip, div[class*="tooltip"], div[class*="popover"]');
                    tooltips.forEach(t => t.remove());
                }""")
            except Exception:
                pass

            # Identifica quais linhas ficaram visíveis neste segundo print a partir do topo das notificações
            try:
                linhas_visiveis = page.evaluate("""() => {
                    const rows = Array.from(document.querySelectorAll('ngx-datatable datatable-row-wrapper'));
                    const vh = window.innerHeight;
                    const vis = [];
                    rows.forEach((r, i) => {
                        const rect = r.getBoundingClientRect();
                        const hVis = Math.min(rect.bottom, vh) - Math.max(rect.top, 0);
                        if (hVis > 50 && rect.top < vh && rect.bottom > 0) {
                            vis.push(i);
                        }
                    });
                    return vis;
                }""")
                linhas_ja_capturadas.update(linhas_visiveis)
            except Exception:
                linhas_ja_capturadas.add(0)

            # Tira o print com a tabela rolada para o topo
            caminho_print_2 = garantir_caminho_seguro(pasta_notificacao / f"{doc_arquivo}_p2.jpg")
            page.screenshot(path=str(caminho_print_2), type="jpeg")
            log_etapa(
                item_id,
                etapa,
                f"Print #2 da tela inteira (rolado até as notificações/tabela) realizado com sucesso ({caminho_print_2.name}), cobrindo linha(s): {sorted(list(linhas_ja_capturadas))}.",
            )
            time.sleep(DELAY_ENTRE_ACOES_S)

            # 3. Se houver notificações VÁLIDAS mais abaixo que ainda não apareceram no print rolado, vai descendo
            # Quando NÃO há notificações válidas (data fora do critério), encerra em exatamente 2 prints (topo + rolagem única)
            indices_validos_restantes = [idx for idx, _, val in dados_linhas if val]

            if indices_validos_restantes:
                num_print = 3
                for idx in indices_validos_restantes:
                    if idx in linhas_ja_capturadas:
                        continue

                    row_loc = linhas_notif.nth(idx)
                    try:
                        row_loc.evaluate("el => el.scrollIntoView({ block: 'start' })")
                    except Exception:
                        row_loc.scroll_into_view_if_needed()
                    time.sleep(DELAY_ENTRE_ACOES_S)

                    try:
                        page.mouse.move(0, 0)
                        time.sleep(0.3)
                        page.evaluate("""() => {
                            const tooltips = document.querySelectorAll('.tooltip, [role="tooltip"], br-tooltip, .br-tooltip, div[class*="tooltip"], div[class*="popover"]');
                            tooltips.forEach(t => t.remove());
                        }""")
                    except Exception:
                        pass

                    try:
                        linhas_visiveis = page.evaluate("""() => {
                            const rows = Array.from(document.querySelectorAll('ngx-datatable datatable-row-wrapper'));
                            const vh = window.innerHeight;
                            const vis = [];
                            rows.forEach((r, i) => {
                                const rect = r.getBoundingClientRect();
                                const hVis = Math.min(rect.bottom, vh) - Math.max(rect.top, 0);
                                if (hVis > 50 && rect.top < vh && rect.bottom > 0) {
                                    vis.push(i);
                                }
                            });
                            return vis;
                        }""")
                        linhas_ja_capturadas.update(linhas_visiveis)
                    except Exception:
                        linhas_ja_capturadas.add(idx)

                    caminho_print_n = garantir_caminho_seguro(pasta_notificacao / f"{doc_arquivo}_p{num_print}.jpg")
                    page.screenshot(path=str(caminho_print_n), type="jpeg")
                    log_etapa(
                        item_id,
                        etapa,
                        f"Print #{num_print} da tela inteira realizado descendo até a linha {idx} ({caminho_print_n.name}), cobrindo linha(s): {sorted(list(linhas_ja_capturadas))}.",
                    )
                    num_print += 1
                    time.sleep(DELAY_ENTRE_ACOES_S)

            for idx, texto_data, linha_valida in dados_linhas:
                etapa = f"Lendo a data da linha {idx}"
                if linha_valida:
                    row_loc = linhas_notif.nth(idx)

                    etapa = f"Rolando a página até a linha {idx} para download"
                    row_loc.scroll_into_view_if_needed()
                    time.sleep(DELAY_ENTRE_ACOES_S)

                    etapa = f"Localizando o botão de download da linha {idx}"
                    candidatos_download = row_loc.locator(
                        "button:has(i.fa-download), a:has(i.fa-download), "
                        "button:has(i.fa-print), a:has(i.fa-print), "
                        "button[title*='Download'], button[title*='Baixar'], button[title*='Imprimir']"
                    )
                    btn_download = None
                    if candidatos_download.count() > 0:
                        btn_download = candidatos_download.first
                    else:
                        celula_acoes = row_loc.locator("datatable-body-cell").last
                        botoes_acoes = celula_acoes.locator("button, a")
                        if botoes_acoes.count() > 1:
                            btn_download = botoes_acoes.nth(1)
                        elif botoes_acoes.count() == 1:
                            btn_download = botoes_acoes.first

                    if btn_download and btn_download.count() > 0 and btn_download.is_visible():
                        log_etapa(item_id, etapa, f"Linha {idx} (data {texto_data}): clicando no botão de download")
                        try:
                            etapa = f"Aguardando o download da linha {idx}"
                            time.sleep(DELAY_ENTRE_ACOES_S)
                            with page.expect_download(timeout=60000) as download_info:
                                btn_download.click()
                                log_etapa(item_id, etapa, f"Linha {idx}: clique no botão de download realizado")

                            download = download_info.value
                            sug_name = download.suggested_filename or f"{doc_arquivo}_linha_{idx}.pdf"
                            destino_final = garantir_caminho_seguro(
                                pasta_arquivos_baixados / sug_name,
                                evitar_sobrescrita=True,
                            )

                            download.save_as(str(destino_final))
                            time.sleep(DELAY_ENTRE_ACOES_S)
                            log_etapa(
                                item_id,
                                etapa,
                                f"Linha {idx}: arquivo baixado e movido para ArquivosBaixados ({destino_final.name})",
                            )
                        except PlaywrightTimeoutError:
                            log_etapa(
                                item_id,
                                etapa,
                                f"AVISO: download não detectado em 60s (linha {idx})",
                            )
                    else:
                        log_etapa(
                            item_id,
                            etapa,
                            f"Linha {idx} (data {texto_data}): notificação válida sem botão de download (apenas leitura).",
                        )
                else:
                    log_etapa(
                        item_id,
                        etapa,
                        f"Linha {idx} ignorada: data {texto_data} fora do critério (ModoTeste={MODO_TESTE}, hoje={hoje_date.strftime('%d/%m/%Y')})",
                    )
        else:
            # Caso residual sem linhas ou sem notificações: tira print único comprobatório
            rolar_pagina_para_o_topo(page)
            time.sleep(DELAY_ENTRE_ACOES_S)
            try:
                page.mouse.move(0, 0)
                time.sleep(0.3)
                page.evaluate("""() => {
                    const tooltips = document.querySelectorAll('.tooltip, [role="tooltip"], br-tooltip, .br-tooltip, div[class*="tooltip"], div[class*="popover"]');
                    tooltips.forEach(t => t.remove());
                }""")
            except Exception:
                pass

            caminho_print_1 = garantir_caminho_seguro(pasta_notificacao / f"{doc_arquivo}_p1.jpg")
            page.screenshot(path=str(caminho_print_1), type="jpeg")
            log_etapa(item_id, etapa, f"Print único da tela de Notificação (sem notificações) realizado com sucesso: {caminho_print_1.name}")
            time.sleep(DELAY_ENTRE_ACOES_S)

        # Retorna à tela de serviços
        time.sleep(DELAY_ENTRE_ACOES_S)
        page.goto(URL_SERVICOS, timeout=60000)
        time.sleep(DELAY_ENTRE_ACOES_S)
        rolar_pagina_para_o_topo(page)

        # Limpeza de diretórios vazios e eventuais prints de erro de tentativa anterior recuperada
        etapa = "Limpando subpastas vazias"
        _limpar_prints_erro_item(pasta_item)
        remover_pastas_vazias_do_item(pasta_item)

        arquivos_guardados = list(pasta_item.rglob("*")) if pasta_item.exists() else []
        qtd_arquivos = sum(1 for f in arquivos_guardados if f.is_file())

        logger.info(
            f"[{item_id}] [CONCLUÍDO] Sucesso na verificação. Arquivos guardados (prints + downloads): {qtd_arquivos}"
        )
        return True, "SUCESSO", f"{qtd_arquivos} arquivo(s) guardado(s)"

    except Exception as e:
        etapa_atual = etapa_ref[0] if etapa_ref and etapa_ref[0] else etapa
        if sessao_det_expirada(page):
            logger.warning(f"[{item_id}] [{etapa_atual}] Sessão do DET/Gov.br expirada ou fechada detectada: {e}")
            return False, "SESSAO_EXPIRADA", f"Sessão expirada na etapa '{etapa_atual}': {e}"

        primeiro_acesso, detalhe_cad = _detectar_primeiro_acesso_cadastro(page)
        if primeiro_acesso:
            return _finalizar_primeiro_acesso_cadastro(
                page, item_id, nome_empresa, screenshots_dir, detalhe_cad
            )

        logger.error(f"[{item_id}] [{etapa_atual}] Falha crítica: {e}")
        try:
            pasta_erro = pasta_item if pasta_item is not None else (
                screenshots_dir / montar_nome_pasta_com_cnpj(nome_empresa, item_id)
            )
            pasta_erro.mkdir(parents=True, exist_ok=True)
            _limpar_prints_erro_item(pasta_erro)
            _limpar_tooltips_e_cursor(page, espera_s=0.15)
            caminho_erro_item = garantir_caminho_seguro(pasta_erro / "erro_execucao.jpg")
            page.screenshot(path=str(caminho_erro_item), type="jpeg")
            logger.info(f"[{item_id}] [COMPROVANTE] Screenshot do erro salvo em: {caminho_erro_item.name}")
        except Exception:
            pass
        try:
            page.goto(URL_SERVICOS, timeout=60000)
        except Exception:
            pass
        if sessao_det_expirada(page):
            logger.warning(f"[{item_id}] [{etapa_atual}] Redirecionamento para login após erro confirma sessão expirada.")
            return False, "SESSAO_EXPIRADA", f"Sessão expirada na etapa '{etapa_atual}': {e}"
        return False, "FALHA_SISTEMA", f"Erro na etapa '{etapa_atual}': {e}"


def processar_item_det_com_retry(
    page,
    item_id: str,
    idx_item: int,
    total_itens: int,
    screenshots_dir: Path,
    hoje_date,
    perfil_ref: list,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    stop_event: Optional[threading.Event] = None,
    nome_empresa: str = "",
    eh_proprio_certificado: bool = False,
) -> tuple[bool, str, str]:
    """
    Executa processar_item_det e, em caso de FALHA_SISTEMA temporária,
    efetua 1 retry imediato retornando para a tela de Serviços.
    """
    sucesso, status_code, detalhe = processar_item_det(
        page=page,
        item_id=item_id,
        idx_item=idx_item,
        total_itens=total_itens,
        screenshots_dir=screenshots_dir,
        hoje_date=hoje_date,
        perfil_ref=perfil_ref,
        progress_callback=progress_callback,
        stop_event=stop_event,
        nome_empresa=nome_empresa,
        eh_proprio_certificado=eh_proprio_certificado,
    )

    if not sucesso and status_code == "FALHA_SISTEMA":
        if stop_event and stop_event.is_set():
            return sucesso, status_code, detalhe
        logger.warning(
            f"[{item_id}] [RETRY] Falha/instabilidade detectada. Recarregando a página do DET e tentando novamente (1/1)..."
        )
        try:
            url_atual = ""
            try:
                url_atual = (page.url or "").lower()
            except Exception:
                pass
            if "/servicos" in url_atual:
                try:
                    page.reload(wait_until="domcontentloaded", timeout=60000)
                except Exception:
                    page.goto(URL_SERVICOS, timeout=60000)
            else:
                page.goto(URL_SERVICOS, timeout=60000)
            _aguardar_loading_det(
                page, item_id, "recarregando Serviços para retry", timeout_s=TIMEOUT_LOADING_DET_S, stop_event=stop_event
            )
            time.sleep(1.5)
            rolar_pagina_para_o_topo(page)
            sucesso, status_code, detalhe = processar_item_det(
                page=page,
                item_id=item_id,
                idx_item=idx_item,
                total_itens=total_itens,
                screenshots_dir=screenshots_dir,
                hoje_date=hoje_date,
                perfil_ref=perfil_ref,
                progress_callback=progress_callback,
                stop_event=stop_event,
                nome_empresa=nome_empresa,
                eh_proprio_certificado=eh_proprio_certificado,
            )
            if sucesso:
                detalhe = f"{detalhe} (recuperado no retry após recarregar página)"
        except Exception as e_ret:
            detalhe = f"Falha persistente após retry imediato: {e_ret}"

    return sucesso, status_code, detalhe


class ItemExecucao:
    """Representa o ciclo de vida e histórico de execução de um CNPJ nas duas tentativas."""
    def __init__(self, cnpj: str, certificado: str, nome: str):
        self.cnpj = str(cnpj).strip()
        self.certificado = str(certificado).strip()
        self.nome = str(nome).strip()
        self.status_t1 = "NAO_EXECUTADO"
        self.detalhe_t1 = ""
        self.status_t2 = "-"
        self.detalhe_t2 = "-"
        self.status_final = "NAO_EXECUTADO"
        self.data_hora = ""


def salvar_relatorio_execucao(base_dir: Path, execucao_dt_str: str, itens: list[ItemExecucao]) -> Path:
    """
    Cria a pasta Resultados/Relatorios se não existir e gera o arquivo Excel com o histórico
    detalhado de todas as tentativas e status consolidado de cada CNPJ.
    """
    pasta_resultados = base_dir / "Resultados"
    pasta_relatorios = pasta_resultados / "Relatorios"
    pasta_relatorios.mkdir(parents=True, exist_ok=True)
    caminho_relatorio = pasta_relatorios / f"Relatorio_Execucao_{execucao_dt_str}.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Relatório de Execução"

    headers = [
        "CNPJ",
        "Nome da Empresa",
        "Certificado",
        "Status 1ª Tentativa",
        "Detalhe 1ª Tentativa",
        "Status 2ª Tentativa",
        "Detalhe 2ª Tentativa",
        "Status Final",
        "Data/Hora",
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="1351B4", end_color="1351B4", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    header_align = Alignment(horizontal="center", vertical="center")

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align

    fill_sucesso = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_2fa = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_negocio = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_falha = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    for it in itens:
        status_final_texto = it.status_final
        if it.status_final == "EXIGE_2FA":
            status_final_texto = "Necessita confirmação de identidade"
        elif it.status_final == "SUCESSO":
            status_final_texto = "SUCESSO"

        ws.append([
            it.cnpj,
            it.nome,
            it.certificado,
            it.status_t1,
            it.detalhe_t1,
            it.status_t2,
            it.detalhe_t2,
            status_final_texto,
            it.data_hora or datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        ])
        row_idx = ws.max_row
        status_cell = ws.cell(row=row_idx, column=8)
        if it.status_final == "SUCESSO":
            status_cell.fill = fill_sucesso
        elif it.status_final in (
            "EXIGE_2FA",
            "PRIMEIRO_ACESSO_CADASTRO",
            "CERTIFICADO_NAO_INSTALADO",
            "CERTIFICADO_EXPIRADO",
            "CNPJ_IGUAL_USUARIO_LOGADO",
        ):
            status_cell.fill = fill_2fa
        elif it.status_final in ("SEM_PROCURACAO", "CNPJ_RECUSADO_DET"):
            status_cell.fill = fill_negocio
        elif it.status_final in ("FALHA_SISTEMA", "NAO_EXECUTADO"):
            status_cell.fill = fill_falha

    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 15)

    wb.save(str(caminho_relatorio))
    wb.close()
    logger.info(f"[RELATÓRIO] Planilha de relatório geral gerada com sucesso em: {caminho_relatorio.name}")
    return caminho_relatorio





def salvar_planilha_pendentes(base_dir: Path, itens: list[ItemExecucao]) -> Optional[Path]:
    """
    Gera a planilha PlanilhasBase/CNPJs_Pendentes.xlsx contendo os CNPJs com falha temporária,
    não executados ou bloqueados por 2FA. Caso não haja pendentes, remove qualquer versão residual anterior.
    """
    pasta_planilhas = base_dir / "PlanilhasBase"
    pasta_planilhas.mkdir(parents=True, exist_ok=True)
    caminho_pendentes = pasta_planilhas / "CNPJs_Pendentes.xlsx"
    caminho_pendentes_raiz = base_dir / "CNPJs_Pendentes.xlsx"
    pendentes = [it for it in itens if it.status_final in ("FALHA_SISTEMA", "NAO_EXECUTADO", "EXIGE_2FA")]

    if pendentes:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "CNPJs_consultados"
        ws["A1"] = "CNPJ"
        ws["B1"] = "Certificado"
        ws["C1"] = "Nome da Empresa"

        cor_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        fonte_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        alinhamento_centro = Alignment(horizontal="center", vertical="center")
        borda_fina = Border(
            left=Side(style="thin", color="D9D9D9"),
            right=Side(style="thin", color="D9D9D9"),
            top=Side(style="thin", color="D9D9D9"),
            bottom=Side(style="thin", color="D9D9D9"),
        )

        ws.row_dimensions[1].height = 24
        for col_idx in [1, 2, 3]:
            c = ws.cell(row=1, column=col_idx)
            c.fill = cor_header
            c.font = fonte_header
            c.alignment = alinhamento_centro

        for p in pendentes:
            ws.append([p.cnpj, p.certificado, p.nome])

        for row_idx in range(2, ws.max_row + 1):
            ws.row_dimensions[row_idx].height = 20
            c_cnpj = ws.cell(row=row_idx, column=1)
            c_cert = ws.cell(row=row_idx, column=2)
            c_nome = ws.cell(row=row_idx, column=3)
            c_cnpj.font = Font(name="Calibri", size=11)
            c_cnpj.alignment = alinhamento_centro
            c_cnpj.border = borda_fina
            c_cnpj.number_format = "@"
            c_cert.font = Font(name="Calibri", size=11)
            c_cert.alignment = Alignment(horizontal="left", vertical="center")
            c_cert.border = borda_fina
            c_nome.font = Font(name="Calibri", size=11)
            c_nome.alignment = Alignment(horizontal="left", vertical="center")
            c_nome.border = borda_fina

        ws.column_dimensions["A"].width = 25
        ws.column_dimensions["B"].width = 65
        ws.column_dimensions["C"].width = 45

        wb.save(str(caminho_pendentes))
        wb.close()
        logger.info(f"[PENDENTES] Planilha 'CNPJs_Pendentes.xlsx' gerada com {len(pendentes)} CNPJ(s) pendente(s).")
        return caminho_pendentes
    else:
        if caminho_pendentes.exists():
            try:
                caminho_pendentes.unlink()
                logger.info("[PENDENTES] Todos os CNPJs foram processados com sucesso. Arquivo 'PlanilhasBase/CNPJs_Pendentes.xlsx' removido.")
            except Exception as e:
                logger.warning(f"[PENDENTES] Não foi possível remover planilha de pendentes: {e}")
        if caminho_pendentes_raiz.exists():
            try:
                caminho_pendentes_raiz.unlink()
            except Exception:
                pass
        return None


def _obter_item_mapa(mapa_itens: dict, cert_chave_mapa: str, doc: str) -> Optional[ItemExecucao]:
    """Busca o ItemExecucao usando chave composta (cert_chave, doc) com fallback para doc simples."""
    chave = (cert_chave_mapa, doc)
    if chave in mapa_itens:
        return mapa_itens[chave]
    return mapa_itens.get(doc)


def registrar_pulo_2fa(
    lista_cnpjs: list[str],
    mapa_itens: dict,
    nome_cert_exibicao: str,
    rodada: int,
    num_grupo: int,
    total_grupos: int,
    total_itens: int,
    item_global_counter: list[int],
    pasta_cert: Path,
    base_dir: Path,
    execucao_dt_str: str,
    pagina_2fa=None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    cert_chave_mapa: str = "",
):
    """
    Registra o pulo imediato de um certificado que exibiu a tela de Verificação em duas etapas (2FA).
    Salva screenshot comprobatório na pasta do certificado, preenche os itens como
    'Necessita confirmação de identidade' e grava imediatamente nos relatórios e pendentes.
    """
    logger.warning("=" * 80)
    logger.warning(
        f"[2FA] O certificado '{nome_cert_exibicao}' exibiu tela de Verificação em duas etapas no Gov.br."
    )
    logger.warning(
        f"[2FA] Fechando o navegador e pulando todos os {len(lista_cnpjs)} CNPJ(s) associados a este certificado."
    )
    logger.warning("=" * 80)

    pasta_cert.mkdir(parents=True, exist_ok=True)
    caminho_print_2fa = garantir_caminho_seguro(pasta_cert / "01_necessita_confirmacao_2fa.png")
    try:
        salvo = False
        if pagina_2fa and not pagina_2fa.is_closed():
            try:
                pagina_2fa.bring_to_front()
                pagina_2fa.screenshot(path=str(caminho_print_2fa))
                salvo = True
            except Exception:
                pass
        if not salvo:
            try:
                pyautogui.screenshot(str(caminho_print_2fa))
                salvo = True
            except Exception:
                pass
        if not salvo:
            img = Image.new("RGB", (1280, 720), color=(255, 242, 204))
            img.save(str(caminho_print_2fa))
            salvo = True
        logger.info(f"[COMPROVANTE] Screenshot da tela de 2FA salvo na pasta do certificado: {caminho_print_2fa.name}")
    except Exception as e_shot:
        logger.warning(f"[COMPROVANTE] Não foi possível salvar screenshot de 2FA: {e_shot}")

    for doc in lista_cnpjs:
        it = _obter_item_mapa(mapa_itens, cert_chave_mapa, doc.strip())
        if it is None:
            continue
        status_code = "EXIGE_2FA"
        status_exibicao = "Necessita confirmação de identidade"
        msg = "Necessita confirmação de identidade (2FA Gov.br)"
        if rodada == 1:
            it.status_t1 = status_exibicao
            it.detalhe_t1 = msg
        else:
            it.status_t2 = status_exibicao
            it.detalhe_t2 = msg
        it.status_final = status_code
        it.data_hora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    item_global_counter[0] += len(lista_cnpjs)

    # Grava imediatamente no Relatório de Execução e na Planilha de Pendentes
    try:
        salvar_relatorio_execucao(base_dir, execucao_dt_str, list(mapa_itens.values()))
        salvar_planilha_pendentes(base_dir, list(mapa_itens.values()))
    except Exception as e_rel:
        logger.debug(f"Aviso ao salvar relatórios após 2FA: {e_rel}")

    if progress_callback:
        progress_callback(
            item_global_counter[0],
            total_itens,
            f"Grupo {num_grupo}/{total_grupos} pulado: 2FA ({nome_cert_exibicao[:20]})",
        )


# ==============================================================================
# FLUXO PRINCIPAL DA AUTOMAÇÃO HÍBRIDA
# ==============================================================================
def encerrar_sessao_det_navegador(
    playwright_mgr,
    browser,
    context,
    page,
    nome_cert_exibicao: str,
    fazer_logout: bool = True,
):
    """Efetua logout opcional no DET, fecha o Chrome da automação e encerra o Playwright."""
    if not any([playwright_mgr, browser, context, page]):
        return

    if fazer_logout and page and not page.is_closed():
        efetuar_logout_det(page)

    logger.info(f"[LOGOUT] Fechando sessão do Chrome para certificado '{nome_cert_exibicao}'...")
    fechar_navegador(browser, context, page)
    if playwright_mgr:
        try:
            playwright_mgr.stop()
        except Exception:
            pass


def _marcar_itens_grupo_status(
    lista_cnpjs_pendentes: list[str],
    mapa_itens: dict,
    rodada: int,
    status_code: str,
    msg: str,
    item_global_counter: list[int],
    total_itens: int,
    texto_progresso: str,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    cert_chave_mapa: str = "",
):
    """Registra um status uniforme para os itens pendentes de um grupo de certificado."""
    qtd_validos = 0
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    for doc in lista_cnpjs_pendentes:
        doc_limpo = doc.strip()
        if not doc_limpo:
            continue
        it = _obter_item_mapa(mapa_itens, cert_chave_mapa, doc_limpo)
        if it is None:
            continue
        if rodada == 1:
            it.status_t1 = status_code
            it.detalhe_t1 = msg
        else:
            it.status_t2 = status_code
            it.detalhe_t2 = msg
        it.status_final = status_code
        it.data_hora = agora
        qtd_validos += 1

    item_global_counter[0] += qtd_validos
    if progress_callback:
        progress_callback(item_global_counter[0], total_itens, texto_progresso)


def _marcar_itens_pendentes_nao_executados(
    lista_cnpjs_pendentes: list[str],
    mapa_itens: dict,
    rodada: int,
    msg: str,
    item_global_counter: list[int],
    total_itens: int,
    texto_progresso: str,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    cert_chave_mapa: str = "",
):
    """Registra itens ainda não processados como NAO_EXECUTADO após falha na abertura/renovação de sessão."""
    _marcar_itens_grupo_status(
        lista_cnpjs_pendentes=lista_cnpjs_pendentes,
        mapa_itens=mapa_itens,
        rodada=rodada,
        status_code="NAO_EXECUTADO",
        msg=msg,
        item_global_counter=item_global_counter,
        total_itens=total_itens,
        texto_progresso=texto_progresso,
        progress_callback=progress_callback,
        cert_chave_mapa=cert_chave_mapa,
    )


def abrir_sessao_det_certificado(
    cert_alvo: str,
    nome_cert_exibicao: str,
    lista_cnpjs_pendentes: list[str],
    mapa_itens: dict,
    rodada: int,
    num_grupo: int,
    total_grupos: int,
    total_itens: int,
    item_global_counter: list[int],
    pasta_cert: Path,
    base_dir: Path,
    execucao_dt_str: str,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    stop_event: Optional[threading.Event] = None,
    cert_chave_mapa: str = "",
) -> tuple[bool, Optional[object], Optional[object], Optional[object], Optional[object]]:
    """
    Executa Fases 1 e 2 (abertura do Chrome, login Gov.br com certificado, retry de Captcha,
    fallback de 60s para instabilidade do portal e conexão Playwright via CDP).
    Em caso de falha definitiva, marca apenas os CNPJs ainda pendentes deste grupo.
    """
    MAX_TENTATIVAS_CAPTCHA = 5
    MAX_TENTATIVAS_PORTAL = 3

    playwright_mgr = None
    browser = None
    context = None
    page = None
    sessao_estabelecida = False

    for tentativa_portal in range(1, MAX_TENTATIVAS_PORTAL + 1):
        if stop_event and stop_event.is_set():
            break

        falha_portal = False
        motivo_falha_portal = "Instabilidade na resposta do portal Gov.br / DET"
        sucesso_cert = False

        # Sub-etapa: Localização de botões e seleção do certificado com retry contra Captcha
        for tentativa_captcha in range(1, MAX_TENTATIVAS_CAPTCHA + 1):
            if stop_event and stop_event.is_set():
                break

            logger.info(
                f"[LOGIN] Conexão ao Portal (Tentativa {tentativa_portal}/{MAX_TENTATIVAS_PORTAL} | "
                f"Captcha {tentativa_captcha}/{MAX_TENTATIVAS_CAPTCHA}): "
                f"Abertura do Chrome e Login gov.br para '{nome_cert_exibicao}'..."
            )
            fechar_navegador(browser, context, page)
            if playwright_mgr:
                try:
                    playwright_mgr.stop()
                except Exception:
                    pass
                playwright_mgr = None
            browser = None
            context = None
            page = None

            liberar_porta_se_ocupada()
            iniciar_chrome_hibrido()

            try:
                chrome_win = obter_janela_chrome(timeout_segundos=30)
                focar_janela_segura(chrome_win)
                time.sleep(2)

                if stop_event and stop_event.is_set():
                    break

                if not clicar_botao_govbr_garantido(
                    timeout_segundos=25,
                    stop_event=stop_event,
                    progress_callback=progress_callback,
                    item_atual=item_global_counter[0],
                    total_itens=total_itens,
                ):
                    logger.warning("[LOGIN] Não foi possível localizar o botão 'Entrar com gov.br'.")
                    falha_portal = True
                    motivo_falha_portal = "Botão 'Entrar com gov.br' não encontrado"
                    break

                if stop_event and stop_event.is_set():
                    break

                res_cert = clicar_botao_certificado_garantido(
                    timeout_segundos=30,
                    stop_event=stop_event,
                    progress_callback=progress_callback,
                    item_atual=item_global_counter[0],
                    total_itens=total_itens,
                )
                if not res_cert:
                    logger.warning("[LOGIN] Não foi possível localizar 'Seu certificado digital'.")
                    falha_portal = True
                    motivo_falha_portal = "Opção 'Seu certificado digital' não encontrada"
                    break

                if res_cert == "JA_NO_DET":
                    logger.info("[LOGIN] Sessão redirecionada diretamente ao DET; prosseguindo para validação via Playwright.")
                    break

                if stop_event and stop_event.is_set():
                    break

                # Seleciona o certificado específico do grupo no popup nativo
                sucesso_cert = selecionar_e_confirmar_certificado(
                    termo_busca=cert_alvo,
                    timeout_segundos=25,
                    stop_event=stop_event,
                    progress_callback=progress_callback,
                    item_atual=item_global_counter[0],
                    total_itens=total_itens,
                )
                if not sucesso_cert:
                    logger.error(
                        f"[CERTIFICADOS] O certificado '{nome_cert_exibicao}' NÃO foi localizado ou não está instalado no Windows. "
                        f"Todos os {len(lista_cnpjs_pendentes)} CNPJ(s) pendentes associados a este grupo foram marcados como CERTIFICADO_NAO_INSTALADO."
                    )
                    _marcar_itens_grupo_status(
                        lista_cnpjs_pendentes=lista_cnpjs_pendentes,
                        mapa_itens=mapa_itens,
                        rodada=rodada,
                        status_code="CERTIFICADO_NAO_INSTALADO",
                        msg=f"Certificado '{nome_cert_exibicao}' não localizado no Windows",
                        item_global_counter=item_global_counter,
                        total_itens=total_itens,
                        texto_progresso=f"Grupo {num_grupo}/{total_grupos} ignorado (Certificado não instalado)",
                        progress_callback=progress_callback,
                        cert_chave_mapa=cert_chave_mapa,
                    )
                    try:
                        salvar_relatorio_execucao(base_dir, execucao_dt_str, list(mapa_itens.values()))
                    except Exception:
                        pass
                    fechar_navegador(browser, context, page)
                    return False, None, None, None, None

                # Certificado confirmado no popup nativo!
                break

            except VerificacaoDuasEtapasException:
                registrar_pulo_2fa(
                    lista_cnpjs=lista_cnpjs_pendentes,
                    mapa_itens=mapa_itens,
                    nome_cert_exibicao=nome_cert_exibicao,
                    rodada=rodada,
                    num_grupo=num_grupo,
                    total_grupos=total_grupos,
                    total_itens=total_itens,
                    item_global_counter=item_global_counter,
                    pasta_cert=pasta_cert,
                    base_dir=base_dir,
                    execucao_dt_str=execucao_dt_str,
                    pagina_2fa=page,
                    progress_callback=progress_callback,
                    cert_chave_mapa=cert_chave_mapa,
                )
                fechar_navegador(browser, context, page)
                return False, None, None, None, None

            except CaptchaDetectadoException as e_cap:
                logger.warning(f"[CAPTCHA] {e_cap}")
                if stop_event and stop_event.is_set():
                    break
                logger.warning(
                    f"[CAPTCHA] Fechando o navegador e tentando novamente (tentativa {tentativa_captcha}/{MAX_TENTATIVAS_CAPTCHA})..."
                )
                fechar_navegador(browser, context, page)
                time.sleep(3)
                if tentativa_captcha == MAX_TENTATIVAS_CAPTCHA:
                    logger.error(f"[CAPTCHA] Limite de {MAX_TENTATIVAS_CAPTCHA} tentativas atingido para '{nome_cert_exibicao}'.")
                    falha_portal = True
                    motivo_falha_portal = "Bloqueio persistente por Captcha no gov.br"
                    break

        # Se houve falha nos botões ou no captcha antes de selecionar o certificado
        if falha_portal:
            encerrar_sessao_det_navegador(
                playwright_mgr, browser, context, page, nome_cert_exibicao, fazer_logout=False
            )
            playwright_mgr = browser = context = page = None

            if tentativa_portal < MAX_TENTATIVAS_PORTAL:
                logger.warning("=" * 80)
                logger.warning("[INSTABILIDADE] [ATENÇÃO - NÃO MEXA NO COMPUTADOR]")
                logger.warning(f"[INSTABILIDADE] O portal gov.br apresentou instabilidade: {motivo_falha_portal}.")
                logger.warning(f"[INSTABILIDADE] O navegador será reiniciado e aguardará 60 segundos antes da tentativa {tentativa_portal + 1}/{MAX_TENTATIVAS_PORTAL}.")
                logger.warning("=" * 80)

                for seg_restantes in range(60, 0, -10):
                    if stop_event and stop_event.is_set():
                        break
                    logger.info(f"[AGUARDE] Tentando reconexão ao gov.br em {seg_restantes} segundos... (Não mexa no computador)")
                    if progress_callback:
                        progress_callback(
                            item_global_counter[0],
                            total_itens,
                            f"Gov.br instável. Aguardando {seg_restantes}s para tentar novamente...",
                        )
                    time.sleep(10)
                continue
            else:
                logger.error(f"[PORTAL GOV.BR INDISPONÍVEL] O portal não respondeu após {MAX_TENTATIVAS_PORTAL} tentativas com intervalo de 60s.")
                pasta_cert.mkdir(parents=True, exist_ok=True)
                caminho_print_erro_gov = garantir_caminho_seguro(pasta_cert / "00_erro_govbr_indisponivel.jpg")
                try:
                    pyautogui.screenshot(str(caminho_print_erro_gov))
                    logger.info(f"[COMPROVANTE] Screenshot do erro no gov.br salvo em: {caminho_print_erro_gov.name}")
                except Exception:
                    pass

                _marcar_itens_pendentes_nao_executados(
                    lista_cnpjs_pendentes=lista_cnpjs_pendentes,
                    mapa_itens=mapa_itens,
                    rodada=rodada,
                    msg=f"Portal Gov.br indisponível após {MAX_TENTATIVAS_PORTAL} tentativas (espera de 60s)",
                    item_global_counter=item_global_counter,
                    total_itens=total_itens,
                    texto_progresso=f"Grupo {num_grupo}/{total_grupos} falhou: Portal Gov.br indisponível",
                    progress_callback=progress_callback,
                    cert_chave_mapa=cert_chave_mapa,
                )
                return False, None, None, None, None

        # Conecta o Playwright via CDP para validar a chegada ao DET
        logger.info(f"[LOGIN] Certificado '{nome_cert_exibicao}' autenticado no Windows. Conectando Playwright para validar chegada ao DET...")
        playwright_mgr = sync_playwright().start()

        for tentativa_cdp in range(1, 6):
            if stop_event and stop_event.is_set():
                break
            try:
                browser = playwright_mgr.chromium.connect_over_cdp(
                    f"http://127.0.0.1:{CDP_PORT}",
                    slow_mo=DELAY_SLOW_MO_MS
                )
                break
            except Exception:
                time.sleep(2)

        if not browser:
            logger.warning(f"[LOGIN] Não foi possível conectar o Playwright via CDP na tentativa {tentativa_portal}/{MAX_TENTATIVAS_PORTAL}.")
            falha_portal = True
            motivo_falha_portal = "Falha de conexão CDP do Playwright"
        else:
            context = browser.contexts[0]
            page = context.pages[0] if context.pages else context.new_page()

            inicio_espera = time.time()
            timeout_login = 45
            tela_2fa_detectada = False
            pagina_2fa = None

            logger.info(f"[LOGIN] Aguardando autenticação e carregamento do portal DET para '{nome_cert_exibicao}'...")

            while time.time() - inicio_espera < timeout_login:
                if stop_event and stop_event.is_set():
                    break

                # 0. Se surgir hCaptcha durante a transição do login, aguarda o usuário preencher sem fechar
                if detectar_presenca_captcha():
                    if aguardar_resolucao_captcha_usuario(
                        contexto_etapa="após confirmar certificado",
                        stop_event=stop_event,
                        progress_callback=progress_callback,
                        item_atual=item_global_counter[0],
                        total_itens=total_itens,
                    ):
                        inicio_espera = time.time()
                        continue
                    else:
                        falha_portal = True
                        motivo_falha_portal = "Captcha não resolvido durante redirecionamento de login"
                        break

                # 1. Verifica se a tela de 2FA surgiu em alguma das páginas do navegador
                tem_2fa, p_2fa = verificar_2fa_em_todas_paginas(context)
                if not tem_2fa and detectar_presenca_2fa_uia():
                    tem_2fa = True
                    p_2fa = page

                if tem_2fa:
                    tela_2fa_detectada = True
                    pagina_2fa = p_2fa
                    break

                # 2. Verifica se surgiu tela de erro inesperado do DET (tela vermelha / erro na requisição)
                det_com_erro = False
                for p in context.pages:
                    if not p.is_closed():
                        try:
                            url_p = p.url.lower()
                            if "det.sit.trabalho.gov.br" in url_p or "acessogov" in url_p:
                                tem_erro_msg = p.evaluate("""() => {
                                    const txt = (document.body.innerText || '').toLowerCase();
                                    return txt.includes('erro inesperado ao processar a requisição') || 
                                           txt.includes('erro inesperado ao processar a requisicao') ||
                                           txt.includes('erro inesperado ao processar');
                                }""")
                                if tem_erro_msg:
                                    det_com_erro = True
                                    break
                        except Exception:
                            pass

                if det_com_erro:
                    logger.warning(
                        f"[DET INSTÁVEL] Detectada mensagem 'Erro inesperado ao processar a requisição' no portal DET "
                        f"(tentativa {tentativa_portal}/{MAX_TENTATIVAS_PORTAL})."
                    )
                    falha_portal = True
                    motivo_falha_portal = "Erro inesperado ao processar a requisição no DET"
                    break

                # 3. Verifica se houve sucesso de login e chegada no DET (/servicos com card CAIXA POSTAL ou tela /cadastro)
                for p in reversed(context.pages):
                    if not p.is_closed():
                        try:
                            url_p = p.url.lower()
                            if "det.sit.trabalho.gov.br" in url_p or "/servicos" in url_p:
                                card = p.locator(".cardListItem:has(span.title:has-text('CAIXA POSTAL'))")
                                if card.is_visible():
                                    page = p
                                    sessao_estabelecida = True
                                    break
                                if not _loading_det_ativo(p) and _detectar_primeiro_acesso_cadastro(p)[0]:
                                    page = p
                                    sessao_estabelecida = True
                                    break
                        except Exception:
                            pass
                if sessao_estabelecida:
                    break

                time.sleep(1.0)

            if tela_2fa_detectada:
                registrar_pulo_2fa(
                    lista_cnpjs=lista_cnpjs_pendentes,
                    mapa_itens=mapa_itens,
                    nome_cert_exibicao=nome_cert_exibicao,
                    rodada=rodada,
                    num_grupo=num_grupo,
                    total_grupos=total_grupos,
                    total_itens=total_itens,
                    item_global_counter=item_global_counter,
                    pasta_cert=pasta_cert,
                    base_dir=base_dir,
                    execucao_dt_str=execucao_dt_str,
                    pagina_2fa=pagina_2fa,
                    progress_callback=progress_callback,
                    cert_chave_mapa=cert_chave_mapa,
                )
                encerrar_sessao_det_navegador(
                    playwright_mgr, browser, context, page, nome_cert_exibicao, fazer_logout=False
                )
                return False, None, None, None, None

            if not sessao_estabelecida and not falha_portal:
                logger.warning(
                    f"[DET TIMEOUT] Tempo limite esgotado ({timeout_login}s) aguardando chegada ao DET "
                    f"(tentativa {tentativa_portal}/{MAX_TENTATIVAS_PORTAL})."
                )
                falha_portal = True
                motivo_falha_portal = "Tempo limite esgotado aguardando carregamento do portal DET"

        if sessao_estabelecida:
            logger.info(f"[LOGIN] Sessão ativa estabelecida com sucesso no portal DET para certificado '{nome_cert_exibicao}'!")
            return True, playwright_mgr, browser, context, page

        # Se falhou nesta tentativa de portal:
        encerrar_sessao_det_navegador(
            playwright_mgr, browser, context, page, nome_cert_exibicao, fazer_logout=False
        )
        playwright_mgr = browser = context = page = None

        if tentativa_portal < MAX_TENTATIVAS_PORTAL:
            logger.warning("=" * 80)
            logger.warning("[INSTABILIDADE] [ATENÇÃO - NÃO MEXA NO COMPUTADOR]")
            logger.warning(f"[INSTABILIDADE] O portal DET / gov.br apresentou instabilidade: {motivo_falha_portal}.")
            logger.warning(f"[INSTABILIDADE] O navegador será reiniciado e aguardará 60 segundos antes da tentativa {tentativa_portal + 1}/{MAX_TENTATIVAS_PORTAL}.")
            logger.warning("=" * 80)

            for seg_restantes in range(60, 0, -10):
                if stop_event and stop_event.is_set():
                    break
                logger.info(f"[AGUARDE] Tentando reconexão ao DET/gov.br em {seg_restantes} segundos... (Não mexa no computador)")
                if progress_callback:
                    progress_callback(
                        item_global_counter[0],
                        total_itens,
                        f"DET/Gov.br instável. Aguardando {seg_restantes}s para tentar novamente...",
                    )
                time.sleep(10)
        else:
            logger.error(f"[PORTAL DET/GOV.BR INDISPONÍVEL] O portal não respondeu após {MAX_TENTATIVAS_PORTAL} tentativas com intervalo de 60s: {motivo_falha_portal}.")
            pasta_cert.mkdir(parents=True, exist_ok=True)
            caminho_print_erro_gov = garantir_caminho_seguro(pasta_cert / "00_erro_det_indisponivel.jpg")
            try:
                pyautogui.screenshot(str(caminho_print_erro_gov))
                logger.info(f"[COMPROVANTE] Screenshot do erro no DET salvo em: {caminho_print_erro_gov.name}")
            except Exception:
                pass

            _marcar_itens_pendentes_nao_executados(
                lista_cnpjs_pendentes=lista_cnpjs_pendentes,
                mapa_itens=mapa_itens,
                rodada=rodada,
                msg=f"Portal DET/Gov.br indisponível após {MAX_TENTATIVAS_PORTAL} tentativas (espera de 60s): {motivo_falha_portal}",
                item_global_counter=item_global_counter,
                total_itens=total_itens,
                texto_progresso=f"Grupo {num_grupo}/{total_grupos} falhou: Portal DET/Gov.br indisponível",
                progress_callback=progress_callback,
                cert_chave_mapa=cert_chave_mapa,
            )
            return False, None, None, None, None

    encerrar_sessao_det_navegador(
        playwright_mgr, browser, context, page, nome_cert_exibicao, fazer_logout=False
    )
    return False, None, None, None, None


def processar_sessao_certificado(
    cert_alvo: str,
    lista_cnpjs: list[str],
    mapa_itens: dict,
    rodada: int,
    num_grupo: int,
    total_grupos: int,
    total_itens: int,
    item_global_counter: list[int],
    screenshots_dir: Path,
    hoje_date,
    base_dir: Path,
    execucao_dt_str: str,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    stop_event: Optional[threading.Event] = None,
    certs_instalados: Optional[list[dict]] = None,
    consulta_certs_ok: bool = False,
) -> bool:
    """
    Executa a sessão completa para um grupo de certificado (Fases 1 a 4):
    - Pré-validação no repositório de certificados do Windows (sem abrir Chrome se ausente/expirado).
    - Login no Gov.br com retry contra Captcha e Fallback com espera de 60s em caso de portal fora do ar.
    - Conexão Playwright via CDP.
    - Reautenticação automática caso a sessão expire inesperadamente.
    - Processamento de cada CNPJ com retry imediato em caso de erro temporário.
    - Circuit breaker contando apenas falhas técnicas reais (STATUS_FALHA_TECNICA).
    - Logout e fechamento limpo do navegador.
    """
    cert_chave_mapa = cert_alvo
    cert_alvo_resolvido = cert_alvo
    nome_cert_exibicao = cert_alvo if cert_alvo else "Padrão"

    logger.info("=" * 60)
    logger.info(
        f"[GRUPO {num_grupo}/{total_grupos}] [RODADA {rodada}] "
        f"Certificado: '{nome_cert_exibicao}' ({len(lista_cnpjs)} CNPJ(s))"
    )
    logger.info("=" * 60)

    # Pré-validação contra certificados instalados no Windows antes de abrir o Chrome
    if consulta_certs_ok and cert_alvo.strip():
        status_cert, cert_info = resolver_certificado_windows(cert_alvo, certs_instalados or [])
        if status_cert == "NAO_INSTALADO":
            logger.error(
                f"[CERTIFICADOS] Certificado '{nome_cert_exibicao}' NÃO está instalado em Cert:\\CurrentUser\\My. "
                f"Pulando {len(lista_cnpjs)} CNPJ(s) sem abrir o navegador."
            )
            _marcar_itens_grupo_status(
                lista_cnpjs_pendentes=lista_cnpjs,
                mapa_itens=mapa_itens,
                rodada=rodada,
                status_code="CERTIFICADO_NAO_INSTALADO",
                msg=f"Certificado '{nome_cert_exibicao}' não instalado no Windows",
                item_global_counter=item_global_counter,
                total_itens=total_itens,
                texto_progresso=f"Grupo {num_grupo}/{total_grupos} pulado: Certificado não instalado",
                progress_callback=progress_callback,
                cert_chave_mapa=cert_chave_mapa,
            )
            try:
                salvar_relatorio_execucao(base_dir, execucao_dt_str, list(mapa_itens.values()))
            except Exception:
                pass
            return False

        if status_cert == "EXPIRADO" and cert_info:
            validade_str = cert_info.get("validade") or "data desconhecida"
            logger.error(
                f"[CERTIFICADOS] Certificado '{nome_cert_exibicao}' está EXPIRADO (validade: {validade_str}). "
                f"Pulando {len(lista_cnpjs)} CNPJ(s) sem abrir o navegador."
            )
            _marcar_itens_grupo_status(
                lista_cnpjs_pendentes=lista_cnpjs,
                mapa_itens=mapa_itens,
                rodada=rodada,
                status_code="CERTIFICADO_EXPIRADO",
                msg=f"Certificado '{nome_cert_exibicao}' expirado em {validade_str}",
                item_global_counter=item_global_counter,
                total_itens=total_itens,
                texto_progresso=f"Grupo {num_grupo}/{total_grupos} pulado: Certificado expirado",
                progress_callback=progress_callback,
                cert_chave_mapa=cert_chave_mapa,
            )
            try:
                salvar_relatorio_execucao(base_dir, execucao_dt_str, list(mapa_itens.values()))
            except Exception:
                pass
            return False

        if status_cert == "VALIDO" and cert_info:
            nome_completo_win = str(cert_info.get("nome_completo") or "").strip()
            if nome_completo_win:
                if nome_completo_win != cert_alvo:
                    logger.info(
                        f"[CERTIFICADOS] Certificado da planilha '{cert_alvo}' resolvido para '{nome_completo_win}' no Windows."
                    )
                cert_alvo_resolvido = nome_completo_win
                nome_cert_exibicao = nome_completo_win
                lista_cnpjs = priorizar_proprio_certificado_no_grupo(lista_cnpjs, cert_alvo_resolvido)

    pasta_cert = screenshots_dir / montar_nome_pasta_com_cnpj(cert_alvo_resolvido or "Certificado_Padrao")
    pasta_cert.mkdir(parents=True, exist_ok=True)

    playwright_mgr = None
    browser = None
    context = None
    page = None

    def _abrir_sessao(pendentes: list[str]):
        return abrir_sessao_det_certificado(
            cert_alvo=cert_alvo_resolvido,
            nome_cert_exibicao=nome_cert_exibicao,
            lista_cnpjs_pendentes=pendentes,
            mapa_itens=mapa_itens,
            rodada=rodada,
            num_grupo=num_grupo,
            total_grupos=total_grupos,
            total_itens=total_itens,
            item_global_counter=item_global_counter,
            pasta_cert=pasta_cert,
            base_dir=base_dir,
            execucao_dt_str=execucao_dt_str,
            progress_callback=progress_callback,
            stop_event=stop_event,
            cert_chave_mapa=cert_chave_mapa,
        )

    try:
        # FASE 1 e 2: Autenticação no Gov.br e Validação da Sessão no DET
        sucesso_login, playwright_mgr, browser, context, page = _abrir_sessao(lista_cnpjs)
        if not sucesso_login:
            return False

        time.sleep(DELAY_ENTRE_ACOES_S)
        logger.info(f"[LOGIN] Sessão confirmada: Pronto para processamento de CNPJs do certificado '{nome_cert_exibicao}'!")

        # ==================================================================
        # FASE 3: Loop de CNPJs deste certificado
        # ==================================================================
        perfil_ref = [0]
        falhas_seguidas = 0

        for idx_lista, current_item in enumerate(lista_cnpjs):
            if stop_event and stop_event.is_set():
                logger.warning("[CONTROLE] Execução cancelada pelo usuário.")
                break

            if falhas_seguidas >= 3:
                logger.error(
                    f"[GRUPO] 3 falhas técnicas seguidas no grupo '{nome_cert_exibicao}'. Interrompendo itens restantes deste certificado."
                )
                break

            item_id = current_item.strip()
            if not item_id:
                continue

            it = _obter_item_mapa(mapa_itens, cert_chave_mapa, item_id)
            if it is None:
                continue
            idx_atual = item_global_counter[0] + 1

            if progress_callback:
                progress_callback(
                    item_global_counter[0],
                    total_itens,
                    f"R{rodada}: Processando {idx_atual}/{total_itens} ({item_id}) [Cert: {nome_cert_exibicao[:20]}]",
                )

            eh_proprio = eh_cnpj_do_certificado(item_id, cert_alvo_resolvido)

            # Executa com retry imediato em caso de erro temporário
            sucesso, status_code, detalhe = processar_item_det_com_retry(
                page=page,
                item_id=item_id,
                idx_item=idx_atual,
                total_itens=total_itens,
                screenshots_dir=pasta_cert,
                hoje_date=hoje_date,
                perfil_ref=perfil_ref,
                progress_callback=progress_callback,
                stop_event=stop_event,
                nome_empresa=it.nome,
                eh_proprio_certificado=eh_proprio,
            )

            # Se a sessão expirou ou foi fechada pelo DET/Gov.br, reautentica e reexecuta o mesmo CNPJ
            if not sucesso and status_code == "SESSAO_EXPIRADA" and not (stop_event and stop_event.is_set()):
                logger.warning(
                    f"[{item_id}] [SESSÃO] Sessão expirada/fechada detectada durante o processamento. "
                    f"Reiniciando navegador e refazendo login para '{nome_cert_exibicao}'..."
                )
                encerrar_sessao_det_navegador(
                    playwright_mgr, browser, context, page, nome_cert_exibicao, fazer_logout=False
                )
                playwright_mgr = browser = context = page = None
                time.sleep(2)

                sucesso_login, playwright_mgr, browser, context, page = _abrir_sessao(lista_cnpjs[idx_lista:])
                if not sucesso_login:
                    return False

                perfil_ref = [0]
                time.sleep(DELAY_ENTRE_ACOES_S)

                sucesso, status_code, detalhe = processar_item_det_com_retry(
                    page=page,
                    item_id=item_id,
                    idx_item=idx_atual,
                    total_itens=total_itens,
                    screenshots_dir=pasta_cert,
                    hoje_date=hoje_date,
                    perfil_ref=perfil_ref,
                    progress_callback=progress_callback,
                    stop_event=stop_event,
                    nome_empresa=it.nome,
                    eh_proprio_certificado=eh_proprio,
                )
                if sucesso:
                    detalhe = f"{detalhe} (recuperado após renovação de sessão)"
                elif status_code == "SESSAO_EXPIRADA":
                    status_code = "FALHA_SISTEMA"

            item_global_counter[0] = idx_atual

            # Registra no ItemExecucao correspondente
            if rodada == 1:
                it.status_t1 = status_code
                it.detalhe_t1 = detalhe
            else:
                it.status_t2 = status_code
                it.detalhe_t2 = detalhe
            it.status_final = status_code
            it.data_hora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

            # Atualiza o relatório geral consolidado com os resultados mais recentes
            try:
                salvar_relatorio_execucao(base_dir, execucao_dt_str, list(mapa_itens.values()))
            except Exception:
                pass

            if sucesso:
                falhas_seguidas = 0
            elif status_code in STATUS_FALHA_TECNICA:
                falhas_seguidas += 1
            else:
                logger.info(
                    f"[{item_id}] [FLUXO] Status de negócio '{status_code}' registrado; "
                    "seguindo para o próximo item sem contabilizar falha técnica."
                )

            if progress_callback:
                progress_callback(
                    idx_atual,
                    total_itens,
                    f"R{rodada}: Item {idx_atual}/{total_itens} ({item_id}) - {status_code}",
                )

            if status_code == "PRIMEIRO_ACESSO_CADASTRO" and not (stop_event and stop_event.is_set()):
                itens_restantes = [c for c in lista_cnpjs[idx_lista + 1:] if c and c.strip()]
                if itens_restantes:
                    if perfil_ref[0] == 0:
                        logger.warning(
                            f"[{item_id}] [CADASTRO] Bloqueio de primeiro acesso ocorreu no perfil titular do certificado "
                            f"'{nome_cert_exibicao}'. Marcando {len(itens_restantes)} item(ns) restante(s) e encerrando grupo."
                        )
                        _marcar_itens_grupo_status(
                            lista_cnpjs_pendentes=itens_restantes,
                            mapa_itens=mapa_itens,
                            rodada=rodada,
                            status_code="PRIMEIRO_ACESSO_CADASTRO",
                            msg=(
                                f"Certificado titular '{nome_cert_exibicao}' exige primeiro acesso (/cadastro) "
                                "antes de trocar perfil no DET"
                            ),
                            item_global_counter=item_global_counter,
                            total_itens=total_itens,
                            texto_progresso=f"Grupo {num_grupo}/{total_grupos} pausado: primeiro acesso pendente no titular",
                            progress_callback=progress_callback,
                            cert_chave_mapa=cert_chave_mapa,
                        )
                        try:
                            salvar_relatorio_execucao(base_dir, execucao_dt_str, list(mapa_itens.values()))
                        except Exception:
                            pass
                        break

                    logger.info(
                        f"[{item_id}] [CADASTRO] CNPJ pulado por primeiro acesso pendente (/cadastro). "
                        f"Reiniciando sessão do certificado '{nome_cert_exibicao}' para destravar o navegador e "
                        f"continuar nos próximos {len(itens_restantes)} CNPJ(s)..."
                    )
                    encerrar_sessao_det_navegador(
                        playwright_mgr, browser, context, page, nome_cert_exibicao, fazer_logout=True
                    )
                    playwright_mgr = browser = context = page = None
                    time.sleep(2)

                    sucesso_login, playwright_mgr, browser, context, page = _abrir_sessao(lista_cnpjs[idx_lista + 1:])
                    if not sucesso_login:
                        return False
                    perfil_ref = [0]
                    time.sleep(DELAY_ENTRE_ACOES_S)

        return True

    except Exception as e_grupo:
        logger.error(f"[GRUPO] Erro no processamento do grupo de certificado '{nome_cert_exibicao}': {e_grupo}")
        return False

    finally:
        # FASE 4: Logout do DET e Fechamento Limpo do Chrome deste grupo
        encerrar_sessao_det_navegador(
            playwright_mgr, browser, context, page, nome_cert_exibicao, fazer_logout=True
        )
        time.sleep(2)


def executar_robo_hibrido(
    base_dir: Path,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    stop_event: Optional[threading.Event] = None,
    planilha_especifica: Optional[str] = None,
):
    if not base_dir:
        raise ValueError("O parâmetro 'base_dir' é obrigatório para executar o robô.")
    base_dir = Path(base_dir).resolve()

    pasta_planilhas = base_dir / "PlanilhasBase"
    pasta_planilhas.mkdir(parents=True, exist_ok=True)
    pasta_resultados = base_dir / "Resultados"
    pasta_resultados.mkdir(parents=True, exist_ok=True)

    if planilha_especifica:
        p = Path(planilha_especifica)
        if p.is_absolute():
            excel_path = p
        elif (pasta_planilhas / p).exists():
            excel_path = pasta_planilhas / p
        else:
            excel_path = base_dir / p
    else:
        if (pasta_planilhas / "CNPJs.xlsx").exists():
            excel_path = pasta_planilhas / "CNPJs.xlsx"
        elif (base_dir / "CNPJs.xlsx").exists():
            excel_path = base_dir / "CNPJs.xlsx"
        elif (pasta_planilhas / "CNPJs-e-CPFs.xlsx").exists():
            excel_path = pasta_planilhas / "CNPJs-e-CPFs.xlsx"
        elif (base_dir / "CNPJs-e-CPFs.xlsx").exists():
            excel_path = base_dir / "CNPJs-e-CPFs.xlsx"
        else:
            excel_path = pasta_planilhas / "CNPJs.xlsx"

    hoje_date = datetime.now().date()
    execucao_dt_str = datetime.now().strftime("%d-%m-%Y_%H-%M-%S")
    screenshots_raiz = pasta_resultados / "CapturasDeTela-Downloads"
    screenshots_dir = screenshots_raiz / execucao_dt_str
    pasta_logs = pasta_resultados / "Logs"
    pasta_relatorios = pasta_resultados / "Relatorios"

    # Garante a existência prévia das pastas da automação
    pasta_logs.mkdir(parents=True, exist_ok=True)
    screenshots_raiz.mkdir(parents=True, exist_ok=True)
    pasta_relatorios.mkdir(parents=True, exist_ok=True)

    # Rotatividade de histórico: exclui itens com mais de 60 dias se houver 10 ou mais itens
    executar_rotatividade_antigos(pasta_logs, eh_pasta=False, min_itens=10, limite_dias=60)
    executar_rotatividade_antigos(screenshots_raiz, eh_pasta=True, min_itens=10, limite_dias=60)
    executar_rotatividade_antigos(pasta_relatorios, eh_pasta=False, min_itens=10, limite_dias=60)

    # Garante que qualquer resíduo anterior do Chrome seja encerrado antes do início
    liberar_porta_se_ocupada()

    # 1. Verificação da Planilha de Entrada (se não existir, é criada automaticamente se for a padrão)
    if not excel_path.exists():
        if planilha_especifica:
            logger.info(f"[PLANILHA] A planilha '{excel_path.name}' não foi encontrada em '{base_dir}'. Não há itens pendentes a processar.")
            return True
        logger.error(f"[PLANILHA] Planilha de CNPJs não encontrada em: {excel_path}")
        try:
            base_dir.mkdir(parents=True, exist_ok=True)
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "CNPJs_consultados"
            ws["A1"] = "CNPJ"
            ws["B1"] = "Certificado"
            ws["C1"] = "Nome da Empresa"
            cor_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            fonte_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            alinhamento_centro = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[1].height = 24
            ws["A1"].fill = cor_header
            ws["A1"].font = fonte_header
            ws["A1"].alignment = alinhamento_centro
            ws["B1"].fill = cor_header
            ws["B1"].font = fonte_header
            ws["B1"].alignment = alinhamento_centro
            ws["C1"].fill = cor_header
            ws["C1"].font = fonte_header
            ws["C1"].alignment = alinhamento_centro
            ws.column_dimensions["A"].width = 25
            ws.column_dimensions["B"].width = 65
            ws.column_dimensions["C"].width = 45

            wb.save(str(excel_path))
            wb.close()
            logger.info(f"[PLANILHA] Planilha modelo criada automaticamente com sucesso em: {excel_path}")
        except Exception as e:
            logger.error(f"[PLANILHA] Falha ao criar planilha modelo: {e}")
        exibir_alerta_planilha_inexistente(excel_path)
        return False

    # Leitura das linhas da planilha: Coluna A = CNPJ, Coluna B = Certificado
    try:
        wb = openpyxl.load_workbook(str(excel_path), data_only=True)
        if "CNPJs_consultados" in wb.sheetnames:
            sheet = wb["CNPJs_consultados"]
        elif "Documentos" in wb.sheetnames:
            sheet = wb["Documentos"]
        else:
            sheet = wb.active
        linhas_lidas = []
        for row in sheet.iter_rows(min_row=1, values_only=True):
            if not row:
                continue
            col_a = str(row[0]).strip() if len(row) > 0 and row[0] is not None else ""
            col_b = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
            col_c = str(row[2]).strip() if len(row) > 2 and row[2] is not None else ""
            if col_a:
                linhas_lidas.append((col_a, col_b, col_c))
        wb.close()
    except Exception as e:
        logger.error(f"[PLANILHA] Erro ao ler a planilha {excel_path}: {e}")
        return False

    # Filtra cabeçalhos conhecidos
    header_names = {
        "CNPJ_OU_CPF", "CNPJ_E_CPF", "CNPJS_E_CPFS", "CNPJ", "CPF",
        "DOCUMENTO", "DOCUMENTOS", "CNPJS_CONSULTADOS"
    }
    dados_filtrados = [
        (doc, cert, nome) for doc, cert, nome in linhas_lidas
        if doc.upper() not in header_names
    ]

    if not dados_filtrados:
        logger.warning(
            f"[PLANILHA] A planilha em '{excel_path}' não contém CNPJs para processar. Preencha e inicie novamente."
        )
        return False

    # Inicializa o mapa de rastreamento com chave composta (certificado, cnpj),
    # deduplicando apenas linhas idênticas (mesmo certificado + mesmo CNPJ) com aviso explícito
    mapa_itens: dict[tuple[str, str], ItemExecucao] = {}
    grupos_certificados: dict[str, list[str]] = defaultdict(list)
    duplicados_ignorados: list[str] = []

    for doc, cert, nome in dados_filtrados:
        doc_limpo = doc.strip()
        cert_chave = cert.strip()
        chave = (cert_chave, doc_limpo)
        if chave in mapa_itens:
            duplicados_ignorados.append(f"{doc_limpo} (Cert: {cert_chave or 'Padrão'})")
            continue
        mapa_itens[chave] = ItemExecucao(doc_limpo, cert_chave, nome)
        grupos_certificados[cert_chave].append(doc_limpo)

    if duplicados_ignorados:
        amostra = ", ".join(duplicados_ignorados[:10])
        sufixo_extra = f" ... (+{len(duplicados_ignorados) - 10})" if len(duplicados_ignorados) > 10 else ""
        logger.warning(
            f"[PLANILHA] {len(duplicados_ignorados)} linha(s) duplicada(s) (mesmo CNPJ e mesmo certificado) ignorada(s): {amostra}{sufixo_extra}"
        )

    for cert_chave in grupos_certificados:
        grupos_certificados[cert_chave] = priorizar_proprio_certificado_no_grupo(
            grupos_certificados[cert_chave], cert_chave
        )

    # Consulta uma única vez os certificados instalados no Windows para pré-validação dos grupos
    consulta_certs_ok, certs_instalados = consultar_certificados_instalados_windows()
    if consulta_certs_ok:
        logger.info(
            f"[CERTIFICADOS] Pré-validação ativa: {len(certs_instalados)} certificado(s) localizado(s) em Cert:\\CurrentUser\\My."
        )
    else:
        logger.warning(
            "[CERTIFICADOS] Não foi possível consultar previamente o repositório do Windows; a validação ocorrerá no popup do navegador."
        )

    total_itens = len(mapa_itens)
    total_grupos = len(grupos_certificados)

    logger.info(
        f"[PLANILHA] Planilha carregada com sucesso. Total de CNPJs únicos a processar: {total_itens} "
        f"distribuídos em {total_grupos} grupo(s) de certificado."
    )
    if progress_callback:
        progress_callback(0, total_itens, f"Iniciando automação... (0/{total_itens})")

    limpar_ou_criar_pasta(screenshots_dir)
    logger.info(f"[DIRETÓRIO] Pasta de capturas desta execução: {screenshots_dir}")

    item_counter = [0]

    try:
        # ==================================================================
        # RODADA 1: Execução Principal de todos os grupos de certificado
        # ==================================================================
        for num_grupo, (cert_alvo, lista_cnpjs) in enumerate(grupos_certificados.items(), start=1):
            if stop_event and stop_event.is_set():
                logger.warning("[CONTROLE] Execução interrompida pelo usuário.")
                break

            processar_sessao_certificado(
                cert_alvo=cert_alvo,
                lista_cnpjs=lista_cnpjs,
                mapa_itens=mapa_itens,
                rodada=1,
                num_grupo=num_grupo,
                total_grupos=total_grupos,
                total_itens=total_itens,
                item_global_counter=item_counter,
                screenshots_dir=screenshots_dir,
                hoje_date=hoje_date,
                base_dir=base_dir,
                execucao_dt_str=execucao_dt_str,
                progress_callback=progress_callback,
                stop_event=stop_event,
                certs_instalados=certs_instalados,
                consulta_certs_ok=consulta_certs_ok,
            )

        # ==================================================================
        # RODADA 2: Reprocessamento Automático de CNPJs Pendentes (somente falhas técnicas)
        # ==================================================================
        itens_pendentes = [it for it in mapa_itens.values() if it.status_final in ("FALHA_SISTEMA", "NAO_EXECUTADO")]
        if itens_pendentes and not (stop_event and stop_event.is_set()):
            logger.info("=" * 80)
            logger.info(f"[RODADA 2 - REPROCESSAMENTO AUTOMÁTICO] {len(itens_pendentes)} CNPJ(s) pendente(s).")
            logger.info("[RODADA 2 - REPROCESSAMENTO AUTOMÁTICO] Executando segunda passada para recuperar itens com falha temporária...")
            logger.info("=" * 80)

            grupos_pendentes = defaultdict(list)
            for it in itens_pendentes:
                grupos_pendentes[it.certificado].append(it.cnpj)
            for cert_chave in grupos_pendentes:
                grupos_pendentes[cert_chave] = priorizar_proprio_certificado_no_grupo(
                    grupos_pendentes[cert_chave], cert_chave
                )

            total_grupos_p = len(grupos_pendentes)
            item_counter_r2 = [0]

            for num_grupo, (cert_alvo, lista_p) in enumerate(grupos_pendentes.items(), start=1):
                if stop_event and stop_event.is_set():
                    break

                processar_sessao_certificado(
                    cert_alvo=cert_alvo,
                    lista_cnpjs=lista_p,
                    mapa_itens=mapa_itens,
                    rodada=2,
                    num_grupo=num_grupo,
                    total_grupos=total_grupos_p,
                    total_itens=len(itens_pendentes),
                    item_global_counter=item_counter_r2,
                    screenshots_dir=screenshots_dir,
                    hoje_date=hoje_date,
                    base_dir=base_dir,
                    execucao_dt_str=execucao_dt_str,
                    progress_callback=progress_callback,
                    stop_event=stop_event,
                    certs_instalados=certs_instalados,
                    consulta_certs_ok=consulta_certs_ok,
                )

    finally:
        # Garante o fechamento definitivo de qualquer processo restante do Chrome
        matar_processos_chrome_automacao()
        # Gera o Relatório de Execução consolidado com histórico e a Planilha de Pendentes sempre!
        salvar_relatorio_execucao(base_dir, execucao_dt_str, list(mapa_itens.values()))
        salvar_planilha_pendentes(base_dir, list(mapa_itens.values()))

    itens_sucesso = sum(1 for it in mapa_itens.values() if it.status_final == "SUCESSO")
    itens_negocio = sum(1 for it in mapa_itens.values() if it.status_final in STATUS_NEGOCIO_NAO_TECNICO)
    itens_2fa = sum(1 for it in mapa_itens.values() if it.status_final == "EXIGE_2FA")
    itens_falha_tecnica = sum(1 for it in mapa_itens.values() if it.status_final in ("FALHA_SISTEMA", "NAO_EXECUTADO"))
    if itens_falha_tecnica == 0 and itens_2fa == 0 and itens_negocio == 0:
        logger.info(f"[RESUMO] Automação finalizada com sucesso total: {itens_sucesso}/{total_itens} CNPJ(s) processados com êxito.")
        return True
    else:
        logger.warning(
            f"[RESUMO] Automação finalizada: {itens_sucesso} sucesso(s), "
            f"{itens_negocio} validação(ões) de negócio (sem procuração/CNPJ inválido/certificado ausente ou expirado), "
            f"{itens_2fa} bloqueado(s) por 2FA, "
            f"{itens_falha_tecnica} falha(s) técnica(s)/pendente(s) de {total_itens} CNPJ(s)."
        )
        return itens_falha_tecnica == 0 and itens_2fa == 0




if __name__ == "__main__":
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s - %(message)s",
        datefmt="%d/%m/%Y %H:%M:%S"
    )
    executar_robo_hibrido()

