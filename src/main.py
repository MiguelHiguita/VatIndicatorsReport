import os
import sys
import json
import tkinter
import getpass
import logging
from pathlib import Path
from dotenv import load_dotenv
from datetime import datetime
from tkinter import simpledialog

# ---CONFIGURACIONES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

if sys.stdout is not None and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

INGRESAR_FECHA = True
DOWNLOAD_SAP_REPORTS = True
MERGE_FILES = True
GENERATE_TEMP_FILES = True
SEND_MAILS = True
FECHA_INICIAL = None
FECHA_FINAL = None

LOGGER_NAME = "Automatización informe de indicadores IVA"
REQUIRED_CREDENTIALS = ("SAP",)
SAP_SCRIPTING_TIMEOUT = 120
SAP_EXPORT_WINDOW_TIMEOUT = 120
FILE_UNLOCK_TIMEOUT = 60
OUTLOOK_TIMEOUT = 60

# ---RUTAS-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

BASE_FOLDER_PATH = Path(__file__).resolve().parent.parent
load_dotenv(BASE_FOLDER_PATH / ".env")
SOCIETIES = os.getenv("SAP_COMPANY_CODES", "1000;2000;3000").split(";")
LOGS_FOLDER_PATH = str(BASE_FOLDER_PATH / "logs")
INPUT_FOLDER_PATH = str(BASE_FOLDER_PATH / "input")
MAPPING_FOLDER_PATH = str(BASE_FOLDER_PATH / "mapping")
MAIL_MASTER_PATH = str(BASE_FOLDER_PATH / "mail_master" / "Maestra correos.xlsx")
OUTPUT_FOLDER_PATH = str(BASE_FOLDER_PATH / "output")
TEMP_FOLDER_PATH = str(BASE_FOLDER_PATH / "temp")
RESULT_FILE_PATH = os.path.join(OUTPUT_FOLDER_PATH, 'Resultado.xlsx')
LOCAL_DATA_PATH = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local") / "ReportBot"

BOTS_LOCK_PATH = Path(os.getenv("BOTS_LOCK_PATH", str(BASE_FOLDER_PATH / "orquestador.lock")))

# ---CLASES/FUNCIONES--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

class TimelineFormatter(logging.Formatter):
    '''
    Formato del log de información: incluye advertencias y errores en una sola línea (sin traceback) para que ese log
    muestre la línea de tiempo completa de la ejecución; el traceback completo queda en el log de errores.
    '''
    def format(self, record):
        exc_info, exc_text, stack_info = record.exc_info, record.exc_text, record.stack_info
        record.exc_info, record.exc_text, record.stack_info = None, None, None
        try:
            text = " ".join(line.strip() for line in super().format(record).splitlines() if line.strip())
        finally:
            record.exc_info, record.exc_text, record.stack_info = exc_info, exc_text, stack_info
        if exc_info and exc_info[0] is not None:
            text += " (traceback en log_errores)"
        return text

class ResilientFileHandler(logging.FileHandler):
    '''
    FileHandler para la carpeta de red: si falla la escritura (p. ej. se cae la conexión en una ejecución larga), reabre
    el archivo y reintenta; si vuelve a fallar, escribe la línea en el log local de respaldo y no vuelve a intentar con
    la red durante RETRY_SECONDS (para no frenar el bot esperando timeouts de red). Nunca deja que un error del log
    detenga el bot.
    '''
    RETRY_SECONDS = 60

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.retry_after = 0
        self.fallback_lines = 0
        self.fallback_path = LOCAL_DATA_PATH / "logs_respaldo" / LOGGER_NAME / os.path.basename(self.baseFilename)

    def emit(self, record):
        import time
        if time.monotonic() < self.retry_after:
            self.write_fallback(record)
            return
        try:
            super().emit(record)
        except Exception:
            self.handleError(record)

    def handleError(self, record):
        import time
        try:
            if self.stream is not None:
                try:
                    self.stream.close()
                except Exception:
                    pass
            self.stream = None
            self.stream = self._open()
            self.stream.write(self.format(record) + self.terminator)
            self.stream.flush()
        except Exception:
            self.stream = None
            self.retry_after = time.monotonic() + self.RETRY_SECONDS
            self.write_fallback(record)

    def write_fallback(self, record):
        try:
            self.fallback_path.parent.mkdir(parents=True, exist_ok=True)
            with open(self.fallback_path, "a", encoding="utf-8") as file:
                file.write(self.format(record) + self.terminator)
            self.fallback_lines += 1
        except Exception:
            pass

class LevelCounter(logging.Handler):
    '''
    Cuenta las advertencias y errores registrados durante la ejecución para el resumen final.
    '''
    def __init__(self):
        super().__init__(level=logging.WARNING)
        self.counts = {}
    def emit(self, record):
        self.counts[record.levelname] = self.counts.get(record.levelname, 0) + 1

class UserFilter(logging.Filter):
    def __init__(self):
        super().__init__()
        try:
            self.username = getpass.getuser()
        except Exception:
            self.username = os.environ.get("USERNAME", "system")

    def filter(self, record):
        record.username = self.username
        return True

class Interface(simpledialog.Dialog):
    '''
    Formulario con calendario para seleccionar el rango de fechas de los informes (se muestra cuando INGRESAR_FECHA = True).
    Propone por defecto el rango predeterminado (primer día del mes a hoy) y no permite una fecha inicial posterior a la final.
    '''
    def __init__(self, parent, start_date=None, end_date=None):
        self.default_start_date = start_date
        self.default_end_date = end_date
        self.start_date = None
        self.end_date = None
        simpledialog.Dialog.__init__(self, parent, "Seleccione un rango de fechas")

    def body(self, master):
        from tkinter import ttk
        from tkcalendar import DateEntry
        style = ttk.Style()
        style.configure("TLabel", font=("Segoe UI", 11))
        style.configure("TButton", font=("Segoe UI", 11, "bold"))
        style.configure("TLabelframe.Label", font=("Segoe UI", 12, "bold"))
        master.configure(padx=15, pady=15, bg="#b1c2ff")
        dates_frame = ttk.LabelFrame(master, text='Rango de fechas', padding=(10, 5))
        dates_frame.grid(row=0, column=0, columnspan=2, padx=10, pady=10, sticky='nsew')
        ttk.Label(dates_frame, text='Fecha inicial:').grid(row=0, column=0, padx=5, pady=5, sticky='w')
        self.start_date_input = DateEntry(dates_frame, date_pattern='dd/mm/yyyy')
        self.start_date_input.grid(row=0, column=1, padx=10, pady=5, sticky="w")
        ttk.Label(dates_frame, text='Fecha final:').grid(row=1, column=0, padx=5, pady=5, sticky='w')
        self.end_date_input = DateEntry(dates_frame, date_pattern='dd/mm/yyyy')
        self.end_date_input.grid(row=1, column=1, padx=10, pady=5, sticky="w")
        if self.default_start_date is not None:
            self.start_date_input.set_date(self.default_start_date)
        if self.default_end_date is not None:
            self.end_date_input.set_date(self.default_end_date)
        return self.start_date_input

    def validate(self):
        from tkinter import messagebox
        if self.start_date_input.get_date() > self.end_date_input.get_date():
            messagebox.showwarning("Rango de fechas inválido", "La fecha inicial no puede ser posterior a la fecha final.", parent=self)
            return False
        return True

    def apply(self):
        self.start_date = datetime.combine(self.start_date_input.get_date(), datetime.min.time())
        self.end_date = datetime.combine(self.end_date_input.get_date(), datetime.min.time())

def clean_old_logs(logs_path, days=30):
    '''
    Limpia los archivos de las carpetas "execution_info" y "execution_errors" que tienen mas de 30 días
    '''
    now = datetime.now()
    for subfolder in ("execution_info", "execution_errors"):
        folder = os.path.join(logs_path, subfolder)
        if not os.path.isdir(folder):
            continue
        for filename in os.listdir(folder):
            filepath = os.path.join(folder, filename)
            if not os.path.isfile(filepath):
                continue
            try:
                modified_time = datetime.fromtimestamp(os.path.getmtime(filepath))
                age_days = (now - modified_time).days
                if age_days > days:
                    os.remove(filepath)
            except OSError:
                continue

def setup_logging(logs_path, name="app"):
    '''
    Configuración del logger
        -Crea los directorios donde se guardarán los logs
        -Limpia logs que tengan más de 30 días en la carpeta
        -log_info: línea de tiempo completa de la ejecución (todos los niveles, errores en una línea)
        -log_errores: solo errores, con traceback completo (solo se crea si hay errores)
        -Aplica formato personalizado a los logs con información útil
        -Configura todos los logs para también aparecer en la consola
        -Cuenta advertencias y errores para el resumen final
        -Si falla la escritura en la carpeta de red, reintenta y usa un log local de respaldo (ResilientFileHandler)
    '''
    logging.raiseExceptions = False
    LOG_DIR_INFO = os.path.join(logs_path, "execution_info")
    LOG_DIR_ERROR = os.path.join(logs_path, "execution_errors")
    os.makedirs(LOG_DIR_INFO, exist_ok=True)
    os.makedirs(LOG_DIR_ERROR, exist_ok=True)
    clean_old_logs(logs_path, days=30)
    timestamp = datetime.now().strftime("%d_%m_%Y_%H_%M_%S")
    logger = logging.getLogger(name)
    logger.propagate = False
    logger.setLevel(logging.INFO)
    if logger.hasHandlers():
        logger.handlers.clear()
    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)-8s | USER = %(username)s | SYS = %(name)s | MOD = %(module)s | FUNC = %(funcName)s | LN = %(lineno)d | MSG = %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    )
    user_filter = UserFilter()
    info_handler = ResilientFileHandler(
        os.path.join(LOG_DIR_INFO, f"log_info_{timestamp}.log"),
        encoding="utf-8"
    )
    info_handler.setLevel(logging.INFO)
    info_handler.setFormatter(TimelineFormatter(formatter._fmt, datefmt=formatter.datefmt))
    info_handler.addFilter(user_filter)
    error_handler = ResilientFileHandler(
        os.path.join(LOG_DIR_ERROR, f"log_errores_{timestamp}.log"),
        encoding="utf-8",
        delay=True
    )
    error_handler.setLevel(logging.ERROR)
    error_handler.setFormatter(formatter)
    error_handler.addFilter(user_filter)
    logger.addHandler(info_handler)
    logger.addHandler(error_handler)
    logger.addHandler(LevelCounter())
    if sys.stdout is not None:
        console_handler = logging.StreamHandler(sys.stdout)
        console_handler.setLevel(logging.INFO)
        console_handler.setFormatter(formatter)
        console_handler.addFilter(user_filter)
        logger.addHandler(console_handler)
    return logger

def init_logger():
    '''
    Inicializa el logger global, en caso de error al configurar el logger, usa la configuración basica o de respaldo
    '''
    global logger
    try:
        logger = setup_logging(LOGS_FOLDER_PATH, name=LOGGER_NAME)
    except Exception as e:
        print(f"Ocurrió un error al inicializar el logger: {e}")
        fallback_path = LOCAL_DATA_PATH / "logs_respaldo" / LOGGER_NAME
        try:
            logger = setup_logging(fallback_path, name=LOGGER_NAME)
            logger.warning(f"No fue posible escribir los logs en '{LOGS_FOLDER_PATH}' ({e}); se usan los logs de respaldo en: {fallback_path}")
        except Exception as e_respaldo:
            logging.basicConfig(level=logging.INFO)
            logger = logging.getLogger("fallback")
            logger.warning(f"Usando logger de respaldo (consola únicamente): {e} | {e_respaldo}")
    def log_uncaught_exception(exc_type, exc_value, exc_traceback):
        logger.critical("Excepción no controlada: la ejecución terminó de forma inesperada.", exc_info=(exc_type, exc_value, exc_traceback))
    sys.excepthook = log_uncaught_exception
    return logger

def process_alive(pid, started_at=None):
    '''
    True si el proceso `pid` de este PC sigue vivo (y no es otro proceso que reutilizó el mismo PID después de
    `started_at`). Ante cualquier duda retorna True, para no liberar un lock que sí está en uso.
    '''
    import ctypes
    from ctypes import wintypes
    try:
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        handle = kernel32.OpenProcess(0x1000, False, int(pid))
        if not handle:
            return ctypes.get_last_error() != 87
        try:
            exit_code = wintypes.DWORD()
            if kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)) and exit_code.value != 259:
                return False
            times = [wintypes.FILETIME() for _ in range(4)]
            if started_at and kernel32.GetProcessTimes(handle, *[ctypes.byref(t) for t in times]):
                created = ((times[0].dwHighDateTime << 32) + times[0].dwLowDateTime) / 1e7 - 11644473600
                if created > float(started_at) + 5:
                    return False
            return True
        finally:
            kernel32.CloseHandle(handle)
    except Exception:
        return True

def acquire_bots_lock():
    '''
    Evita que este bot corra al mismo tiempo que una orden del orquestador u otro bot ejecutado a mano (comparten Chrome,
    SAP y Outlook): toma el mismo lock del orquestador. Si lo lanzó el orquestador (variable ORQUESTADOR_EN_EJECUCION)
    no hace nada, porque el orquestador ya tiene el lock. Un lock de este equipo creado antes del último arranque de
    Windows o cuyo proceso ya no existe se aparta y se descarta. Retorna False si otra ejecución tiene el lock; si no se
    puede acceder a la carpeta del orquestador deja una advertencia y continúa.
    '''
    import json
    import time
    import ctypes
    import getpass
    import platform
    from datetime import datetime
    if os.environ.get("ORQUESTADOR_EN_EJECUCION"):
        return True
    info = {"equipo": platform.node(), "usuario": getpass.getuser(), "pid": os.getpid(), "inicio": datetime.now().isoformat(timespec="seconds"), "inicio_ts": time.time(), "origen": f"manual: {LOGGER_NAME}"}
    try:
        for _ in range(2):
            try:
                fd = os.open(BOTS_LOCK_PATH, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                with os.fdopen(fd, "w", encoding="utf-8") as file:
                    json.dump(info, file)
                return True
            except FileExistsError:
                try:
                    text = BOTS_LOCK_PATH.read_text(encoding="utf-8-sig")
                except FileNotFoundError:
                    continue
                try:
                    holder = json.loads(text)
                except json.JSONDecodeError:
                    holder = {}
                stale = False
                if holder.get("equipo") == platform.node():
                    try:
                        ctypes.windll.kernel32.GetTickCount64.restype = ctypes.c_ulonglong
                        boot_time = time.time() - ctypes.windll.kernel32.GetTickCount64() / 1000
                    except Exception:
                        boot_time = None
                    started_at = holder.get("inicio_ts")
                    if boot_time and (not isinstance(started_at, (int, float)) or started_at < boot_time):
                        stale = True
                    elif holder.get("pid"):
                        stale = not process_alive(holder["pid"], started_at)
                if not stale:
                    logger.error(f"Hay otra ejecución en curso (orquestador u otro bot): {holder or 'sin datos'}. No se ejecuta este bot para no chocar en Chrome, SAP u Outlook. Si no hay nada corriendo, borra el archivo {BOTS_LOCK_PATH}.")
                    return False
                aside_path = BOTS_LOCK_PATH.with_name(f"orquestador.lock.abandonado_{os.getpid()}")
                try:
                    os.replace(BOTS_LOCK_PATH, aside_path)
                except FileNotFoundError:
                    continue
                if aside_path.read_text(encoding="utf-8-sig") != text:
                    try:
                        os.rename(aside_path, BOTS_LOCK_PATH)
                    except OSError:
                        pass
                    logger.error("Otra ejecución tomó el lock en este momento; no se ejecuta este bot.")
                    return False
                logger.warning(f"Lock de bots abandonado descartado: {text}")
                aside_path.unlink(missing_ok=True)
    except OSError as e:
        logger.warning(f"No fue posible verificar el lock de bots en {BOTS_LOCK_PATH} ({e}); se continúa sin él.")
        return True
    return False

def release_bots_lock():
    '''
    Libera el lock de bots solo si lo tomó este proceso (ejecución manual).
    '''
    import json
    if os.environ.get("ORQUESTADOR_EN_EJECUCION"):
        return
    try:
        if json.loads(BOTS_LOCK_PATH.read_text(encoding="utf-8-sig")).get("pid") == os.getpid():
            BOTS_LOCK_PATH.unlink(missing_ok=True)
    except Exception:
        pass

def start_execution():
    '''
    Registra y devuelve la hora a la que inicia el flujo
    '''
    import platform
    start_date = datetime.now()
    logger.info(f"Inicio de la ejecución: {start_date.strftime('%d/%m/%Y %I:%M %p')}")
    logger.info(f"Script: {Path(__file__).resolve()} | Equipo: {platform.node()} | Python {platform.python_version()} | PID {os.getpid()}")
    flags = ', '.join(f'{name}={value}' for name, value in globals().items() if name.isupper() and isinstance(value, bool))
    if flags:
        logger.info(f"Configuración: {flags}")
    return start_date

def end_execution(start, exit_code=None):
    '''
    Registra la hora a la que finaliza el flujo, su duración total y el resumen de la ejecución
    (resultado de cada paso, advertencias, errores y resultado final).
    '''
    try:
        end = datetime.now()
        logger.info(f"Fin de ejecución: {end.strftime('%d/%m/%Y %I:%M %p')}")
        if start is not None:
            duration = end - start
            h, r = divmod(duration.total_seconds(), 3600)
            m, s = divmod(r, 60)
            logger.info(f"Duración total: {int(h):02}:{int(m):02}:{int(s):02}")
        logger.info("---------- RESUMEN DE LA EJECUCIÓN ----------")
        for step_name, status, elapsed in execution_steps:
            logger.info(f"{step_name} | {status} | {elapsed}")
        for handler in logger.handlers:
            if isinstance(handler, ResilientFileHandler) and handler.fallback_lines:
                logger.warning(f"{handler.fallback_lines} línea(s) de este log no se pudieron escribir en la carpeta de red y quedaron en el respaldo local: {handler.fallback_path}")
        counter = next((handler for handler in logger.handlers if isinstance(handler, LevelCounter)), None)
        counts = counter.counts if counter is not None else {}
        warnings = counts.get("WARNING", 0)
        errors = counts.get("ERROR", 0) + counts.get("CRITICAL", 0)
        if exit_code == 0 and errors == 0:
            logger.info(f"RESULTADO: EXITOSA | exit code {exit_code} | líneas WARNING: {warnings} | líneas ERROR: {errors}")
        elif exit_code == 0:
            logger.error(f"RESULTADO: COMPLETADA CON ERRORES | exit code {exit_code} | líneas WARNING: {warnings} | líneas ERROR: {errors}")
        else:
            logger.error(f"RESULTADO: FALLIDA | exit code {exit_code} | líneas WARNING: {warnings} | líneas ERROR: {errors}")
    except Exception as e:
        logger.error(f"Ocurrió un error al registrar la hora de finalización de la ejecución del script:\n\n {str(e)} \n\n", exc_info=True)

def format_elapsed(seconds):
    m, s = divmod(int(seconds), 60)
    return f"{m // 60:02}:{m % 60:02}:{s:02}"

def log_step(step_name):
    '''
    Decorador para los pasos del flujo principal: registra inicio, fin, duración y resultado (OK / FALLÓ) de cada paso
    y lo agrega al resumen de la ejecución. Un paso FALLA si retorna False / None o si lanza una excepción.
    '''
    import time
    import functools
    def decorator(func):
        @functools.wraps(func)
        def wrapper(*args, **kwargs):
            logger.info(f"========== INICIO PASO: {step_name} ==========", stacklevel=2)
            begin = time.monotonic()
            status = "FALLÓ"
            try:
                result = func(*args, **kwargs)
                status = "OK" if result is not None and result is not False else "FALLÓ"
                return result
            except Exception as e:
                status = f"FALLÓ ({type(e).__name__}: {e})"
                raise
            finally:
                elapsed = format_elapsed(time.monotonic() - begin)
                execution_steps.append((step_name, status, elapsed))
                if status == "OK":
                    logger.info(f"========== FIN PASO: {step_name} | {status} | {elapsed} ==========", stacklevel=2)
                else:
                    logger.error(f"========== FIN PASO: {step_name} | {status} | {elapsed} ==========", stacklevel=2)
        return wrapper
    return decorator

def skip_step(step_name, reason, is_error=False):
    '''
    Registra en el log y en el resumen un paso que no se ejecutó: OMITIDO si su bandera está desactivada,
    NO EJECUTADO (error) si estaba activo pero le faltó un insumo.
    '''
    if is_error:
        execution_steps.append((step_name, f"NO EJECUTADO ({reason})", "-"))
        logger.error(f"========== PASO NO EJECUTADO: {step_name} | {reason} ==========", stacklevel=2)
    else:
        execution_steps.append((step_name, f"OMITIDO ({reason})", "-"))
        logger.info(f"========== PASO OMITIDO: {step_name} | {reason} ==========", stacklevel=2)

@log_step("Carga de credenciales")
def load_credentials():
    '''
    Obtiene las credenciales desde variables de entorno y levanta un error si llega a faltar alguna credencial.
    '''
    faltantes = [
        f"{sistema}_{campo}"
        for sistema in REQUIRED_CREDENTIALS
        for campo in ("USER", "PASSWORD")
        if not os.getenv(f"{sistema}_{campo}")
    ]
    if faltantes:
        raise KeyError(f"Faltan variables de entorno: {', '.join(faltantes)}")
    return {sistema: {campo: os.getenv(f"{sistema}_{campo}") for campo in ("USER", "PASSWORD")} for sistema in REQUIRED_CREDENTIALS}

def get_credential(system, field):
    if config is None:
        raise RuntimeError("Las credenciales no han sido cargadas.")
    return config[system][field]

@log_step("Selección de fechas")
def get_dates():
    '''
    Retorna (fecha_inicial, fecha_final) de los informes. Con INGRESAR_FECHA = True muestra el calendario para elegir un
    rango personalizado; con False usa el rango predeterminado: desde el primer día del mes hasta hoy.
    Si se recibe FECHA_INICIAL y/o FECHA_FINAL (argumentos --fecha-inicial / --fecha-final) usa ese rango sin mostrar
    el calendario. Retorna None si se cierra o cancela el formulario.
    '''
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    first_day = today.replace(day=1)
    if FECHA_INICIAL or FECHA_FINAL:
        start_date = datetime.strptime(FECHA_INICIAL, "%d/%m/%Y") if FECHA_INICIAL else first_day
        end_date = datetime.strptime(FECHA_FINAL, "%d/%m/%Y") if FECHA_FINAL else today
        if start_date > end_date:
            logger.error(f"Rango de fechas inválido recibido por argumentos: {start_date.strftime('%d/%m/%Y')} a {end_date.strftime('%d/%m/%Y')}")
            return None
        logger.info(f"Rango de fechas recibido por argumentos: {start_date.strftime('%d/%m/%Y')} a {end_date.strftime('%d/%m/%Y')}")
        return start_date, end_date
    if not INGRESAR_FECHA:
        logger.info(f"Rango de fechas predeterminado: {first_day.strftime('%d/%m/%Y')} a {today.strftime('%d/%m/%Y')}")
        return first_day, today
    root = tkinter.Tk()
    root.withdraw()
    try:
        data = Interface(root, first_day, today)
    finally:
        root.destroy()
    if data.start_date is None or data.end_date is None:
        logger.warning("Se cerró el formulario de fechas sin confirmar; no se ejecuta nada.")
        return None
    logger.info(f"Rango de fechas seleccionado en el calendario: {data.start_date.strftime('%d/%m/%Y')} a {data.end_date.strftime('%d/%m/%Y')}")
    return data.start_date, data.end_date

def apply_arguments():
    '''
    Permite sobrescribir las configuraciones desde la línea de comandos, como lo hace el orquestador de bots
    (p. ej. --no-ingresar-fecha, --no-enviar-correo o --fecha-inicial 01/09/2026 --fecha-final 30/09/2026).
    Sin argumentos se usan los valores definidos en CONFIGURACIONES.
    '''
    import argparse
    parser = argparse.ArgumentParser()
    for name in ("INGRESAR_FECHA", "DOWNLOAD_SAP_REPORTS", "MERGE_FILES", "GENERATE_TEMP_FILES", "SEND_MAILS"):
        parser.add_argument(f"--{name.lower().replace('_', '-')}", dest=name, action=argparse.BooleanOptionalAction, default=globals()[name])
    parser.add_argument("--fecha-inicial", dest="FECHA_INICIAL", default=FECHA_INICIAL, help="dd/mm/aaaa")
    parser.add_argument("--fecha-final", dest="FECHA_FINAL", default=FECHA_FINAL, help="dd/mm/aaaa")
    globals().update(vars(parser.parse_args()))

def stablish_sap_connection():
    import time
    import win32com.client
    logger.info("Iniciando conexión con SAP...")
    SAP_LOGON_PATH = r"C:\Program Files\SAP\FrontEnd\SAPGUI\saplogon.exe"
    CONNECTION_NAMES = [name.strip() for name in os.getenv("SAP_CONNECTION_NAMES", "SAP-PRD").split(";")]
    os.startfile(SAP_LOGON_PATH)
    app = None
    deadline = time.monotonic() + SAP_SCRIPTING_TIMEOUT
    while app is None:
        try:
            sapgui = win32com.client.GetObject("SAPGUI")
            app = sapgui.GetScriptingEngine
        except Exception as e:
            if time.monotonic() >= deadline:
                raise TimeoutError(f"SAP GUI Scripting no estuvo disponible en {SAP_SCRIPTING_TIMEOUT}s (¿SAP Logon abrió? ¿scripting habilitado?).") from e
            time.sleep(1)
    connection = None
    for name in CONNECTION_NAMES:
        try:
            connection = app.OpenConnection(name, True)
            if connection is not None:
                logger.info(f"Conexión establecida correctamente con: {name}.")
                break
        except Exception as e:
            logger.warning(f"No fue posible conectar con {name}: {e}")
    if connection is None:
        raise ConnectionError(f"No fue posible conectar con ninguna entrada de SAP Logon: {CONNECTION_NAMES}")
    return connection.Children(0)

def sap_status(session):
    '''
    Retorna la ventana activa y la barra de estado de SAP (tipo y mensaje) para dejar en el log el punto exacto donde quedó SAP.
    '''
    try:
        sbar = session.findById("wnd[0]/sbar")
        return f"ventana activa='{session.ActiveWindow.Text}' | barra de estado [{sbar.MessageType or '-'}]: '{sbar.Text}'"
    except Exception as e:
        return f"no fue posible leer el estado de SAP ({e})"

def verify_sap_login(session):
    '''
    Confirma el inicio de sesión en SAP: si SAP responde con error (clave incorrecta, usuario bloqueado...) lanza el error
    con el mensaje de SAP. Si aparece el aviso de inicio de sesión múltiple, continúa con una sesión nueva sin cerrar las
    demás (el usuario lo usan varias personas en otros equipos); cualquier otra ventana emergente la deja en el log.
    '''
    sbar = session.findById("wnd[0]/sbar")
    if sbar.MessageType in ("E", "A"):
        raise PermissionError(f"SAP rechazó el inicio de sesión: [{sbar.MessageType}] {sbar.Text}")
    try:
        popup = session.findById("wnd[1]", False)
        if popup is not None:
            multi_logon = session.findById("wnd[1]/usr/radMULTI_LOGON_OPT2", False)
            if multi_logon is not None:
                logger.info("SAP avisó que el usuario ya tiene otras sesiones abiertas (inicio de sesión múltiple); se continúa con una sesión nueva sin cerrar las demás.")
                multi_logon.Select()
                session.findById("wnd[1]").sendVKey(0)
            else:
                logger.warning(f"SAP mostró una ventana emergente después del inicio de sesión: '{popup.Text}'")
        info = session.Info
        if info.User:
            logger.info(f"Sesión SAP iniciada | usuario {info.User} | sistema {info.SystemName} | mandante {info.Client}")
        else:
            logger.warning(f"No se pudo confirmar el inicio de sesión en SAP | {sap_status(session)}")
    except Exception as e:
        logger.warning(f"No fue posible leer la información de la sesión SAP: {e}")

def open_sap_session():
    '''
    Abre SAP Logon, inicia sesión con el usuario del bot y confirma el ingreso. Si el inicio de sesión falla,
    deja el estado de SAP en el log, cierra la conexión abierta y lanza el error.
    '''
    session = stablish_sap_connection()
    try:
        logger.info("Iniciando sesión en SAP...")
        session.findById("wnd[0]").Maximize()
        session.findById("wnd[0]/usr/txtRSYST-BNAME").Text = get_credential('SAP', 'USER')
        session.findById("wnd[0]/usr/pwdRSYST-BCODE").Text = get_credential('SAP', 'PASSWORD')
        session.findById("wnd[0]").SendVKey(0)
        verify_sap_login(session)
    except Exception:
        logger.error(f"Estado de SAP al fallar el inicio de sesión: {sap_status(session)}")
        close_sap_session(session)
        raise
    return session

def close_sap_session(session):
    '''
    Cierra la sesión de SAP (/nex) sin detener el flujo si SAP ya no responde.
    '''
    if session is None:
        return
    try:
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/nex"
        session.findById("wnd[0]").sendVKey(0)
        logger.info("Sesión de SAP cerrada.")
    except Exception as e:
        logger.warning(f"No fue posible cerrar la sesión de SAP: {e}")

def clean_folder(folder_path):
    '''
    Crea la carpeta de la ruta proporcionada si no existe, si detecta archivos en la carpeta los elimina todos.
    '''
    try:
        os.makedirs(folder_path, exist_ok=True)
        files = [file for file in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, file))]
        if files:
            logger.info(f"Limpiando carpeta {folder_path}: {len(files)} archivo(s) anterior(es) {files}")
            for file in files:
                try:
                    os.remove(os.path.join(folder_path, file))
                except OSError as e:
                    logger.warning(f"No se pudo eliminar '{file}' (¿está abierto?): {e}")
        else:
            logger.info(f"La carpeta {folder_path} ya estaba vacía.")
    except Exception as e:
        logger.error(f"Ocurrió un error al limpiar la carpeta {folder_path}:\n\n {str(e)} \n\n", exc_info=True)

def get_window_by_title(window_title, exact_match=False, print_available_windows=True):
    import win32gui, win32con
    found_windows = []
    total_windows = []
    def enum_windows(window, _):
        title = win32gui.GetWindowText(window)
        total_windows.append((window, title))
        if exact_match:
            if title == window_title:
                found_windows.append((window, title))
        else:
            if window_title.lower() in title.lower():
                found_windows.append((window, title))
    win32gui.EnumWindows(enum_windows, None)
    if found_windows:
        print("Found windows:")
        for _, title in found_windows:
            print(f"{title}")
        window_handler = found_windows[0][0]
        title_text = found_windows[0][1]
        try:
            win32gui.ShowWindow(window_handler, win32con.SW_RESTORE)
            win32gui.MoveWindow(window_handler, 0, 0, 500, 500, True)
            win32gui.ShowWindow(window_handler, win32con.SW_MAXIMIZE)
        except Exception as e:
            logger.warning(f"No se pudo maximizar la ventana '{title_text}': {e}")
        return window_handler, title_text
    print(f"No window found with title: {window_title}")
    if print_available_windows:
        try:
            print("\nAvailable windows:")
            for _, title in total_windows:
                print(f"- {title}")
        except UnicodeEncodeError:
            print("Some window titles contain special characters")
    return None

def wait_for_window(window_title, timeout, exact_match=False):
    import time
    deadline = time.monotonic() + timeout
    while True:
        found = get_window_by_title(window_title, exact_match=exact_match, print_available_windows=False)
        if found:
            return found
        if time.monotonic() >= deadline:
            return None
        print("la ventana aún no ha sido encontrada, reintentando...")
        time.sleep(1)

def wait_for_file_unlocked(file_path, timeout=FILE_UNLOCK_TIMEOUT, poll_interval=1):
    import time
    '''
    Espera a que otro proceso (p. ej. Excel) libere el archivo. Retorna True si quedó disponible.
    '''
    deadline = time.monotonic() + timeout
    while True:
        try:
            with open(file_path, "r+b"):
                return True
        except FileNotFoundError:
            pass
        except PermissionError:
            pass
        if time.monotonic() >= deadline:
            return False
        time.sleep(poll_interval)

def remove_file(file_path):
    '''
    Elimina la exportación anterior antes de exportar de nuevo, para que la validación posterior confirme que el archivo
    es de esta ejecución. Lanza un error claro si el archivo está abierto.
    '''
    try:
        os.remove(file_path)
        logger.info(f"Se eliminó la exportación anterior: {file_path}")
    except FileNotFoundError:
        pass
    except PermissionError as e:
        raise PermissionError(f"No se pudo reemplazar '{file_path}'. ¿Está abierto en Excel? Ciérrelo y vuelva a ejecutar.") from e

def wait_for_export(file_path):
    '''
    Espera la ventana de Excel que abre SAP al exportar (con límite de tiempo) y la cierra, confirma que el archivo exista
    y espera a que Excel lo libere. Lanza un error claro si SAP no generó el archivo.
    '''
    import win32gui, win32con
    window_name = os.path.splitext(os.path.basename(file_path))[0]
    found = wait_for_window(window_name, timeout=SAP_EXPORT_WINDOW_TIMEOUT)
    if found:
        handler, _ = found
        try:
            win32gui.PostMessage(handler, win32con.WM_CLOSE, 0, 0)
            logger.info("Informe cerrado exitosamente.")
        except Exception as e:
            logger.warning(f"No fue posible cerrar la ventana del informe descargado: {e}")
    else:
        logger.warning(f"No apareció la ventana de Excel del informe en {SAP_EXPORT_WINDOW_TIMEOUT}s; se continúa si el archivo existe.")
    if not os.path.isfile(file_path):
        raise FileNotFoundError(f"SAP no generó el archivo esperado: {file_path}")
    if not wait_for_file_unlocked(file_path):
        raise PermissionError(f"El archivo sigue bloqueado por otro proceso después de {FILE_UNLOCK_TIMEOUT}s: {file_path}")
    logger.info(f"Informe guardado: {file_path} ({os.path.getsize(file_path) / 1024:.0f} KB)")

def download_S_ALR(session, folder_path, start_date, end_date):
    first_day_month = start_date.strftime("%d.%m.%Y")
    current_day = end_date.strftime("%d.%m.%Y")
    societies = SOCIETIES
    try:
        logger.info(f"Iniciando descarga de los informes de la S_ALR | {first_day_month} a {current_day}")
        for society in societies:
            logger.info(f"Descargando sociedad {society}")
            final_path = os.path.join(folder_path, f"export_S_ALR_{society}.xlsx")
            remove_file(final_path)
            session.findById("wnd[0]").Maximize()
            session.findById("wnd[0]/tbar[0]/okcd").Text = "/nS_ALR_87012357"
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]/tbar[1]/btn[17]").Press()
            session.findById("wnd[1]/usr/txtV-LOW").Text = "/REPIVABOT"
            session.findById("wnd[1]/tbar[0]/btn[8]").Press()
            session.findById("wnd[0]/usr/ctxtBR_BUKRS-LOW").text = society
            session.findById("wnd[0]/usr/ctxtBR_BUDAT-LOW").text = first_day_month
            session.findById("wnd[0]/usr/ctxtBR_BUDAT-HIGH").text = current_day
            session.findById("wnd[0]/tbar[1]/btn[8]").Press()
            try:
                session.findById("wnd[0]").sendVKey(43)
            except Exception:
                logger.warning(f"No se encontraron registros para la sociedad: {society}, continuando... | {sap_status(session)}")
                continue
            session.findById("wnd[1]/usr/ssubSUB_CONFIGURATION:SAPLSALV_GUI_CUL_EXPORT_AS:0512/txtGS_EXPORT-FILE_NAME").text = f"export_S_ALR_{society}"
            session.findById("wnd[1]/tbar[0]/btn[20]").Press()
            session.findById("wnd[1]/usr/ctxtDY_PATH").Text = folder_path
            session.findById("wnd[1]/tbar[0]/btn[11]").Press()
            wait_for_export(final_path)
            logger.info(f"Informe de la sociedad {society} descargado.")
        logger.info("Informes de la S_ALR descargados exitosamente...")
        return session
    except Exception as e:
        raise RuntimeError(f"Ocurrió un error al descargar los informes de la S_ALR: {e}") from e

def download_FB03(session, documents, folder_path, start_date):
    import pyperclip
    final_path = os.path.join(folder_path, "export_FB03.xlsx")
    try:
        logger.info(f"Iniciando descarga del informe de la FB03 | ejercicio {start_date.year}")
        remove_file(final_path)
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/nFB03"
        session.findById("wnd[0]").SendVKey(0)
        session.findById("wnd[0]/tbar[1]/btn[20]").Press()
        session.findById("wnd[0]/usr/btn%_BR_BUKRS_%_APP_%-VALU_PUSH").Press()
        session.findById("wnd[0]").SendVKey(0)
        session.findById("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/ctxtRSCSEL_255-SLOW_I[1,0]").text = SOCIETIES[0]
        session.findById("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/ctxtRSCSEL_255-SLOW_I[1,1]").text = SOCIETIES[1]
        session.findById("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/ctxtRSCSEL_255-SLOW_I[1,2]").text = SOCIETIES[2]
        session.findById("wnd[1]/tbar[0]/btn[8]").Press()
        session.findById("wnd[0]/usr/txtBR_GJAHR-LOW").Text = str(start_date.year)
        session.findById("wnd[0]/usr/btn%_BR_BELNR_%_APP_%-VALU_PUSH").Press()
        session.findById("wnd[0]").sendVKey(0)
        pyperclip.copy(documents)
        session.findById("wnd[1]/tbar[0]/btn[24]").Press() # pegar los documentos del portapapeles
        session.findById("wnd[1]/tbar[0]/btn[8]").Press()
        session.findById("wnd[0]/tbar[1]/btn[8]").Press()
        logger.info(f"FB03 ejecutada | {sap_status(session)}")
        session.findById("wnd[0]/tbar[1]/btn[33]").Press()
        session.findById("wnd[1]/usr/subSUB_CONFIGURATION:SAPLSALV_CUL_LAYOUT_CHOOSE:0500/cntlD500_CONTAINER/shellcont/shell").ContextMenu()
        session.findById("wnd[1]/usr/subSUB_CONFIGURATION:SAPLSALV_CUL_LAYOUT_CHOOSE:0500/cntlD500_CONTAINER/shellcont/shell").SelectContextMenuItem("&FIND")
        session.findById("wnd[2]/usr/txtGS_SEARCH-VALUE").Text = "USER_DOCS"
        session.findById("wnd[2]/tbar[0]/btn[0]").Press()
        session.findById("wnd[2]").Close()
        session.findById("wnd[1]/usr/subSUB_CONFIGURATION:SAPLSALV_CUL_LAYOUT_CHOOSE:0500/cntlD500_CONTAINER/shellcont/shell").ClickCurrentCell()
        session.findById("wnd[0]/usr/cntlGRID1/shellcont/shell/shellcont[1]/shell").ContextMenu()
        session.findById("wnd[0]/usr/cntlGRID1/shellcont/shell/shellcont[1]/shell").SelectContextMenuItem("&XXL")
        session.findById("wnd[1]/usr/ssubSUB_CONFIGURATION:SAPLSALV_GUI_CUL_EXPORT_AS:0512/txtGS_EXPORT-FILE_NAME").Text = "export_FB03"
        session.findById("wnd[1]/tbar[0]/btn[20]").Press()
        session.findById("wnd[1]/usr/ctxtDY_PATH").Text = folder_path
        session.findById("wnd[1]/tbar[0]/btn[11]").Press()
        wait_for_export(final_path)
        logger.info("Informe de la FB03 descargado con exito.")
        return session
    except Exception as e:
        raise RuntimeError(f"Ocurrió un error al descargar el informe de la FB03: {e}") from e

def concatenate_dataframes(folder_path):
    import pandas as pd
    try:
        logger.info("Concatenando dataframes...")
        dfs = {
            os.path.splitext(file)[0][-4:]: pd.read_excel(os.path.join(folder_path, file))
            for file in os.listdir(folder_path)
            if file.endswith((".xlsx", ".xls")) and not file.startswith("~$") and file != "informe_concatenado.xlsx"
        }
        if not dfs:
            raise FileNotFoundError(f"La S_ALR no generó informes para ninguna sociedad en: {folder_path}")
        logger.info(f"Registros leídos por sociedad: {', '.join(f'{society}={len(df)}' for society, df in dfs.items())}")
        concatenated_df = (
            pd.concat(dfs, names=["Sociedad"])
            .reset_index(level=0)
            .reset_index(drop=True)
        )
        concatenated_df.to_excel(os.path.join(folder_path, "informe_concatenado.xlsx"), index=False)
        logger.info(f"Dataframes concatenados exitosamente: {len(concatenated_df)} registro(s).")
        return concatenated_df
    except Exception as e:
        raise RuntimeError(f"Ocurrió un error al concatenar los dataframes: {e}") from e

@log_step("Descarga informes SAP (S_ALR y FB03)")
def download_sap_reports(start_date, end_date):
    S_ALR_folder_path = os.path.join(INPUT_FOLDER_PATH, "S_ALR")
    FB_03_folder_path = os.path.join(INPUT_FOLDER_PATH, 'FB03')
    session = None
    try:
        logger.info("Iniciando descarga de los informes de SAP...")
        clean_folder(S_ALR_folder_path)
        clean_folder(FB_03_folder_path)
        session = open_sap_session()
        session = download_S_ALR(session, S_ALR_folder_path, start_date, end_date)
        concatenated_df = concatenate_dataframes(S_ALR_folder_path)
        documents: str = "\r\n".join(concatenated_df["Nº documento"].astype(str))
        logger.info(f"Documentos a consultar en la FB03: {len(concatenated_df)}")
        session = download_FB03(session, documents, FB_03_folder_path, start_date)
        logger.info("Todos los informes de SAP fueron descargados con exito.")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al descargar los informes de SAP:\n\n {str(e)} \n\n", exc_info=True)
        if session is not None:
            logger.error(f"Estado de SAP al fallar: {sap_status(session)}")
        return False
    finally:
        close_sap_session(session)

def validate_columns(dataframe, required_columns, dataframe_name="DataFrame"):
    found_columns = set(dataframe.columns)
    missing_columns = set(required_columns) - found_columns
    unexpected_columns = found_columns - required_columns
    if missing_columns:
        raise ValueError(
            f"""
            [{dataframe_name}] Column validation failed.

            Expected columns:
            {sorted(required_columns)}

            Found columns:
            {sorted(found_columns)}

            Missing columns:
            {sorted(missing_columns)}

            Unexpected columns:
            {sorted(unexpected_columns)}
            """
        )
    return True

def format_table(file_path, columnas_formato_numero=None):
    from openpyxl import load_workbook
    from openpyxl.worksheet.table import Table, TableStyleInfo
    try:
        logger.info(f"Creando formato de tabla para el archivo: {os.path.basename(file_path)}")
        wb = load_workbook(file_path)
        for ws in wb.worksheets:
            max_col = ws.max_column
            max_row = ws.max_row
            if max_row < 2 or max_col < 1:
                continue
            for col in ws.columns:
                col_letter = col[0].column_letter
                max_length = max((len(str(cell.value)) for cell in col if cell.value), default=0)
                ws.column_dimensions[col_letter].width = max(8, min(50, max_length * 1.2))
            if columnas_formato_numero:
                header_map = {cell.value: cell.column for cell in ws[1] if cell.value}
                for nombre_col in columnas_formato_numero:
                    col_idx = header_map.get(nombre_col)
                    if col_idx is None:
                        continue
                    for row in range(2, max_row + 1):
                        celda = ws.cell(row=row, column=col_idx)
                        if celda.value is not None and str(celda.value).strip() not in ('', 'None'):
                            try:
                                raw = str(celda.value).strip().replace(',', '')
                                numeric = float(raw)
                                celda.value = int(numeric) if numeric == int(numeric) else numeric
                            except (ValueError, TypeError):
                                pass
                        celda.number_format = '#,##0'
            table_range = (f"{ws.cell(row=1, column=1).coordinate}:{ws.cell(row=max_row, column=max_col).coordinate}")
            table_name = f"Tabla_{ws.title.replace(' ', '_')}"
            if any(tbl.displayName == table_name for tbl in ws._tables):
                continue
            table = Table(displayName=table_name, ref=table_range)
            table.tableStyleInfo = TableStyleInfo(
                name="TableStyleLight13",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=True
            )
            ws.add_table(table)
        wb.save(file_path)
        logger.info("Formato aplicado exitosamente.")
    except Exception as e:
        logger.error(f"Ocurrió un error al darle formato a las tablas del archivo {os.path.basename(file_path)}: {e}")   

def latest_file(folder):
    '''
    Retorna el archivo más reciente de la carpeta (ignora temporales de Excel '~$'). Si la carpeta no existe o está vacía
    lanza un error claro (antes os.listdir(...)[0] fallaba con IndexError o tomaba un archivo cualquiera).
    '''
    files = [os.path.join(folder, f) for f in os.listdir(folder) if not f.startswith("~$") and os.path.isfile(os.path.join(folder, f))] if os.path.isdir(folder) else []
    if not files:
        raise FileNotFoundError(f"No hay archivos de entrada en: {folder}")
    path = max(files, key=os.path.getmtime)
    logger.info(f"Archivo de entrada: '{os.path.basename(path)}' (modificado {datetime.fromtimestamp(os.path.getmtime(path)).strftime('%d/%m/%Y %I:%M %p')})")
    return path

def mail_master_file():
    if not os.path.isfile(MAIL_MASTER_PATH):
        raise FileNotFoundError(f"No existe la maestra de correos: {MAIL_MASTER_PATH}")
    logger.info(f"Archivo de entrada: '{os.path.basename(MAIL_MASTER_PATH)}' (modificado {datetime.fromtimestamp(os.path.getmtime(MAIL_MASTER_PATH)).strftime('%d/%m/%Y %I:%M %p')})")
    return MAIL_MASTER_PATH
@log_step("Validación del informe existente")
def existing_report_from_today():
    '''
    Cuando no se genera el informe en esta ejecución, solo se permite usar uno generado hoy (evita enviar un informe viejo).
    '''
    if not os.path.isfile(RESULT_FILE_PATH):
        logger.error(f"No existe el informe {RESULT_FILE_PATH}.")
        return None
    modified = datetime.fromtimestamp(os.path.getmtime(RESULT_FILE_PATH))
    if modified.date() != datetime.now().date():
        logger.error(f"El informe existente es del {modified.strftime('%d/%m/%Y %I:%M %p')}, no de hoy; no se usará.")
        return None
    logger.warning(f"Se usará el informe existente generado el {modified.strftime('%d/%m/%Y %I:%M %p')}.")
    return RESULT_FILE_PATH

@log_step("Generación de Resultado.xlsx")
def merge_files():
    """Genera el Resultado.xlsx. Retorna la ruta del archivo o None si falló."""
    import re
    import pandas as pd
    source_file_path = os.path.join(INPUT_FOLDER_PATH, 'S_ALR', 'informe_concatenado.xlsx')
    users_file_path = os.path.join(INPUT_FOLDER_PATH, 'FB03', 'export_FB03.xlsx')
    output_file_path = RESULT_FILE_PATH
    try:
        logger.info("Iniciando el cruce de los archivos...")
        mapping_file_path = latest_file(MAPPING_FOLDER_PATH)
        clean_folder(OUTPUT_FOLDER_PATH)
        source_dataframe = pd.read_excel(source_file_path)
        mapping_dataframe = pd.read_excel(mapping_file_path, sheet_name='LLAVES INDICADORES IVA')
        users_dataframe = pd.read_excel(users_file_path)
        logger.info(f"Registros leídos: S_ALR={len(source_dataframe)}, MAESTRA={len(mapping_dataframe)}, FB03={len(users_dataframe)}")
        required_source_columns = [
            'Cuenta de mayor', 'Referencia', 'Nº documento', 'Importe base del impuesto', 'Importe bruto',
            'IVA soport.deduc.', 'IVA soportado', 'Texto cab.documento',
            'Indicador impuestos', 'Sociedad'
        ]
        required_mapping_columns = [
            'CODIGO: INDICADOR IVA', 'LLAVE TEXTO - INDICADOR'
        ]
        required_user_columns = [
            'Nº documento', 'Nombre del usuario'
        ]
        validate_columns(source_dataframe, set(required_source_columns), 'source_dataframe')
        validate_columns(mapping_dataframe, set(required_mapping_columns), "mapping_dataframe")
        validate_columns(users_dataframe, set(required_user_columns), 'users_dataframe')
        source_dataframe['Validación Tarifa'] = source_dataframe['IVA soport.deduc.'] / source_dataframe['Importe base del impuesto']
        source_dataframe["Validación Tarifa"] = ((source_dataframe["Validación Tarifa"] * 100).round(0).astype(int).astype(str) + "%")
        for col in mapping_dataframe.columns:
            mapping_dataframe[col] = mapping_dataframe[col].astype("string")
        for col in source_dataframe.columns:
            source_dataframe[col] = source_dataframe[col].astype("string")
        for col in users_dataframe.columns:
            users_dataframe[col] = users_dataframe[col].astype("string")
        source_dataframe = source_dataframe.merge(
            users_dataframe[["Nº documento", "Nombre del usuario"]],
            "left",
            "Nº documento"
        )
        required_source_columns.insert(3, 'Nombre del usuario')
        required_source_columns.insert(8, 'Validación Tarifa')
        source_dataframe = source_dataframe[list(required_source_columns)]
        mapping_dataframe['LLAVE TEXTO - INDICADOR'] = (
            mapping_dataframe['LLAVE TEXTO - INDICADOR']
            .str.strip()
            .str.upper()
        )
        duplicated_keys_dataframe = mapping_dataframe[mapping_dataframe.duplicated('LLAVE TEXTO - INDICADOR', keep=False)]
        if not duplicated_keys_dataframe.empty:
            logger.warning(
                f"mapping_dataframe tiene keywords duplicadas que generarían many-to-many:\n"
                f"{duplicated_keys_dataframe['LLAVE TEXTO - INDICADOR'].value_counts().to_string()}"
            )
            mapping_dataframe = mapping_dataframe.drop_duplicates(subset='LLAVE TEXTO - INDICADOR', keep='first')
        keywords = (
            mapping_dataframe['LLAVE TEXTO - INDICADOR']
            .str.strip()
            .str.lower()
            .drop_duplicates()
            .pipe(sorted, key=len, reverse=True)
        )
        keywords_regex_pattern = '|'.join(map(re.escape, keywords))
        keyword_match_mask = source_dataframe['Texto cab.documento'].str.contains(keywords_regex_pattern, case=False, na=False)
        matched_dataframe = source_dataframe[keyword_match_mask].copy()
        unmatched_dataframe = source_dataframe[~keyword_match_mask].copy()
        matched_dataframe['LLAVE TEXTO - INDICADOR'] = (
            matched_dataframe['Texto cab.documento']
            .str.extract(f'({keywords_regex_pattern})', flags=re.IGNORECASE, expand=False)
            .str.upper()
        )
        matched_dataframe = matched_dataframe.merge(
            mapping_dataframe[['LLAVE TEXTO - INDICADOR', 'CODIGO: INDICADOR IVA']],
            on='LLAVE TEXTO - INDICADOR',
            how='left',
        )
        matched_dataframe = matched_dataframe[[
            'Cuenta de mayor', 'Referencia', 'Nº documento', 'Nombre del usuario', 'Importe base del impuesto', 'Importe bruto',
            'IVA soport.deduc.', 'IVA soportado', 'Validación Tarifa', 'Texto cab.documento',
            'LLAVE TEXTO - INDICADOR', 'Indicador impuestos', 'CODIGO: INDICADOR IVA', 'Sociedad'
        ]]
        indicator_mismatch_mask= (
            matched_dataframe['Indicador impuestos'].astype(str).str.strip().str.upper()
            !=
            matched_dataframe['CODIGO: INDICADOR IVA'].astype(str).str.strip().str.upper()
        )
        mismatched_dataframe = matched_dataframe[indicator_mismatch_mask]
        summary_pivot_table = pd.pivot_table(
            matched_dataframe,
            values='IVA soportado',
            index='Cuenta de mayor',
            columns='Indicador impuestos',
            aggfunc='count',
            fill_value=0,
            margins=True,
            margins_name='Total general'
        )
        logger.info(
            "Información del cruce:"
            f"\nFilas archivo original:    {len(source_dataframe)}"
            f"\nFilas cruzadas correctamente:    {len(matched_dataframe)}"
            f"\nFilas sin indicador encontrado:  {len(unmatched_dataframe)}"
            f"\nFilas del cruce con indicado encontrado diferente al original: {len(mismatched_dataframe)}"
        )
        if len(matched_dataframe) > len(source_dataframe[keyword_match_mask]):
            logger.error("El cruce generó más filas de las esperadas. Revisar mapping.")
        temp_path = os.path.join(OUTPUT_FOLDER_PATH, f"_tmp_Resultado_{os.getpid()}.xlsx")
        try:
            with pd.ExcelWriter(temp_path, engine='openpyxl') as writer:
                summary_pivot_table.to_excel(writer,  sheet_name="TOTALES INDICADORES"),
                mismatched_dataframe.to_excel(writer, sheet_name="INDICADORES DIFERENTES", index=False)
                unmatched_dataframe.to_excel(writer,  sheet_name="SIN INDICADOR",          index=False)
                matched_dataframe.to_excel(writer,    sheet_name="RESULTADO CRUCE",        index=False)
                source_dataframe.to_excel(writer,     sheet_name="INFORME ORIGINAL",       index=False)
                users_dataframe.to_excel(writer, sheet_name="DOCUMENTOS USUARIOS",         index=False)
                mapping_dataframe.to_excel(writer,    sheet_name="MAESTRA INDICADORES",    index=False)
            format_table(temp_path, ['Importe base del impuesto', 'Importe bruto', 'IVA soport.deduc.', 'IVA soportado'])
            try:
                os.replace(temp_path, output_file_path)
            except PermissionError as e:
                raise PermissionError(f"No se pudo reemplazar '{output_file_path}'. ¿Está abierto en Excel? Ciérrelo y vuelva a ejecutar.") from e
        finally:
            if os.path.exists(temp_path):
                os.remove(temp_path)
        logger.info(f"Archivos cruzados con exito: {output_file_path}")
        return output_file_path
    except Exception as e:
        logger.error(f"Ocurrió un error en el cruce de los archivos:\n\n {str(e)} \n\n", exc_info=True)
        return None

@log_step("Generación de archivos por usuario")
def generate_temp_files(report_path):
    import pandas as pd
    original_file_path = report_path
    try:
        logger.info("Generando archivos individuales para cada usuario...")
        clean_folder(TEMP_FOLDER_PATH)
        hoja_ind_dif = pd.read_excel(io=original_file_path,      sheet_name='INDICADORES DIFERENTES', dtype=str)
        hoja_sin_ind = pd.read_excel(io=original_file_path,      sheet_name='SIN INDICADOR'         , dtype=str)
        hoja_inf_original = pd.read_excel(io=original_file_path, sheet_name='INFORME ORIGINAL'      , dtype=str)
        for usuario in hoja_inf_original['Nombre del usuario'].unique():
            temp_file_path = os.path.join(TEMP_FOLDER_PATH, f"info_{usuario}.xlsx")
            filtrada_ind_dif = (
                hoja_ind_dif[hoja_ind_dif['Nombre del usuario'] == usuario]
                if not hoja_ind_dif.empty else pd.DataFrame()
            )
            filtrada_sin_ind = (
                hoja_sin_ind[hoja_sin_ind['Nombre del usuario'] == usuario]
                if not hoja_sin_ind.empty else pd.DataFrame()
            )
            if filtrada_ind_dif.empty and filtrada_sin_ind.empty:
                continue
            with pd.ExcelWriter(temp_file_path, engine='openpyxl') as writer:
                if not filtrada_ind_dif.empty:
                    filtrada_ind_dif.to_excel(writer, sheet_name='INDICADORES DIFERENTES', index=False)
                if not filtrada_sin_ind.empty:
                    filtrada_sin_ind.to_excel(writer, sheet_name='SIN INDICADOR', index=False)
            format_table(temp_file_path, ['Importe base del impuesto', 'Importe bruto', 'IVA soport.deduc.', 'IVA soportado'])
        archivos = len([f for f in os.listdir(TEMP_FOLDER_PATH) if f.lower().startswith("info_") and f.lower().endswith(".xlsx")])
        logger.info(f"Archivos individuales generados exitosamente: {archivos} de {hoja_inf_original['Nombre del usuario'].nunique()} usuario(s).")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error separando los archivos:\n\n {str(e)} \n\n", exc_info=True)
        return False

def kill_process(process):
    """Termina los procesos cuyo nombre sea EXACTAMENTE `process` (antes coincidía por subcadena en nombre y línea de comandos, pudiendo matar procesos ajenos)."""
    import psutil
    found = False
    target = process.lower()
    for proc in psutil.process_iter(['pid', 'name']):
        try:
            name = proc.info.get('name') or ''
            if name.lower() == target:
                logger.info(f"Cerrando proceso: {name} (PID: {proc.pid})")
                proc.terminate()
                try:
                    proc.wait(timeout=3)
                except psutil.TimeoutExpired:
                    proc.kill()
                found = True
        except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
            continue
    return found

def verify_process_running(process_name):
    import psutil
    for process in psutil.process_iter(['name']):
        if process.info['name'] and process.info['name'].lower() == process_name.lower():
            return True
    return False

def open_app(exe_paths, subprocess_exe, window_title=None, maximize=True, timeout=10):
    import time
    import subprocess
    for exe_path in exe_paths:
        if not os.path.isfile(exe_path):
            continue
        try:
            print(f"Intentando abrir la aplicación desde: {exe_path}")
            subprocess.Popen([exe_path])
            start_time = time.time()
            while not verify_process_running(subprocess_exe):
                if time.time() - start_time >= timeout:
                    raise TimeoutError(f"La aplicación no inició en {timeout} segundos.")
                print("Waiting for the app to open...")
                time.sleep(0.5)
            logger.info(f"Aplicación iniciada correctamente: {exe_path}")
            if maximize and window_title:
                wait_for_window(window_title, timeout=timeout)
            return True
        except Exception as e:
            logger.warning(f"No se pudo iniciar la aplicación desde: {exe_path}: {e}")
    logger.error("No fue posible iniciar la aplicación con ninguna de las rutas.")
    return False

def get_outlook():
    '''
    Usa el Outlook que ya está abierto si responde por COM (no cierra el del usuario); si no está abierto o no responde,
    lo reinicia y espera (con límite de tiempo) a que responda. Lanza un error claro si no responde.
    '''
    import time
    import win32com.client
    OUTLOOK_PATHS = [
        r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\OUTLOOK.EXE"
    ]
    if verify_process_running("OUTLOOK.EXE"):
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            outlook.GetNamespace("MAPI")
            logger.info("Outlook ya estaba abierto y responde; se usa esa instancia (no se reinicia).")
            return outlook
        except Exception as e:
            logger.warning(f"Outlook está abierto pero no responde por COM ({e}); se reinicia.")
    kill_process("OUTLOOK.EXE")
    open_app(OUTLOOK_PATHS, "OUTLOOK.EXE", "Bandeja de entrada", timeout=30)
    deadline = time.monotonic() + OUTLOOK_TIMEOUT
    while True:
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")
            namespace.GetDefaultFolder(6)
            if outlook.ActiveExplorer() is None:
                raise RuntimeError("La ventana principal de Outlook aún no está cargada.")
            logger.info("Outlook completamente desplegado y disponible por COM.")
            return outlook
        except Exception as e:
            if time.monotonic() >= deadline:
                raise TimeoutError(f"Outlook no quedó completamente desplegado en {OUTLOOK_TIMEOUT}s.") from e
            time.sleep(2)

@log_step("Envío de correos")
def send_mails(report_path):
    import re
    import pandas as pd
    original_file_path = report_path
    usuarios = []
    usuarios_sin_correo = []
    try:
        logger.info("Iniciando envío de correos personalizados...")
        if not os.path.isfile(original_file_path):
            raise FileNotFoundError(f"No existe el adjunto: {original_file_path}")
        mapping_file_path = mail_master_file()
        outlook = get_outlook()
        df_correos = pd.read_excel(mapping_file_path, sheet_name='Correos')
        correos_usuarios = dict(zip(df_correos['USUARIO RED'], df_correos['CORREO']))
        for archivo in os.listdir(TEMP_FOLDER_PATH):
            match = re.match(r"info_(.+?)\.xlsx$", archivo, re.IGNORECASE)
            if match:
                ruta_archivo = os.path.join(TEMP_FOLDER_PATH, archivo)
                if datetime.fromtimestamp(os.path.getmtime(ruta_archivo)).date() != datetime.now().date():
                    logger.warning(f"Se omite '{archivo}': no fue generado hoy (evita enviar novedades de una ejecución anterior).")
                    continue
                usuarios.append(match.group(1))
        mail = outlook.CreateItem(0)
        mail.attachments.Add(str(original_file_path))
        mail.Subject = f"Consolidado reporte novedades general - Bot Indicadores de IVA"
        mail.HTMLBody = f"""
        <html>
            <body>
                <p>Buen día,</p>

                <p>
                    Adjunto encontrarán el archivo consolidado con las novedades encontradas resultado de
                    la validación de indicadores de IVA.
                </p>

                <p>
                    Por favor revisar la información y, en caso de presentar dudas, requerir ajustes o correcciones, 
                    contactar con la mayor brevedad posible para su gestión.
                </p>

                <p>
                    Este correo fue generado y enviado de manera automática por el Bot Indicadores de IVA.
                </p>

                <p>
                    Quedamos atentos ante cualquier inquietud.
                </p>

                <p>
                    Analista<br>
                    Equipo de Analítica
                </p>
            </body>
        </html>
        """
        para = "manager@example.com"
        cc = "analyst@example.com; controller@example.com"
        # para = "analyst@example.com"
        # cc = "analyst@example.com"
        mail.To = para
        mail.CC = cc
        mail.Send()
        logger.info(f"Correo consolidado enviado | Para: {para} | CC: {cc} | Adjunto: {os.path.basename(original_file_path)}")
        for usuario in usuarios:
            correo = correos_usuarios.get(usuario)
            ruta_adjunto = os.path.join(TEMP_FOLDER_PATH, f"info_{usuario}.xlsx")
            if correo is None:
                correo = "analyst@example.com"
                usuarios_sin_correo.append(usuario)
            mail = outlook.CreateItem(0)
            mail.attachments.Add(ruta_adjunto)
            mail.Subject = f"Reporte novedades {usuario} - Bot Indicadores de IVA"
            mail.HTMLBody = f"""
            <html>
                <body>
                    <p>Buen día,</p>

                    <p>
                        Adjunto encontrarán el archivo con las novedades encontradas resultado de
                        la validación de indicadores de IVA.
                    </p>

                    <p>El archivo podría contener las hojas:</p>

                    <ul>
                        <li>INDICADORES DIFERENTES: Registros con diferencias entre indicadores</li>
                        <li>SIN INDICADOR: Registros sin indicador identificado</li>
                    </ul>

                    <p>
                        Por favor revisar la información y, en caso de presentar dudas, requerir ajustes o correcciones, 
                        contactar con <strong>el responsable del reporte (manager@example.com)</strong>.
                    </p>

                    <p>
                        Este correo fue generado y enviado de manera automática por el Bot Indicadores de IVA.
                    </p>

                    <p>
                        Quedamos atentos ante cualquier inquietud.
                    </p>

                    <p>
                        Analista<br>
                        Equipo de Analítica
                    </p>
                </body>
            </html>
            """
            para = correo
            cc = "analyst@example.com"
            # para = "analyst@example.com"
            # cc = "analyst@example.com"
            mail.To = para
            mail.CC = cc
            mail.Send()
            logger.info(f"Correo enviado a {usuario} | Para: {para} | Adjunto: {os.path.basename(ruta_adjunto)}")
        logger.info(f"Correos individuales enviados: {len(usuarios)}")
        logger.info(f"\n\nListado usuarios sin correo encontrado: {usuarios_sin_correo}\n")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al enviar los correos personalizados de cada usuario:\n\n {str(e)} \n\n", exc_info=True)
        return False

# ---LOGGER Y CREDENCIALES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

logger = logging.getLogger(LOGGER_NAME)
config = None
execution_steps = []

# ---FLUJO PRINCIPAL---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

def main():
    '''
    Flujo principal de la automatización.
    '''
    global config
    exit_code = 0
    apply_arguments()
    init_logger()
    start = start_execution()
    try:
        if not acquire_bots_lock():
            exit_code = 1
            return exit_code
        try:
            config = load_credentials()
        except Exception as e:
            logger.critical(f"No fue posible cargar las credenciales desde las variables de entorno:\n\n {str(e)} \n\n", exc_info=True)
            exit_code = 1
            return exit_code

        downloads_ok = True

        if DOWNLOAD_SAP_REPORTS:
            dates = get_dates()
            if dates is None:
                exit_code = 1
                return exit_code
            start_date, end_date = dates
            downloads_ok &= download_sap_reports(start_date, end_date)
        else:
            skip_step("Selección de fechas", "no hay descargas activas")
            skip_step("Descarga informes SAP (S_ALR y FB03)", "DOWNLOAD_SAP_REPORTS=False")

        report_path = None
        if MERGE_FILES:
            if downloads_ok:
                report_path = merge_files()
            else:
                skip_step("Generación de Resultado.xlsx", "falló alguna descarga (se evitaría cruzar información incompleta o vieja)", is_error=True)
        else:
            report_path = existing_report_from_today()

        temp_files_ok = True
        if GENERATE_TEMP_FILES:
            if report_path:
                temp_files_ok = generate_temp_files(report_path)
            else:
                skip_step("Generación de archivos por usuario", "no hay un informe válido", is_error=True)
                temp_files_ok = False
            if not temp_files_ok:
                exit_code = 1
        else:
            skip_step("Generación de archivos por usuario", "GENERATE_TEMP_FILES=False")

        if SEND_MAILS:
            if not report_path:
                skip_step("Envío de correos", "no hay un informe válido", is_error=True)
                exit_code = 1
            elif not temp_files_ok:
                skip_step("Envío de correos", "fallaron los archivos por usuario (se evitaría enviar novedades incompletas)", is_error=True)
                exit_code = 1
            elif not send_mails(report_path):
                exit_code = 1
        else:
            skip_step("Envío de correos", "SEND_MAILS=False")

        if not downloads_ok or (MERGE_FILES and not report_path):
            exit_code = 1
    except KeyboardInterrupt:
        logger.critical("Ejecución interrumpida manualmente (Ctrl+C).")
        exit_code = 1
    except Exception as e:
        logger.error(f"Ocurrió un error en el flujo principal:\n\n {str(e)} \n\n", exc_info=True)
        exit_code = 1
    finally:
        release_bots_lock()
        end_execution(start, exit_code)
    return exit_code

if __name__ == "__main__":
    sys.exit(main())
