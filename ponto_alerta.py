import sys
import json
import os
import threading
import logging
import tempfile
from datetime import datetime, date, time, timedelta
import tkinter as tk
from tkinter import messagebox

from openpyxl import Workbook, load_workbook
import pystray
from pystray import MenuItem as item

try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False


def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, relative_path)


APP_TITLE = "Alerta de Ponto"

# Sempre salva na mesma pasta do app
if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(sys.executable)
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))

os.makedirs(APP_DIR, exist_ok=True)

STATE_FILE = os.path.join(APP_DIR, "ponto_estado.json")
EXCEL_FILE = os.path.join(APP_DIR, "registro_horas.xlsx")
LOGO_FILE = resource_path("logo.png")
LOG_FILE = os.path.join(APP_DIR, "app.log")
LOCK_FILE = os.path.join(APP_DIR, "app.lock")

# Cores
COLOR_RED = "#E1251B"
COLOR_YELLOW = "#FFC629"
COLOR_WHITE = "#FFFFFF"

# Regras
FLEX_START = time(6, 0, 0)
LUNCH_START = time(12, 0, 0)
LUNCH_END = time(13, 0, 0)

# 44 horas semanais
MON_THU_DAILY = timedelta(hours=8, minutes=48)
FRI_DAILY = timedelta(hours=8)

TOLERANCE = timedelta(minutes=5)
BANK_VALIDITY_DAYS = 120

# Alertas
REMINDER_DELAY_MIN = 5
REMINDER_INTERVAL_MIN = 10

# Persistência / atualização
EXCEL_SYNC_INTERVAL_SECONDS = 300   # 5 min
BANK_REFRESH_INTERVAL_SECONDS = 60  # 1 min


logging.basicConfig(
    filename=LOG_FILE,
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    encoding="utf-8"
)


def log_exception(msg):
    logging.exception(msg)


def now():
    return datetime.now()


def today():
    return date.today()


def today_str():
    return today().isoformat()


def is_friday(d):
    return d.weekday() == 4


def expected_daily_work(d):
    return FRI_DAILY if is_friday(d) else MON_THU_DAILY


def dt_from_iso(value):
    return datetime.fromisoformat(value) if value else None


def td_to_str(td):
    total_seconds = int(td.total_seconds())
    negative = total_seconds < 0
    total_seconds = abs(total_seconds)

    hours = total_seconds // 3600
    minutes = (total_seconds % 3600) // 60
    seconds = total_seconds % 60

    text = f"{hours:02d}:{minutes:02d}:{seconds:02d}"
    return f"-{text}" if negative else text


def parse_or_blank(value):
    if not value:
        return "--:--:--"
    return dt_from_iso(value).strftime("%H:%M:%S")


def get_startup_folder():
    return os.path.join(
        os.environ["APPDATA"],
        "Microsoft",
        "Windows",
        "Start Menu",
        "Programs",
        "Startup"
    )


def get_app_launch_target():
    if getattr(sys, "frozen", False):
        return sys.executable
    return os.path.abspath(__file__)


def ensure_startup_entry():
    try:
        startup_folder = get_startup_folder()
        app_target = get_app_launch_target()
        startup_bat = os.path.join(startup_folder, "AlertaDePonto_IniciarComWindows.bat")

        if getattr(sys, "frozen", False):
            command = f'@echo off\nstart "" "{app_target}"\n'
        else:
            python_exe = sys.executable
            command = f'@echo off\nstart "" "{python_exe}" "{app_target}"\n'

        with open(startup_bat, "w", encoding="utf-8") as f:
            f.write(command)

        logging.info("Entrada de inicialização garantida com sucesso.")
    except Exception:
        log_exception("Erro ao criar entrada de inicialização com Windows.")


def ensure_excel():
    headers = [
        "Data",
        "Dia da semana",
        "Entrada",
        "Saída final",
        "Jornada esperada",
        "Horas trabalhadas",
        "Saldo bruto do dia",
        "Saldo considerado",
        "Banco acumulado válido",
        "Status",
        "Observação",
    ]

    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        try:
            ws = wb.active
            ws.title = "Ponto"
            ws.append(headers)
            wb.save(EXCEL_FILE)
            logging.info("Planilha criada com sucesso.")
        except PermissionError:
            messagebox.showwarning(
                "Arquivo em uso",
                "Feche o Excel para continuar."
            )
            logging.warning("Não foi possível criar a planilha: arquivo em uso.")
        except Exception:
            log_exception("Erro inesperado ao criar planilha.")
        finally:
            wb.close()
        return

    wb = None
    try:
        wb = load_workbook(EXCEL_FILE)

        if "Ponto" not in wb.sheetnames:
            ws = wb.active
            ws.title = "Ponto"

            if ws.max_row == 1 and ws.max_column == 1 and ws["A1"].value is None:
                ws.delete_rows(1, ws.max_row)
                ws.append(headers)

            wb.save(EXCEL_FILE)
            logging.info("Aba 'Ponto' recriada na planilha.")

    except PermissionError:
        messagebox.showwarning(
            "Arquivo em uso",
            "Feche o Excel para continuar."
        )
        logging.warning("Não foi possível validar planilha: arquivo em uso.")
    except Exception:
        log_exception("Erro inesperado ao validar planilha.")
    finally:
        if wb is not None:
            wb.close()


def default_state():
    return {
        "date": today_str(),
        "entrada": None,
        "saida_final": None,
        "status": "nao_iniciado",
        "last_reminder": None,
        "app_open_time": now().isoformat(timespec="seconds"),
    }


def load_state():
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE, "r", encoding="utf-8") as f:
                state = json.load(f)
                logging.info("Estado carregado com sucesso.")
                return state
        except Exception:
            log_exception("Erro ao carregar JSON de estado. Estado padrão será recriado.")

    return default_state()


def atomic_write_text(file_path, content):
    directory = os.path.dirname(file_path)
    fd, temp_path = tempfile.mkstemp(dir=directory, prefix="tmp_", suffix=".tmp")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as tmp_file:
            tmp_file.write(content)
        os.replace(temp_path, file_path)
    finally:
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except Exception:
                pass


def save_state(state):
    try:
        content = json.dumps(state, ensure_ascii=False, indent=2)
        atomic_write_text(STATE_FILE, content)
        logging.info("Estado salvo com sucesso.")
    except Exception:
        log_exception("Erro ao salvar JSON de estado.")


def reset_if_new_day(state):
    if state.get("date") != today_str():
        logging.info("Novo dia detectado. Estado reiniciado.")
        return default_state()

    if not state.get("app_open_time"):
        state["app_open_time"] = now().isoformat(timespec="seconds")

    return state


def should_show_punch_reminder(state):
    if state.get("entrada"):
        return False

    app_open_time = dt_from_iso(state.get("app_open_time"))
    if not app_open_time:
        return False

    current = now()

    if current < app_open_time + timedelta(minutes=REMINDER_DELAY_MIN):
        return False

    last_reminder = dt_from_iso(state.get("last_reminder"))
    if not last_reminder:
        return True

    return current >= last_reminder + timedelta(minutes=REMINDER_INTERVAL_MIN)


def get_state_date(state):
    if state.get("date") == today_str():
        return today()
    return date.fromisoformat(state["date"])


def current_phase(state):
    if state.get("saida_final"):
        return "encerrado"
    if state.get("entrada"):
        return "trabalhando"
    return "nao_iniciado"


def get_fixed_lunch_discount(entrada_dt, reference_dt):
    if not entrada_dt or not reference_dt:
        return timedelta()

    lunch_start_dt = datetime.combine(entrada_dt.date(), LUNCH_START)
    lunch_end_dt = datetime.combine(entrada_dt.date(), LUNCH_END)

    if entrada_dt <= lunch_start_dt and reference_dt >= lunch_end_dt:
        return timedelta(hours=1)

    return timedelta()


def calc_worked_time(state):
    entrada = dt_from_iso(state.get("entrada"))
    if not entrada:
        return timedelta()

    saida_final = dt_from_iso(state.get("saida_final")) or now()

    if saida_final <= entrada:
        return timedelta()

    bruto = saida_final - entrada
    desconto_almoco = get_fixed_lunch_discount(entrada, saida_final)
    worked = bruto - desconto_almoco

    if worked.total_seconds() < 0:
        return timedelta()

    return worked


def calc_raw_balance(state):
    if not state.get("entrada"):
        return timedelta()
    d = get_state_date(state)
    return calc_worked_time(state) - expected_daily_work(d)


def apply_tolerance(balance):
    if abs(balance.total_seconds()) <= TOLERANCE.total_seconds():
        return timedelta()
    return balance


def calc_considered_balance(state):
    return apply_tolerance(calc_raw_balance(state))


def get_predicted_exit_time(state):
    entrada = dt_from_iso(state.get("entrada"))
    if not entrada:
        return None

    d = get_state_date(state)
    expected = expected_daily_work(d)

    lunch_start_dt = datetime.combine(entrada.date(), LUNCH_START)
    lunch_end_dt = datetime.combine(entrada.date(), LUNCH_END)

    saida_prevista = entrada + expected

    if entrada <= lunch_start_dt and saida_prevista >= lunch_start_dt:
        saida_prevista += timedelta(hours=1)

    if lunch_start_dt < entrada < lunch_end_dt:
        saida_prevista += (lunch_end_dt - entrada)

    return saida_prevista


def expected_next_countdown(state):
    phase = current_phase(state)

    if phase == "nao_iniciado":
        return timedelta(), "Aguardando início da jornada"

    if phase == "encerrado":
        return timedelta(), "Dia encerrado"

    predicted_exit = get_predicted_exit_time(state)
    if predicted_exit:
        diff = predicted_exit - now()
        if diff.total_seconds() >= 0:
            return diff, "Tempo restante para fechar a jornada"
        return now() - predicted_exit, "Saldo positivo em andamento"

    return timedelta(), "Aguardando"


def weekday_ptbr(d):
    names = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]
    return names[d.weekday()]


def str_to_timedelta(value):
    if not value:
        return timedelta()

    txt = str(value).strip()
    sign = -1 if txt.startswith("-") else 1
    txt = txt.replace("-", "")

    h, m, s = map(int, txt.split(":"))
    return sign * timedelta(hours=h, minutes=m, seconds=s)


def get_valid_bank_balance():
    ensure_excel()
    wb = None
    try:
        wb = load_workbook(EXCEL_FILE, data_only=True)
        ws = wb["Ponto"]

        cutoff = today() - timedelta(days=BANK_VALIDITY_DAYS)
        total = timedelta()

        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue

            try:
                row_date = date.fromisoformat(str(row[0]))
            except Exception:
                continue

            if row_date < cutoff:
                continue

            total += str_to_timedelta(row[7])

        return total

    except PermissionError:
        logging.warning("Não foi possível ler banco válido: planilha em uso.")
        return timedelta()
    except Exception:
        log_exception("Erro ao calcular banco válido.")
        return timedelta()
    finally:
        if wb is not None:
            wb.close()


def bank_alert_message():
    cutoff = today() - timedelta(days=BANK_VALIDITY_DAYS)
    return (
        f"As horas positivas ou negativas vencem após 4 meses. "
        f"Hoje valem os lançamentos desde {cutoff.strftime('%d/%m/%Y')}."
    )


def upsert_today_row(state, final=False):
    ensure_excel()
    wb = None

    try:
        wb = load_workbook(EXCEL_FILE)
        ws = wb["Ponto"]

        d = get_state_date(state)
        worked = calc_worked_time(state)
        raw_balance = calc_raw_balance(state)
        considered_balance = calc_considered_balance(state)

        target_row = None
        for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if str(row[0]) == state["date"]:
                target_row = idx
                break

        cutoff = d - timedelta(days=BANK_VALIDITY_DAYS)
        valid_bank = timedelta()

        for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if idx == target_row:
                continue
            if not row or not row[0]:
                continue
            try:
                row_date = date.fromisoformat(str(row[0]))
            except Exception:
                continue
            if row_date < cutoff:
                continue
            valid_bank += str_to_timedelta(row[7])

        valid_bank += considered_balance

        obs = ""
        if state.get("entrada") and abs(raw_balance.total_seconds()) <= TOLERANCE.total_seconds():
            obs = "Tolerância de 5 min aplicada"

        row_data = [
            state["date"],
            weekday_ptbr(d),
            parse_or_blank(state.get("entrada")) if state.get("entrada") else "",
            parse_or_blank(state.get("saida_final")) if state.get("saida_final") else "",
            td_to_str(expected_daily_work(d)),
            td_to_str(worked),
            td_to_str(raw_balance),
            td_to_str(considered_balance),
            td_to_str(valid_bank),
            "encerrado" if final else current_phase(state),
            obs,
        ]

        if target_row:
            for col, value in enumerate(row_data, start=1):
                ws.cell(row=target_row, column=col, value=value)
        else:
            ws.append(row_data)

        wb.save(EXCEL_FILE)
        logging.info("Planilha atualizada com sucesso.")

    except PermissionError:
        messagebox.showwarning(
            "Arquivo em uso",
            "Feche o Excel para continuar."
        )
        logging.warning("Não foi possível atualizar planilha: arquivo em uso.")
    except Exception:
        log_exception("Erro ao atualizar linha do dia na planilha.")
    finally:
        if wb is not None:
            wb.close()


def ensure_single_instance():
    try:
        if os.path.exists(LOCK_FILE):
            try:
                with open(LOCK_FILE, "r", encoding="utf-8") as f:
                    old_pid = f.read().strip()
                if old_pid:
                    logging.warning(f"Arquivo de lock encontrado. PID anterior: {old_pid}")
            except Exception:
                pass

        with open(LOCK_FILE, "w", encoding="utf-8") as f:
            f.write(str(os.getpid()))

        logging.info("Lock de instância criado.")
        return True
    except Exception:
        log_exception("Erro ao criar lock de instância.")
        return True


def remove_lock_file():
    try:
        if os.path.exists(LOCK_FILE):
            os.remove(LOCK_FILE)
            logging.info("Lock de instância removido.")
    except Exception:
        log_exception("Erro ao remover lock de instância.")


class PontoApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("760x760")
        self.root.minsize(500, 420)
        self.root.resizable(True, True)
        self.root.attributes("-topmost", True)

        self.logo_img = None
        self.tray_icon = None
        self.is_exiting = False

        self.state = reset_if_new_day(load_state())
        save_state(self.state)

        self.last_excel_sync = None
        self.last_bank_refresh = None
        self.cached_bank_balance = timedelta()

        ensure_excel()
        self.sync_today_row(force=True)
        self.refresh_bank_cache(force=True)

        ensure_startup_entry()

        self.build_ui()
        self.create_tray_icon()

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.after(100, self._show_window_safe)
        self.update_clock()

    def on_close(self):
        # Igual ao Teams: fecha a janela e continua em segundo plano
        self.hide_window()

    def hide_window(self):
        self.root.withdraw()

    def create_tray_icon(self):
        if not os.path.exists(LOGO_FILE):
            logging.warning("Ícone da bandeja não encontrado.")
            return

        try:
            image = Image.open(LOGO_FILE)

            menu = (
                item("Abrir", self.show_window),
                item("Abrir planilha", self.open_excel),
                item("Sair", self.exit_app),
            )

            self.tray_icon = pystray.Icon("AlertaPonto", image, "Alerta de Ponto", menu)
            threading.Thread(target=self.tray_icon.run, daemon=True).start()
            logging.info("Ícone da bandeja iniciado com sucesso.")
        except Exception:
            log_exception("Erro ao criar ícone da bandeja.")

    def show_window(self, icon=None, menu_item=None):
        self.root.after(0, self._show_window_safe)

    def _show_window_safe(self):
        self.root.deiconify()
        self.root.lift()
        self.root.attributes("-topmost", True)
        self.root.focus_force()

    def open_excel(self, icon=None, menu_item=None):
        try:
            ensure_excel()
            os.startfile(EXCEL_FILE)
            logging.info("Planilha aberta pelo menu da bandeja.")
        except Exception:
            log_exception("Erro ao abrir planilha.")
            messagebox.showerror(
                "Erro",
                "Não foi possível abrir a planilha."
            )

    def exit_app(self, icon=None, menu_item=None):
        self.is_exiting = True
        try:
            self.sync_today_row(force=True)
            save_state(self.state)
        except Exception:
            log_exception("Erro ao salvar dados antes de sair.")

        try:
            if self.tray_icon:
                self.tray_icon.stop()
        except Exception:
            log_exception("Erro ao encerrar ícone da bandeja.")

        remove_lock_file()
        self.root.after(0, self.root.destroy)

    def show_punch_reminder(self):
        self._show_window_safe()

        messagebox.showwarning(
            "Alerta de ponto",
            "Você ainda não bateu o ponto."
        )

        self.state["last_reminder"] = now().isoformat(timespec="seconds")
        save_state(self.state)

    def _on_frame_configure(self, event):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event):
        self.canvas.itemconfig(self.canvas_window, width=event.width)

    def _on_mousewheel(self, event):
        self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def build_ui(self):
        self.root.configure(bg=COLOR_YELLOW)

        outer = tk.Frame(self.root, bg=COLOR_YELLOW, padx=8, pady=8)
        outer.pack(fill="both", expand=True)

        container = tk.Frame(outer, bg=COLOR_RED)
        container.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(
            container,
            bg=COLOR_RED,
            highlightthickness=0,
            bd=0
        )
        self.canvas.pack(side="left", fill="both", expand=True)

        scrollbar = tk.Scrollbar(container, orient="vertical", command=self.canvas.yview)
        scrollbar.pack(side="right", fill="y")

        self.canvas.configure(yscrollcommand=scrollbar.set)

        self.content = tk.Frame(self.canvas, bg=COLOR_RED)
        self.canvas_window = self.canvas.create_window((0, 0), window=self.content, anchor="nw")

        self.content.bind("<Configure>", self._on_frame_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)

        top_frame = tk.Frame(self.content, bg=COLOR_RED)
        top_frame.pack(fill="x", pady=(14, 4))

        if PIL_AVAILABLE and os.path.exists(LOGO_FILE):
            try:
                image = Image.open(LOGO_FILE)
                image = image.resize((180, 82))
                self.logo_img = ImageTk.PhotoImage(image)
                tk.Label(top_frame, image=self.logo_img, bg=COLOR_RED).pack(pady=(0, 8))
            except Exception:
                log_exception("Erro ao carregar logo na interface.")

        tk.Label(
            top_frame,
            text="Controle de Ponto",
            font=("Segoe UI", 22, "bold"),
            bg=COLOR_RED,
            fg=COLOR_WHITE
        ).pack()

        self.lbl_now = tk.Label(
            self.content,
            text="Agora: --/--/---- --:--:--",
            font=("Segoe UI", 14),
            bg=COLOR_RED,
            fg=COLOR_WHITE
        )
        self.lbl_now.pack(pady=(8, 6))

        self.lbl_phase = tk.Label(
            self.content,
            text="Aguardando entrada",
            font=("Segoe UI", 18, "bold"),
            bg=COLOR_RED,
            fg=COLOR_WHITE
        )
        self.lbl_phase.pack(pady=(6, 4))

        self.lbl_countdown_title = tk.Label(
            self.content,
            text="Aguardando início da jornada",
            font=("Segoe UI", 13),
            bg=COLOR_RED,
            fg=COLOR_WHITE
        )
        self.lbl_countdown_title.pack()

        self.lbl_countdown = tk.Label(
            self.content,
            text="00:00:00",
            font=("Consolas", 34, "bold"),
            bg=COLOR_RED,
            fg=COLOR_WHITE
        )
        self.lbl_countdown.pack(pady=(8, 14))

        self.lbl_saida_prevista = tk.Label(
            self.content,
            text="Saída prevista: --:--:--",
            font=("Segoe UI", 13, "bold"),
            bg=COLOR_RED,
            fg=COLOR_WHITE
        )
        self.lbl_saida_prevista.pack(pady=(0, 10))

        info_box = tk.Frame(
            self.content,
            bg=COLOR_RED,
            highlightbackground=COLOR_YELLOW,
            highlightthickness=2,
            bd=0
        )
        info_box.pack(fill="x", padx=28, pady=8)

        self.lbl_entrada = tk.Label(
            info_box,
            text="Entrada: --:--:--",
            anchor="w",
            font=("Segoe UI", 13),
            bg=COLOR_RED,
            fg=COLOR_WHITE
        )
        self.lbl_entrada.pack(fill="x", padx=14, pady=(14, 6))

        self.lbl_saida_final = tk.Label(
            info_box,
            text="Saída: --:--:--",
            anchor="w",
            font=("Segoe UI", 13),
            bg=COLOR_RED,
            fg=COLOR_WHITE
        )
        self.lbl_saida_final.pack(fill="x", padx=14, pady=6)

        self.lbl_worked = tk.Label(
            info_box,
            text="Horas trabalhadas: 00:00:00",
            anchor="w",
            font=("Segoe UI", 13, "bold"),
            bg=COLOR_RED,
            fg=COLOR_WHITE
        )
        self.lbl_worked.pack(fill="x", padx=14, pady=(12, 6))

        self.lbl_raw_balance = tk.Label(
            info_box,
            text="Saldo bruto do dia: 00:00:00",
            anchor="w",
            font=("Segoe UI", 12),
            bg=COLOR_RED,
            fg=COLOR_WHITE
        )
        self.lbl_raw_balance.pack(fill="x", padx=14, pady=6)

        self.lbl_considered_balance = tk.Label(
            info_box,
            text="Saldo considerado após tolerância: 00:00:00",
            anchor="w",
            font=("Segoe UI", 13, "bold"),
            bg=COLOR_RED,
            fg=COLOR_WHITE
        )
        self.lbl_considered_balance.pack(fill="x", padx=14, pady=6)

        self.lbl_bank = tk.Label(
            info_box,
            text="Banco válido dos últimos 4 meses: 00:00:00",
            anchor="w",
            font=("Segoe UI", 13, "bold"),
            bg=COLOR_RED,
            fg=COLOR_WHITE
        )
        self.lbl_bank.pack(fill="x", padx=14, pady=(6, 14))

        self.lbl_alert = tk.Label(
            self.content,
            text="",
            font=("Segoe UI", 11),
            wraplength=660,
            justify="center",
            bg=COLOR_RED,
            fg=COLOR_WHITE
        )
        self.lbl_alert.pack(fill="x", padx=20, pady=(10, 12))

        btns = tk.Frame(self.content, bg=COLOR_RED)
        btns.pack(fill="x", pady=(8, 20))

        self.btn_entrada = tk.Button(
            btns,
            text="Iniciar jornada",
            width=18,
            font=("Segoe UI", 12, "bold"),
            bg=COLOR_YELLOW,
            fg=COLOR_RED,
            activebackground=COLOR_WHITE,
            activeforeground=COLOR_RED,
            relief="flat",
            command=self.bater_entrada
        )
        self.btn_entrada.pack(side="left", expand=True, padx=20)

        self.btn_saida_final = tk.Button(
            btns,
            text="Finalizar jornada",
            width=18,
            font=("Segoe UI", 12, "bold"),
            bg=COLOR_YELLOW,
            fg=COLOR_RED,
            activebackground=COLOR_WHITE,
            activeforeground=COLOR_RED,
            relief="flat",
            command=self.bater_saida_final
        )
        self.btn_saida_final.pack(side="right", expand=True, padx=20)

    def refresh_bank_cache(self, force=False):
        current_ts = now().timestamp()

        if force or self.last_bank_refresh is None or (
            current_ts - self.last_bank_refresh >= BANK_REFRESH_INTERVAL_SECONDS
        ):
            self.cached_bank_balance = get_valid_bank_balance()
            self.last_bank_refresh = current_ts

    def sync_today_row(self, force=False, final=False):
        current_ts = now().timestamp()

        if final or force or self.last_excel_sync is None or (
            current_ts - self.last_excel_sync >= EXCEL_SYNC_INTERVAL_SECONDS
        ):
            upsert_today_row(self.state, final=final)
            self.last_excel_sync = current_ts
            self.refresh_bank_cache(force=True)

    def refresh_labels(self):
        self.lbl_entrada.config(text=f"Entrada: {parse_or_blank(self.state.get('entrada'))}")
        self.lbl_saida_final.config(text=f"Saída: {parse_or_blank(self.state.get('saida_final'))}")

        worked = calc_worked_time(self.state)
        raw_balance = calc_raw_balance(self.state)
        considered_balance = calc_considered_balance(self.state)

        self.refresh_bank_cache(force=False)
        bank = self.cached_bank_balance

        saida_prevista = get_predicted_exit_time(self.state)
        if saida_prevista and current_phase(self.state) != "encerrado":
            self.lbl_saida_prevista.config(text=f"Saída prevista: {saida_prevista.strftime('%H:%M:%S')}")
        else:
            self.lbl_saida_prevista.config(text="Saída prevista: --:--:--")

        self.lbl_worked.config(text=f"Horas trabalhadas: {td_to_str(worked)}")
        self.lbl_raw_balance.config(text=f"Saldo bruto do dia: {td_to_str(raw_balance)}")
        self.lbl_considered_balance.config(
            text=f"Saldo considerado após tolerância: {td_to_str(considered_balance)}"
        )
        self.lbl_bank.config(text=f"Banco válido dos últimos 4 meses: {td_to_str(bank)}")
        self.lbl_alert.config(text=bank_alert_message())

        phase_map = {
            "nao_iniciado": "Aguardando entrada",
            "trabalhando": "Jornada em andamento",
            "encerrado": "Dia encerrado",
        }
        self.lbl_phase.config(text=phase_map.get(current_phase(self.state), ""))

        self.btn_entrada.config(
            state="normal" if not self.state.get("entrada") else "disabled"
        )
        self.btn_saida_final.config(
            state="normal" if self.state.get("entrada") and not self.state.get("saida_final") else "disabled"
        )

    def update_clock(self):
        try:
            old_date = self.state.get("date")
            self.state = reset_if_new_day(self.state)

            if self.state.get("date") != old_date:
                save_state(self.state)
                self.sync_today_row(force=True)

            self.lbl_now.config(text=f"Agora: {now().strftime('%d/%m/%Y %H:%M:%S')}")

            countdown, title = expected_next_countdown(self.state)
            self.lbl_countdown_title.config(text=title)
            self.lbl_countdown.config(text=td_to_str(countdown))

            self.refresh_labels()

            if should_show_punch_reminder(self.state):
                self.show_punch_reminder()

            if current_phase(self.state) != "encerrado":
                self.sync_today_row(force=False, final=False)

        except Exception:
            log_exception("Erro no loop principal update_clock().")

        if not self.is_exiting:
            self.root.after(1000, self.update_clock)

    def bater_entrada(self):
        current = now()

        if current.time() < FLEX_START:
            messagebox.showwarning(
                "Entrada não permitida",
                "A entrada só pode ser registrada a partir das 06:00."
            )
            return

        if self.state.get("entrada"):
            messagebox.showwarning(
                "Atenção",
                "A entrada já foi registrada."
            )
            return

        self.state["entrada"] = current.isoformat(timespec="seconds")
        self.state["status"] = "trabalhando"
        self.state["last_reminder"] = None

        save_state(self.state)
        self.sync_today_row(force=True)
        self.refresh_labels()
        logging.info(f"Entrada registrada às {self.state['entrada']}.")

    def bater_saida_final(self):
        if not self.state.get("entrada"):
            messagebox.showwarning(
                "Atenção",
                "Você precisa iniciar a jornada antes de finalizar."
            )
            return

        if self.state.get("saida_final"):
            messagebox.showwarning(
                "Atenção",
                "A saída final já foi registrada."
            )
            return

        self.state["saida_final"] = now().isoformat(timespec="seconds")
        self.state["status"] = "encerrado"

        save_state(self.state)
        self.sync_today_row(force=True, final=True)

        worked = calc_worked_time(self.state)
        raw_balance = calc_raw_balance(self.state)
        considered_balance = calc_considered_balance(self.state)
        self.refresh_bank_cache(force=True)
        bank = self.cached_bank_balance

        messagebox.showinfo(
            "Resumo do dia",
            f"Horas trabalhadas: {td_to_str(worked)}\n"
            f"Saldo bruto do dia: {td_to_str(raw_balance)}\n"
            f"Saldo considerado após tolerância: {td_to_str(considered_balance)}\n"
            f"Banco válido dos últimos 4 meses: {td_to_str(bank)}\n\n"
            f"Registro salvo em:\n{EXCEL_FILE}"
        )

        self.refresh_labels()
        logging.info(f"Saída final registrada às {self.state['saida_final']}.")


if __name__ == "__main__":
    if not ensure_single_instance():
        messagebox.showwarning("Atenção", "O aplicativo já está em execução.")
        sys.exit(0)

    try:
        root = tk.Tk()
        app = PontoApp(root)
        root.mainloop()
    except Exception:
        log_exception("Erro fatal ao iniciar o aplicativo.")
        raise
    finally:
        remove_lock_file()