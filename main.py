# Aplicação para apontamento de horas em atividades operacionais.

import customtkinter as ctk
import pandas as pd
from PIL import Image
import pystray
import threading
import os
import sys
from datetime import datetime, timedelta, time
import time as time_module
from datetime import datetime
import uuid
import queue
import shutil
from datetime import datetime, timedelta
import openpyxl
import time
from CTkScrollableDropdown import CTkScrollableDropdown
from config_manager import ConfigManager


# ==============================================================================
# --- RESOLUÇÃO DE CAMINHOS PARA O EXECUTÁVEL  ---
# ==============================================================================
def resource_path(relative_path):
    """ Retorna o caminho absoluto para o recurso, funcionando para dev e para o PyInstaller """
    try:
        # PyInstaller cria uma pasta temporária e armazena o caminho em _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


# ==============================================================================
# --- CONSTANTES E CONFIGURAÇÃO GLOBAL ---
# ==============================================================================
APP_VERSION = "2.2.0.0"  # Versão atualizada
APP_NAME = "TimeSheet Manager"
WINDOW_WIDTH = 520
WINDOW_HEIGHT_NORMAL = 550
WINDOW_HEIGHT_EXTENDED = 640
TASK_STATE_RUNNING = "running"
TASK_STATE_PAUSED = "paused"

# Diretório para armazenar dados do usuário
DATA_DIR = "tsm_data"

# Arquivos que serão criados/gerenciados no diretório de trabalho do usuário
FILE_CREDENTIALS = os.path.join(DATA_DIR, "credenciais.txt")
FILE_OPERATIONS_OBTENCAO = os.path.join(DATA_DIR, "operacoes_obtencao.xlsx")
FILE_OPERATIONS_RASTREIO = os.path.join(DATA_DIR, "operacoes_rastreio.xlsx")
FILE_TIMESHEET = os.path.join(DATA_DIR, "timesheet.xlsx")

# Arquivos de recurso que são empacotados com a aplicação (read-only)
FILE_DIARIOS = resource_path("diarios.xlsx")
ICON_FILE = resource_path("icon.ico")

TIMESHEET_COLUMNS = [
    "Data", "Nome Operador", "Email", "UF", "Caderno", "Operação",
    "Hora Início", "Hora Fim", "Tempo Gasto", "Observações"
]

OPERATIONS_TRIGGER_NOTEBOOK = {"TRATAMENTO"}
OBSERVATION_OPTIONS = [
    "Erro ou Bug", "Alteração Sumário", "Alteração txt",
    "Ferramenta Auxiliar", "Revisão regras e assertivas", "Bookmarks Manuais"
]


# ==============================================================================
# --- CLASSES AUXILIARES E DE DIÁLOGO (REATORADAS) ---
# ==============================================================================
class BaseDialog(ctk.CTkToplevel):
    """Classe base para todos os diálogos, com posicionamento automático no canto inferior direito."""

    def __init__(self, master=None, title="Dialog", width=350, height=150):
        super().__init__(master)
        self.title(title)
        self.lift()
        self.attributes("-topmost", True)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.after(100, lambda: self.position_dialog(width, height))

        if master:
            self.transient(master)
        self.grab_set()

    def position_dialog(self, width, height):
        self.update_idletasks()

        # Centralizar a caixa de diálogo sobre a janela principal
        if self.master:
            master_x = self.master.winfo_rootx()
            master_y = self.master.winfo_rooty()
            master_width = self.master.winfo_width()
            master_height = self.master.winfo_height()

            # Calcular posição central
            x = master_x + (master_width - width) // 2
            y = master_y + (master_height - height) // 2
        else:
            # Fallback para tela inteira se não tiver master
            screen_width = self.winfo_screenwidth()
            screen_height = self.winfo_screenheight()
            x = (screen_width - width) // 2
            y = (screen_height - height) // 2

        self.geometry(f"{width}x{height}+{x}+{y}")
        self.lift()  # Garante que a janela fique em cima
        self.attributes("-topmost", True)  # Mantém no topo

    def _on_close(self):
        self.attributes("-topmost", False)  # Remove a propriedade topmost antes de destruir
        self.destroy()


class LoadingWindow(BaseDialog):
    def __init__(self, master):
        super().__init__(master, title="Carregando...", width=300, height=100)
        self.overrideredirect(True)
        main_frame = ctk.CTkFrame(self, corner_radius=10)
        main_frame.grid(row=0, column=0, sticky="nsew", padx=5, pady=5)
        main_frame.grid_rowconfigure(0, weight=1)
        main_frame.grid_columnconfigure(0, weight=1)
        label = ctk.CTkLabel(main_frame, text="Configurando a aplicação...\nPor favor, aguarde.", font=("", 14))
        label.grid(row=0, column=0, padx=20, pady=20, sticky="nsew")


class SetupWizard(BaseDialog):
    def __init__(self, master, callback):
        super().__init__(master, title="Configuração Inicial", width=400, height=250)
        self.callback = callback
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)

        ctk.CTkLabel(self, text="Bem-vindo ao TimeSheet Manager!", font=("", 16, "bold")).grid(row=0, column=0, padx=20,
                                                                                               pady=(20, 10))
        ctk.CTkLabel(self, text="Para começar, por favor, insira suas credenciais.", wraplength=380).grid(row=1,
                                                                                                          column=0,
                                                                                                          padx=20,
                                                                                                          pady=5)

        self.name_entry = ctk.CTkEntry(self, placeholder_text="Seu Nome Completo")
        self.name_entry.grid(row=2, column=0, padx=20, pady=5, sticky="ew")
        self.email_entry = ctk.CTkEntry(self, placeholder_text="seu.email@exemplo.com")
        self.email_entry.grid(row=3, column=0, padx=20, pady=5, sticky="ew")

        save_button = ctk.CTkButton(self, text="Salvar e Continuar", command=self._on_save)
        save_button.grid(row=4, column=0, padx=20, pady=20, sticky="ew")
        self.wait_window()

    def _on_save(self):
        name = self.name_entry.get().strip()
        email = self.email_entry.get().strip()

        if not name or not email or "@" not in email or "." not in email:
            CTkMessagebox(self, title="Erro", message="Por favor, preencha nome e e-mail válidos.")
            return

        self.callback(name, email)
        self.destroy()

    def _on_cancel(self):
        self.callback(None, None)
        self.destroy()


class CTkMessagebox(BaseDialog):
    def __init__(self, master, title="Mensagem", message="...", width=400, height=180, checkbox_text=None):
        super().__init__(master, title=title, width=width, height=height)
        self.checkbox_var = None

        label = ctk.CTkLabel(self, text=message, wraplength=width - 40)
        label.grid(row=0, column=0, padx=20, pady=20, sticky="nsew")

        button_frame = ctk.CTkFrame(self, fg_color="transparent")
        button_frame.grid(row=1, column=0, padx=20, pady=(0, 20), sticky="s")

        if checkbox_text:
            self.checkbox_var = ctk.BooleanVar()
            checkbox = ctk.CTkCheckBox(button_frame, text=checkbox_text, variable=self.checkbox_var)
            checkbox.pack(side="left", padx=(0, 20))

        button = ctk.CTkButton(button_frame, text="OK", command=self.destroy, width=100)
        button.pack(side="right")

        self.wait_window()

    def get_checkbox_state(self):
        return self.checkbox_var.get() if self.checkbox_var else False


class CTkRetryCancelMessagebox(BaseDialog):
    def __init__(self, parent, title, message):
        super().__init__(parent, title, width=400, height=160)
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)
        self.result = "cancel"

        label = ctk.CTkLabel(self, text=message, wraplength=380, justify="left")
        label.grid(row=0, column=0, padx=20, pady=20, sticky="nsew")

        button_frame = ctk.CTkFrame(self, fg_color="transparent")
        button_frame.grid(row=1, column=0, padx=20, pady=(0, 20), sticky="e")

        retry_button = ctk.CTkButton(button_frame, text="Tentar Novamente", command=self._on_retry)
        retry_button.pack(side="left", padx=(0, 10))
        cancel_button = ctk.CTkButton(button_frame, text="Cancelar", command=self._on_cancel, fg_color="gray50",
                                      hover_color="gray60")
        cancel_button.pack(side="left")
        self.wait_window()

    def _on_retry(self):
        self.result = "retry"
        self.destroy()

    def _on_cancel(self):
        self.result = "cancel"
        self.destroy()

    def get_result(self):
        return self.result


class CustomCTkInputDialog(ctk.CTkInputDialog):
    def __init__(self, *args, **kwargs):
        # Remover 'master' dos kwargs antes de passar para o construtor pai
        if 'master' in kwargs:
            self.master = kwargs.pop('master')
        else:
            self.master = None

        super().__init__(*args, **kwargs)

        # Configurar tamanho e posição
        self.update_idletasks()
        width = 400
        height = 200
        self.geometry(f"{width}x{height}")

        # Centralizar na janela principal
        if self.master:
            master_x = self.master.winfo_rootx()
            master_y = self.master.winfo_rooty()
            master_width = self.master.winfo_width()
            master_height = self.master.winfo_height()

            # Calcular posição central
            x = master_x + (master_width - width) // 2
            y = master_y + (master_height - height) // 2
        else:
            # Fallback para tela inteira se não tiver master
            screen_width = self.winfo_screenwidth()
            screen_height = self.winfo_screenheight()
            x = (screen_width - width) // 2
            y = (screen_height - height) // 2

        self.geometry(f"{width}x{height}+{x}+{y}")
        self.lift()  # Garante que a janela fique em cima
        self.attributes("-topmost", True)  # Mantém no topo

    def _on_closing(self):
        self.attributes("-topmost", False)  # Remove a propriedade topmost antes de destruir
        super()._on_closing()


# ==============================================================================
# --- GERENCIAMENTO DE DADOS (COM CACHE E SALVAMENTO OTIMIZADO) ---
# ==============================================================================

class DataManager:
    def __init__(self, root):
        self.root = root
        self._user_credentials = None
        self._operations = {}
        self._df_diarios = None
        self._provision_data_files()

    def _provision_data_files(self):
        """
        Garante que os arquivos de dados editáveis pelo usuário (operações, etc.) existam
        no diretório de dados. Se não existirem, os copia dos recursos internos
        (empacotados no .exe), permitindo que o usuário os personalize.
        """
        # Garante que o diretório de dados exista
        os.makedirs(DATA_DIR, exist_ok=True)

        # Arquivos que são empacotados e devem ser copiados para o espaço do usuário se ausentes.
        files_to_provision = [
            FILE_OPERATIONS_OBTENCAO,
            FILE_OPERATIONS_RASTREIO
        ]

        for file_name in files_to_provision:
            # O caminho de destino agora está dentro de DATA_DIR.
            if not os.path.exists(file_name):
                try:
                    # O caminho de origem é o arquivo empacotado, encontrado com resource_path() usando o nome base.
                    base_filename = os.path.basename(file_name)
                    bundled_path = resource_path(base_filename)
                    shutil.copy(bundled_path, file_name)
                except FileNotFoundError:
                    # Fallback: se o arquivo não estiver no pacote, cria um padrão mínimo.
                    base_filename = os.path.basename(file_name)
                    print(f"AVISO: Recurso '{base_filename}' não encontrado. Criando um arquivo padrão.")
                    if file_name == FILE_OPERATIONS_OBTENCAO:
                        pd.DataFrame({"OPERACAO": ["REUNIÃO", "EXECUTANDO DRIVER MANUAL"]}).to_excel(file_name,
                                                                                                     index=False)
                    elif file_name == FILE_OPERATIONS_RASTREIO:
                        pd.DataFrame({"OPERACAO": ["TRATAMENTO", "ALMOÇO", "PAUSA"]}).to_excel(file_name, index=False)
                except Exception as e:
                    print(f"ERRO: Não foi possível provisionar o arquivo '{file_name}': {e}")

        # Garante que o arquivo timesheet exista, criando-o se necessário.
        if not os.path.exists(FILE_TIMESHEET):
            pd.DataFrame(columns=TIMESHEET_COLUMNS).to_excel(FILE_TIMESHEET, index=False)

    def load_user_credentials(self):
        if self._user_credentials:
            return self._user_credentials
        try:
            with open(FILE_CREDENTIALS, "r", encoding="utf-8") as f:
                name = f.readline().strip()
                email = f.readline().strip()
            if not name or not email or "seu.email" in email or "Seu Nome" in name:
                return None, None
            self._user_credentials = (name, email)
            return name, email
        except FileNotFoundError:
            return None, None

    def save_user_credentials(self, name, email):
        try:
            with open(FILE_CREDENTIALS, "w", encoding="utf-8") as f:
                f.write(f"{name}\n")
                f.write(f"{email}\n")
            self._user_credentials = (name, email)
            return True
        except IOError:
            return False

    def load_operations(self, use_obtencao, use_rastreio):
        cache_key = f"{use_obtencao}-{use_rastreio}"
        if cache_key in self._operations:
            return self._operations[cache_key]

        ops_list = []
        files_to_load = []
        if use_obtencao: files_to_load.append(FILE_OPERATIONS_OBTENCAO)
        if use_rastreio: files_to_load.append(FILE_OPERATIONS_RASTREIO)

        for file_path in files_to_load:
            try:
                ops_list.extend(pd.read_excel(file_path)["OPERACAO"].tolist())
            except (FileNotFoundError, KeyError, Exception) as e:
                CTkMessagebox(master=self.root, title="Erro de Leitura",
                              message=f"Não foi possível ler '{os.path.basename(file_path)}'.\n\nVerifique se o arquivo existe e não está corrompido.\nDetalhes: {e}")

        sorted_ops = sorted(list(set(ops_list)))
        self._operations[cache_key] = sorted_ops
        return sorted_ops

    def load_diarios_data(self):
        if self._df_diarios is not None:
            return self._df_diarios
        try:
            df = pd.read_excel(FILE_DIARIOS)
            # Verificar se as colunas necessárias existem
            required_columns = ["uf", "Nome Caderno", "Horario Liberacao"]
            if not all(col in df.columns for col in required_columns):
                missing = [col for col in required_columns if col not in df.columns]
                CTkMessagebox(master=self.root, title="Erro de Dados",
                              message=f"O arquivo '{os.path.basename(FILE_DIARIOS)}' não contém as colunas necessárias: {', '.join(missing)}.")
                return None

            # Garantir que a coluna de horário seja do tipo datetime
            if "Horario Liberacao" in df.columns:
                # Converter para datetime se for string
                if df["Horario Liberacao"].dtype == object:
                    df["Horario Liberacao"] = pd.to_datetime(df["Horario Liberacao"], errors='coerce',
                                                             format='%H:%M:%S').dt.time

            self._df_diarios = df
            return df
        except FileNotFoundError:
            CTkMessagebox(master=self.root, title="Erro Crítico",
                          message=f"Não foi possível encontrar o arquivo de dados '{os.path.basename(FILE_DIARIOS)}'. A aplicação não pode continuar.")
            self.root.quit()
            return None

    def save_operations(self, file_path, operations_list):
        try:
            pd.DataFrame({"OPERACAO": operations_list}).to_excel(file_path, index=False)
            self.clear_operations_cache()
            return True
        except Exception as e:
            CTkMessagebox(self.root, title="Erro ao Salvar",
                          message=f"Não foi possível salvar as operações em {os.path.basename(file_path)}.\n\nDetalhes: {e}")
            return False

    def clear_operations_cache(self):
        self._operations = {}

    def save_timesheet_record(self, record: dict):
        while True:
            try:
                workbook = openpyxl.load_workbook(FILE_TIMESHEET)
                sheet = workbook.active
                row_to_append = [record.get(col, "") for col in TIMESHEET_COLUMNS]
                sheet.append(row_to_append)
                workbook.save(FILE_TIMESHEET)
                return True
            except PermissionError:
                dialog = CTkRetryCancelMessagebox(
                    self.root, title="Arquivo em Uso",
                    message=f"Não foi possível salvar. O arquivo '{os.path.basename(FILE_TIMESHEET)}' está aberto em outro programa.\n\nPor favor, feche o arquivo para continuar."
                )
                if dialog.get_result() == "retry":
                    continue
                else:
                    return False
            except Exception as e:
                CTkMessagebox(master=self.root, title="Erro ao Salvar",
                              message=f"Ocorreu um erro inesperado ao salvar o registro: {e}")
                return False


# ==============================================================================
# --- FRAMES DA INTERFACE GRÁFICA (GUI) ---
# ==============================================================================

class SetupFrame(ctk.CTkFrame):
    """Frame inicial de boas-vindas para selecionar as frentes de trabalho."""

    def __init__(self, parent, user_name, continue_command):
        super().__init__(parent)
        self.pack(padx=20, pady=20, fill="both", expand=True)
        ctk.CTkLabel(self, text=f"Bem-vindo ao {APP_NAME},", font=("", 16)).pack(pady=(20, 5))
        ctk.CTkLabel(self, text=user_name, font=("", 18, "bold"), text_color=("green", "#2CC985")).pack(pady=(0, 20))
        ctk.CTkLabel(self, text="Selecione suas frentes de trabalho:").pack(pady=(10, 5))
        self.check_obtencao = ctk.CTkCheckBox(self, text="Obtenção de dados / Download")
        self.check_obtencao.pack(pady=5, anchor="w", padx=40)
        self.check_obtencao.select()
        self.check_rastreio = ctk.CTkCheckBox(self, text="Rastreio de Cadernos /  Tratamento")
        self.check_rastreio.pack(pady=5, anchor="w", padx=40)
        self.check_rastreio.select()
        ctk.CTkButton(self, text="Continuar", command=lambda: continue_command({
            "obtencao": self.check_obtencao.get() == 1,
            "rastreio": self.check_rastreio.get() == 1
        })).pack(pady=20, padx=40, fill="x")


class MainApplicationFrame(ctk.CTkFrame):
    def __init__(self, master, user_name, user_email, operations, df_diarios, data_manager, active_tasks,
                 finished_today):
        super().__init__(master)
        self.user_name = user_name
        self.user_email = user_email
        self.data_manager = data_manager

        self.active_tasks = active_tasks
        self.finished_today = finished_today

        self.queue = queue.Queue()

        self.update_configuration(operations, df_diarios)
        self._create_widgets()

        self._update_active_tasks_ui()
        self._update_finished_tasks_ui()

        self.status_bar.configure(text="Pronto.")
        self._update_timers()

        self._check_release_times()

    def update_configuration(self, operations, df_diarios):
        self.operations_list = operations
        self.df_diarios = df_diarios if df_diarios is not None else pd.DataFrame(columns=["uf", "Nome Caderno"])

        if hasattr(self, "op_combobox"):
            self.op_combobox.configure(values=self.operations_list)
            self.op_combobox.set("")
            notebook_list = sorted(self.df_diarios["Nome Caderno"].unique().tolist())
            self.notebook_combobox.configure(values=notebook_list)
            self.notebook_combobox.set("")
            self._on_operation_select("")

    def _create_widgets(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(4, weight=1)
        self.control_frame = ctk.CTkFrame(self)
        self.control_frame.grid(row=0, column=0, padx=10, pady=10, sticky="ew")
        self.control_frame.grid_columnconfigure(1, weight=1)
        self.op_label = ctk.CTkLabel(self.control_frame, text="Operação:")
        self.op_label.grid(row=0, column=0, padx=10, pady=10, sticky="w")

        op_list = self.operations_list
        self.op_combobox = CTkScrollableDropdown(
            self.control_frame, values=op_list, command=self._on_operation_select,
            autocomplete=True, placeholder_text="Selecione ou busque...",
            width=300  # Adicione este parâmetro
        )
        self.op_combobox.grid(row=0, column=1, padx=10, pady=10, sticky="ew")

        self.filter_frame = ctk.CTkFrame(self.control_frame, fg_color="transparent")
        self.filter_frame.grid_columnconfigure(1, weight=1)
        self.uf_label = ctk.CTkLabel(self.filter_frame, text="UF:")
        self.uf_label.grid(row=0, column=0, padx=10, pady=(10, 5), sticky="w")

        uf_list = ["Todos"] + sorted(self.df_diarios["uf"].dropna().unique().tolist())
        self.uf_combobox = CTkScrollableDropdown(
            self.filter_frame, values=uf_list, command=self._on_uf_select,
            autocomplete=True, placeholder_text="Todos"
        )
        self.uf_combobox.grid(row=0, column=1, padx=10, pady=(10, 5), sticky="ew")
        self.uf_combobox.set("Todos")

        self.notebook_label = ctk.CTkLabel(self.filter_frame, text="Vincular Caderno:")
        self.notebook_label.grid(row=1, column=0, padx=10, pady=(5, 10), sticky="w")
        notebook_list = sorted(self.df_diarios["Nome Caderno"].unique().tolist())
        self.notebook_combobox = CTkScrollableDropdown(
            self.filter_frame, values=notebook_list, state="disabled", autocomplete=True,
            placeholder_text="Digite para buscar..."
        )
        self.notebook_combobox.grid(row=1, column=1, padx=10, pady=(5, 10), sticky="ew")
        self.start_button = ctk.CTkButton(self, text="Iniciar Operação", command=self._start_task, state="disabled")
        self.start_button.grid(row=1, column=0, padx=10, pady=10, sticky="ew")

        ctk.CTkFrame(self, height=2, fg_color="gray30").grid(row=2, column=0, padx=10, pady=5, sticky="ew")

        self.tab_view = ctk.CTkTabview(self, anchor="w")
        self.tab_view.grid(row=3, column=0, rowspan=2, padx=10, pady=(0, 5), sticky="nsew")
        self.tab_view.add("Operações em Andamento")
        self.tab_view.add("Operações Finalizadas (Hoje)")

        self.tasks_frame = ctk.CTkScrollableFrame(self.tab_view.tab("Operações em Andamento"))
        self.tasks_frame.pack(fill="both", expand=True)

        self.finished_tasks_frame = ctk.CTkScrollableFrame(self.tab_view.tab("Operações Finalizadas (Hoje)"))
        self.finished_tasks_frame.pack(fill="both", expand=True)

        self.status_bar = ctk.CTkLabel(self, text="Pronto para iniciar.", text_color="gray", anchor="w")
        self.status_bar.grid(row=5, column=0, padx=10, pady=5, sticky="ew")

    def _update_timers(self):
        current_time = datetime.now()

        for card in self.tasks_frame.winfo_children():
            if hasattr(card, "task_id"):
                task = next((t for t in self.active_tasks if t["id"] == card.task_id), None)
                if task and hasattr(card, "timer_label"):
                    if task["state"] == TASK_STATE_RUNNING:
                        elapsed = current_time - task["start_time"] - task["total_paused_time"]
                    else:
                        # Se estiver pausado, não incrementa o tempo
                        if task["paused_time"]:
                            paused_duration = current_time - task["paused_time"]
                            elapsed = current_time - task["start_time"] - task["total_paused_time"] - paused_duration
                        else:
                            elapsed = current_time - task["start_time"] - task["total_paused_time"]

                    elapsed_str = str(elapsed).split('.')[0]
                    card.timer_label.configure(text=f"Tempo: {elapsed_str}")

                    # Alerta visual para tarefas com mais de 1 hora
                    if elapsed.total_seconds() > 3600:  # 1 hora em segundos
                        card.timer_label.configure(text_color=("red", "#ff6b6b"))

                        # Piscar o card a cada 2 segundos se ultrapassou 1 hora
                        if int(elapsed.total_seconds()) % 2 == 0:
                            card.configure(border_color=("red", "#ff6b6b"), border_width=2)
                        else:
                            card.configure(border_color=("gray70", "gray70"), border_width=1)
                    else:
                        card.timer_label.configure(text_color=("gray", "gray70"))
                        card.configure(border_color=("gray70", "gray70"), border_width=1)

                    # Adicionar alerta visual para proximidade do horário de liberação
                    if task["operation"] == "TRATAMENTO" and task["release_time"]:
                        release_time = task["release_time"]
                        now = datetime.now()
                        release_datetime = datetime.combine(now.date(), release_time)

                        # Se o horário de liberação já passou para hoje, considerar o dia seguinte
                        if release_datetime < now:
                            release_datetime = datetime.combine(now.date() + timedelta(days=1), release_time)

                        time_diff = (release_datetime - now).total_seconds() / 60  # em minutos

                        # Atualizar o texto do horário de liberação no card, se existir
                        if hasattr(card, "release_label"):
                            if time_diff <= 60:  # Menos de 1 hora
                                card.release_label.configure(
                                    text=f"⚠️ Liberação: {release_time.strftime('%H:%M')} (faltam {int(time_diff)} min)",
                                    text_color=("red", "#ff6b6b")
                                )
                            else:
                                card.release_label.configure(
                                    text=f"Liberação: {release_time.strftime('%H:%M')} (faltam {int(time_diff / 60)} horas)",
                                    text_color=("gray", "gray70")
                                )

                        if task["operation"] == "TRATAMENTO" and task["release_time"]:
                            release_time = task["release_time"]
                            now = datetime.now()
                            release_datetime = datetime.combine(now.date(), release_time)

                            # Se o horário de liberação já passou para hoje
                            if release_datetime < now:
                                # Mostrar como atrasado
                                if hasattr(card, "release_label"):
                                    card.release_label.configure(
                                        text=f"⚠️ ATRASO: Liberação era {release_time.strftime('%H:%M')}",
                                        text_color=("red", "#ff6b6b")
                                    )
                                    # Piscar o card para indicar atraso crítico
                                    if int(elapsed.total_seconds()) % 2 == 0:
                                        card.configure(border_color=("red", "#ff6b6b"), border_width=2)
                                    else:
                                        card.configure(border_color=("gray70", "gray70"), border_width=1)
                            else:
                                # Calcular quanto tempo falta
                                time_diff = (release_datetime - now).total_seconds() / 60  # em minutos

                                # Atualizar o texto do horário de liberação no card, se existir
                                if hasattr(card, "release_label"):
                                    if time_diff <= 60:  # Menos de 1 hora
                                        card.release_label.configure(
                                            text=f"⚠️ Liberação: {release_time.strftime('%H:%M')} (faltam {int(time_diff)} min)",
                                            text_color=("red", "#ff6b6b")
                                        )
                                    else:
                                        card.release_label.configure(
                                            text=f"Liberação: {release_time.strftime('%H:%M')} (faltam {int(time_diff / 60)} horas)",
                                            text_color=("gray", "gray70")
                                        )

        self.after(1000, self._update_timers)

    def _on_operation_select(self, op: str):
        if op:
            self.op_combobox._hide_dropdown()

        self.start_button.configure(state="normal" if op else "disabled")
        if op in OPERATIONS_TRIGGER_NOTEBOOK:
            self.filter_frame.grid(row=1, column=0, columnspan=2, sticky="ew", padx=0, pady=0, in_=self.control_frame)
            self.uf_combobox.set("Todos")
            self._update_notebook_list()
            self.filter_frame.grid(row=1, column=0, columnspan=2, sticky="ew", padx=0, pady=0, in_=self.control_frame)
            self.uf_combobox.set("Todos")
            self._update_notebook_list()
        else:
            self.filter_frame.grid_remove()
            self.uf_combobox.set("Todos")
            self.notebook_combobox.set("")
            self.filter_frame.grid_remove()
            self.uf_combobox.set("Todos")
            self.notebook_combobox.set("")

    def _update_notebook_list(self, uf_filter=None):
        df_filtered = self.df_diarios
        if uf_filter and uf_filter != "Todos":
            df_filtered = self.df_diarios[self.df_diarios["uf"] == uf_filter]
        notebook_list = sorted(df_filtered["Nome Caderno"].unique().tolist())
        self.notebook_combobox.configure(values=notebook_list, state="normal" if notebook_list else "disabled")
        self.notebook_combobox.set("")
        if not notebook_list:
            self.notebook_combobox.entry.configure(placeholder_text="Nenhum caderno encontrado")

    def _on_uf_select(self, selected_uf: str):
        if selected_uf:
            self.uf_combobox._hide_dropdown()
        self._update_notebook_list(uf_filter=selected_uf)

    def _start_task(self):
        op = self.op_combobox.get()
        if not op: return

        task = {
            "id": str(uuid.uuid4()),
            "operation": op,
            "start_time": datetime.now(),
            "notebook": None,
            "uf": None,
            "observation_vars": {},
            "state": TASK_STATE_RUNNING,
            "paused_time": None,
            "total_paused_time": timedelta(0),
            "expanded": False,
            "has_observations": False,
            "release_time": None,  # Adicionar campo para horário de liberação
            "alert_1h_shown": False,  # Flag para controle de alertas
            "alert_30min_shown": False  # Flag para controle de alertas
        }

        if op in OPERATIONS_TRIGGER_NOTEBOOK:
            notebook_name = self.notebook_combobox.get()
            if not notebook_name or "Nenhum caderno" in notebook_name:
                CTkMessagebox(self.master, title="Aviso", message="Um caderno deve ser vinculado para esta operação.")
                return
            match_row = self.df_diarios[self.df_diarios["Nome Caderno"] == notebook_name]
            if not match_row.empty:
                task.update(notebook=notebook_name, uf=match_row.iloc[0]["uf"])
                # Adicionar horário de liberação se disponível
                if "Horario Liberacao" in match_row.columns and not pd.isna(match_row.iloc[0]["Horario Liberacao"]):
                    task["release_time"] = match_row.iloc[0]["Horario Liberacao"]
                task["observation_vars"] = {opt: ctk.BooleanVar() for opt in OBSERVATION_OPTIONS}
                task["add_custom_observation_var"] = ctk.BooleanVar(value=False)
                task["no_observations_var"] = ctk.BooleanVar(value=False)
            else:
                return

        self.active_tasks.append(task)
        self._update_active_tasks_ui()
        self.op_combobox.set("")
        self.notebook_combobox.set("")
        self._on_operation_select("")
        self.status_bar.configure(text=f"Operação iniciada. {len(self.active_tasks)} tarefa(s) ativa(s).")

    def _finish_task(self, task_id):
        task_to_finish = next((t for t in self.active_tasks if t["id"] == task_id), None)
        if not task_to_finish: return

        # Inicializa observations com valor padrão
        observations = ""

        # Para operações de tratamento, verificar se tem observações
        if task_to_finish["operation"] in OPERATIONS_TRIGGER_NOTEBOOK and not task_to_finish[
            "no_observations_var"].get():
            if task_to_finish["add_custom_observation_var"].get():
                # Coleta observações marcadas
                checked_obs = "; ".join([txt for txt, var in task_to_finish["observation_vars"].items() if var.get()])

                # Sempre perguntar por observações adicionais quando "Adicionar Observação" estiver marcado
                dialog = CustomCTkInputDialog(text="Observações adicionais (opcional):", title="Finalizar Operação")
                additional_obs = dialog.get_input()
                # Se o usuário cancelou, retornar sem finalizar a tarefa
                if additional_obs is None:  # None é retornado quando o usuário cancela
                    return
                additional_obs = additional_obs or ""  # Convert None to empty string if needed

                # Combina todas as observações
                obs_parts = [obs for obs in (checked_obs, additional_obs) if obs]
                observations = "; ".join(obs_parts)
        elif task_to_finish["operation"] in OPERATIONS_TRIGGER_NOTEBOOK and task_to_finish["no_observations_var"].get():
            observations = "Sem observações"

        # Calcular o tempo real (considerando pausas)
        end_time = datetime.now()
        if task_to_finish["state"] == TASK_STATE_PAUSED and task_to_finish["paused_time"]:
            paused_duration = end_time - task_to_finish["paused_time"]
            task_to_finish["total_paused_time"] += paused_duration

        # Tempo total é o tempo decorrido menos o tempo total de pausa
        total_time = end_time - task_to_finish["start_time"] - task_to_finish["total_paused_time"]

        record = {
            "Data": task_to_finish["start_time"].strftime("%Y-%m-%d"), "Nome Operador": self.user_name,
            "Email": self.user_email, "UF": task_to_finish.get("uf") or "",
            "Caderno": task_to_finish.get("notebook") or "", "Operação": task_to_finish["operation"],
            "Hora Início": task_to_finish["start_time"].strftime("%H:%M:%S"),
            "Hora Fim": end_time.strftime("%H:%M:%S"),
            "Tempo Gasto": str(total_time).split(".")[0],
            "Observações": observations
        }

        if self.data_manager.save_timesheet_record(record):
            CTkMessagebox(master=self, title="Sucesso", message="Operação finalizada e salva!")
            self.active_tasks.remove(task_to_finish)
            self.finished_today.append(record)
            self._update_finished_tasks_ui()
            self._update_active_tasks_ui()
            status_text = f"{len(self.active_tasks)} tarefa(s) ativa(s)." if self.active_tasks else "Nenhuma tarefa ativa."
            self.status_bar.configure(text=status_text)
        else:
            self.status_bar.configure(text=f"Falha ao salvar. {len(self.active_tasks)} tarefa(s) ativa(s).")

    def _update_active_tasks_ui(self):
        for widget in self.tasks_frame.winfo_children():
            widget.destroy()
        if not self.active_tasks:
            ctk.CTkLabel(self.tasks_frame, text="Nenhuma operação em andamento.").pack(pady=20)
            return
        for task in sorted(self.active_tasks, key=lambda t: t["start_time"]):
            self._create_task_card(task)

    def cleanup_resources(self):
        """Libera recursos em memória que não estão sendo utilizados"""
        # Limpar caches quando não necessários
        self._df_diarios = None
        self._operations = {}
        gc.collect()  # Forçar coleta de lixo

    def _check_release_times(self):
        """Verifica os horários de liberação dos cadernos em tratamento e exibe alertas quando necessário."""
        current_time = datetime.now().time()

        for task in self.active_tasks:
            # Verificar apenas tarefas de tratamento com horário de liberação definido
            if task["operation"] == "TRATAMENTO" and task["release_time"] and task["state"] == TASK_STATE_RUNNING:
                release_time = task["release_time"]

                # Converter para datetime para facilitar a comparação
                now = datetime.now()
                release_datetime = datetime.combine(now.date(), release_time)

                # Calcular tempo restante até a liberação
                time_diff = (release_datetime - now).total_seconds() / 60  # em minutos

                # Alerta de 1 hora
                if 59 <= time_diff <= 61 and not task["alert_1h_shown"]:
                    task["alert_1h_shown"] = True
                    notebook_name = task.get("notebook", "")
                    CTkMessagebox(
                        self.master,
                        title="⚠️ Alerta de Horário",
                        message=f"⚠️ ATENÇÃO ⚠️\n\nFalta aproximadamente 1 hora para o horário de liberação do caderno:\n\n{notebook_name}\n\nHorário de liberação: {release_time.strftime('%H:%M:%S')}",
                        width=420,
                        height=240
                    )

                # Alerta de 30 minutos
                elif 29 <= time_diff <= 31 and not task["alert_30min_shown"]:
                    task["alert_30min_shown"] = True
                    notebook_name = task.get("notebook", "")
                    CTkMessagebox(
                        self.master,
                        title="⚠️ ALERTA URGENTE",
                        message=f"⚠️ ATENÇÃO URGENTE ⚠️\n\nFaltam apenas 30 minutos para o horário de liberação do caderno:\n\n{notebook_name}\n\nHorário de liberação: {release_time.strftime('%H:%M:%S')}",
                        width=420,
                        height=240
                    )

        # Verificar novamente após 1 minuto
        self.after(60000, self._check_release_times)  # 60000 ms = 1 minuto

    def _create_task_card(self, task):
        card = ctk.CTkFrame(self.tasks_frame, border_width=1)
        card.pack(fill="x", padx=5, pady=5)
        card.task_id = task["id"]

        # Frame principal (sempre visível)
        main_frame = ctk.CTkFrame(card, fg_color="transparent")
        main_frame.pack(fill="x", padx=10, pady=5)
        main_frame.columnconfigure(0, weight=4)  # Aumentado o peso da coluna de texto
        main_frame.columnconfigure(1, weight=1)  # Coluna dos botões recebe menos espaço

        # Linha superior com título e botões
        details_text = f"{task['operation']}"
        if task.get("notebook"):
            details_text += f"  |  Caderno: {task['notebook']} ({task['uf']})"

        details_label = ctk.CTkLabel(main_frame, text=details_text, font=("", 14, "bold"), anchor="w", wraplength=500)
        details_label.grid(row=0, column=0, sticky="ew", padx=(0, 10))

        buttons_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
        buttons_frame.grid(row=0, column=1, sticky="e", padx=(10, 0))

        # Informações de tempo (sempre visíveis)
        time_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
        time_frame.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(5, 0))
        time_frame.columnconfigure(0, weight=1)

        start_label = ctk.CTkLabel(time_frame, text=f"Início: {task['start_time']:%H:%M:%S}", anchor="w")
        start_label.grid(row=0, column=0, sticky="w")

        card.timer_label = ctk.CTkLabel(time_frame, text="Tempo: 0:00:00", text_color="gray", anchor="w")
        card.timer_label.grid(row=0, column=1, sticky="e", padx=(10, 0))

        # Adicionar informação de horário de liberação para tarefas de tratamento
        if task["operation"] == "TRATAMENTO" and task.get("release_time"):
            release_time = task["release_time"]
            card.release_label = ctk.CTkLabel(time_frame, text=f"Liberação: {task['release_time'].strftime('%H:%M')}",
                                              text_color="gray", anchor="w")
            card.release_label.grid(row=1, column=0, columnspan=2, sticky="w", pady=(2, 0))

        # Estado visual (cor do card)
        if task["state"] == TASK_STATE_PAUSED:
            card.configure(fg_color=("lightgray", "gray30"))
        else:
            card.configure(fg_color=("white", "gray20"))

        # Botão de expandir/colapsar
        expand_text = "Retrair" if task.get("expanded", False) else "Expandir"
        expand_btn = ctk.CTkButton(buttons_frame, text=expand_text, width=80, height=30,
                                   command=lambda t_id=task["id"]: self._toggle_expand_task(t_id))
        expand_btn.pack(side="left", padx=(0, 5))

        # Botão de pausar/continuar
        pause_text = "Continuar" if task["state"] == TASK_STATE_PAUSED else "Pausar"
        pause_btn = ctk.CTkButton(buttons_frame, text=pause_text, width=80, height=30,
                                  command=lambda t_id=task["id"]: self._toggle_pause_task(t_id))
        pause_btn.pack(side="left", padx=(0, 5))

        # Botão de finalizar
        finish_btn = ctk.CTkButton(buttons_frame, text="Finalizar", width=80, height=30,
                                   command=lambda t_id=task["id"]: self._finish_task(t_id))

        # Desabilitar botão de finalizar para tratamento sem observações
        if task["operation"] in OPERATIONS_TRIGGER_NOTEBOOK and not task.get("has_observations", False):
            finish_btn.configure(state="disabled")

        finish_btn.pack(side="left")

        # Frame de detalhes (visível apenas quando expandido)
        details_container = ctk.CTkFrame(card, fg_color=("gray95", "gray25"))

        if task.get("expanded", False) and task["operation"] in OPERATIONS_TRIGGER_NOTEBOOK:
            details_container.pack(fill="x", padx=10, pady=5)

            ctk.CTkFrame(details_container, height=2, fg_color="gray50").pack(fill="x", padx=10, pady=5)

            obs_frame = ctk.CTkFrame(details_container, fg_color="transparent")
            obs_frame.pack(fill="x", padx=10, pady=(0, 5))
            obs_frame.columnconfigure((0, 1), weight=1, uniform="obs_cols")

            # Opção "Sem Observações"
            no_obs_check = ctk.CTkCheckBox(obs_frame, text="Sem Observações",
                                           variable=task["no_observations_var"],
                                           command=lambda t_id=task["id"]: self._update_observation_state(t_id))
            no_obs_check.grid(row=0, column=0, sticky="w", pady=(2, 8), padx=5)

            # Opção "Adicionar Observação"
            add_obs_check = ctk.CTkCheckBox(obs_frame, text="Adicionar Observação",
                                            variable=task["add_custom_observation_var"],
                                            command=lambda t_id=task["id"]: self._update_observation_state(t_id))
            add_obs_check.grid(row=0, column=1, sticky="w", pady=(2, 8), padx=5)

            # Checkboxes de observações (visíveis apenas se "Adicionar Observação" estiver marcado)
            if task["add_custom_observation_var"].get():
                options_frame = ctk.CTkFrame(details_container, fg_color="transparent")
                options_frame.pack(fill="x", padx=10, pady=(0, 5))
                options_frame.columnconfigure((0, 1), weight=1, uniform="obs_cols")

                for i, (text, var) in enumerate(task["observation_vars"].items()):
                    row, col = divmod(i, 2)
                    ctk.CTkCheckBox(options_frame, text=text, variable=var,
                                    command=lambda t_id=task["id"]: self._update_observation_state(t_id)
                                    ).grid(row=row, column=col, sticky="w", pady=2, padx=5)

            # Adicionar label para informação de horário de liberação
            if task["operation"] == "TRATAMENTO" and "release_time" in task and task["release_time"]:
                card.release_label = ctk.CTkLabel(time_frame,
                                                  text=f"Liberação: {task['release_time'].strftime('%H:%M')}",
                                                  text_color="gray", anchor="w")
                card.release_label.grid(row=3, column=0, sticky="w")

    def _toggle_expand_task(self, task_id):
        task = next((t for t in self.active_tasks if t["id"] == task_id), None)
        if task:
            task["expanded"] = not task.get("expanded", False)
            self._update_active_tasks_ui()

    def _toggle_pause_task(self, task_id):
        task = next((t for t in self.active_tasks if t["id"] == task_id), None)
        if not task: return

        current_time = datetime.now()

        if task["state"] == TASK_STATE_RUNNING:
            task["state"] = TASK_STATE_PAUSED
            task["paused_time"] = current_time
        else:
            task["state"] = TASK_STATE_RUNNING
            if task["paused_time"]:
                paused_duration = current_time - task["paused_time"]
                task["total_paused_time"] += paused_duration
                task["paused_time"] = None

        self._update_active_tasks_ui()

    def _update_observation_state(self, task_id):
        task = next((t for t in self.active_tasks if t["id"] == task_id), None)
        if not task: return

        # Verificar se "Sem Observações" foi marcado
        if task["no_observations_var"].get():
            # Desmarcar "Adicionar Observação"
            task["add_custom_observation_var"].set(False)
            task["has_observations"] = True
        else:
            # Verificar se "Adicionar Observação" foi marcado
            if task["add_custom_observation_var"].get():
                # Alterar esta linha para definir has_observations como True
                # quando "Adicionar Observação" estiver marcado, independentemente
                # dos checkboxes específicos
                task["has_observations"] = True
            else:
                task["has_observations"] = False

        self._update_active_tasks_ui()

    def _update_finished_tasks_ui(self):
        for widget in self.finished_tasks_frame.winfo_children():
            widget.destroy()

        if not self.finished_today:
            ctk.CTkLabel(self.finished_tasks_frame, text="Nenhuma operação finalizada hoje.").pack(pady=20)
            return

        for record in sorted(self.finished_today, key=lambda r: r["Hora Início"]):
            card = ctk.CTkFrame(self.finished_tasks_frame)
            card.pack(fill="x", padx=5, pady=5)

            op_text = record["Operação"]
            if record.get("Caderno"):
                op_text += f" ({record['Caderno']})"

            ctk.CTkLabel(card, text=op_text, anchor="w", font=("", 12, "bold")).pack(fill="x", padx=10, pady=(5, 0))

            time_text = f"Início: {record['Hora Início']}  |  Fim: {record['Hora Fim']}  |  Duração: {record['Tempo Gasto']}"
            ctk.CTkLabel(card, text=time_text, anchor="w", text_color="gray").pack(fill="x", padx=10, pady=(0, 5))


# ==============================================================================
# --- CLASSE PRINCIPAL DA APLICAÇÃO ---
# ==============================================================================

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.withdraw()

        self.config_manager = ConfigManager()

        loading_window = LoadingWindow(self)
        self.update()

        self.data_manager = DataManager(self)

        loading_window.destroy()
        self.deiconify()

        self.user_name, self.user_email = self.data_manager.load_user_credentials()

        self.tray_icon = None
        self.settings_window = None
        self.setup_frame = None
        self.main_frame = None
        self.footer_frame = None
        self.current_theme = "blue"
        self.current_selections = None

        self.active_tasks = []
        self.finished_today = []

        self._configure_window()

        if not self.user_name or not self.user_email:
            self.show_setup_wizard()
        else:
            self.show_setup_frame()

    def show_setup_wizard(self):
        self.withdraw()
        SetupWizard(self, self.handle_wizard_result)

    def handle_wizard_result(self, name, email):
        if name and email:
            if self.data_manager.save_user_credentials(name, email):
                self.user_name, self.user_email = name, email
                self.deiconify()
                self.show_setup_frame()
            else:
                self.quit()
        else:
            self.quit()

    def _on_window_configure(self, event):
        # Ignorar eventos que não são da janela principal
        if event.widget != self:
            return

        # Armazenar apenas a cada 500ms para evitar sobrecarga
        current_time = time.time()
        if not hasattr(self, "_last_configure_time") or current_time - self._last_configure_time > 0.5:
            self._last_configure_time = current_time

            # Armazenar geometria atual
            geometry = self.geometry()
            self.config_manager.set("window_geometry", geometry)

    def _configure_window(self):
        self.title(APP_NAME)
        self.geometry(f"{WINDOW_WIDTH}x{WINDOW_HEIGHT_NORMAL}")
        if os.path.exists(ICON_FILE):
            self.iconbitmap(ICON_FILE)
        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme(self.current_theme)
        self.protocol("WM_DELETE_WINDOW", self._hide_or_quit)

        # Adicionar esta linha para definir o tamanho mínimo da janela
        self.minsize(WINDOW_WIDTH, WINDOW_HEIGHT_NORMAL)

        # Alterar esta linha para permitir redimensionamento
        self.resizable(True, True)

    def _position_window_bottom_right(self):
        saved_geometry = self.config_manager.get("window_geometry")

        if saved_geometry:
            # Manter a geometria salva
            return
        else:
            self.update_idletasks()
            screen_width = self.winfo_screenwidth()
            screen_height = self.winfo_screenheight()
            x = screen_width - self.winfo_width() - 10
            y = screen_height - self.winfo_height() - 80
            self.geometry(f"+{x}+{y}")

    def show_setup_frame(self, selections=None):
        if self.main_frame:
            self.main_frame.destroy()
            self.main_frame = None
        if self.footer_frame:
            self.footer_frame.destroy()
            self.footer_frame = None
        if self.setup_frame:
            self.setup_frame.destroy()
            self.setup_frame = None

        self.title(APP_NAME)
        self.setup_frame = SetupFrame(self, user_name=self.user_name, continue_command=self.show_main_frame)
        self._position_window_bottom_right()
        self.lift()
        self.focus_force()

    def show_main_frame(self, selections):
        if not selections["obtencao"] and not selections["rastreio"]:
            return

        self.current_selections = selections

        operations = self.data_manager.load_operations(selections["obtencao"], selections["rastreio"])
        df_diarios = self.data_manager.load_diarios_data()

        # Se o df_diarios for None, significa que o arquivo não pôde ser carregado e o app já deve ter sido encerrado.
        if df_diarios is None:
            return

        if self.setup_frame:
            self.setup_frame.destroy()
            self.setup_frame = None

        if self.main_frame is None:
            self.main_frame = MainApplicationFrame(self, self.user_name, self.user_email, operations, df_diarios,
                                                   self.data_manager, self.active_tasks, self.finished_today)
            self._create_footer()
            self._setup_system_tray()
        else:
            self.main_frame.update_configuration(operations, df_diarios)

        self.title(f"{APP_NAME} v{APP_VERSION}")
        self.main_frame.pack(side="top", fill="both", expand=True)
        self.footer_frame.pack(side="bottom", fill="x")
        self._position_window_bottom_right()

    def _create_footer(self):
        self.footer_frame = ctk.CTkFrame(self, height=40, border_width=0, corner_radius=0)
        self.footer_frame.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(self.footer_frame, text=f"Usuário: {self.user_name}", anchor="w").grid(row=0, column=0, padx=10,
                                                                                            pady=5, sticky="w")
        button_container = ctk.CTkFrame(self.footer_frame, fg_color="transparent")
        button_container.grid(row=0, column=2, padx=10, pady=5, sticky="e")
        ctk.CTkButton(button_container, text="Mudar Atividade", width=100, command=self.show_setup_frame).pack(
            side="left", padx=(0, 5))

        ctk.CTkButton(button_container, text="Finalizar Dia", width=100, command=self._end_day,
                      fg_color="#C00000", hover_color="#A00000").pack(side="left", padx=(0, 5))

        ctk.CTkButton(button_container, text="⚙️", width=30, command=self._open_settings).pack(side="left")

    def _end_day(self):
        """Mostra uma mensagem de despedida e fecha a aplicação."""
        CTkMessagebox(self, title="Fim do Expediente", message="Bom descanso! Até amanhã!")
        self._quit_app(None, None)

    def _apply_theme_settings(self, appearance_var, theme_var):
        new_appearance = appearance_var.get()
        new_theme = theme_var.get()

        ctk.set_appearance_mode(new_appearance)

        if new_theme != self.current_theme:
            self.current_theme = new_theme
            ctk.set_default_color_theme(self.current_theme)
            if self.main_frame:
                self.main_frame.destroy()
                self.main_frame = None
            if self.footer_frame:
                self.footer_frame.destroy()
                self.footer_frame = None

        if self.settings_window and self.settings_window.winfo_exists():
            self.settings_window.destroy()
            self.settings_window = None

        if self.main_frame is None and self.current_selections:
            self.show_main_frame(self.current_selections)

    def _open_settings(self):
        if self.settings_window and self.settings_window.winfo_exists():
            self.settings_window.focus()
            return

        self.settings_window = BaseDialog(self, title="Configurações", width=500, height=600)

        tab_view = ctk.CTkTabview(self.settings_window)
        tab_view.pack(padx=10, pady=10, fill="both", expand=True)
        tab_view.add("Aparência e Tema")
        tab_view.add("Operações")

        tab_appearance = tab_view.tab("Aparência e Tema")
        appearance_var = ctk.StringVar(value=ctk.get_appearance_mode())
        theme_var = ctk.StringVar(value=self.current_theme)
        ctk.CTkLabel(tab_appearance, text="Aparência:").pack(padx=20, pady=(10, 5), anchor="w")
        ctk.CTkOptionMenu(tab_appearance, values=["Light", "Dark", "System"], variable=appearance_var).pack(padx=20,
                                                                                                            pady=5,
                                                                                                            fill="x")
        ctk.CTkLabel(tab_appearance, text="Tema (Paleta de Cores):").pack(padx=20, pady=(10, 5), anchor="w")
        ctk.CTkOptionMenu(tab_appearance, values=["blue", "green", "dark-blue"], variable=theme_var).pack(padx=20,
                                                                                                          pady=5,
                                                                                                          fill="x")

        button_frame = ctk.CTkFrame(tab_appearance, fg_color="transparent")
        button_frame.pack(padx=20, pady=(20, 10), fill="x")

        apply_button = ctk.CTkButton(button_frame, text="Aplicar Tema",
                                     command=lambda: self._apply_theme_settings(appearance_var, theme_var))
        apply_button.pack(side="left", expand=True, fill="x", padx=(0, 5))

        exit_button = ctk.CTkButton(button_frame, text="Sair", fg_color="gray50", hover_color="gray60",
                                    command=self.settings_window.destroy)
        exit_button.pack(side="right", expand=True, fill="x", padx=(5, 0))

        tab_ops = tab_view.tab("Operações")
        self._create_operations_manager_tab(tab_ops, tab_view)

    def _create_operations_manager_tab(self, tab, tab_view):
        """
        Cria a aba de gerenciamento de operações (Adicionar/Remover/Salvar).
        Esta versão usa exclusivamente o gerenciador .grid() para evitar conflitos.
        """

        # --- Funções auxiliares internas ---
        def load_ops_to_textbox(textbox, file_path):
            try:
                if os.path.exists(file_path):
                    ops = pd.read_excel(file_path)["OPERACAO"].tolist()
                    textbox.delete("1.0", "end")
                    textbox.insert("1.0", "\n".join(ops))
                else:
                    textbox.delete("1.0", "end")
                    textbox.insert("1.0", f"Arquivo '{os.path.basename(file_path)}' não encontrado.")
            except Exception as e:
                textbox.delete("1.0", "end")
                textbox.insert("1.0", f"Erro ao ler {os.path.basename(file_path)}: {e}")

        def add_op(textbox, entry):
            new_op = entry.get().strip()
            if new_op:
                current_text = textbox.get("1.0", "end-1c").strip()
                if current_text:
                    textbox.insert("end", f"\n{new_op}")
                else:
                    textbox.insert("1.0", new_op)
                entry.delete(0, "end")

        def remove_op(textbox):
            if not textbox.tag_ranges("sel"):
                return
            try:
                # Remove a(s) linha(s) inteira(s) que contêm a seleção
                start_index = textbox.index("sel.first")
                end_index = textbox.index("sel.last")
                start_line = textbox.index(f"{start_index} linestart")
                end_line = textbox.index(f"{end_index} lineend")
                textbox.delete(start_line, f"{end_line}+1c")

                # Limpa linhas em branco extras que podem ter sobrado
                all_text = textbox.get("1.0", "end-1c").strip()
                textbox.delete("1.0", "end")
                textbox.insert("1.0", all_text)
            except Exception:
                pass  # Ignora erros de seleção inválida

        def save_ops(textbox, file_path):
            ops_list = [line.strip() for line in textbox.get("1.0", "end-1c").split("\n") if line.strip()]
            if self.data_manager.save_operations(file_path, ops_list):
                CTkMessagebox(self.settings_window, title="Sucesso",
                              message=f"Operações de '{os.path.basename(file_path)}' salvas.")
                if self.main_frame and self.current_selections:
                    # Recarrega a tela principal para refletir as novas operações
                    self.show_main_frame(self.current_selections)

        # --- Configuração do Layout Principal da Aba ---
        tab.grid_rowconfigure((0, 1), weight=1)  # Faz os frames de obtenção e rastreio expandirem
        tab.grid_columnconfigure(0, weight=1)

        # --- Frame de Operações de OBTENÇÃO ---
        obtencao_frame = ctk.CTkFrame(tab)
        obtencao_frame.grid(row=0, column=0, pady=(10, 5), padx=10, sticky="nsew")
        obtencao_frame.grid_rowconfigure(1, weight=1)
        obtencao_frame.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(obtencao_frame, text="Operações de Obtenção", font=("", 12, "bold")).grid(row=0, column=0,
                                                                                               sticky="w", padx=10,
                                                                                               pady=(5, 0))

        tb_obt = ctk.CTkTextbox(obtencao_frame)
        # LINHA REMOVIDA: A linha abaixo estava causando o problema de seleção.
        # tb_obt.tag_config("sel", background="#36719F", foreground="white")
        tb_obt.grid(row=1, column=0, pady=5, padx=10, sticky="nsew")

        entry_obt = ctk.CTkEntry(obtencao_frame, placeholder_text="Digite para adicionar nova operação")
        entry_obt.grid(row=2, column=0, sticky="ew", padx=10, pady=(0, 5))

        buttons_obt_frame = ctk.CTkFrame(obtencao_frame, fg_color="transparent")
        buttons_obt_frame.grid(row=3, column=0, sticky="ew", padx=10, pady=(0, 5))
        buttons_obt_frame.grid_columnconfigure((0, 1), weight=1)
        ctk.CTkButton(buttons_obt_frame, text="Adicionar", command=lambda: add_op(tb_obt, entry_obt)).grid(row=0,
                                                                                                           column=0,
                                                                                                           padx=(0, 5),
                                                                                                           sticky="ew")
        ctk.CTkButton(buttons_obt_frame, text="Remover Seleção", command=lambda: remove_op(tb_obt), fg_color="gray50",
                      hover_color="gray60").grid(row=0, column=1, padx=(5, 0), sticky="ew")

        ctk.CTkButton(obtencao_frame, text="Salvar Alterações de Obtenção",
                      command=lambda: save_ops(tb_obt, FILE_OPERATIONS_OBTENCAO)).grid(row=4, column=0, pady=(5, 10),
                                                                                       padx=10, sticky="ew")

        # --- Frame de Operações de RASTREIO ---
        rastreio_frame = ctk.CTkFrame(tab)
        rastreio_frame.grid(row=1, column=0, pady=(5, 10), padx=10, sticky="nsew")
        rastreio_frame.grid_rowconfigure(1, weight=1)
        rastreio_frame.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(rastreio_frame, text="Operações de Rastreio", font=("", 12, "bold")).grid(row=0, column=0,
                                                                                               sticky="w", padx=10,
                                                                                               pady=(5, 0))

        tb_ras = ctk.CTkTextbox(rastreio_frame)
        # LINHA REMOVIDA: A linha abaixo estava causando o problema de seleção.
        # tb_ras.tag_config("sel", background="#36719F", foreground="white")
        tb_ras.grid(row=1, column=0, pady=5, padx=10, sticky="nsew")

        entry_ras = ctk.CTkEntry(rastreio_frame, placeholder_text="Digite para adicionar nova operação")
        entry_ras.grid(row=2, column=0, sticky="ew", padx=10, pady=(0, 5))

        buttons_ras_frame = ctk.CTkFrame(rastreio_frame, fg_color="transparent")
        buttons_ras_frame.grid(row=3, column=0, sticky="ew", padx=10, pady=(0, 5))
        buttons_ras_frame.grid_columnconfigure((0, 1), weight=1)
        ctk.CTkButton(buttons_ras_frame, text="Adicionar", command=lambda: add_op(tb_ras, entry_ras)).grid(row=0,
                                                                                                           column=0,
                                                                                                           padx=(0, 5),
                                                                                                           sticky="ew")
        ctk.CTkButton(buttons_ras_frame, text="Remover Seleção", command=lambda: remove_op(tb_ras), fg_color="gray50",
                      hover_color="gray60").grid(row=0, column=1, padx=(5, 0), sticky="ew")

        ctk.CTkButton(rastreio_frame, text="Salvar Alterações de Rastreio",
                      command=lambda: save_ops(tb_ras, FILE_OPERATIONS_RASTREIO)).grid(row=4, column=0, pady=(5, 10),
                                                                                       padx=10, sticky="ew")

        # --- Carregar dados iniciais ---
        load_ops_to_textbox(tb_obt, FILE_OPERATIONS_OBTENCAO)
        load_ops_to_textbox(tb_ras, FILE_OPERATIONS_RASTREIO)

    def _hide_or_quit(self):
        if self.tray_icon and self.tray_icon.visible:
            if self.config_manager.get("show_tray_notification", True):
                msg_box = CTkMessagebox(
                    self, title="Minimizado",
                    message="A aplicação foi minimizada para a bandeja do sistema (próximo ao relógio).\n\nPara fechar, clique com o botão direito no ícone e selecione 'Sair'.",
                    width=420, height=180,
                    checkbox_text="Não mostrar esta mensagem novamente"
                )
                if msg_box.get_checkbox_state():
                    self.config_manager.set("show_tray_notification", False)
            self.withdraw()
        else:
            self.quit()

    def _show_window(self, icon, item):
        self.deiconify()
        self.lift()
        self.focus_force()

    def _quit_app(self, icon, item):
        if self.tray_icon: self.tray_icon.stop()
        self.quit()

    def _setup_system_tray(self):
        if self.tray_icon: return
        try:
            image = Image.open(ICON_FILE) if os.path.exists(ICON_FILE) else Image.new("RGB", (64, 64), color="blue")
            menu = (pystray.MenuItem("Mostrar", self._show_window, default=True),
                    pystray.MenuItem("Sair", self._quit_app))
            self.tray_icon = pystray.Icon(APP_NAME, image, f"{APP_NAME} v{APP_VERSION}", menu)
            threading.Thread(target=self.tray_icon.run, daemon=True).start()
        except Exception:
            # Se a criação do ícone da bandeja falhar, a aplicação continuará funcionando normalmente.
            pass


if __name__ == "__main__":
    app = App()
    try:
        app.mainloop()
    except KeyboardInterrupt:
        if app.tray_icon: app.tray_icon.stop()
        app.quit()