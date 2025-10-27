# FILE: config_manager.py
# Módulo para gerenciar o arquivo de configuração da aplicação (config.json).
# Usado para persistir pequenas configurações do usuário, como preferências de notificação.
# ## PARTE DA MELHORIA A5 ##

import json
import os

DATA_DIR = "tsm_data"
os.makedirs(DATA_DIR, exist_ok=True)
CONFIG_FILE = os.path.join(DATA_DIR, "config.json")

class ConfigManager:
    """Gerencia a leitura e escrita de um arquivo de configuração JSON."""

    def __init__(self):
        self.config = self._load_config()

    def _load_config(self) -> dict:
        """Carrega a configuração do arquivo JSON. Se não existir, retorna um dicionário padrão."""
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    return json.load(f)
            except (json.JSONDecodeError, IOError):
                # Se o arquivo estiver corrompido ou ilegível, usa o padrão.
                return self._get_default_config()
        else:
            return self._get_default_config()

    def _save_config(self):
        """Salva o dicionário de configuração atual no arquivo JSON."""
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(self.config, f, indent=4)
        except IOError as e:
            print(f"Erro ao salvar o arquivo de configuração: {e}")

    def _get_default_config(self) -> dict:
        """Retorna a configuração padrão da aplicação."""
        return {
            "show_tray_notification": True,
            "window_geometry": None,
            "window_position": None
        }

    def get(self, key: str, default=None):
        """
        Obtém um valor da configuração pela chave.

        Args:
            key (str): A chave a ser buscada.
            default: O valor a ser retornado se a chave não for encontrada.

        Returns:
            O valor da configuração ou o valor padrão.
        """
        return self.config.get(key, default)

    def set(self, key: str, value):
        """
        Define um valor para uma chave na configuração e salva o arquivo.

        Args:
            key (str): A chave a ser definida.
            value: O valor a ser associado à chave.
        """
        self.config[key] = value
        self._save_config()