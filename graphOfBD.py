import sys
import threading
import time
import random
from datetime import datetime
from datetime import timedelta
from io import BytesIO
import psycopg2
from psycopg2 import extras
import contextlib
import tkinter as tk
from tkinter import ttk, messagebox
import json
import os
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QPushButton, QVBoxLayout, QWidget,
    QFileDialog, QMessageBox, QLabel, QSizePolicy, QHBoxLayout, QGridLayout, QSizePolicy, QDialog, QComboBox,
    QDoubleSpinBox, QSpinBox, QFormLayout, QLineEdit, QDialogButtonBox, QMessageBox, QTextEdit
)
from PyQt5.QtWidgets import QMenuBar, QMenu, QAction, QFrame
from PyQt5.QtWidgets import QTableWidget
from PyQt5.QtCore import QThread, pyqtSignal, Qt, QTimer, QBuffer, QByteArray, QSize, QDateTime
from PyQt5.QtWidgets import QTableWidgetItem
import pyqtgraph as pg
from PyQt5 import QtGui
from PyQt5.QtGui import QFont, QColor, QPen
from pyqtgraph.exporters import ImageExporter
from docx import Document
import openpyxl
from openpyxl import load_workbook
from PIL import Image
import io
import uuid
import tempfile
import numpy as np
import pymodbus
from pymodbus.client.serial import ModbusSerialClient as ModbusClient
# --- Работа с БД ---


BASE_PATH = 'C:\\Users\\wwwde\\PyCharmMiscProject\\.venv\\sessions_data'
saved_param_json = os.path.join(BASE_PATH, 'saved_params.json')
ACTIVE_PROFILE_FILE = os.path.join(BASE_PATH, 'active_profile.json')
COMMON_FILE_PATH2 = os.path.join(BASE_PATH, 'saved_params.json')
ACTIVE_PROFILE_PATH = os.path.join(BASE_PATH, 'active_profile.json')
REGISTERS_FILE = os.path.join(BASE_PATH, 'registers.json')
LOG_FILE_NAME = os.path.join(BASE_PATH,"app_log.json")

def list_serial_ports():
    try:
        from serial.tools import list_ports
        return [p.device for p in list_ports.comports()]
    except Exception: return []

class ConnectionSettingsDialog(QDialog):
    config_applied = pyqtSignal(dict)
    def __init__(self, current_config=None, parent=None):

        super().__init__(parent)
        self.setWindowTitle("Настройки Modbus RTU")
        self.resize(420, 420)

        self.layout = QVBoxLayout(self)

        # Порты
        port_layout = QHBoxLayout()
        port_label = QLabel("Порт:")
        self.port_cb = QComboBox()
        self.refresh_ports_btn = QPushButton("Обновить порты")
        self.refresh_ports_btn.clicked.connect(self.populate_ports)

        port_layout.addWidget(port_label)
        port_layout.addWidget(self.port_cb)
        port_layout.addWidget(self.refresh_ports_btn)
        self.layout.addLayout(port_layout)

        # Тип соединения (framer)
        self.framer_cb = QComboBox()
        self.framer_cb.addItems(['rtu', 'ascii'])
        self.layout.addWidget(QLabel("Тип соединения:"))
        self.layout.addWidget(self.framer_cb)

        # Baudrate
        self.baud_cb = QComboBox()
        self.baud_cb.addItems(['9600', '19200', '38400', '57600', '115200'])
        self.layout.addWidget(QLabel("Скорость (baudrate):"))
        self.layout.addWidget(self.baud_cb)

        # Паритет
        self.parity_cb = QComboBox()
        self.parity_cb.addItems(['N', 'E', 'O'])
        self.layout.addWidget(QLabel("Паритет:"))
        self.layout.addWidget(self.parity_cb)

        # Stop bits
        self.stopbits_cb = QComboBox()
        self.stopbits_cb.addItems(['1', '2'])
        self.layout.addWidget(QLabel("Stop bits:"))
        self.layout.addWidget(self.stopbits_cb)

        # Byte size
        self.bytesize_cb = QComboBox()
        self.bytesize_cb.addItems(['7', '8'])
        self.layout.addWidget(QLabel("Byte size:"))
        self.layout.addWidget(self.bytesize_cb)

        # Timeout
        self.timeout_sb = QDoubleSpinBox()
        self.timeout_sb.setDecimals(1)
        self.timeout_sb.setRange(0.1, 5.0)
        self.timeout_sb.setSingleStep(0.1)
        self.timeout_sb.setValue(1.0)
        self.layout.addWidget(QLabel("Timeout (s):"))
        self.layout.addWidget(self.timeout_sb)

        # Device ID
        self.device_id_sb = QSpinBox()
        self.device_id_sb.setRange(1, 247)
        self.device_id_sb.setValue(5)
        self.layout.addWidget(QLabel("Device ID:"))
        self.layout.addWidget(self.device_id_sb)

        # Кнопки
        btn_layout = QHBoxLayout()
        self.ok_btn = QPushButton("Применить")
        self.cancel_btn = QPushButton("Отмена")
        btn_layout.addWidget(self.ok_btn)
        btn_layout.addWidget(self.cancel_btn)
        self.layout.addLayout(btn_layout)

        self.ok_btn.clicked.connect(self.apply)
        self.cancel_btn.clicked.connect(self.reject)

        self.populate_ports()
        if current_config:
            self.load_config(current_config)


    def populate_ports(self):
        self.port_cb.clear()
        ports = list_serial_ports()
        if not ports:
            self.port_cb.addItem("Нет доступных портов")
            self.port_cb.setEnabled(False)
        else:
            self.port_cb.addItems(ports)
            self.port_cb.setEnabled(True)


    def load_config(self, cfg):
        port = cfg.get('port')
        if port:
            idx = self.port_cb.findText(port)
            if idx >= 0:
                self.port_cb.setCurrentIndex(idx)
        self.framer_cb.setCurrentText(cfg.get('framer', 'rtu'))
        self.baud_cb.setCurrentText(str(cfg.get('baudrate', 9600)))
        self.parity_cb.setCurrentText(cfg.get('parity', 'E'))
        self.stopbits_cb.setCurrentText(str(cfg.get('stopbits', 1)))
        self.bytesize_cb.setCurrentText(str(cfg.get('bytesize', 8)))
        self.timeout_sb.setValue(cfg.get('timeout', 1.0))
        self.device_id_sb.setValue(cfg.get('device_id', 5))


    def apply(self):
        if self.port_cb.currentIndex() == -1:
            return
        cfg = {
            'port': self.port_cb.currentText(),
            'framer': self.framer_cb.currentText(),
            'baudrate': int(self.baud_cb.currentText()),
            'parity': self.parity_cb.currentText(),
            'stopbits': int(self.stopbits_cb.currentText()),
            'bytesize': int(self.bytesize_cb.currentText()),
            'timeout': float(self.timeout_sb.value()),
            'device_id': int(self.device_id_sb.value())
        }
        self.config_applied.emit(cfg)
        self.accept()

import threading

class ModbusClientSingleton:
    _instance = None
    _lock = threading.Lock()

    def __new__(cls, *args, **kwargs):
        with cls._lock:
            if cls._instance is None:
                cls._instance = super().__new__(cls)
                # Важно: _init вызывается один раз при первом создании экземпляра
                cls._instance._init()
        return cls._instance

    # Инициализация только при первом создании экземпляра
    def _init(self):
        self._client = None
        self._config = {}
        self._connected = False

    def configure(self, **cfg):
        if self._connected:
            self.disconnect()

        self._config = cfg
        if 'method' in self._config:
            self._config.pop('method')

        print(f"ModbusSingleton configured with: {self._config}")

    def get_config(self):
        return self._config

    def connect(self):
        port = self._config.get('port')
        if not port:
            print("ModbusSingleton connect error: Port is not specified in configuration.")
            self._connected = False
            return False

        # Используем 'method', если 'framer' был передан и преобразован
        framer = self._config.get('framer', 'rtu')
        baudrate = self._config.get('baudrate', 9600)
        parity = self._config.get('parity', 'N')
        stopbits = self._config.get('stopbits', 1)
        bytesize = self._config.get('bytesize', 8)
        timeout = self._config.get('timeout', 1.0)
        try:
            # Инициализируем клиент с правильными параметрами
            self._client = ModbusClient(
                framer=framer,
                port=port,
                baudrate=baudrate,
                parity=parity,
                stopbits=stopbits,
                bytesize=bytesize,
                timeout=timeout
            )
            # Подключаемся
            self._connected = self._client.connect()
            if not self._connected:
                print(f"ModbusSingleton connect error: Failed to establish connection to {port}.")
                self._client = None
            else:
                print(f"ModbusSingleton successfully connected to {port}")
        except ImportError:
            print("Error: pymodbus library not found. Please install it: pip install pymodbus")
            self._connected = False
        except PermissionError as pe:
             print(f"ModbusSingleton connect error: Permission denied for port {port}. {pe}")
             self._connected = False
             self._client = None # Важно сбросить клиент при ошибке доступа
        except Exception as e:
            print(f"ModbusSingleton connect error: {e}")
            self._connected = False
            self._client = None
        return self._connected

    def disconnect(self):
        try:
            if self._client:
                self._client.close()
        except Exception as e:
            print(f"ModbusSingleton disconnect error: {e}")
        finally:
            self._client = None
            self._connected = False

    def is_connected(self):
        return self._connected

    def get_client(self):
        # Проверяем, что клиент существует и соединение активно
        if self._client and self._connected:
            return self._client
        else:
            # Если не подключено, пытаемся переподключиться
            if self.connect():
                return self._client
            else:
                return None

    # Обертка для чтения регистров
    def read_holding_registers(self, address, count=1, device_id=5):  # device_id здесь - ПАРАМЕТР ФУНКЦИИ
        current_client = self.get_client()
        if current_client is None:
            return None
        current_device_id = device_id if device_id is not None else self._config.get('device_id')
        if current_device_id is None:
            current_device_id = 5  # Значение по умолчанию, если не указано

        try:
            if isinstance(address, str):
                address = int(address)
            elif not isinstance(address, int):
                # Если это не строка и не int, то что-то не так
                raise ValueError(f"Invalid address type: {type(address)}")
            # Если адрес 0 или отрицательный, возможно, стоит вернуть None или 0
            if address <= 0:
                print(f"Warning: Invalid address value {address} received.")
                return None  # Или можно вернуть 0, в зависимости от логики
        except (ValueError, TypeError) as e:
            print(f"Error converting address '{address}' to int: {e}")
            return None  # Не можем продолжить без корректного адреса

        try:
            result = current_client.read_holding_registers(address, count=1, device_id=current_device_id)

            if not result.isError():
                return result.registers
            else:
                print(f"ModbusSingleton read error at {address} (Device ID: {current_device_id}): {result}")
                return None
        except Exception as e:
            print(f"ModbusSingleton read exception at {address} (Device ID: {current_device_id}): {e}")
            self._connected = False
            self._client = None
            return None


class LogWindow(QDialog):
    # Ключ для сеанса без сессии (например, системные сообщения, старт/стоп приложения)
    NO_SESSION_KEY = "system"

    def __init__(self, parent=None, log_file="app_log.json"):
        super().__init__(parent)
        self.setWindowTitle("Журнал действий")
        self.setMinimumSize(QSize(600, 400))
        self.setWindowFlag(Qt.WindowMaximizeButtonHint, True)
        self.setWindowFlag(Qt.WindowMinimizeButtonHint, True)

        self.log_file = log_file
        self.all_log_data = {}  # Словарь: {session_key: [log_entry1, log_entry2, ...]}
        self.current_session_key = self.NO_SESSION_KEY  # Текущий выбранный сеанс

        self.auto_save_timer = QTimer(self)
        self.auto_save_interval = 30000  # 30 секунд

        # --- Основной Layout ---
        main_layout = QVBoxLayout()

        # --- Комбобокс для выбора сеанса ---
        session_layout = QHBoxLayout()
        session_label = QLabel("Выберите сеанс:")
        session_label.setStyleSheet("font-weight: bold;")
        self.session_combo = QComboBox()
        self.session_combo.setMinimumWidth(200)
        self.session_combo.currentIndexChanged.connect(self.on_session_changed)

        session_layout.addWidget(session_label)
        session_layout.addWidget(self.session_combo)
        session_layout.addStretch()  # Растягиваем, чтобы комбобокс был слева
        main_layout.addLayout(session_layout)

        # --- Поле для отображения логов ---
        self.log_display = QTextEdit()
        self.log_display.setReadOnly(True)
        log_font = QFont("Consolas", 10)
        self.log_display.setFont(log_font)
        self.log_display.setStyleSheet("background-color: #f0f0f0; color: #333; border: 1px solid #ccc;")
        main_layout.addWidget(self.log_display)

        # --- Кнопки управления ---
        button_layout = QHBoxLayout()
        self.clear_log_action = QPushButton("Очистить лог")
        self.clear_log_action.setFixedSize(100, 30)
        self.clear_log_action.setStyleSheet("background-color: #e0e0e0; color: #555;")
        self.clear_log_action.clicked.connect(self.clear_log)
        button_layout.addWidget(self.clear_log_action, 0, Qt.AlignLeft)

        close_button = QPushButton("Закрыть")
        close_button.setFixedSize(80, 30)
        close_button.setStyleSheet("background-color: #ddd; color: black; font-weight: bold;")
        close_button.clicked.connect(self.close)
        button_layout.addWidget(close_button, 0, Qt.AlignRight)

        main_layout.addLayout(button_layout)
        self.setLayout(main_layout)

        # --- Инициализация ---
        self.load_log()
        self.update_session_combo()  # Заполняем комбобокс сеансами

        self.auto_save_timer.timeout.connect(self.save_log)
        self.auto_save_timer.start(self.auto_save_interval)

    def get_current_session_key(self):
        """Возвращает текущий ключ сеанса из комбобокса."""
        if self.session_combo.currentIndex() == -1:
            return self.NO_SESSION_KEY
        return self.session_combo.currentData()  # Получаем ключ, сохраненный как data

    def log_message(self, message, level="INFO", context="Unknown", session_key=None):
        """
        Добавляет сообщение в лог.
        session_key: Ключ сеанса, к которому относится сообщение. Если None, используется NO_SESSION_KEY.
        """
        now = QDateTime.currentDateTime()
        timestamp = now.toString("yyyy-MM-dd hh:mm:ss.zzz")

        # Определяем ключ сеанса
        if session_key is None:
            session_key = self.NO_SESSION_KEY

        log_entry = {
            "timestamp": timestamp,
            "level": level,
            "context": context,
            "message": message
        }

        # Добавляем запись в словарь all_log_data
        if session_key not in self.all_log_data:
            self.all_log_data[session_key] = []
            # Если это новый сеанс, обновляем комбобокс
            if session_key != self.NO_SESSION_KEY and session_key not in [self.session_combo.itemData(i) for i in
                                                                          range(self.session_combo.count())]:
                self.session_combo.addItem(session_key, session_key)  # Добавляем как текст и как data

        self.all_log_data[session_key].append(log_entry)

        # Отображаем, только если это текущий выбранный сеанс
        if session_key == self.get_current_session_key():
            formatted_message = f"[{timestamp}] [{level}] [{context}] {message}\n"
            self.log_display.insertPlainText(formatted_message)
            self.log_display.ensureCursorVisible()

    def load_log(self):
        """Загружает логи из JSON файла."""
        try:
            with open(self.log_file, 'r', encoding='utf-8') as f:
                loaded_data = json.load(f)
                if isinstance(loaded_data, dict):
                    self.all_log_data = loaded_data
                    self.log_message("Лог успешно загружен из файла.", level="SYSTEM", context="LogWindow")
                else:
                    self.log_message(f"Ошибка: Файл лога '{self.log_file}' имеет неверный формат (ожидается словарь).",
                                     level="ERROR", context="LogWindow")
                    self.all_log_data = {self.NO_SESSION_KEY: []}  # Начинаем с пустого словаря
        except FileNotFoundError:
            self.log_message(f"Файл лога '{self.log_file}' не найден. Будет создан новый.", level="INFO",
                             context="LogWindow")
            self.all_log_data = {self.NO_SESSION_KEY: []}  # Начинаем с пустого словаря
        except json.JSONDecodeError:
            self.log_message(f"Ошибка: Не удалось декодировать JSON из файла лога '{self.log_file}'.", level="ERROR",
                             context="LogWindow")
            self.all_log_data = {self.NO_SESSION_KEY: []}  # Начинаем с пустого словаря
        except Exception as e:
            self.log_message(f"Неизвестная ошибка при загрузке лога: {e}", level="ERROR", context="LogWindow")
            self.all_log_data = {self.NO_SESSION_KEY: []}

    def save_log(self):
        """Сохраняет текущие логи в JSON файл."""
        try:
            with open(self.log_file, 'w', encoding='utf-8') as f:
                json.dump(self.all_log_data, f, indent=4, ensure_ascii=False)
            # print(f"Log saved successfully to {self.log_file}") # Для отладки
            return True
        except IOError as e:
            print(f"Error saving log to {self.log_file}: {e}")
            self.log_message(f"Ошибка записи лога в файл '{self.log_file}': {e}", level="ERROR", context="LogWindow")
            return False
        except Exception as e:
            print(f"Unexpected error saving log: {e}")
            self.log_message(f"Неизвестная ошибка при сохранении лога: {e}", level="ERROR", context="LogWindow")
            return False

    def clear_log(self):
        """Очищает лог (в памяти, отображении, файле)."""
        self.log_display.clear()
        self.all_log_data = {self.NO_SESSION_KEY: []}  # Очищаем все сеансы
        self.session_combo.clear()  # Очищаем комбобокс
        self.session_combo.addItem(self.NO_SESSION_KEY, self.NO_SESSION_KEY)  # Добавляем системный сеанс
        self.current_session_key = self.NO_SESSION_KEY
        self.log_message("Лог был полностью очищен.", level="SYSTEM", context="LogWindow")
        # Сохраняем пустой лог сразу
        self.save_log()

    def on_session_changed(self, index):
        """Обработчик смены выбранного сеанса в комбобоксе."""
        if index == -1:  # Если комбобокс пуст (не должно произойти после добавления NO_SESSION_KEY)
            self.current_session_key = self.NO_SESSION_KEY
        else:
            # Получаем ключ сеанса, который был сохранен как data для элемента комбобокса
            self.current_session_key = self.session_combo.currentData()

        self.display_current_session_logs()

    def display_current_session_logs(self):
        """Отображает логи для текущего выбранного сеанса."""
        self.log_display.clear()  # Очищаем текущий текст
        if self.current_session_key in self.all_log_data:
            logs_for_session = self.all_log_data[self.current_session_key]
            for entry in logs_for_session:
                ts = entry.get("timestamp", "----")
                lvl = entry.get("level", "INFO")
                ctx = entry.get("context", "Unknown")
                msg = entry.get("message", "Error loading message")
                formatted_message = f"[{ts}] [{lvl}] [{ctx}] {msg}\n"
                self.log_display.insertPlainText(formatted_message)
        self.log_display.ensureCursorVisible()

    def update_session_combo(self):
        """Обновляет список сеансов в комбобоксе."""
        self.session_combo.blockSignals(True)  # Блокируем сигнал, чтобы не вызвать on_session_changed
        self.session_combo.clear()
        self.session_combo.addItem(self.NO_SESSION_KEY, self.NO_SESSION_KEY)  # Всегда добавляем системный сеанс

        # Сортируем ключи сеансов (кроме системного) для порядка
        session_keys = sorted([key for key in self.all_log_data.keys() if key != self.NO_SESSION_KEY])

        # Добавляем остальные сеансы
        for key in session_keys:
            self.session_combo.addItem(key, key)  # Текст и data одинаковые

        # Устанавливаем выбранный сеанс (если он есть), иначе системный
        if self.current_session_key in session_keys or self.current_session_key == self.NO_SESSION_KEY:
            # Ищем индекс по data
            index = self.session_combo.findData(self.current_session_key)
            if index != -1:
                self.session_combo.setCurrentIndex(index)
            else:  # Если вдруг не нашли, ставим системный
                self.session_combo.setCurrentIndex(0)  # Индекс системного сеанса
        else:  # Если текущего сеанса больше нет (редко, но возможно)
            self.current_session_key = self.NO_SESSION_KEY
            self.session_combo.setCurrentIndex(0)  # Ставим системный

        self.session_combo.blockSignals(False)  # Разблокируем сигнал

    def closeEvent(self, event):
        """Перехватываем закрытие окна логгера."""
        self.auto_save_timer.stop()
        if self.save_log():
            print(f"Log saved successfully on close to {self.log_file}")
        else:
            print(f"Failed to save log on close to {self.log_file}")
        super().closeEvent(event)


def open_connection(cfg):
    mb = ModbusClientSingleton()
    mb.configure(**cfg)
    return mb.connect()

def close_connection():
    ModbusClientSingleton().disconnect()

def read_registers(address, count=1, device_id=None):
    mb = ModbusClientSingleton()
    # при отсутствии явного device_id используем текущую конфигурацию
    cfg = mb.get_config()
    if device_id is None:
        device_id = cfg.get('device_id', 5) if cfg else 5
    # читаем через синглтон
    if not mb.is_connected():
        return None
    regs = mb.read_holding_registers(address, count=1, device_id=device_id)
    return regs  # список регистров или None

def get_db_connection():
    try:
        return psycopg2.connect(
            user='postgres', password='postgres',
            host='localhost', port='5432', database='mydb'
        )
    except Exception as e:
        print(f"Ошибка подключения: {e}")
        return None

def init_db():
    conn = get_db_connection()
    try:
        with conn:
            cursor = conn.cursor()
            # Обновленная структура таблицы с новыми столбцами
            cursor.execute("""
            CREATE TABLE IF NOT EXISTS sessions (
                session_id VARCHAR PRIMARY KEY,
                start_time TIMESTAMP,
                end_time TIMESTAMP,
                file_path TEXT,
                file_content JSONB,
                customer_name TEXT,
                tz_text TEXT,
                active BOOLEAN DEFAULT TRUE
            )
            """)
            # Проверка и добавление столбца customer_name, если его нет
            cursor.execute("""
                SELECT column_name
                FROM information_schema.columns
                WHERE table_name='sessions' AND column_name='customer_name';
            """)
            if cursor.fetchone() is None:
                cursor.execute("ALTER TABLE sessions ADD COLUMN customer_name TEXT;")

            # Проверка и добавление столбца tz_text, если его нет
            cursor.execute("""
                SELECT column_name
                FROM information_schema.columns
                WHERE table_name='sessions' AND column_name='tz_text';
            """)
            if cursor.fetchone() is None:
                cursor.execute("ALTER TABLE sessions ADD COLUMN tz_text TEXT;")

            cursor.close()
    finally:
        conn.close()

def create_session(duration_minutes=100, customer_name=None, tz_text=None, profile_id=None):
    session_id = str(uuid.uuid4())
    start_time = datetime.now()
    end_time = start_time + timedelta(minutes=duration_minutes)
    filename = f"{session_id}.json"
    file_path = os.path.join(BASE_PATH, filename)

    conn = get_db_connection()
    try:
        with conn:
            cursor = conn.cursor()
            cursor.execute(
                """
                INSERT INTO sessions (
                    session_id, start_time, end_time, file_path, active,
                    customer_name, tz_text
                ) VALUES (%s, %s, %s, %s, %s, %s, %s)
                """,
                (session_id, start_time, end_time, file_path, True, customer_name, tz_text)
            )
            cursor.close()
    finally:
        conn.close()

    with open(file_path, 'w', encoding='utf-8') as f:
        json.dump([], f)

    return session_id, file_path

def get_session_data(session_id, file_path):
    if not os.path.exists(file_path):
        print(f"Файл не найден: {file_path}")
        return [], [], []

    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
    except json.JSONDecodeError as e:
        print(f"Ошибка при чтении файла: {e}")
        return [], [], []

    # Фильтрация данных по session_id
    session_data = [entry for entry in data if entry.get('session_id') == session_id]

    times = []
    values1 = []
    values2 = []

    for entry in session_data:
        # Преобразуем время из строки в timestamp
        time_str = entry.get('time')
        try:
            dt = datetime.fromisoformat(time_str)
            timestamp = dt.timestamp()
        except ValueError:
            # В случае неправильного формата
            print(f"Некорректный формат времени: {time_str}")
            continue

        # Взяты значения из списка value
        value_list = entry.get('value', [0, 0, 0])
        if len(value_list) >= 2:
            val1 = value_list[0]
            val2 = value_list[1]
        else:
            val1 = 0
            val2 = 0

        times.append(timestamp)
        values1.append(val1)
        values2.append(val2)

    return times, values1, values2

def stop_session(session_id):
    conn = get_db_connection()
    try:
        with conn:
            cursor = conn.cursor()
            cursor.execute("UPDATE sessions SET active=FALSE WHERE session_id=%s", (session_id,))
            cursor.close()
    finally:
        conn.close()

def start_session(session_id):
    conn = get_db_connection()
    try:
        with conn:
            cursor = conn.cursor()
            cursor.execute("UPDATE sessions SET active=TRUE WHERE session_id=%s", (session_id,))
            cursor.close()
    finally:
        conn.close()

def get_all_sessions():
    conn = get_db_connection()
    sessions = []
    try:
        with conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT session_id, start_time, end_time, active, customer_name, tz_text
                FROM sessions
                ORDER BY start_time DESC
            """)
            rows = cursor.fetchall()
            for row in rows:
                sessions.append({
                    'session_id': row[0],
                    'start_time': row[1],
                    'end_time': row[2],
                    'active': row[3],
                    'customer_name': row[4],
                    'tz_text': row[5]
                })
            cursor.close()
    finally:
        conn.close()
    return sessions

def get_active_session():
    conn = get_db_connection()
    session = None
    try:
        with conn:
            cursor = conn.cursor()
            now = datetime.now()
            cursor.execute("""
                SELECT session_id, start_time, end_time, file_path, customer_name, tz_text
                FROM sessions
                WHERE active=TRUE AND end_time > %s
                ORDER BY start_time DESC
                LIMIT 1
            """, (now,))
            row = cursor.fetchone()
            if row:
                session = {
                    'session_id': row[0],
                    'start_time': row[1],
                    'end_time': row[2],
                    'file_path': row[3],
                    'customer_name': row[4],
                    'tz_text': row[5]
                }
            cursor.close()
    finally:
        conn.close()
    return session

# def append_data(session):
#     file_path = session['file_path']
#     print('пошла функция append_data')
#     try:
#         with open(file_path, 'r', encoding='utf-8') as f:
#             data = json.load(f)
#     except (FileNotFoundError, json.JSONDecodeError):
#         data = []
#
#     # Обеспечиваем соединение
#     if not self.mb.is_connected():
#         mb.configure(**current_modbus_config)
#         mb.connect()
#     if not self.mb.is_connected():
#         data.append({
#             "time": datetime.now().isoformat(),
#             "value": [0, 0, 0],
#             "session_id": session['session_id']
#         })
#         with open(file_path, 'w', encoding='utf-8') as f:
#             json.dump(data, f, ensure_ascii=False, indent=4)
#         return
#
#     device_id = current_modbus_config.get('device_id', 5)
#
#     # Чтение через позиционные аргументы (чтобы совместить с вашей версией PyModbus)
#     reg1 = mb.read_holding_registers(5207, 1, device_id)
#     value1 = reg1[0] if reg1 else 0
#
#     reg2 = mb.read_holding_registers(5209, 1, device_id)
#     value2 = reg2[0] if reg2 else 0
#
#     reg3 = mb.read_holding_registers(5208, 1, device_id)
#     value3 = reg3[0] if reg3 else 0
#
#     data.append({
#         "time": datetime.now().isoformat(),
#         "value": [value1, value2, value3],
#         "session_id": session['session_id']
#     })
#
#     with open(file_path, 'w', encoding='utf-8') as f:
#         json.dump(data, f, ensure_ascii=False, indent=4)

def data_generator(stop_event, update_ui_callback, main_window):
    while not stop_event.is_set():
        session = get_active_session()
        if session:
            print('Всё ок')
            main_window.append_data(session)
            update_ui_callback()
        time.sleep(1)
    if hasattr(main_window, 'data_update'):
        main_window.data_update.emit()
        time.sleep(1)
    if hasattr(main_window, 'data_generation_stopped'):
        main_window.data_generation_stopped.emit()


def load_session_file_content(session_id: str):
    """
    Читает файл по path из sessions.file_path и сохраняет его содержимое в sessions.file_content (JSONB).
    Если файл содержит валидный JSON, сохраняем как JSONB.
    Если файл не является валидным JSON, сохраняем как TEXT (строку).
    """
    conn = get_db_connection()
    try:
        with conn:
            with conn.cursor() as cur:
                # Получаем путь к файлу для сессии
                cur.execute("SELECT file_path FROM sessions WHERE session_id = %s;", (session_id,))
                row = cur.fetchone()
                if not row or not row[0]:
                    return False  # Нет файла
                path = row[0]

                if not os.path.exists(path):
                    return False  # Файл не найден

                try:
                    with open(path, 'r', encoding='utf-8') as f:
                        content = json.load(f)
                    # Сохраняем как JSONB
                    cur.execute(
                        "UPDATE sessions SET file_content = %s WHERE session_id = %s;",
                        (extras.Json(content), session_id)
                    )
                except json.JSONDecodeError:
                    # Файл не JSON, читаем как текст
                    with open(path, 'r', encoding='utf-8') as f:
                        text = f.read()
                    # Сохраняем как TEXT (конвертируем в строку)
                    cur.execute(
                        "UPDATE sessions SET file_content = %s WHERE session_id = %s;",
                        (text, session_id)
                    )
                return True
    finally:
        conn.close()

def update_all_sessions_file_content():
    """
    Обновляет file_content для всех сессий в таблице.
    """
    conn = get_db_connection()
    try:
        with conn:
            with conn.cursor() as cur:
                cur.execute("SELECT session_id FROM sessions;")
                ids = [row[0] for row in cur.fetchall()]

        # Обновляем контент по каждому session_id (вне транзакции последовательно)
        for sid in ids:
            load_session_file_content(sid)

    finally:
        conn.close()

class SessionManagerController:
    closed = pyqtSignal()

    def __init__(self):
        self.app = None

    def get_app(self):
        return self.app

    def set_app(self, app):
        self.app = app

    def show_app(self):
        if self.app is None:
            self.app = SessionManagerApp()
            self.app.closed.connect(self.clear_app)
        if not self.app.isVisible():
            self.app.show()
        self.app.raise_()
        self.app.activateWindow()
        return self.app

    def clear_app(self):
        # Очистить ссылку на приложение, чтобы последующий запрос вновь создавал окно
        self.app = None

    def start_session(self):
        app = self.show_app()
        if hasattr(app, 'start_session'):
            app.start_session()

    def stop_session(self):
        if self.app:
            if hasattr(self.app, 'stop_selected_session'):
                self.app.stop_selected_session()
            if hasattr(self.app, 'stop_data_generation'):
                self.app.stop_data_generation()
        try:
            self.app.close()
        except Exception:
            print('Не получилось, но мы попробовали!')  # self.app = None #

    def closeEvent(self, event):
        self.closed.emit()
        super().closeEvent(event)


class ButtonManager(QMainWindow):
    closed = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.app = None
        self.is_running = False
        self.thread = None

        self.setWindowTitle("Кнопки управления регулятором")
        self.setFixedSize(550, 250)

        self._setup_ui()

    def _setup_ui(self):
        # Центральный виджет и сеточная раскладка
        central_widget = QWidget()
        self.setCentralWidget(central_widget)

        grid = QGridLayout()
        central_widget.setLayout(grid)

        # Создаём 6 кнопок через методы button_of_one/..../button_of_six
        btn1 = self.button_of_one()
        btn2 = self.button_of_two()
        btn3 = self.button_of_three()
        btn4 = self.button_of_four()
        btn5 = self.button_of_five()
        btn6 = self.button_of_six()

        # Расположим кнопки в сетке 2x3
        grid.addWidget(btn1, 0, 0)
        grid.addWidget(btn2, 0, 1)
        grid.addWidget(btn3, 0, 2)
        grid.addWidget(btn4, 1, 0)
        grid.addWidget(btn5, 1, 1)
        grid.addWidget(btn6, 1, 2)

        # Равномерное заполнение площади
        for r in range(2):
            grid.setRowStretch(r, 1)
        for c in range(3):
            grid.setColumnStretch(c, 1)

    def button_of_one(self):
        btn = QPushButton("Кнопка1")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=1: self.button_clicked(idx))
        return btn

    def button_of_two(self):
        btn = QPushButton("Кнопка2")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=2: self.button_clicked(idx))
        return btn

    def button_of_three(self):
        btn = QPushButton("Кнопка3")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=3: self.button_clicked(idx))
        return btn

    def button_of_four(self):
        btn = QPushButton("Кнопка4")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=4: self.button_clicked(idx))
        return btn

    def button_of_five(self):
        btn = QPushButton("Кнопка5")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=5: self.button_clicked(idx))
        return btn

    def button_of_six(self):
        btn = QPushButton("Кнопка6")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=6: self.button_clicked(idx))
        return btn

    def button_clicked(self, idx):
        print(f"Была нажата {idx} кнопка. Нажатие успешно")

    def closeEvent(self, event):
        self.closed.emit()
        super().closeEvent(event)

# -------------------- Новые утилиты для общего файла --------------------

COMMON_FILE_PATH = os.path.join(BASE_PATH, 'common.json')
_COMMON_WRITE_LOCK = threading.Lock()

def ensure_common_file():
    """Гарантирует существование общего JSON-файла и директории BASE_PATH."""
    os.makedirs(BASE_PATH, exist_ok=True)
    if not os.path.exists(COMMON_FILE_PATH):
        with open(COMMON_FILE_PATH, 'w', encoding='utf-8') as f:
            json.dump([], f, ensure_ascii=False, indent=4)

def clear_common_file():
    """Полностью очищает общий JSON-файл."""
    with _COMMON_WRITE_LOCK:
        ensure_common_file()
        with open(COMMON_FILE_PATH, 'w', encoding='utf-8') as f:
            json.dump([], f, ensure_ascii=False, indent=4)

def copy_entries_to_common(stop_event):
    """
    Постоянно копирует новые записи из активной сессии в общий JSON в реальном времени.
    Работает только для одной активной сессии (get_active_session).
    """
    ensure_common_file()
    last_index = 0

    while not stop_event.is_set():
        session = get_active_session()
        if session and session.get('file_path'):
            src_path = session['file_path']
            try:
                with open(src_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
            except (FileNotFoundError, json.JSONDecodeError):
                data = []

            if len(data) > last_index:
                new_entries = data[last_index:]
                with _COMMON_WRITE_LOCK:
                    # Загружаем текущий общий файл
                    try:
                        with open(COMMON_FILE_PATH, 'r', encoding='utf-8') as cf:
                            common = json.load(cf)
                    except (FileNotFoundError, json.JSONDecodeError):
                        common = []
                    # Добавляем новые записи
                    common.extend(new_entries)
                    with open(COMMON_FILE_PATH, 'w', encoding='utf-8') as cf:
                        json.dump(common, cf, ensure_ascii=False, indent=4)

                last_index = len(data)

        time.sleep(0.2)  # небольшая задержка для минимальной нагрузки

# -------------------- Интеграция в вашу текущую логику --------------------


class SessionManagerApp(QMainWindow):
    closed = pyqtSignal()
    content_updated = pyqtSignal()
    data_generation_stopped = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.content_updated.connect(self.refresh_sessions)
        self.is_running = False
        self.thread = None
        self.setWindowTitle("Настройка сессий ООО НПП АГРЕГАТ")
        self.setFixedSize(1500, 650)
        self.sessions = []
        self.mb = ModbusClientSingleton()
        self.current_modbus_config = {
            'port': 'COM5',  # пример текущих значений
            'framer': 'rtu',
            'baudrate': 9600,
            'parity': 'E',
            'stopbits': 1,
            'bytesize': 8,
            'timeout': 1.0,
            'device_id': 5
        }
        self._session_active = False
        self.data_timer = None

        self.active_profile = self._load_profile_from_path(ACTIVE_PROFILE_PATH)
        if isinstance(self.active_profile, dict) and self.active_profile:
            self.current_profile = self.active_profile
        else:
            self.current_profile = self._load_profile_from_path(COMMON_FILE_PATH2)
        # Инициализация элементов интерфейса
        self.create_widgets()

        # Установка путей и переменных для мониторинга файла
        self.json_file_path = ''  # задайте путь к вашему JSON файлу
        self.last_read_index = 0
        self.sessions_id = 0

        self.data_generation_stopped.connect(self.on_data_generation_stopped)
        # Запуск фонового потока данных (пример)
        self.stop_event = threading.Event()
        self.data_thread = threading.Thread(target=data_generator, args=(self.stop_event, self.refresh_sessions, self), daemon=True)
        self.data_thread.start()

        # Мониторинг файла

        # Запуск периодического обновления списков с помощью QTimer
        self.refresh_timer = QTimer(self)
        self.refresh_timer.timeout.connect(self.refresh_sessions)
        self.refresh_timer.start(5000)  # каждые 5000 мс

        # Вызов первой проверки и обновления
        self.refresh_sessions()

        #self.start_monitoring()
        self.show()

        self._content_updater_stop = threading.Event()
        self._content_updater_thread = threading.Thread(
            target=self._active_session_content_updater, daemon=True
        )
        self._content_updater_thread.start()

        # Запуск мониторинга новых записей

        # ---------------- Новые элементы: копирование в общий файл ----------------
        # Замечание: копирование осуществляется в отдельном потоке и относится к одному активному файлу сессии
        self._copy_stop_event = threading.Event()
        self._copy_thread = threading.Thread(target=copy_entries_to_common, args=(self._copy_stop_event,), daemon=True)
        self._copy_thread.start()

    # ---------------- UI элементы ----------------

    def on_data_generation_stopped(self):
        # Отключаем Modbus через основной поток (UI-safe)
        try:
            if self.mb and self.mb.is_connected():
                self.mb.disconnect()
                print("Modbus disconnected after data generation stopped.")
        except Exception as e:
            print(f"Error during Modbus disconnect: {e}")

    def stop_data_generation(self):
        # Остановить генератор данных
        if hasattr(self, 'stop_event') and not self.stop_event.is_set():
            self.stop_event.set()
        if hasattr(self, 'data_thread') and self.data_thread.is_alive():
            self.data_thread.join(timeout=3)
        # Сообщаем об остановке для безопасного отключения Modbus
        self.data_generation_stopped.emit()

    def append_data(self, session):
        file_path = session['file_path']
        print('пошла функция append_data')

        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
        except (FileNotFoundError, json.JSONDecodeError):
            data = []

        # Обеспечиваем соединение
        if not self.mb.is_connected():
            # используем текущую конфигурацию
            self.mb.configure(**self.current_modbus_config)
            self.mb.connect()

        if not self.mb.is_connected():
            data.append({
                "time": datetime.now().isoformat(),
                "value": [0, 0, 0],
                "session_id": session['session_id']
            })
            with open(file_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
            return

        device_id = self.current_modbus_config.get('device_id', 5)

        # Чтение регистров без использования keyword 'unit'
        reg1 = self.mb.read_holding_registers(5207, 1, device_id)
        value1 = reg1[0] if reg1 else 0

        reg2 = self.mb.read_holding_registers(5209, 1, device_id)
        value2 = reg2[0] if reg2 else 0

        reg3 = self.mb.read_holding_registers(5208, 1, device_id)
        value3 = reg3[0] if reg3 else 0

        data.append({
            "time": datetime.now().isoformat(),
            "value": [value1, value2, value3],
            "session_id": session['session_id']
        })

        with open(file_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=4)

    def create_widgets(self):
        # Центральный виджет и основной лэйаут
        central_widget = QWidget()
        layout = QVBoxLayout()

        # Кнопка "Начать сессию"
        self.btn_start = QPushButton("Начать сессию")
        self.btn_start.clicked.connect(self.start_session)
        layout.addWidget(self.btn_start, alignment=Qt.AlignTop)

        # Таблица сессий
        self.sessions_list = QTableWidget()
        self.sessions_list.setColumnCount(6)
        self.sessions_list.setHorizontalHeaderLabels(['ID', 'Время начала', 'Время окончания', 'Статус', 'Имя заказчика', 'Номер ТЗ'])
        self.sessions_list.setSelectionBehavior(QTableWidget.SelectRows)
        self.sessions_list.setSelectionMode(QTableWidget.SingleSelection)
        self.sessions_list.horizontalHeader().setStretchLastSection(True)
        layout.addWidget(self.sessions_list)

        # Кнопка "Остановить выбранную"
        self.btn_stop = QPushButton("Остановить выбранную")
        self.btn_stop.clicked.connect(self.stop_selected_session)
        layout.addWidget(self.btn_stop, alignment=Qt.AlignTop)

        # Кнопка очистки общего JSON
        self.btn_clear_common = QPushButton("Очистить общий JSON")
        self.btn_clear_common.clicked.connect(self.clear_common_file_action)
        layout.addWidget(self.btn_clear_common, alignment=Qt.AlignTop)

        central_widget.setLayout(layout)
        self.setCentralWidget(central_widget)

    # ---------------- Дополнительные методы ----------------
    def start_periodic_refresh(self):
        self.timer = QTimer()
        self.timer.timeout.connect(self.refresh_sessions)
        self.timer.start(5000)  # каждые 5000 мс

    def _load_profile_from_path(self, path):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                data = json.load(f)
        except (FileNotFoundError, json.JSONDecodeError):
            return {}
        profile = {}
        if isinstance(data, dict):
            profile = data
        elif isinstance(data, list) and len(data) > 0 and isinstance(data[0], dict):
            profile = data[0]
        else:
            profile = {}

        # Нормализация ключей под ваши ожидания
        if "Имя Заказчика" not in profile:
            profile["Имя Заказчика"] = profile.get("customer_name", "")
        if "Номер ТЗ" not in profile:
            profile["Номер ТЗ"] = profile.get("tz_text", "")

        return profile

    def _sessions_changed(self, old, new):
        if old is None:
            return True
        if len(old) != len(new):
            return True
        for a, b in zip(old, new):
            if (a.get('session_id') != b.get('session_id') or a.get('start_time') != b.get('start_time') or
                    a.get('end_time') != b.get('end_time') or a.get('active') != b.get('active')):
                return True
        return False

    def refresh_sessions(self):
        new_sessions = get_all_sessions()
        if not self._sessions_changed(self.sessions, new_sessions):
            return

        self.sessions = new_sessions
        self.sessions_list.blockSignals(True)
        self.sessions_list.setUpdatesEnabled(False)
        self.sessions_list.setRowCount(0)

        for session in self.sessions:
            start = session['start_time'].strftime('%Y-%m-%d %H:%M:%S')
            end = session['end_time'].strftime('%Y-%m-%d %H:%M:%S')
            status = 'Активна' if session['active'] else 'Завершена'
            customer = session.get('customer_name') or ''
            tz = session.get('tz_text') or ''

            row_position = self.sessions_list.rowCount()
            self.sessions_list.insertRow(row_position)
            self.sessions_list.setItem(row_position, 0, QTableWidgetItem(str(session['session_id'])))
            self.sessions_list.setItem(row_position, 1, QTableWidgetItem(start))
            self.sessions_list.setItem(row_position, 2, QTableWidgetItem(end))
            self.sessions_list.setItem(row_position, 3, QTableWidgetItem(status))
            self.sessions_list.setItem(row_position, 4, QTableWidgetItem(customer))
            self.sessions_list.setItem(row_position, 5, QTableWidgetItem(tz))


        # Восстановление выбора (если было)
        selected_rows = self.sessions_list.selectionModel().selectedRows()
        if selected_rows:
            for index in selected_rows:
                self.sessions_list.selectRow(index.row())
        elif self.sessions_list.rowCount() > 0:
            self.sessions_list.selectRow(0)

        # Возвращаем доступность обновления
        self.sessions_list.blockSignals(False)
        self.sessions_list.setUpdatesEnabled(True)

    def start_session(self):
        profile = self.current_profile or {}
        if not isinstance(profile, dict): profile = {}
        customer_name = profile.get("Имя Заказчика") or profile.get("customer_name") or ""
        tz_text = profile.get("Номер ТЗ") or profile.get("tz_text") or ""

        session_id, file_path = create_session(customer_name=customer_name, tz_text=tz_text)
        self.json_file_path = file_path
        self.sessions_id = session_id
        QMessageBox.information(self, "Создана сессия", "Новая сессия создана.")
        self.refresh_sessions()

    def data_all_bd(self):
        return self.json_file_path, self.sessions_id

    def stop_selected_session(self):
        selected_rows = self.sessions_list.selectionModel().selectedRows()
        if not selected_rows:
            QMessageBox.warning(self, "Не выбрана", "Выберите сессию для остановки.")
            return
        row = selected_rows[0].row()
        session_id_item = self.sessions_list.item(row, 0)
        session_id = session_id_item.text()
        # Поиск и остановка сессии
        for session in self.sessions:
            if session['session_id'] == session_id:
                if not session['active']:
                    QMessageBox.information(self, "Готово", "Эта сессия уже завершена.")
                else:
                    stop_session(session_id)
                    QMessageBox.information(self, "Остановка", f"Сессия {session_id} остановлена.")
                break
        self.refresh_sessions()


    def _get_active_session_file(self):
        """Возвращает (session_id, file_path) активной сессии из БД."""
        try:
            conn = get_db_connection()
            with conn:
                with conn.cursor() as cur:
                    cur.execute("""
                        SELECT session_id, file_path
                        FROM sessions
                        WHERE active = TRUE
                        ORDER BY start_time DESC
                        LIMIT 1;
                    """)
                    row = cur.fetchone()
                    if row:
                        return row[0], row[1]
        except Exception as e:
            print(f"Ошибка получения активной сессии: {e}")
        finally:
            try:
                conn.close()
            except Exception:
                pass
        return None, None

    def _read_file_content(self, path):
        """Читает файл и возвращает JSON-объект или текст в виде JSON-структуры."""
        if not path or not os.path.exists(path):
            return None
        try:
            with open(path, 'r', encoding='utf-8') as f:
                raw = f.read()
            try:
                return json.loads(raw)
            except json.JSONDecodeError:
                # не JSON: сохраняем как JSON-объект с текстом
                return {"text": raw}
        except Exception as e:
            print(f"Ошибка чтения файла {path}: {e}")
            return None

    def _store_session_content(self, session_id, content):
        """Сохраняет content в sessions.file_content (JSONB) и обновляет customer_name и tz_text из первого элемента списка."""
        if not session_id or content is None:
            return
        try:
            conn = get_db_connection()
            with conn:
                with conn.cursor() as cur:
                    customer_name = None
                    tz_text = None

                    # Проверяем, что content - список с элементами-словами
                    if isinstance(content, list) and len(content) > 0 and isinstance(content[0], dict):
                        first_entry = content[0]
                        customer_name = first_entry.get("Имя Заказчика")
                        tz_text = first_entry.get("Номер ТЗ")

                        if customer_name is not None or tz_text is not None:
                            cur.execute(
                                """
                                UPDATE sessions
                                SET customer_name = %s, tz_text = %s
                                WHERE session_id = %s;
                                """,
                                (customer_name, tz_text, session_id)
                            )

                    # Сохраняем в file_content как JSONB
                    cur.execute(
                        "UPDATE sessions SET file_content = %s WHERE session_id = %s;",
                        (extras.Json(content), session_id)
                    )
        except Exception as e:
            print(f"Ошибка сохранения содержимого файла для сессии {session_id}: {e}")
        finally:
            try:
                if conn:
                    conn.close()
            except Exception:
                pass

    def _active_session_content_updater(self, poll_interval=1.0):
        last_session_id = None
        last_path = None
        last_mtime = None
        last_size = None

        while not self._content_updater_stop.is_set():
            session_id, file_path = self._get_active_session_file()
            if session_id and file_path:
                try:
                    current_mtime = os.path.getmtime(file_path)
                    current_size = os.path.getsize(file_path)
                except OSError:
                    current_mtime = None
                    current_size = None

                if (session_id != last_session_id) or (file_path != last_path) or \
                        (last_mtime != current_mtime) or (last_size != current_size):
                    content = self._read_file_content(file_path)
                    if content is not None:
                        self._store_session_content(session_id, content)
                    self.content_updated.emit()
                    last_session_id = session_id
                    last_path = file_path
                    last_mtime = current_mtime
                    last_size = current_size

            time.sleep(poll_interval)

    def _stop_all_active_sessions(self):
        # Остановить все активные сессии в БД
        try:
            conn = get_db_connection()
            with conn:
                with conn.cursor() as cur:
                    cur.execute("SELECT session_id FROM sessions WHERE active = TRUE;")
                    rows = cur.fetchall()
                    for row in rows:
                        session_id = row[0]
                        try:
                            # Используем существующую глобальную функцию остановки сессии
                            stop_session(session_id)
                        except Exception as e:
                            print(f"Ошибка остановки сессии {session_id}: {e}")
        except Exception as e:
            print(f"Ошибка доступа к БД при остановке активных сессий: {e}")
        finally:
            try:
                conn.close()
            except Exception:
                pass

    def on_close(self):
        # Остановить существующие потоки
        #self.stop_monitoring()
        self.stop_event.set()
        self.stop_data_generation()
        # Остановить динамическое заполнение содержимого активной сессии
        if hasattr(self, '_content_updater_stop'):
            self._content_updater_stop.set()
        if hasattr(self, '_content_updater_thread') and self._content_updater_thread.is_alive():
            self._content_updater_thread.join(timeout=1)

        # Остановка копирования и закрытие окна
        self._copy_stop_event.set()
        if self._copy_thread.is_alive():
            self._copy_thread.join(timeout=1)
        self.close()

    # При необходимости переопределите closeEvent аналогично
    def closeEvent(self, event):
        self._stop_all_active_sessions()

        # Грейсфул-остановка фона (если у вас есть stop_event/фонтовый поток)
        try:
            if hasattr(self, 'stop_event') and not self.stop_event.is_set():
                self.stop_event.set()
            if hasattr(self, 'data_thread') and self.data_thread.is_alive():
                self.data_thread.join(timeout=2)
        except Exception as e:
            print(f"Ошибка при остановке фоновых потоков на закрытие: {e}")

        self.on_close()
        self.closed.emit()
        super().closeEvent(event)
        event.accept()

    # -----------------action для общего файла ----------------
    def clear_common_file_action(self):
        """Обработчик кнопки очистки общего файла."""
        clear_common_file()
        QMessageBox.information(self, "Готово", "Общий JSON очищен.")



def insert_random_value(value, value2):
    conn = get_db_connection()
    if conn:
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute(
                    "INSERT INTO data_points2 (time, value, value2) VALUES (%s, %s, %s)",
                    (datetime.now(), value, value2)
                )
                cursor.close()
                conn.commit()
        except Exception as e:
            print(f"Ошибка вставки данных: {e}")
        finally:
            conn.close()

def get_all_values():
    conn = get_db_connection()
    if conn:
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT time, value, value2 FROM data_points2 ORDER BY time")
            data = cursor.fetchall()
            cursor.close()
            return data
        except Exception as e:
            print(f"Ошибка получения данных: {e}")

            return []
        finally:
            conn.close()
    return []

class RegisterSettingsWindow(QDialog):
    registers_updated = pyqtSignal()

    def __init__(self, parent=None, log_window=None, current_session_id=None):
        super().__init__(parent)
        self.setWindowTitle("Настройки Регистров")
        self.resize(800, 700) # Увеличил размер окна

        self.log_window = log_window
        self.current_session_id = current_session_id

        self.registers_data = {} # Будет хранить {'0': {'name': '', 'address': '', 'coeffs': {...}}, ...}
        self.register_widgets = {} # Хранит виджеты для каждого регистра {'0': {'name_input': QLineEdit, 'address_input': QLineEdit, 'coeffs': {...}}, ...}

        self.max_registers = 8 # Увеличиваем до 8
        self.normal_registers_count = 4 # Первые 4 - обычные
        self.extended_registers_count = self.max_registers - self.normal_registers_count # Оставшиеся - расширенные

        self.coeff_labels_map = {
            'general': "Общий коэф-нт:",
            'sensor': "Коэф-нт датчика:",
            'negative': "Отрицательный коэф-нт:"
        }
        self.coeff_keys_map = {
            'general': 'general_coeff',
            'sensor': 'sensor_coeff',
            'negative': 'negative_coeff'
        }

        self.init_ui()
        self.load_and_display_registers()

    def init_ui(self):
        """Инициализирует UI элементы окна."""
        main_layout = QVBoxLayout(self)
        self.setLayout(main_layout)

        self.header_label = QLabel("<h3>Настройки Регистров</h3>")
        self.header_label.setAlignment(Qt.AlignCenter)
        main_layout.addWidget(self.header_label)

        # --- Контейнер для строк регистров ---
        self.registers_container_widget = QWidget()
        self.registers_container_layout = QVBoxLayout(self.registers_container_widget)
        self.registers_container_layout.setAlignment(Qt.AlignTop) # Выравниваем по верхнему краю
        main_layout.addWidget(self.registers_container_widget)

        # --- Разделитель для обычных и расширенных регистров ---
        self.separator_frame = QFrame()
        self.separator_frame.setFrameShape(QFrame.HLine)
        self.separator_frame.setFrameShadow(QFrame.Sunken)
        self.registers_container_layout.addWidget(self.separator_frame)

        self.separator_label = QLabel(f"Расширенные регистры (с {self.normal_registers_count + 1} по {self.max_registers})")
        self.separator_label.setAlignment(Qt.AlignCenter)
        self.separator_label.setStyleSheet("font-style: italic; color: grey;")
        self.registers_container_layout.addWidget(self.separator_label)

        # --- Кнопка "Добавить регистр" ---
        self.add_register_button = QPushButton("Добавить регистр")
        self.add_register_button.clicked.connect(self.add_register_input_row)
        main_layout.addWidget(self.add_register_button)

        # --- Кнопки "Сохранить" и "Отмена" ---
        self.button_box = QDialogButtonBox(
            QDialogButtonBox.Ok | QDialogButtonBox.Cancel
        )
        self.button_box.accepted.connect(self.save_registers)
        self.button_box.rejected.connect(self.reject)
        main_layout.addWidget(self.button_box)

    def clear_register_rows(self):
        """Очищает все строки ввода регистров и связанные виджеты."""
        # Удаляем виджеты из layout'а контейнера
        while self.registers_container_layout.count():
            item = self.registers_container_layout.takeAt(0)
            widget = item.widget()
            if widget:
                widget.deleteLater()
            else: # Если это layout (например, QHBoxLayout для строки)
                layout = item.layout()
                if layout:
                    while layout.count():
                        sub_item = layout.takeAt(0)
                        sub_widget = sub_item.widget()
                        if sub_widget:
                            sub_widget.deleteLater()
                    layout.deleteLater()

        self.register_widgets.clear()
        self.registers_data.clear() # Очищаем данные

    def load_registers(self):
        """Загружает данные регистров из JSON файла."""
        if not os.path.exists(REGISTERS_FILE):
            self.registers_data = {}
            # Создаем пустые данные для первых 4 регистров, если файл не существует
            for i in range(self.normal_registers_count):
                self.registers_data[str(i)] = self.get_default_register_data()
            # Добавляем пустые для расширенных, если они есть
            for i in range(self.normal_registers_count, self.max_registers):
                self.registers_data[str(i)] = self.get_default_register_data()
            return

        try:
            with open(REGISTERS_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
                if not isinstance(data, dict):
                    self.registers_data = {}
                    return

                loaded_data = {}
                # Сначала загружаем существующие данные, сортируя по ключу
                sorted_keys = sorted([k for k in data.keys() if k.isdigit()])

                # Загружаем обычные регистры (первые 4)
                for i in range(self.normal_registers_count):
                    idx_str = str(i)
                    if idx_str in sorted_keys:
                        entry = data[idx_str]
                        if isinstance(entry, dict):
                           loaded_data[idx_str] = self.process_loaded_entry(entry)
                        else:
                           loaded_data[idx_str] = self.get_default_register_data()
                    else:
                        loaded_data[idx_str] = self.get_default_register_data()

                # Загружаем расширенные регистры
                for i in range(self.normal_registers_count, self.max_registers):
                    idx_str = str(i)
                    if idx_str in sorted_keys:
                        entry = data[idx_str]
                        if isinstance(entry, dict):
                           loaded_data[idx_str] = self.process_loaded_entry(entry)
                        else:
                           loaded_data[idx_str] = self.get_default_register_data()
                    else:
                        loaded_data[idx_str] = self.get_default_register_data()

                self.registers_data = loaded_data

        except (json.JSONDecodeError, IOError, TypeError) as e:
            self.log_message(f"Ошибка загрузки {REGISTERS_FILE}: {e}", context="RegisterSettings")
            self.registers_data = {}
            # Создаем пустые данные, если произошла ошибка
            for i in range(self.max_registers):
                self.registers_data[str(i)] = self.get_default_register_data()

    def get_default_register_data(self):
        """Возвращает структуру данных по умолчанию для одного регистра."""
        return {
            'name': '',
            'address': '',
            'coeffs': {
                'general_coeff': '',
                'sensor_coeff': '',
                'negative_coeff': ''
            }
        }

    def process_loaded_entry(self, entry):
        """Обрабатывает загруженную запись регистра, добавляя коэффициенты по умолчанию, если их нет."""
        processed = self.get_default_register_data() # Начинаем с пустой структуры
        processed['name'] = str(entry.get('name', ''))
        processed['address'] = str(entry.get('address', ''))

        loaded_coeffs = entry.get('coeffs', {})
        if isinstance(loaded_coeffs, dict):
            processed['coeffs']['general_coeff'] = str(loaded_coeffs.get('general_coeff', ''))
            processed['coeffs']['sensor_coeff'] = str(loaded_coeffs.get('sensor_coeff', ''))
            processed['coeffs']['negative_coeff'] = str(loaded_coeffs.get('negative_coeff', ''))
        return processed

    def load_and_display_registers(self):
        """Загружает данные и отображает строки регистров."""
        self.clear_register_rows()
        self.load_registers()

        # Создаем строки на основе загруженных данных
        for i in range(self.max_registers):
            idx_str = str(i)
            data = self.registers_data.get(idx_str)
            if data:
                self.add_register_input_row(
                    index_str=idx_str,
                    initial_data=data # Передаем весь словарь данных
                )
        self.update_add_button_state()

    def add_register_input_row(self, index_str=None, initial_data=None):
        """Добавляет строку ввода для имени, адреса и коэффициентов регистра."""

        if len(self.register_widgets) >= self.max_registers:
            self.log_message(f"Достигнуто максимальное количество регистров ({self.max_registers}).", context="RegisterSettings")
            self.add_register_button.setEnabled(False)
            self.add_register_button.setText("Максимум регистров достигнуто")
            return

        # --- Определение индекса ---
        if index_str is None:
            # Находим следующий доступный индекс (строковый)
            used_indices = set(self.registers_data.keys())
            new_index = 0
            while str(new_index) in used_indices:
                new_index += 1
            index_str = str(new_index)
            # Добавляем в словарь данных, если это новая строка
            self.registers_data[index_str] = self.get_default_register_data()
            initial_data = self.registers_data[index_str]
        elif initial_data is None:
            # Если индекс передан, но данные не предоставлены (например, при загрузке, если ключ был, а значение нет)
            initial_data = self.registers_data.get(index_str, self.get_default_register_data())


        # --- Создание виджетов для строки ---
        row_layout = QHBoxLayout()
        row_layout.setContentsMargins(0, 5, 0, 5) # Небольшие отступы сверху/снизу для строк

        # 1. Индекс регистра (для отображения)
        index_label = QLabel(f"{int(index_str) + 1}.") # Начинаем с 1
        index_label.setFixedWidth(30)
        index_label.setAlignment(Qt.AlignCenter)
        row_layout.addWidget(index_label)

        # 2. Поля ввода имени и адреса
        # Используем QWidget и QGridLayout для группировки полей имени/адреса
        input_group_widget = QWidget()
        input_group_layout = QGridLayout(input_group_widget)
        input_group_layout.setContentsMargins(0,0,0,0) # Убираем отступы у grid layout
        input_group_layout.setHorizontalSpacing(5)
        input_group_layout.setVerticalSpacing(2)

        # Имя регистра
        name_label = QLabel("Имя:")
        name_input = QLineEdit(str(initial_data.get('name', '')))
        name_input.setPlaceholderText("Имя")
        name_input.setMinimumWidth(100)
        input_group_layout.addWidget(name_label, 0, 0)
        input_group_layout.addWidget(name_input, 0, 1)

        # Адрес регистра
        address_label = QLabel("Адрес:")
        address_input = QLineEdit(str(initial_data.get('address', '')))
        address_input.setPlaceholderText("Адрес")
        address_input.setMinimumWidth(80)
        input_group_layout.addWidget(address_label, 1, 0)
        input_group_layout.addWidget(address_input, 1, 1)

        row_layout.addWidget(input_group_widget)


        # 3. Коэффициенты
        coeffs_layout = QHBoxLayout()
        coeffs_widget = QWidget() # Контейнер для коэффициентов
        coeffs_widget.setLayout(coeffs_layout)
        coeffs_widget.setFixedWidth(550) # Примерная ширина для коэффициентов

        for key, label_text in self.coeff_labels_map.items():
            coeff_key = self.coeff_keys_map[key]
            initial_value = initial_data['coeffs'].get(coeff_key, '')

            coeff_container = QWidget()
            coeff_row_layout = QVBoxLayout(coeff_container)
            coeff_row_layout.setContentsMargins(0,0,0,0)
            coeff_row_layout.setSpacing(2)

            coeff_label = QLabel(label_text)
            coeff_label.setStyleSheet("font-size: 9pt;")
            coeff_input = QLineEdit(str(initial_value))
            coeff_input.setPlaceholderText("Число")
            coeff_input.setMinimumWidth(80) # Фиксированная ширина для полей ввода коэффициентов
            coeff_input.setStyleSheet("font-size: 10pt;") # Уменьшаем шрифт для коэффициентов

            coeff_row_layout.addWidget(coeff_label)
            coeff_row_layout.addWidget(coeff_input)

            coeffs_layout.addWidget(coeff_container)

            # Сохраняем виджеты коэффициентов
            if 'coeffs_inputs' not in self.register_widgets.setdefault(index_str, {}):
                self.register_widgets[index_str]['coeffs_inputs'] = {}
            self.register_widgets[index_str]['coeffs_inputs'][key] = coeff_input

        row_layout.addWidget(coeffs_widget)


        # 4. Кнопка удаления
        remove_button = QPushButton("X")
        remove_button.setFixedSize(30, 30) # Делаем кнопку квадратной
        remove_button.clicked.connect(lambda _, idx=index_str: self.remove_register_row(idx))
        row_layout.addWidget(remove_button)


        # --- Сохраняем виджеты ---
        self.register_widgets[index_str]['name_input'] = name_input
        self.register_widgets[index_str]['address_input'] = address_input
        self.register_widgets[index_str]['layout_item'] = self.registers_container_layout.addLayout(row_layout) # Сохраняем item для удаления

        # --- Обновляем состояние кнопки "Добавить регистр" ---
        self.update_add_button_state()

        # --- Визуальное разделение ---
        # Добавляем разделитель после 4-го обычного регистра, если он еще не добавлен
        if int(index_str) == self.normal_registers_count - 1 and self.normal_registers_count < self.max_registers:
            # Создаем фрейм-разделитель
            separator = QFrame()
            separator.setFrameShape(QFrame.HLine)
            separator.setFrameShadow(QFrame.Sunken)
            separator.setContentsMargins(0, 5, 0, 5)
            self.registers_container_layout.addWidget(separator)

            # Добавляем метку для расширенных регистров
            extended_label = QLabel(f"Расширенные регистры (с {self.normal_registers_count + 1} по {self.max_registers})")
            extended_label.setAlignment(Qt.AlignCenter)
            extended_label.setStyleSheet("font-style: italic; color: grey;")
            extended_label.setContentsMargins(0, 0, 0, 5)
            self.registers_container_layout.addWidget(extended_label)


    def remove_register_row(self, index_str):
        """Удаляет строку ввода регистра по ее индексу."""
        if index_str not in self.register_widgets:
            self.log_message(f"Widget for index {index_str} not found.", context="RegisterSettings")
            return

        # Получаем item layout'а строки, чтобы удалить его из основного layout'а
        layout_item_to_remove = self.register_widgets[index_str].get('layout_item')
        if layout_item_to_remove:
            self.registers_container_layout.takeAt(self.registers_container_layout.indexOf(layout_item_to_remove))
            # Удаляем сам layout строки
            layout_item_to_remove.layout().deleteLater()


        # Удаляем виджеты из памяти
        widgets = self.register_widgets[index_str]
        for widget in widgets.values():
            if isinstance(widget, QLineEdit):
                widget.deleteLater()
            elif isinstance(widget, dict): # Это 'coeffs_inputs'
                for coeff_input in widget.values():
                    coeff_input.deleteLater()

        del self.register_widgets[index_str]
        if index_str in self.registers_data:
            del self.registers_data[index_str]

        self.update_add_button_state()

    def update_add_button_state(self):
        """Обновляет состояние кнопки 'Добавить регистр'."""
        if len(self.register_widgets) >= self.max_registers:
            self.add_register_button.setEnabled(False)
            self.add_register_button.setText(f"Максимум ({self.max_registers}) регистров достигнуто")
        else:
            self.add_register_button.setEnabled(True)
            self.add_register_button.setText("Добавить регистр")

    def validate_input(self):
        """Проверяет корректность введенных данных."""
        is_valid = True
        error_messages = []

        # Очищаем предыдущие стили ошибок
        for index_str, widgets in self.register_widgets.items():
            widgets['name_input'].setStyleSheet("")
            widgets['address_input'].setStyleSheet("")
            if 'coeffs_inputs' in widgets:
                for coeff_input in widgets['coeffs_inputs'].values():
                    coeff_input.setStyleSheet("")

        # Проверяем каждый регистр
        for index_str, widgets in self.register_widgets.items():
            reg_name = widgets['name_input'].text().strip()
            reg_address = widgets['address_input'].text().strip()
            coeffs_inputs = widgets['coeffs_inputs']

            # Проверка адреса
            if reg_address and not reg_address.isdigit():
                widgets['address_input'].setStyleSheet("background-color: #FFCCCC;") # Красный фон
                error_messages.append(f"Адрес регистра '{reg_name or index_str}' должен быть числом.")
                is_valid = False

            # Проверка коэффициентов
            for key, coeff_input in coeffs_inputs.items():
                coeff_value = coeff_input.text().strip()
                if coeff_value and not (coeff_value.replace('.', '', 1).replace('-', '', 1).isdigit()): # Проверка на число (включая отрицательные и десятичные)
                    coeff_input.setStyleSheet("background-color: #FFCCCC;")
                    coeff_label = self.coeff_labels_map.get(key, key)
                    error_messages.append(f"Коэффициент '{coeff_label}' для регистра '{reg_name or index_str}' должен быть числом.")
                    is_valid = False

        if not is_valid:
            # Отображаем все ошибки пользователю
            # Здесь можно использовать QMessageBox
            # from PyQt5.QtWidgets import QMessageBox
            # QMessageBox.warning(self, "Ошибка ввода", "\n".join(error_messages))
            self.log_message("Найдены ошибки ввода:\n" + "\n".join(error_messages), context="RegisterSettings")
            pass # Продолжаем, чтобы показать ошибки, но не сохраняем

        return is_valid

    def save_registers(self):
        """Сохраняет введенные данные регистров в JSON файл."""
        if not self.validate_input():
            return # Прерываем сохранение, если есть ошибки

        updated_registers = {}
        for index_str, widgets in self.register_widgets.items():
            reg_name = widgets['name_input'].text().strip()
            reg_address = widgets['address_input'].text().strip()
            coeffs = {}
            for key, coeff_input in widgets['coeffs_inputs'].items():
                coeffs[self.coeff_keys_map[key]] = coeff_input.text().strip()

            # Сохраняем регистр, только если есть имя ИЛИ адрес
            if reg_name or reg_address:
                updated_registers[index_str] = {
                    'name': reg_name,
                    'address': reg_address,
                    'coeffs': coeffs
                }

        self.registers_data = updated_registers

        try:
            with open(REGISTERS_FILE, 'w', encoding='utf-8') as f:
                json.dump(self.registers_data, f, ensure_ascii=False, indent=4)
            self.log_message(f"Данные регистров сохранены в {REGISTERS_FILE}", context="RegisterSettings")
            self.accept() # Закрываем диалог с кодом "OK"
        except IOError as e:
            self.log_message(f"Ошибка сохранения {REGISTERS_FILE}: {e}", context="RegisterSettings")
            # Здесь можно показать QMessageBox об ошибке сохранения
            pass

    def reject(self):
        """Переопределяем метод reject для корректного закрытия."""
        # Можно добавить проверку на несохраненные изменения перед закрытием
        super().reject() # Закрываем диалог с кодом "Cancel"

    def log_message(self, message, level="INFO", context="Unknown", session_key=None):
        """Вспомогательный метод для логирования."""
        if self.log_window:
            if session_key is None:
                session_key = self.current_session_id if self.current_session_id else self.log_window.NO_SESSION_KEY
            self.log_window.log_message(message, level, context, session_key=session_key)


class Application:
    def __init__(self, root):
        self.root = root
        self.root.title("Информация об испытаниях")
        width = 1000
        height = 400
        self.root.update_idletasks()
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        self.root.geometry(f"{width}x{height}+{x}+{y}")

        # Загрузка сохранённых данных
        self.saved_params_file = 'C:\\Users\\wwwde\\PyCharmMiscProject\\.venv\\sessions_data\\saved_params.json'
        self.data = {}
        if os.path.exists(self.saved_params_file):
            with open(self.saved_params_file, 'r', encoding='utf-8') as f:
                try:
                    self.saved_profiles = json.load(f)
                except json.JSONDecodeError:
                    self.saved_profiles = []
        else:
            self.saved_profiles = []

        # Создаем основной контейнер
        self.frame = ttk.Frame(root, padding=10)
        self.frame.pack(fill='both', expand=True)

        # Переключатель режимов
        # self.mode = 'auto' if self.saved_profiles else 'manual'

        # Виджеты для выбора профиля (новый элемент)
        # Эти атрибуты будут использоваться в методах
        self.profile_combobox = None
        self.btn_load_profile = None
        self.lbl_profile_hint = None
        self.btn_create_new_profile = None

        self.create_profile_selection()

        # Запускаем
        # if self.mode == 'auto' and self.saved_profiles:
        #     # Используем последний профиль
        #     self.data = self.saved_profiles[-1]
        #     self.create_step1(auto=True)
        # else:
        #     self.create_profile_selection()

    def create_profile_selection(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Выберите профиль или создайте новый").pack(pady=10)

        if self.saved_profiles:
            # Формируем подписи для профилей по вашему формату
            def build_label(profile):
                customer = profile.get("Имя Заказчика") or profile.get("Имя заказчика") or ""
                tz = profile.get("Номер ТЗ") or profile.get("Номер TZ") or ""
                return f"Заказчик: {customer}, ТЗ: {tz}"

            labels = [build_label(p) for p in self.saved_profiles]

            # Расчёт ширины Combobox по самой длинной подписи
            max_len = max((len(l) for l in labels), default=0)
            width_chars = max(min(max_len + 2, 120), 20)  # не менее 20 символов, не более 120

            self.profile_combobox = ttk.Combobox(
                self.frame,
                state='readonly',
                values=labels,
                width=width_chars
            )
            self.profile_combobox.current(0)
            self.profile_combobox.pack(pady=5)

            self.btn_load_profile = ttk.Button(
                self.frame,
                text="Загрузить профиль",
                command=self.load_profile_from_selection
            )
            self.btn_load_profile.pack(pady=5, padx=5)
        else:
            ttk.Label(self.frame, text="Нет сохранённых профилей").pack(pady=5, padx=5)

        ttk.Button(self.frame, text="Создать новый профиль", command=self.create_new_profile).pack(pady=5, padx=5)

    def load_profile_from_selection(self):
        if not self.saved_profiles:
            return
        index = self.profile_combobox.current()
        if index < 0:
            return
        profile = self.saved_profiles[index]
        self.load_profile(profile)

    def create_new_profile(self):
        self.data = {}
        self.create_step1()

    def load_profile(self, profile):
        self.data = profile
        # Сохраняем активный профиль
        # with open(ACTIVE_PROFILE_FILE, 'w', encoding='utf-8') as f:
        #     json.dump(self.data, f, ensure_ascii=False, indent=4)
        self.create_step1(auto=True)

    def clear_frame(self):
        for widget in self.frame.winfo_children():
            widget.destroy()

    def create_step1(self, auto=False):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 1: Введите номер протокола").pack()
        self.entry_protocol = ttk.Entry(self.frame)
        self.entry_protocol.pack(pady=5)
        if auto:
            self.entry_protocol.insert(0, self.data.get('Номер протокола', ''))
        ttk.Button(self.frame, text="Далее", command=self.next_step1).pack(pady=10)

    def next_step1(self):
        self.data['Номер протокола'] = self.entry_protocol.get()
        self.create_step2()

    def create_step2(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 2: Введите номер Опросного листа").pack()
        self.entry_opl = ttk.Entry(self.frame)
        self.entry_opl.pack(pady=5)
        if 'Номер Опросного листа' in self.data:
            self.entry_opl.insert(0, self.data['Номер Опросного листа'])
        ttk.Button(self.frame, text="Далее", command=self.next_step2).pack(pady=10)

    def next_step2(self):
        self.data['Номер Опросного листа'] = self.entry_opl.get()
        self.create_step3()

    def create_step3(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 3: Введите номер ТЗ").pack()
        self.entry_tz = ttk.Entry(self.frame)
        self.entry_tz.pack(pady=5)
        if 'Номер ТЗ' in self.data:
            self.entry_tz.insert(0, self.data['Номер ТЗ'])
        ttk.Button(self.frame, text="Далее", command=self.next_step3).pack(pady=10)

    def next_step3(self):
        self.data['Номер ТЗ'] = self.entry_tz.get()
        self.create_step4()

    def create_step4(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 4: Введите Имя Заказчика").pack()
        self.entry_name = ttk.Entry(self.frame)
        self.entry_name.pack(pady=5)
        if 'Имя Заказчика' in self.data:
            self.entry_name.insert(0, self.data['Имя Заказчика'])
        ttk.Button(self.frame, text="Далее", command=self.next_step4).pack(pady=10)

    def next_step4(self):
        self.data['Имя Заказчика'] = self.entry_name.get()
        self.create_step6()

    def create_step6(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 6: Введите Входное Давление").pack()
        self.entry_upper_pressure = ttk.Entry(self.frame)
        self.entry_upper_pressure.pack(pady=5)
        if 'Входное Давление' in self.data:
            self.entry_upper_pressure.insert(0, self.data['Входное Давление'])

        ttk.Label(self.frame, text="Введите Выходное Давление").pack()
        self.entry_lower_pressure = ttk.Entry(self.frame)
        self.entry_lower_pressure.pack(pady=5)
        if 'Выходное Давление' in self.data:
            self.entry_lower_pressure.insert(0, self.data['Выходное Давление'])

        ttk.Button(self.frame, text="Завершить", command=self.finish_input).pack(pady=10)

    def finish_input(self):
        # Сохраняем параметры
        self.data['Входное Давление'] = self.entry_upper_pressure.get()
        self.data['Выходное Давление'] = self.entry_lower_pressure.get()

        # Добавляем или обновляем профиль
        if self.data not in self.saved_profiles:
            self.saved_profiles.append(self.data)

        # Сохраняем в файл
        with open(self.saved_params_file, 'w', encoding='utf-8') as f:
            json.dump(self.saved_profiles, f, ensure_ascii=False, indent=4)

        # Создаём Word-документ
        self.data['Дата'] = datetime.now().strftime("%d.%m.%Y")
        #self.create_word_document()

        # Сохраняем активный профиль
        with open(ACTIVE_PROFILE_FILE, 'w', encoding='utf-8') as f:
            json.dump(self.data, f, ensure_ascii=False, indent=4)

        messagebox.showinfo("Готово", "Информация заполнена и сохранена.")
        self.root.quit()
        self.root.withdraw()

    def create_word_document(self):
        doc = Document()
        # Текущая дата и время
        current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        doc.add_heading("Информация об испытаниях", level=1)
        # Добавляем дату и время
        doc.add_paragraph(f"Дата создания: {current_datetime}")
        # Заполняем остальную информацию
        for key, value in self.data.items():
            doc.add_paragraph(f"{key}: {value}")
        # Название файла по имени заказчика
        filename = f"{self.data.get('Имя Заказчика', 'Заказчик')}.docx"
        filename = "".join(c for c in filename if c.isalnum() or c in (' ', '.', '_')).rstrip()
        doc.save(filename)



# Класс для потока генерации чисел
class NumberGeneratorThread(QThread):
    new_number = pyqtSignal(int, int)  # индекс окна, число
    def __init__(self, index):
        super().__init__()
        self.index = index
        self.running = True

    def run(self):
        while self.running:
            num = random.randint(0, 10000)
            self.new_number.emit(self.index, num)
            time.sleep(random.uniform(0.5, 2))

    def stop(self):
        self.running = False

# --- Поток генерации данных ---

class InsertRandomDataThread(QThread):
    def __init__(self):
        super().__init__()
        self._stop_event = threading.Event()

    def run(self):
        while not self._stop_event.is_set():
            value = random.randint(0, 10000)
            value2 = random.randint(0, 10000)
            insert_random_value(value, value2)
            self.msleep(1000)
            client1.close()

    def stop(self):
        self._stop_event.set()


class NumbersWindow(QDialog):
    closed = pyqtSignal()

    def __init__(self, parent=None, log_window=None, current_session_id=None, cfg=None):
        super().__init__(parent)
        self.setWindowTitle("Настройка параметров ООО НПП АГРЕГАТ")
        # self.setFixedSize(1500, 650)
        self.log_window = log_window # Сохраняем экземпляр
        self.current_session_id = current_session_id
        self.max_registers = 8
        self.labels = []
        self.main_layout = QVBoxLayout()
        self.standard_style = "border: 2px solid black; font-size: 40px; font-family: Arial; background-color: none;"
        self.active_style = "border: 2px solid black; font-size: 40px; font-family: Arial; background-color: green;"
        self.inactive_style = "border: 2px solid black; font-size: 40px; font-family: Arial; background-color: red;"

        self.registers_data = {}
        self.modbus_addresses = {} # Словарь для хранения адресов Modbus {slot_index: modbus_address}

        # Получаем экземпляр синглтона ModbusClient
        self.mb = ModbusClientSingleton() # Теперь вызываем как обычный класс

        if cfg:
            self.mb.configure(**cfg)
            # Пытаемся подключиться при конфигурации
            if not self.mb.connect():
                print("Warning: Failed to connect to Modbus on initialization.")
                self.log_window.log_message(
                    f"Warning: Failed to connect to Modbus on initialization.",
                    context="NumbersWindow",
                    session_key=self.current_session_id)
                # Можно установить флаг ошибки или показать сообщение пользователю

        self.load_registers_from_file() # Загружаем регистры

        self.init_ui()

        # Таймер для опроса Modbus
        self.poll_timer = QTimer()
        self.poll_timer.timeout.connect(self.poll_modbus)
        # Устанавливаем интервал опроса 1 секунду (1000 мс)
        self.poll_timer.start(1000)

        # Изначально устанавливаем стиль для первого активного регистра (если он есть)
        if self.labels and self.registers_data:
            self.set_active_number(0)
        else:
            # Если регистров нет, сбрасываем стиль всех слотов
             self.set_active_number(-1)

    def load_registers_from_file(self):
        """Загружает данные регистров из REGISTERS_FILE.
        Заполняет self.registers_data и self.modbus_addresses для всех найденных регистров.
        Определяет фактическое количество регистров."""
        if not os.path.exists(REGISTERS_FILE):
            self.log_window.log_message(f"File {REGISTERS_FILE} not found. Using empty configuration.",
                                        context="NumbersWindow", session_key=self.current_session_id)
            self.registers_data = {}
            self.modbus_addresses = {}
            return

        try:
            with open(REGISTERS_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
                if not isinstance(data, dict):
                    self.log_window.log_message(f"Invalid data format in {REGISTERS_FILE}. Expected a dictionary.",
                                                context="NumbersWindow", session_key=self.current_session_id)
                    self.registers_data = {}
                    self.modbus_addresses = {}
                    return

                # Очищаем предыдущие данные
                self.registers_data = {}
                self.modbus_addresses = {}

                # Сначала собираем все ключи (индексы регистров) и сортируем их
                sorted_keys = sorted([k for k in data.keys() if k.isdigit()], key=int)

                # Определяем фактическое количество регистров, которые мы будем отображать
                # Это будет количество записей в файле, но не более self.max_registers
                actual_num_registers = 0
                for i in range(self.max_registers):  # Проверяем до max_registers
                    slot_index_str = str(i)
                    if slot_index_str in data:
                        entry = data[slot_index_str]
                        if isinstance(entry, dict) and 'address' in entry and entry['address'] not in [None, ""]:
                            self.registers_data[slot_index_str] = entry
                            self.modbus_addresses[slot_index_str] = entry['address']
                            actual_num_registers += 1
                        else:
                            self.log_window.log_message(
                                f"Skipping invalid entry for slot {slot_index_str} in {REGISTERS_FILE}: Missing or empty 'address'.",
                                context="NumbersWindow", session_key=self.current_session_id)

                # Устанавливаем фактическое количество регистров, которое нужно отображать
                # Это количество будет использоваться в init_ui
                self.num_display_registers = actual_num_registers

                self.log_window.log_message(
                    f"Loaded {len(self.registers_data)} registers. Displaying {self.num_display_registers} widgets.",
                    context="NumbersWindow", session_key=self.current_session_id)
                self.log_window.log_message(
                    f"Modbus addresses mapping (slot_index -> modbus_address): {self.modbus_addresses}",
                    context="NumbersWindow", session_key=self.current_session_id)

        except (json.JSONDecodeError, IOError, TypeError) as e:
            self.log_window.log_message(f"Error loading {REGISTERS_FILE}: {e}", context="NumbersWindow",
                                        session_key=self.current_session_id)
            self.registers_data = {}
            self.modbus_addresses = {}
            self.num_display_registers = 0

    def set_active_number(self, index_to_activate):
        """Устанавливает стиль для активного QLabel и сбрасывает остальные."""
        # Убедимся, что у нас достаточно меток (это должно гарантироваться init_ui)
        if not self.labels:
            self.log_window.log_message("Error: No labels available in set_active_number.", context="NumbersWindow",
                                        session_key=self.current_session_id)
            return

        # Перебираем только те слоты, для которых есть виджеты
        for i in range(len(self.labels)):  # Используем len(self.labels) вместо self.num_display_registers
            label = self.labels[i]
            slot_index_str = str(i)

            # Определяем, настроен ли этот слот (есть ли запись в registers_data)
            is_configured_slot = slot_index_str in self.registers_data
            # Слот считается активным, если он настроен
            is_active_slot = is_configured_slot

            # Получаем текущее значение из label для условного форматирования
            current_value_text = label.text()
            current_value_numeric = None
            try:
                current_value_numeric = float(current_value_text)
            except (ValueError, TypeError):
                pass

            # Определяем базовый стиль
            base_style = self.inactive_style  # По умолчанию неактивный стиль
            if is_configured_slot:
                if current_value_numeric is not None:
                    # Применяем условное форматирование
                    if current_value_numeric < 0:
                        base_style = self.below_1000_style
                    elif current_value_numeric > 10000:
                        base_style = self.above_10000_style
                    else:
                        base_style = self.standard_style
                else:
                    base_style = self.standard_style  # Стандартный, если не числовое

            # Применяем стиль
            if i == index_to_activate and is_configured_slot:  # Активный слот, который должен быть подсвечен
                label.setStyleSheet(self.active_style)
            else:  # Неактивный слот или не целевой
                label.setStyleSheet(base_style)

    def init_ui(self):
        # --- Очистка перед пересозданием ---
        # Удаляем старые виджеты из layout
        layout_items = list(range(self.main_layout.count()))  # Получаем индексы элементов
        for i in reversed(layout_items):  # Удаляем с конца, чтобы не сбить индексы
            item = self.main_layout.itemAt(i)
            if item and item.widget():
                item.widget().setParent(None)  # Отсоединяем виджет
                item.widget().deleteLater()  # Планируем удаление

        # Если используете grid_layout как отдельный объект, очистите и его
        if hasattr(self, 'grid_layout') and self.grid_layout:
            while self.grid_layout.count():
                item = self.grid_layout.takeAt(0)
                widget = item.widget()
                if widget:
                    widget.deleteLater()

        # --- Переопределение layout ---
        # Предполагаем, что self.main_layout уже существует или создается здесь
        # Если вы создаете main_layout в init_ui, убедитесь, что он правильно установлен для self
        if not hasattr(self, 'main_layout') or not self.main_layout:
            self.main_layout = QVBoxLayout()  # Создаем, если не существует

        # Удаляем все из main_layout перед добавлением нового содержимого
        while self.main_layout.count():
            item = self.main_layout.takeAt(0)
            # Можно удалить виджеты, если они были добавлены напрямую в main_layout
            # if item.widget():
            #     item.widget().deleteLater()

        top_layout = QHBoxLayout()
        self.btn_close = QPushButton("Закрыть")
        self.btn_close.setFixedSize(60, 50)
        self.btn_close.setStyleSheet("background-color: red; color: white; font-weight: bold;")
        self.btn_close.clicked.connect(self.close_and_notify)
        top_layout.addStretch()
        top_layout.addWidget(self.btn_close)
        self.main_layout.addLayout(top_layout)

        # Создаем новый grid_layout
        self.grid_layout = QGridLayout()

        # --- Стили (оставляем как есть) ---
        self.standard_style = "color: black; font-size: 100px; font-family: Arial; border: 2px solid black; background-color: yellow;"
        self.inactive_style = "color: white; font-size: 100px; font-family: Arial; border: 2px solid black; background-color: gray;"
        self.active_style = "color: black; font-size: 100px; font-family: Arial; border: 4px solid blue; background-color: yellow;"
        self.below_1000_style = "color: white; font-size: 100px; font-family: Arial; border: 2px solid black; background-color: red;"
        self.above_10000_style = "color: white; font-size: 100px; font-family: Arial; border: 2px solid black; background-color: red;"

        # --- Создаем виджеты только для назначенных регистров ---
        self.labels.clear()  # Очищаем список меток

        # Используем self.num_display_registers, который был установлен в load_registers_from_file
        num_registers_to_display = self.num_display_registers

        for i in range(num_registers_to_display):
            row = i // 2
            col = i % 2

            v_layout = QVBoxLayout()
            label_title = QLabel("")
            label_value = QLabel("0")  # Начальное значение

            slot_index_str = str(i)

            # Получаем информацию о регистре, т.к. i < num_registers_to_display, то слот точно настроен
            register_info = self.registers_data[slot_index_str]
            label_title.setText(register_info.get('name', f'Регистр {slot_index_str}'))

            # Настройки заголовка
            label_title.setFixedSize(350, 50)
            label_title.setAlignment(Qt.AlignCenter)
            label_title.setStyleSheet("font-size: 24px; font-weight: bold;")
            label_title.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

            # Настройки значения
            label_value.setMinimumSize(450, 160)
            label_value.setAlignment(Qt.AlignCenter)
            label_value.setStyleSheet("border: 2px solid black; font-size: 100px; font-family: Arial;")
            label_value.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

            v_layout.addWidget(label_title)
            v_layout.addWidget(label_value)

            container_widget = QWidget()
            container_widget.setLayout(v_layout)
            self.grid_layout.addWidget(container_widget, row, col)

            # Добавляем созданную метку значения в список self.labels
            self.labels.append(label_value)

        # Добавляем сетку в основной layout
        self.main_layout.addLayout(self.grid_layout)
        self.main_layout.addStretch()  # Добавляем растяжение для выравнивания
        self.setLayout(self.main_layout)  # Устанавливаем главный layout для виджета

    def update_number(self, index, value, is_active_slot):
        """Обновляет значение в QLabel и применяет стиль.
        index: индекс метки (0, 1, ...).
        value: значение для отображения.
        is_active_slot: True, если для этого слота есть настроенный адрес Modbus.
        """
        # Проверяем, существует ли метка с таким индексом
        if 0 <= index < len(self.labels):
            label = self.labels[index]
            label.setText(str(value))  # Обновляем текст

            slot_index_str = str(index)
            # Слот считается настроенным, если он есть в registers_data
            is_configured_slot = slot_index_str in self.registers_data

            current_style = ""

            # Определяем стиль
            if not is_configured_slot or not is_active_slot:
                # Не настроен ИЛИ неактивен (например, ошибка чтения Modbus)
                current_style = self.inactive_style
            else:
                # Настроен и активен
                try:
                    numeric_value = float(value)
                    # Условное форматирование
                    if numeric_value < 0:
                        current_style = self.below_1000_style
                    elif numeric_value > 10000:
                        current_style = self.above_10000_style
                    else:
                        current_style = self.standard_style
                except (ValueError, TypeError):
                    # Не числовое значение (например, "-")
                    current_style = self.standard_style
                    self.log_window.log_message(
                        f"Warning: Value '{value}' for slot {index} is not numeric. Applying standard style.",
                        context="NumbersWindow",
                        session_key=self.current_session_id)

            # Применяем стиль
            label.setStyleSheet(current_style)

        else:
            # Если индекс выходит за пределы существующих меток, логируем ошибку
            self.log_window.log_message(
                f"Warning: Index {index} out of bounds for labels list (size {len(self.labels)}). Cannot update number.",
                context="NumbersWindow",
                session_key=self.current_session_id)

    def set_connection_parameters(self, cfg):
        self.mb.disconnect()
        self.mb.configure(**cfg)
        self.mb.connect()

    def poll_modbus(self):
        # Получаем клиент, только если он подключен
        client = self.mb.get_client()

        # Если клиент не подключен, показываем тире и неактивный стиль для всех слотов
        if client is None:
            for i in range(4): # Обновляем все 4 слота
                 # Проверяем, является ли этот слот активным (т.е. есть ли для него регистр)
                 is_active_slot = str(i) in self.modbus_addresses and self.modbus_addresses[str(i)] is not None
                 self.update_number(i, "-", is_active_slot=is_active_slot)
            return

        # Получаем конфигурацию Modbus (например, device_id)
        cfg = self.mb.get_config()
        # device_id = cfg.get('device_id', 5) # device_id берется внутри read_holding_registers

        # Словарь для хранения прочитанных значений {slot_index: value}
        read_values = {}
        # Список для отслеживания, какие слоты были успешно прочитаны
        successfully_read_slots = []

        # Проходим по всем 4 слотам сетки
        for i in range(4):
            slot_index = str(i) # Индекс слота (0, 1, 2, 3)
            modbus_addr = self.modbus_addresses.get(slot_index) # Адрес Modbus для этого слота

            # Проверяем, есть ли адрес для этого слота и является ли он активным
            is_active_slot = modbus_addr is not None
            if is_active_slot:
                try:
                    registers = self.mb.read_holding_registers(modbus_addr, count=1, device_id=5)
                    if registers is not None and len(registers) > 0:
                        raw_value = registers[0]  # Сырое значение из регистра

                        # --- Преобразование в int ---
                        try:
                            # Пытаемся преобразовать в int. Если это уже int, ничего не изменится.
                            # Если это строка, она будет преобразована. Если не получится, будет ошибка.
                            processed_value = int(raw_value)
                        except (ValueError, TypeError):
                            self.log_window.log_message(
                                f"Warning: Could not convert value '{raw_value}' to int for slot {i}, address {modbus_addr}.",
                                context="NumbersWindow",
                                session_key=self.current_session_id)
                            processed_value = 0  # Или другое значение по умолчанию, или '-'

                        successfully_read_slots.append(i)

                        # --- Обработка значений (логика из вашего оригинального кода) ---
                        value = 0
                        if slot_index == '0':  # Для первого регистра (D31)
                            regD31 = processed_value  # Используем преобразованное значение
                            D1 = regD31
                            D2 = D1 - 800
                            regD542 = 1000  # Фиксированное значение
                            D3 = regD542 * 1000
                            D4 = D3 / 3200
                            D5 = D2 * D4
                            D6 = D5 / 1000
                            value = round(round(D6) / 10 + 0.2)
                        elif slot_index == '1':  # Для второго регистра (D1111)
                            regD1111 = processed_value
                            D1 = regD1111
                            D2 = D1 - 200
                            regD538 = 600
                            D3 = regD538 * 1000
                            D4 = D3 / 800
                            D5 = D2 * D4
                            D6 = D5 / 1000
                            value = round(round(D6) / 10 + 0.2)
                        elif slot_index == '2':  # Для третьего регистра (D1112)
                            regD1112 = processed_value
                            D1 = regD1112
                            D2 = D1 - 200
                            regD540 = 600
                            D3 = regD540 * 1000
                            D4 = D3 / 800
                            D5 = D2 * D4
                            D6 = D5 / 1000
                            value = round(round(D6) / 10 + 0.2)
                        elif slot_index == '3':  # Для четвертого регистра (D1113)
                            regD1113 = processed_value
                            D1 = regD1113
                            D2 = D1 - 800
                            regD542 = 600
                            D3 = regD542 * 1000
                            D4 = D3 / 3200
                            D5 = D2 * D4
                            D6 = D5 / 1000
                            value = round(round(D6) / 10 + 0.2)
                        else:  # Для остальных регистров
                            value = processed_value

                        read_values[i] = value  # Сохраняем значение для этого слота
                    else:
                        self.log_window.log_message(
                            f"Modbus read failed or returned no data for slot {i}, address {modbus_addr}",
                            context="NumbersWindow",
                            session_key=self.current_session_id)
                        read_values[i] = "-"
                except Exception as e:
                    self.log_window.log_message(
                        f"Error processing Modbus data for slot {i}, address {modbus_addr}: {e}",
                        context="NumbersWindow",
                        session_key=self.current_session_id)
                    read_values[i] = "-"
            else:
                read_values[i] = "-"

        # --- Обновляем все QLabel ---
        # Сначала сбрасываем стиль всех слотов, если они не были успешно прочитаны
        # или если для них нет активного адреса
        for i in range(4):
            label_to_update = self.labels[i]
            # Проверяем, был ли слот успешно прочитан ИЛИ есть ли для него активный адрес
            is_currently_active_slot = i in successfully_read_slots or (str(i) in self.modbus_addresses and self.modbus_addresses[str(i)] is not None)

            if i in read_values:
                 value_to_display = read_values[i]
                 self.update_number(i, value_to_display, is_active_slot=is_currently_active_slot)
            else:
                 # Если значение не было прочитано (например, нет адреса), показываем тире
                 self.update_number(i, "-", is_active_slot=is_currently_active_slot)


        # --- Устанавливаем стиль активного окна ---
        # Ищем первый успешно прочитанный слот для установки активного стиля
        first_active_index = -1
        if successfully_read_slots:
             first_active_index = successfully_read_slots[0] # Берем первый успешно прочитанный

        # Устанавливаем стиль активного окна
        self.set_active_number(first_active_index)


    def close_and_notify(self):
        """Обработчик нажатия кнопки 'Закрыть'."""
        print("Closing NumbersWindow...")
        self.poll_timer.stop()
        self.mb.disconnect() # Отключаемся от Modbus
        self.closed.emit()
        self.close()


    def closeEvent(self, event):
        """Перехватываем событие закрытия окна."""
        self.log_window.log_message(
            f"Закрыто окно с постоянным чтением регистров NumberWindow",
            context="NumbersWindow",
            session_key=self.current_session_id)
        self.close_and_notify()
        event.accept()


class PasswordDialog(QDialog):
    def __init__(self, parent=None, prompt="Введите пароль для подтверждения"):
        super().__init__(parent)
        self.password = None
        self.setWindowTitle("Подтверждение пароля")
        self._setup_ui(prompt)

    def _setup_ui(self, prompt):
        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.pwd_edit = QLineEdit()
        self.pwd_edit.setEchoMode(QLineEdit.Password)
        form.addRow(QLabel(prompt), self.pwd_edit)
        layout.addLayout(form)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _accept(self):
        self.password = self.pwd_edit.text()
        self.accept()


# --- Главное окно ---

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Программа анализа данных и визуализации")
        self.resize(1000, 700)
        self.debug_mode = False
        init_db()
        self.imported_time = []
        self.imported_value = []
        self.log_window = LogWindow(self, log_file=LOG_FILE_NAME)
        self.log_window.hide()
        self.current_session_id = None
        self.numbers_window = None # переменная для окна
        self.numbers_window2 = None
        self.btn_manager = None
        self.registers_window = None
        self.data_file_path = 'common.json'
        self.session_manager = SessionManagerController()
        self.session_active = False
        self.widget = QWidget()
        self.layout = QVBoxLayout()

        self.time_label = QLabel("Текущее время: --:--:--")
        self.layout.addWidget(self.time_label)

        # Графики
        self.top_plot = pg.PlotWidget(title="Выходное Давление")
        self.bottom_plot = pg.PlotWidget(title="Входное  Выходное Между регуляторами")
        self.top_plot.setTitle('<span style="color: blue;">Выходное Давление</span>')
        self.bottom_plot.setTitle(
            '<span style="color: black;">Входное</span> <span style="color: blue;">Выходное</span> <span style="color: red;">Между регуляторами</span>'
        )
        self.top_plot.setBackground((230, 230, 230))
        self.bottom_plot.setBackground((230, 230, 230))
        self.layout.addWidget(self.top_plot)
        self.layout.addWidget(self.bottom_plot)

        settings = self.menuBar()
        menubar = self.menuBar()
        logger = self.menuBar()
        file_menu = menubar.addMenu("File")
        setting_menu = settings.addMenu("Settings")
        logger_menu = logger.addMenu("Logger")

        self.action_open_log = QAction("Открыть журнал", self)
        self.action_open_log.triggered.connect(self.open_log_window)
        logger_menu.addAction(self.action_open_log)

        self.action_clear_log = QAction("Очистить журнал", self)
        self.action_clear_log.triggered.connect(self.clear_log_action_triggered)
        logger_menu.addAction(self.action_clear_log)


        self.modbus_setting = QAction("Открыть настройки MODBUS соединения")
        setting_menu.addAction(self.modbus_setting)
        self.modbus_setting.triggered.connect(self.open_modbus_settings)

        self.clear_db_action = QAction("Очистить базу данных (пароль)", self)
        setting_menu.addAction(self.clear_db_action)
        self.clear_db_action.triggered.connect(self._open_clear_db_dialog)

        self.register_config_action = QAction("Настройки Регистров", self)
        setting_menu.addAction(self.register_config_action)
        self.register_config_action.triggered.connect(self.open_register_settings)

        self.current_modbus_config = {
            'port': 'COM5',  # пример текущих значений
            'framer': 'rtu',
            'baudrate': 9600,
            'parity': 'E',
            'stopbits': 1,
            'bytesize': 8,
            'timeout': 1.0,
            'device_id': 5
        }


        self.action_clear_table = QAction("Очистить данные графиков")
        file_menu.addAction(self.action_clear_table)
        self.action_clear_table.triggered.connect(self.clear_common_file_action)

        self.action_open_numbers = QAction("Открыть числа")
        file_menu.addAction(self.action_open_numbers)
        self.action_open_numbers.triggered.connect(self.open_numbers_window)

        self.action_open_session = QAction("Открыть список сессий")
        file_menu.addAction(self.action_open_session)
        self.action_open_session.triggered.connect(self.open_session_window)

        self.action_naladki = QAction("Режим наладки")
        file_menu.addAction(self.action_naladki)
        self.action_naladki.triggered.connect(self.toggle_debug_mode)

        self.action_start_stop = QAction("Start/Stop Вставки данных")
        file_menu.addAction(self.action_start_stop)
        self.action_start_stop.triggered.connect(self.toggle_insertion)

        self.action_export_graph = QAction("Экспорт графика в Word")
        file_menu.addAction(self.action_export_graph)
        self.action_export_graph.triggered.connect(self.export_graph_to_word)

        self.action_export_excel = QAction("Экспорт данных в Excel")
        file_menu.addAction(self.action_export_excel)
        self.action_export_excel.triggered.connect(self.export_data_to_excel)

        self.action_import_excel = QAction("Импортировать из Excel")
        file_menu.addAction(self.action_import_excel)
        self.action_import_excel.triggered.connect(self.import_data_from_excel)

        self.action_exit = QAction("Выход")
        file_menu.addAction(self.action_exit)
        self.action_exit.triggered.connect(self.close)


        self.btn_clear_table = QPushButton("Очистить данные графиков")
        self.layout.insertWidget(0, self.btn_clear_table)  # вставляем в верхнюю часть макета

        # Кнопки управления
        self.btn_open_numbers = QPushButton("Открыть числа")
        self.pushButton_naladki = QPushButton("Режим наладки")
        self.layout.addWidget(self.pushButton_naladki)
        self.pushButton_naladki.clicked.connect(self.toggle_debug_mode)
        self.btn_start_stop = QPushButton("Start/Stop Вставки данных")
        self.btn_export_graph = QPushButton("Экспорт графика в Word")
        self.btn_export_excel = QPushButton("Экспорт данных в Excel")
        self.btn_import_excel = QPushButton("Импортировать из Excel")
        self.layout.addWidget(self.btn_import_excel)
        self.btn_import_excel.clicked.connect(self.import_data_from_excel)
        self.btn_exit = QPushButton("Выход")


        pg.setConfigOptions(antialias=True)

        self.setup_graph(self.top_plot)
        self.setup_graph(self.bottom_plot)
        self.setup_lines_and_styles()

        self.bottom_line1_visible = True
        self.bottom_line2_visible = True
        self.bottom_line3_visible = True

        # 2. Для хранения состояния видимости линии
        self.layout.insertWidget(1, self.btn_open_numbers)  # разместите там, где удобно
        self.btn_open_numbers.clicked.connect(self.open_numbers_window)

        button_h_layout = QHBoxLayout()

        self.btn_line1_toggle = QPushButton("Скрыть Выходное Давление", self)
        self.btn_line1_toggle.clicked.connect(self.toggle_bottom_line1_visibility)
        button_h_layout.addWidget(self.btn_line1_toggle)  # Добавляем в горизонтальный layout

        # Кнопка для Линии 2
        self.btn_line2_toggle = QPushButton("Скрыть Между Регуляторами", self)
        self.btn_line2_toggle.clicked.connect(self.toggle_bottom_line2_visibility)
        button_h_layout.addWidget(self.btn_line2_toggle)  # Добавляем в горизонтальный layout

        # Кнопка для Линии 3
        self.btn_line3_toggle = QPushButton("Скрыть Входное Давление", self)
        self.btn_line3_toggle.clicked.connect(self.toggle_bottom_line3_visibility)
        button_h_layout.addWidget(self.btn_line3_toggle)

        self.layout.insertWidget(2, QWidget())  # Вставляем пустой виджет, чтобы занять позицию 2
        self.layout.itemAt(2).widget().setLayout(button_h_layout)

        self.open_manager_btn = QPushButton("Открыть менеджер кнопок", self)
        self.layout.insertWidget(4, self.open_manager_btn)
        self.open_manager_btn.clicked.connect(self.show_button_manager)
        self.layout.addWidget(self.btn_start_stop)
        self.layout.addWidget(self.btn_export_graph)
        self.layout.addWidget(self.btn_export_excel)
        self.layout.addWidget(self.btn_exit)

        # Для очистки графиков

        self.widget.setLayout(self.layout)
        self.setCentralWidget(self.widget)

        # Связи
        self.btn_start_stop.clicked.connect(self.toggle_insertion)
        self.btn_export_graph.clicked.connect(self.export_graph_to_word)
        self.btn_export_excel.clicked.connect(self.export_data_to_excel)
        self.btn_exit.clicked.connect(self.close)
        self.btn_clear_table.clicked.connect(self.clear_common_file_action)


        # Поток вставки данных
        self.insert_thread = None

        # Таймер для обновления UI
        self.timer = QTimer()
        self.timer.timeout.connect(self.update_ui)
        self.timer.start(1000)

    def log_action(self, message, level="INFO", context="Unknown", session_key=None):
        """
        Записывает действие в лог, используя текущий сеанс, если session_key не указан.
        """
        if session_key is None:
            session_key = self.current_session_id if self.current_session_id else self.log_window.NO_SESSION_KEY

        # Передаем контекст и ключ сеанса в LogWindow
        self.log_window.log_message(message, level, context, session_key=session_key)

        if self.debug_mode:
            print(f"[{level}] [{context}] [Session: {session_key}] {message}")

    def open_log_window(self):
        self.log_action("Открыто окно журнала действий.", context="MenuBar", session_key=self.current_session_id)
        if not self.log_window.isVisible():
            self.log_window.show()
            self.log_window.raise_()
            self.log_window.activateWindow()
            # Обновляем комбобокс после показа, чтобы подгрузить все сеансы
            self.log_window.update_session_combo()

    def clear_log_action_triggered(self):
        self.log_action("Запрошена очистка журнала через меню.", context="MenuBar", session_key=self.current_session_id)
        self.log_window.clear_log()
        # После очистки логгера, нужно обновить комбобокс
        if self.log_window:
            self.log_window.update_session_combo()

    def open_modbus_settings(self):
        # Создаём диалог с текущими настройками
        self.log_action("Открытие настроек MODBUS.", context="MenuBar", session_key=self.current_session_id)
        dlg = ConnectionSettingsDialog(current_config=self.current_modbus_config, parent=self)
        # Подключаем слот на получение новых настроек из сигнала
        dlg.config_applied.connect(self.on_modbus_config_applied)
        dlg.exec_()  # Показываем модально

    def open_register_settings(self):
        """Открывает окно настроек регистров."""
        self.log_action("Открытие настроек регистров.", context="MenuBar", session_key=self.current_session_id)
        if self.registers_window is None:
            self.registers_window = RegisterSettingsWindow(self)

        # Перед показом окна, убедимся, что оно обновлено
        # (Это может быть полезно, если окно уже было открыто и закрыто)
        self.registers_window.load_registers() # Перезагружаем данные
        self.registers_window.raise_() # Поднимаем окно на передний план
        self.registers_window.activateWindow() # Делаем его активным
        self.registers_window.show()

    def _verify_password(self, password: str) -> bool:
        """
        Проверка пароля для очистки базы.
        Источник пароля можно перенастроить:
        - через переменные окружения DB_CLEANER_PASSWORD или DB_CLEANER_PASSWORD_HASH
        - через конфигурационный файл
        В этом примере реализован безопасный способ через HASH (если доступен),
        иначе простая строка по умолчанию (менее безопасно).
        """
        try:
            # Безопасный вариант: сравнение хеша
            import hashlib
            expected_hash = os.environ.get("DB_CLEANER_PASSWORD_HASH")
            if expected_hash:
                return hashlib.sha256(password.encode()).hexdigest() == expected_hash

            # Альтернатива без хеша: сравнить с переменной окружения
            expected = os.environ.get("DB_CLEANER_PASSWORD")
            if expected:
                return password == expected

            # Фолбэк: дефолтный пароль (не рекомендуется в продакшн)
            default = "admin"
            return password == default
        except Exception:
            return False

    def _open_clear_db_dialog(self):
        """Открывает диалог ввода пароля и при успешной аутентификации очищает БД."""
        self.log_action("Открытие поля ввода пароля для удаление базы данных!", context="MenuBar", session_key=self.current_session_id)
        dlg = PasswordDialog(self, 'Введите пароль:')
        if dlg.exec_() == QDialog.Accepted:
            password = dlg.password or ""
            if self._verify_password(password):
                self._clear_database()
                QMessageBox.information(self, "Готово", "База данных очищена.")
                self.log_action(f"Готово, База данных очищена!", context="MenuBar",
                                session_key=self.current_session_id)
            else:
                QMessageBox.warning(self, "Неверный пароль", "Неправильный пароль.")
                self.log_action(f"Неверный пароль при попытке очистке БАЗЫ ДАННЫХ", context="MenuBar",
                                session_key=self.current_session_id)

    def _clear_database(self):
        """ Очистка всех пользовательских таблиц в PostgreSQL (сбрасываем идентификаторы). Используется существующая функция get_db_connection(). """
        self.log_action("Попытка удаления всех данных из базы данных", context="MenuBar", session_key=self.current_session_id)
        try:
            conn = get_db_connection()
            if conn is None:
                raise RuntimeError("Не удалось установить соединение с БД PostgreSQL.")
                # noinspection PyUnreachableCode
            with conn:
                with conn.cursor() as cur:
                        # Получаем все таблицы в схеме public
                    cur.execute("""
                        SELECT tablename
                        FROM pg_tables
                        WHERE schemaname = 'public';
                    """)
                    tables = [row[0] for row in cur.fetchall()]
                    self.log_action("Успешная попытка. База данных очищена", context="MenuBar",session_key=self.current_session_id)
                    if not tables:
                        return

                # Собираем корректно раскрытые имена таблиц и очищаем их
                    quoted = ", ".join([f'"{t}"' for t in tables])
                    cur.execute(f"TRUNCATE TABLE {quoted} RESTART IDENTITY CASCADE;")

            conn.close()
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Не удалось очистить БД: {e}")
            self.log_action(f"Ошибка очистки БД: {e}", context="MenuBar",
                            session_key=self.current_session_id)

    def on_modbus_config_applied(self, cfg):
        # Обновляем текущие настройки
        self.log_action("Приняты новые установки соединения ModBus", context="MenuBar", session_key=self.current_session_id)
        self.current_modbus_config = cfg
        print("Приняты новые настройки MODBUS:", cfg)


    def setup_graph(self, graph):
        """Настраиваем шрифты и подписи осей один раз при инициализации."""
        font = QFont()
        font.setPointSize(16)
        font.setBold(True)

        # Настройка боковой оси (Y)
        axis_y = graph.getAxis('left')
        axis_y.setLabel('Значение', font=font, color='black')
        axis_y.setTickFont(font)

        # Настройка нижней оси (X)
        axis_x = graph.getAxis('bottom')
        axis_x.setLabel('Время', font=font, color='black')
        axis_x.setTickFont(font)
        self.log_action("Успешная настройка осей графиков", context="MenuBar", session_key=self.current_session_id)

    def start_new_session(self, duration_minutes=100):
        self.log_action("Отрыта новая сессия.", context="MenuBar", session_key=self.current_session_id)
        session_id, file_path = create_session(duration_minutes)
        self.current_session_id = session_id
        self.data_file_path = file_path
        print(f"Новая сессия: {session_id}, файл: {file_path}")

        # Инициализация менеджера
        if self.session_manager is None:
            self.session_manager = SessionManagerApp()
        self.session_manager.start_session()
        self.session_active = True
        self.btn_start_stop.setText("Остановить вставку")

    def load_current_session_data(self):
        self.log_action("Успешная загрузка всех возможных сессий", context="MenuBar", session_key=self.current_session_id)
        if self.current_session_id and self.data_file_path:
            times, val1, val2 = get_session_data(self.current_session_id, self.data_file_path)
            return times, val1, val2
        else:
            return [], [], []

    def clear_top_graph(self):
        self.top_line.setData([], [])

    def clear_bottom_graph(self):
        self.bottom_line1.setData([], [])
        self.bottom_line2.setData([], [])

    def show_button_manager(self):
        self.log_action("Открытие менеджера кнопок", context="MenuBar", session_key=self.current_session_id)
        if self.btn_manager is None:
            self.btn_manager = ButtonManager(self)
            self.btn_manager.closed.connect(self.on_button_manager_closed)
        self.btn_manager.show()

    def on_button_manager_closed(self):
        self.log_action("Закрытие менеджера кнопок", context="MenuBar", session_key=self.current_session_id)
        self.btn_manager = None

    def toggle_bottom_line1_visibility(self):
        """Переключение видимости bottom_line1 и смена текста кнопки."""
        if hasattr(self, 'bottom_line1') and self.bottom_line1:
            self.bottom_line1_visible = not self.bottom_line1_visible
            self.bottom_line1.setVisible(self.bottom_line1_visible)

            if self.bottom_line1_visible:
                self.bottom_line1.setPen(pg.mkPen(color='b', width=4))  # Вернуть синий цвет
                self.btn_line1_toggle.setText("Скрыть Выходное Давление")
                self.log_action("Была ПОКАЗАНА линия Выходного Давления", context="MenuBar", session_key=self.current_session_id)
            else:
                # line.setPen(None) # Можно убрать перо, чтобы линия исчезла
                # Или установить прозрачное перо, чтобы сохранить возможность вернуть цвет
                self.bottom_line1.setPen(
                    pg.mkPen(color='b', width=4, alpha=0))  # Делаем линию невидимой, но перо сохраняем
                self.btn_line1_toggle.setText("Показать Выходное Давление")
                self.log_action("Была СКРЫТА линия Выходного давления", context="MenuBar", session_key=self.current_session_id)

    def toggle_bottom_line2_visibility(self):
        """Переключение видимости bottom_line2 и смена текста кнопки."""
        if hasattr(self, 'bottom_line2') and self.bottom_line2:
            self.bottom_line2_visible = not self.bottom_line2_visible
            self.bottom_line2.setVisible(self.bottom_line2_visible)

            if self.bottom_line2_visible:
                self.bottom_line2.setPen(pg.mkPen(color='r', width=4))  # Вернуть красный цвет
                self.btn_line2_toggle.setText("Скрыть Между Регуляторами")
                self.log_action("Была ПОКАЗАНА линия Между Регуляторами", context="MenuBar", session_key=self.current_session_id)
            else:
                self.bottom_line2.setPen(pg.mkPen(color='r', width=4, alpha=0))  # Делаем линию невидимой
                self.btn_line2_toggle.setText("Показать Между Регуляторами")
                self.log_action("Была СКРЫТА линия Между Регуляторами", context="MenuBar", session_key=self.current_session_id)

    def toggle_bottom_line3_visibility(self):
        """Переключение видимости bottom_line3 и смена текста кнопки."""
        if hasattr(self, 'bottom_line3') and self.bottom_line3:
            self.bottom_line3_visible = not self.bottom_line3_visible
            self.bottom_line3.setVisible(self.bottom_line3_visible)

            if self.bottom_line3_visible:
                self.bottom_line3.setPen(pg.mkPen(color='black', width=4))  # Вернуть черный цвет
                self.btn_line3_toggle.setText("Скрыть Входное Давление")
                self.log_action("Была ПОКАЗАНА линия Входного Давления", context="MenuBar", session_key=self.current_session_id)
            else:
                self.bottom_line3.setPen(pg.mkPen(color='black', width=4, alpha=0))  # Делаем линию невидимой
                self.btn_line3_toggle.setText("Показать Входное Давление")
                self.log_action("Была СКРЫТА линия Входного Давления", context="MenuBar", session_key=self.current_session_id)

    def open_numbers_window(self):
        ModbusClientSingleton().disconnect()
        # Открываем NumbersWindow и передаём текущие настройки
        """Открывает окно NumbersWindow."""
        self.log_action("Попытка открыть окно NumbersWindow.",
                        context="MainWindow")  # Используем общий метод логирования
        if self.numbers_window is None or not self.numbers_window.isVisible():
            self.numbers_window = NumbersWindow(self,
                                                log_window=self.log_window,
                                                current_session_id=self.current_session_id,
                                                cfg=self.current_modbus_config)
            self.numbers_window.closed.connect(self.on_numbers_window_closed)
            self.log_action("Окно NumbersWindow открыто.", context="MainWindow")
        else:
            self.numbers_window.set_connection_parameters(self.current_modbus_config)
            self.log_action("Окно NumbersWindow уже открыто.", context="MainWindow")
        self.numbers_window.show()


    def open_session_window(self):
        app = self.session_manager.get_app()
        self.log_action("Открыто окно с сессиями", context="MenuBar", session_key=self.current_session_id)
        if app is None or not app.isVisible(): # Если нет окна или оно скрыто — покажем через контроллер
            app = self.session_manager.show_app()
            app.closed.connect(self.on_session_manager_closed)  # если нужно реагировать на закрытие
            self.log_action("Закрыто окно с сессиями", context="MenuBar", session_key=self.current_session_id)
        else: # Просто переключим фокус на уже открытое окно
            app.raise_()
            app.activateWindow()
        return app

    def on_session_manager_closed(self):  # Обновляем состояние кнопки/галочки
        self.session_active = False
        self.btn_start_stop.setText("Start/Stop Вставки данных") # Дополнительно можно очистить состояние, если нужно # например:
        self.session_manager.app = None # не обязательно, сигнал закрытия может это сделать


    def restore_after_numbers_window(self):
        # Восстанавливаем интерфейс и вставки
        self.unblock_insertion()

    def on_numbers_window_closed(self):
        # Разблокируем интерфейс и вставку
        self.unblock_insertion()
        self.numbers_window = None
        singleton = ModbusClientSingleton()
        singleton.configure(**self.current_modbus_config)
        singleton.connect()

    def block_insertion(self):
        """Останавливает поток вставки, если он запущен, и блокирует интерфейс."""
        if hasattr(self, 'insert_thread') and self.insert_thread and self.insert_thread.isRunning():
            self.insert_thread.stop()
            self.insert_thread.wait()
            self.insert_thread = None
            self.btn_start_stop.setText("Start/Stop Вставки данных")
        self.setEnabled(False)  # блокируем весь интерфейс

    def unblock_insertion(self):
        """Разблокирует интерфейс и запускает вставку, если она должна быть активна."""
        self.setEnabled(True)
        # По желанию, можно автоматически запускать вставку:
        # self.toggle_insertion()

    def clear_both_graph(self):
        self.top_plot.clear()
        self.bottom_plot.clear()
        self.top_plot.setBackground('w')
        self.bottom_plot.setBackground('w')

    def toggle_insertion(self):
        if self.session_active:
            self.session_manager.stop_session()
            self.session_active = False
            self.btn_start_stop.setText("Start/Stop Вставки данных")
            self.log_action("Остановлена вставка данных на графики", context="MenuBar", session_key=self.current_session_id)
        else:
            self.session_manager.start_session()  # теперь использует существующее окно или создаёт новое
            self.session_active = True
            self.btn_start_stop.setText("Остановить вставку")
            self.log_action("Начата вставка данных на графики", context="MenuBar", session_key=self.current_session_id)

        # Для визуального переключателя, если нужно
        app = self.session_manager.get_app()
        if app:
            if not app.isVisible():
                app.show()
            app.raise_()
            app.activateWindow()

    def toggle_debug_mode(self):
        self.debug_mode = not self.debug_mode
        mode_text = "Режим наладки" if self.debug_mode else "Обычный режим"
        self.pushButton_naladki.setText(mode_text)
        print(f"Текущий режим: {mode_text}")

        # Обновление графиков в режиме наладке
        self.clear_top_graph()
        self.clear_bottom_graph()
        if hasattr(self, 'imported_time') and hasattr(self, 'imported_value') and hasattr(self, 'imported_value2'):
            self.plot_data(self.imported_time, self.imported_value, self.top_plot)
            self.plot_data(self.imported_time, self.imported_value, self.bottom_plot)

    def clear_common_file_action(self):
        """Обработчик кнопки очистки общего файла."""
        clear_common_file()
        QMessageBox.information(self, "Готово", "Общий JSON очищен.")
        self.log_action("Был очищен общий json файл", context="MenuBar", session_key=self.current_session_id)

    def setup_lines_and_styles(self):
        """
        Создаем линии, которые позже будем обновлять.
        """
        self.top_line = self.top_plot.plot([], [], pen=pg.mkPen(color='b', width=4))
        self.bottom_line1 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='b', width=4))
        self.bottom_line2 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='r', width=4))
        self.bottom_line3 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='black', width=4))
        self.log_action("Успешно установлениы все стили графиков", context="MenuBar", session_key=self.current_session_id)

    def plot_data(self, times, values, graph):
        """
        Обновляет линию Graph, которая уже создана в setup_lines_and_styles().
        """
        try:
            if hasattr(graph, 'setData'):
                if len(times) > 0 and len(values) > 0:
                    x = np.array(times)
                    y = np.array(values)
                    graph.setData(x, y)
                else:
                    # Очистка линии (убираем линию)
                    graph.setData([], [])
            else:
                print("Переданный объект графика не имеет метода setData")
        except Exception as e:
            print(f"Ошибка при отображении данных: {e}")

    def plot_bottom_data(self, times, val1, val2, val3):
        """
        Обновляем существующие линии на нижнем графике.
        """
        try:
            if hasattr(self, 'bottom_line1'):
                self.bottom_line1.setData(times, val1)
            if hasattr(self, 'bottom_line2'):
                self.bottom_line2.setData(times, val2)
            if hasattr(self, 'bottom_line3'):
                self.bottom_line3.setData(times, val3)
        except Exception as e:
            print(f"Ошибка при отображении нижних линий: {e}")

    def update_ui(self):
        common_path = os.path.join(BASE_PATH, 'common.json')

        # Читаем данные из общего файла безопасно (с замком)
        data = []
        try:
            with _COMMON_WRITE_LOCK:
                with open(common_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
        except (FileNotFoundError, json.JSONDecodeError):
            data = []

        # Преобразование в нужные списки (собираем пары (time, v1, v2, v3))
        items = []
        for entry in data:
            time_str = entry.get('time')
            if not time_str:
                continue
            try:
                t = datetime.fromisoformat(time_str).timestamp()
            except ValueError:
                continue

            v = entry.get('value', [0, 0, 0])
            if isinstance(v, list) and len(v) >= 3:
                a, b, c = v[0], v[1], v[2]
            else:
                a, b, c = 0, 0, 0
            items.append((t, a, b, c))

        # Сортировка по времени
        items.sort(key=lambda x: x[0])

        times = [it[0] for it in items]
        val1 = [it[1] for it in items]
        val2 = [it[2] for it in items]
        val3 = [it[3] for it in items]

        # Сохраняем в объекте для возможного использования где-то ещё
        self.times = times
        self.val1 = val1
        self.val2 = val2
        self.val3 = val3

        # Обновление графиков
        # Верхний график: последние 100 точек
        data_top_slice = slice(-100, None)
        times_top = np.array(times)[data_top_slice] if times else np.array([])
        values_top = np.array(val1)[data_top_slice] if val1 else np.array([])

        if hasattr(self, 'top_line'):
            self.plot_data(times_top, values_top, self.top_line)

        # Нижний график: все данные
        if hasattr(self, 'bottom_line1') and hasattr(self, 'bottom_line2') and hasattr(self, 'bottom_line3'):
            self.plot_bottom_data(times, val1, val2, val3)

                # Обновление подписи осей и осей-тикеров
        def timestamp_to_str(ts):
            try:
                return datetime.fromtimestamp(ts).strftime("%H:%M:%S")
            except Exception:
                return str(ts)

        axis_bottom = self.bottom_plot.getPlotItem().getAxis('bottom')
        axis_top = self.top_plot.getPlotItem().getAxis('bottom')

        def make_ticks_from(ts_array):
            if len(ts_array) <= 1:
                return []
            step = max(1, len(ts_array) // 10)
            tick_times = ts_array[::step]
            tick_labels = [timestamp_to_str(ts) for ts in tick_times]
            return list(zip(tick_times, tick_labels))

        bottom_ticks = make_ticks_from(np.array(times))
        top_ticks = make_ticks_from(np.array(times_top))

        axis_bottom.setTicks([bottom_ticks])
        axis_top.setTicks([top_ticks])

        self.top_plot.setLabel('left', 'Значения')
        self.top_plot.setLabel('bottom', 'Время')
        self.bottom_plot.setLabel('left', 'Значения')
        self.bottom_plot.setLabel('bottom', 'Время')

    def export_graph_to_word(self):
        try:
            with open(COMMON_FILE_PATH2, 'r', encoding='utf-8') as f:
                profiles = json.load(f)  # предполагается, что файл содержит список словарей
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Не удалось загрузить common.json: {e}")
            return

        filename, _ = QFileDialog.getSaveFileName(self, "Сохранить файл Word", "", "Word Files (*.docx)")
        if not filename:
            return
        try:
            last_profile = profiles[-1]

            # Захватываем изображение графика
            pixmap = self.bottom_plot.grab()

            # Создаем QBuffer для получения байтов
            buffer = QBuffer()
            buffer.open(QBuffer.ReadWrite)
            pixmap.save(buffer, 'PNG')
            byte_array = buffer.data()

            # Временный файл для вставки
            import os
            with tempfile.NamedTemporaryFile(delete=False, suffix='.png') as tmp_file:
                tmp_path = tmp_file.name
                # Записываем изображение во временный файл
                tmp_file.write(byte_array)

            # Создаем документ Word
            doc = Document()

            current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            doc.add_heading("График и профили", level=1)
            doc.add_paragraph(f"Дата: {current_datetime}")

            # --- Вставляем таблицу профилей ---
            if isinstance(last_profile, dict):
                headers = list(last_profile.keys())
                values = list(last_profile.values())

                table = doc.add_table(rows=1, cols=len(headers))
                hdr_cells = table.rows[0].cells
                for i, header in enumerate(headers):
                    hdr_cells[i].text = header

                row_cells = table.add_row().cells
                for i, value in enumerate(values):
                    row_cells[i].text = str(value)
            else:
                # Если профиль не словарь, вставляем как текст
                doc.add_paragraph("Последний профиль не содержит данных.")

            # Получаем размеры изображения через PIL
            from PIL import Image
            with Image.open(tmp_path) as img:
                img_width, img_height = img.size  # в пикселях

            # Размеры страницы A4 в пунктах (1 дюйм = 72 пункта)
            page_width_pt = 595
            page_height_pt = 842
            margin_pt = 72  # 1 дюйм

            max_width_pt = page_width_pt - 2 * margin_pt
            max_height_pt = page_height_pt - 2 * margin_pt

            # Рассчитываем масштаб
            img_aspect = img_width / img_height
            page_aspect = max_width_pt / max_height_pt

            if img_width > max_width_pt or img_height > max_height_pt:
                if img_aspect > page_aspect:
                    scale_ratio = max_width_pt / img_width
                else:
                    scale_ratio = max_height_pt / img_height
            else:
                scale_ratio = 1

            # Рассчитываем размеры в пунктах
            display_width_pt = int(img_width * scale_ratio)
            display_height_pt = int(img_height * scale_ratio)

            # Обратите внимание: в add_picture лучше передавать параметры в единицах,
            # поддерживаемых `python-docx` (Points, Inches и т.д.)
            # Тут используют Inches, так как ширина/высота в пунктах, а 1 дюйм=72 пункта
            from docx.shared import Inches, Pt

            # Переводим в Inches
            def pts_to_inches(pt):
                return pt / 72

            width_in = pts_to_inches(display_width_pt)
            height_in = pts_to_inches(display_height_pt)

            # Вставляем изображение
            doc.add_picture(tmp_path, width=Inches(width_in), height=Inches(height_in))

            from PyQt5.QtWidgets import QInputDialog

            user_text, ok = QInputDialog.getMultiLineText(self, "Введите Комментарий",
                                                          "Введите комментарий для вставки в документ:")
            if ok and user_text.strip():
                doc.add_heading("Комментарий от испытывающего", level=2)
                doc.add_paragraph(user_text)

            # Сохраняем документ
            doc.save(filename)

            # Удаляем временный файл
            os.remove(tmp_path)

            QMessageBox.information(self, "Успех", "График успешно экспортирован в Word.")
            self.log_action("Успешный экспорт графика в Word-документ", context="MenuBar", session_key=self.current_session_id)

        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Произошла ошибка при экспорте: {e}")
            self.log_action("Ошибка при экспорте графика в Word-документ", context="MenuBar", session_key=self.current_session_id)

    def export_data_to_excel(self):
        """
        Экспорт данных из JSON файла (список объектов) в Excel.
        """
        try:
            # Загружаем данные
            with open(COMMON_FILE_PATH, 'r', encoding='utf-8') as f:
                data = json.load(f)  # список словарей

            # Запрашиваем путь для сохранения Excel
            filename, _ = QFileDialog.getSaveFileName(self, "Сохранить в Excel", "", "Excel Files (*.xlsx)")
            if not filename:
                return

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Данные"

            # Заголовки
            ws.append(["Время", "Входное давление", "Давление между регуляторами", "Выходное давление"])

            # Заполняем данными
            for item in data:
                time_str = item['time']  # ISO формат, можно оставить как есть
                values = item['value']
                # Предполагается, что values содержит 3 элемента
                v1 = values[0]
                v2 = values[1]
                v3 = values[2]
                ws.append([time_str, v1, v2, v3])

            wb.save(filename)
            QMessageBox.information(self, "Успех", "Данные успешно экспортированы в Excel.")
            self.log_action("Успешный экспорт данных в Excel", context="MenuBar", session_key=self.current_session_id)

        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Ошибка при экспорте: {e}")
            self.log_action("Ошибка экспорта данных в Excel", context="MenuBar", session_key=self.current_session_id)

    def parse_time_cell(self, time_cell):
        dt = None
        if isinstance(time_cell, datetime):
            dt = time_cell
        elif isinstance(time_cell, (int, float)):
            # Excel serial date
            dt = datetime(1899, 12, 30) + timedelta(days=float(time_cell))
        elif isinstance(time_cell, str):
            try:
                # Пробуем распарсить ISO формат
                dt = datetime.fromisoformat(time_cell)
            except ValueError:
                # Можно добавить другие форматы, если потребуется
                pass
        return dt

    def import_data_from_excel(self, session_id=None):
        common_file_path = os.path.join(BASE_PATH, 'common.json')
        filename, _ = QFileDialog.getOpenFileName(
            self, "Выберите Excel-файл для импорта", "", "Excel Files (*.xlsx *.xls)"
        )
        if not filename:
            return
        if session_id is None:
            session_id = str(uuid.uuid4())  # сгенерировать новый если не задан

        try:
            wb = load_workbook(filename, read_only=True, data_only=True)
        except Exception as e:
            self.log_action(f"Ошибка открытия Excel во время импорта: {e}", context="MenuBar", session_key=self.current_session_id)
            return

        sheet = wb.active
        data_out = []

        for row in sheet.iter_rows(min_row=2, values_only=True):
            time_cell = row[0]
            dt = self.parse_time_cell(time_cell)
            if dt is None:
                self.log_action(f"Не удалось распознать время в строке при импорте Excel: {row}", context="MenuBar", session_key=self.current_session_id)
                continue

            try:
                v1 = float(row[1]) if row[1] is not None else 0
                v2 = float(row[2]) if row[2] is not None else 0
                v3 = float(row[3]) if row[3] is not None else 0
            except Exception:
                v1 = v2 = v3 = 0

            data_out.append({
                "time": dt.isoformat(),
                "value": [v1, v2, v3],
                "session_id": session_id
            })

        wb.close()

        # Запись в common.json
        try:
            with open(common_file_path, 'w', encoding='utf-8') as f:
                json.dump(data_out, f, ensure_ascii=False, indent=4)
            self.log_action(f"Записано {len(data_out)} строк в {common_file_path}", context="MenuBar",
                            session_key=self.current_session_id)
        except Exception as e:
            self.log_action(f"Ошибка записи файла: {e}", context="MenuBar",
                            session_key=self.current_session_id)

    def closeEvent(self, event):
        self.log_action("Обработка закрытия главного окна", context="MenuBar",
                        session_key=self.current_session_id)
        if self.insert_thread and self.insert_thread.isRunning():
            self.insert_thread.stop()
            self.insert_thread.wait()
        event.accept()

# --- запуск ---
if __name__ == "__main__":
    root = tk.Tk()
    app1 = Application(root)
    root.mainloop()
    app = QApplication(sys.argv)
    # master = tk.Tk()
    # app2 = SessionManagerApp(master)
    # master.mainloop()
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())