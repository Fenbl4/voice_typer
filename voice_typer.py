"""
Voice Typer — fast local voice-to-text with optional cloud fallback.

Two modes:
  Push-to-Talk: Hold hotkey to record, release to transcribe & paste.
  Voice Activated: Detects speech automatically, pastes on silence.

Runs in the system tray.
"""

import sys
import os
import threading
import queue
import io
import wave
import json
import time
import math
import struct
import re
import gzip
import hashlib
import urllib.request
import ctypes
import ctypes.wintypes
import winreg
from datetime import datetime
from types import SimpleNamespace

import tkinter as tk
import customtkinter as ctk
import pystray
from PIL import Image, ImageDraw, ImageTk

import pyaudio
import pyautogui
from pynput import keyboard
from google import genai
from google.genai import types as genai_types

try:
    from groq import Groq
    GROQ_AVAILABLE = True
except ImportError:
    GROQ_AVAILABLE = False
    Groq = None

try:
    import numpy as np
    import onnx_asr
    import onnxruntime as ort
    LOCAL_ASR_AVAILABLE = True
except ImportError:
    np = None
    onnx_asr = None
    ort = None
    LOCAL_ASR_AVAILABLE = False


# =============================================================================
# Configuration
# =============================================================================

LOCAL_PROVIDER = "Local"
AVAILABLE_PROVIDERS = [LOCAL_PROVIDER, "Groq", "Gemini"]
DEFAULT_PROVIDER = LOCAL_PROVIDER
LOCAL_MODEL_NAME = "gigaam-v3-e2e-rnnt"
LOCAL_MODEL_LABEL = "GigaAM v3 E2E RNN-T (RU)"
LOCAL_MODEL_QUANTIZATION = "int8"
LOCAL_DIRECT_MAX_SECONDS = 23.0
LOCAL_MODEL_WAIT_SECONDS = 2.0
# Замер 2026-09-02 на 340 с речи: 4 потока распознают так же быстро, как 8 (14.8 с против 15.5 с),
# а без спин-ожидания свободные ядра не крутятся вхолостую между запусками модели.
LOCAL_ASR_THREADS = 4
# Устройство локального распознавания. На видеокарте (DirectML) работает только кодировщик — основной
# объём вычислений; декодер RNN-T вызывается на каждый токен, и мелкие вызовы на видеокарте медленнее.
# Замер 2026-09-25 (Ryzen 7 1700 под нагрузкой, RTX 3070 Ti), 22 с речи: процессор 3.0-4.2 с,
# всё на DirectML 1.4 с, кодировщик на DirectML + декодер на процессоре 0.7 с, текст тот же.
LOCAL_DEVICE_GPU = "GPU"
LOCAL_DEVICE_CPU = "CPU"
LOCAL_DEVICES = [LOCAL_DEVICE_GPU, LOCAL_DEVICE_CPU]
DEFAULT_LOCAL_DEVICE = LOCAL_DEVICE_GPU
LOCAL_GPU_PROVIDER = "DmlExecutionProvider"
# DirectML быстро считает только ту длину входа, которую кодировщик увидел первой; любая другая
# длина шла ~0.6-0.9 с. Поэтому признаки дополняются нулями до одной длины (23 с по 10 мс с запасом),
# а истинная длина передаётся кодировщику как раньше. Замер 2026-09-25: фразы 1.6-22 с за 0.2-0.6 с,
# 8 из 9 текстов совпали с процессором дословно, 1 отличался точкой вместо запятой.
LOCAL_GPU_FEATURE_FRAMES = 2304
LOCAL_VAD_OPTIONS = {
    "max_speech_duration_s": 22.0,
    "min_speech_duration_ms": 250.0,
    "min_silence_duration_ms": 300.0,
    "speech_pad_ms": 120.0,
}
# Живое распознавание во время записи Push-to-Talk: закрытые речевые отрезки распознаются,
# пока клавиша ещё зажата, и после отпускания остаётся только хвост длиной до ~22 с.
# Порог 20 с оставляет короткие записи целыми, как раньше: резать их незачем, а разрез на заминке
# внутри слова давал обрывок («бу-у-у» вместо «будет», 2026-09-02).
LIVE_MIN_PENDING_SECONDS = 20.0   # столько нераспознанного звука копится перед новой нарезкой
LIVE_POLL_SECONDS = 0.5
LIVE_MIN_GAP_SECONDS = 1.0        # пауза короче этой считается заминкой внутри фразы, а не границей
LIVE_TAIL_GUARD_SECONDS = 1.0     # отрезок закрыт, если после него записано хотя бы столько звука
LIVE_JOIN_TIMEOUT_SECONDS = 30.0
LIVE_MAX_WINDOW_SECONDS = 30.0
SETTINGS_VERSION = 2

LOCAL_MODEL_REPO = "istupakov/gigaam-v3-onnx"
LOCAL_MODEL_REVISION = "322c3b29492673eb7d0b434bfa9dfb8653e34d02"
LOCAL_MODEL_FILES = {
    "config.json": "0641fcf73f4af791c73f05083e38a658ff5dcbee3534a0c61396c10f4b97f0fe",
    "v3_e2e_rnnt_decoder.int8.onnx": "89014e134865615b91e037157e46e389b1271e6072460efc010ea08e61e23146",
    "v3_e2e_rnnt_encoder.int8.onnx": "4e0e076a6076cd110277e529b8ac8f32cd5297f7fbebad5341ae8ddb7d00817b",
    "v3_e2e_rnnt_joint.int8.onnx": "ade116563dbf66e503b0994efab6b5861412743e52bf31c39fc3fffa3783d5d1",
    "v3_e2e_rnnt_vocab.txt": "39abae20e692998290c574e606f11a9edef2902a1995463fcff63d1490cf22b7",
}
LOCAL_VAD_REPO = "istupakov/silero-vad-onnx"
LOCAL_VAD_REVISION = "b3e3ee3cce4c11ceb63b1a0b229d916069c1ddf6"
LOCAL_VAD_FILES = {
    "config.json": "1094039d370c82889582ba739a3d1caac5754c8b3a17a66a534200c9f72086e2",
    "silero_vad.onnx": "1a153a22f4509e292a94e67d6f9b85e8deb25b4988682b7e174c65279d8788e3",
}

# Вторая локальная модель — распознавание Телеграма: движок tinyasr (github.com/dkaraush/tinyasr,
# GPL-3.0), им же распознаёт Telegram Desktop. Работает только на процессоре; библиотеку tinyasr.dll
# собирает build_tinyasr.ps1 из той же ревизии, что и файлы модели ниже (формат файлов привязан к версии).
# Модель en-ru-uk понимает русский, украинский и английский; язык закреплён русским.
LOCAL_ENGINE_GIGAAM = "gigaam"
LOCAL_ENGINE_TINYASR = "tinyasr"
LOCAL_ENGINES = [LOCAL_ENGINE_GIGAAM, LOCAL_ENGINE_TINYASR]
DEFAULT_LOCAL_ENGINE = LOCAL_ENGINE_GIGAAM
TINYASR_MODEL_LABEL = "Telegram tinyasr (RU/UK/EN)"
LOCAL_ENGINE_LABELS = {
    LOCAL_ENGINE_GIGAAM: LOCAL_MODEL_LABEL,
    LOCAL_ENGINE_TINYASR: TINYASR_MODEL_LABEL,
}
LOCAL_ENGINE_NAMES = {LOCAL_ENGINE_GIGAAM: "GigaAM", LOCAL_ENGINE_TINYASR: "tinyasr"}
TINYASR_DLL_NAME = "tinyasr.dll"
TINYASR_LANGS = "ru"
TINYASR_REPO = "dkaraush/tinyasr"
TINYASR_REVISION = "4171b3adb0b5fbeb99864435910d21cc40057652"
TINYASR_URL_TEMPLATE = "https://raw.githubusercontent.com/{repo}/{revision}/models/{filename}"
TINYASR_ASR_FILE = "en-ru-uk.tzf.gz"
TINYASR_VAD_FILE = "silero_vad.onnx.gz"
TINYASR_FILES = {
    TINYASR_ASR_FILE: "5215d4e6c90b9c119f1267862d83833ba5b6ea9c28c5df4ebefe4265e26f2f53",
    TINYASR_VAD_FILE: "4f4fd094f7d05a852d037c5c190c91fd2c0b87047f4f788da63ad7322e7fbc13",
}

GEMINI_MODELS = [
    "gemini-3-flash-preview",   # Gemini 3 Flash (newest, preview)
    "gemini-2.5-flash",        # Gemini 2.5 Flash (stable, default)
    "gemini-2.5-flash-lite",   # Gemini 2.5 Flash Lite (lightweight)
]
DEFAULT_GEMINI_MODEL = "gemini-2.5-flash"

GROQ_MODELS = [
    "whisper-large-v3-turbo",  # $0.04/hr — fast + high quality (default)
    "whisper-large-v3",        # $0.111/hr — max quality
]
DEFAULT_GROQ_MODEL = "whisper-large-v3-turbo"

# Legacy aliases для обратной совместимости
AVAILABLE_MODELS = GEMINI_MODELS
DEFAULT_MODEL = DEFAULT_GEMINI_MODEL

SAMPLE_RATE = 16000
CHANNELS = 1
CHUNK_SIZE = 1024
AUDIO_FORMAT = pyaudio.paInt16
# Push-to-Talk: после отпускания клавиши микрофон пишет ещё столько. Звук приходит из микрофона
# с задержкой (MME, у гарнитур бывает ещё своя обработка звука), а последний слог часто договаривается
# в момент отпускания: обрыв записи ровно по клавише съедал концовки (2026-12-08, фраза кончалась
# на полуслове). Модели хвост не теряют — проверено на обрезанных впритык записях; тишину хвоста
# срезает обрезка краёв. Полнота текста важнее лишней доли секунды ожидания.
PTT_RELEASE_TAIL_SECONDS = 0.7

if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(sys.executable)
    EXE_PATH = sys.executable
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
    EXE_PATH = sys.executable

SETTINGS_FILE = os.path.join(APP_DIR, "settings.json")
HISTORY_FILE = os.path.join(APP_DIR, "history.json")
APP_NAME = "VoiceTyper"
WINDOW_TITLE = "Voice Typer"
LOCAL_DATA_DIR = os.path.join(os.environ.get("LOCALAPPDATA", APP_DIR), APP_NAME)
LOCAL_MODEL_DIR = os.path.join(LOCAL_DATA_DIR, "models", LOCAL_MODEL_NAME)
LOCAL_VAD_DIR = os.path.join(LOCAL_DATA_DIR, "models", "silero-vad")
TINYASR_MODEL_DIR = os.path.join(LOCAL_DATA_DIR, "models", "tinyasr-en-ru-uk")

BASE_SYSTEM_INSTRUCTION = (
    "You are a professional transcriber. Transcribe the provided audio with perfect "
    "grammar and punctuation. Output ONLY the raw transcribed text — no quotes, no "
    "explanations, no markdown formatting, no commentary. Fix obvious speech errors. "
    "Preserve the original language of the speaker. "
    "IMPORTANT: Always use the native script of the language — Russian and Ukrainian "
    "must be in Cyrillic, never transliterate to Latin characters."
)

VAD_SPEECH_THRESHOLD = 300
VAD_SILENCE_TIMEOUT = 1.5
VAD_MIN_SPEECH_DURATION = 0.3

GROQ_HALLUCINATION_TAILS = (
    "продолжение следует",
    "спасибо за просмотр",
    "субтитры сделал",
    "субтитры делал",
)

# Gemini free tier: no cooldown (was 6.0s)
MIN_API_INTERVAL = 0

pyautogui.FAILSAFE = False
pyautogui.PAUSE = 0.02

# =============================================================================
# UI Localization
# =============================================================================

UI_STRINGS = {
    "English": {
        "subtitle": "AI voice transcription",
        "api_key_lbl": "API Key:",
        "paste_btn": "Paste", "show_btn": "Show", "hide_btn": "Hide",
        "settings_lbl": "Settings",
        "mode_lbl": "Mode:",
        "provider_lbl": "Provider:",
        "model_lbl": "Model:",
        "device_lbl": "Device:", "device_gpu": "GPU", "device_cpu": "CPU",
        "hotkey_lbl": "Hotkey:", "hotkey_change": "Change",
        "language_lbl": "Language:",
        "autostart_chk": "Start with Windows",
        "history_btn": "History", "logs_btn": "Logs",
        "copy_sel": "Copy", "select_all": "Select All",
        "hint_ptt": "Hold  [{name}]  to record   |   Release to paste",
        "hint_vad": "Voice Activated — just speak, it records automatically",
        "status_ready": "Ready",
        "status_recording": "Recording...",
        "status_processing": "Processing...",
        "status_pasted": "Pasted!",
        "status_no_audio": "No audio.",
        "status_api_key": "Set API key first!",
        "status_api_error": "API error",
        "status_insert_failed": "Not inserted, text is in History",
        "status_empty": "Empty response.",
        "status_ready_in": "Ready in {n}s",
        "status_retry": "Retry {attempt}/{max} in {n}s...",
        "status_cancelled": "Cancelled — record again",
        "status_wait": "Please wait...",
        "status_model_loading": "Preparing local speech model...",
        "status_model_error": "Local speech model error",
        "status_fallback": "Local model unavailable. Using {provider}...",
        "status_gpu_fallback": "GPU unavailable, using CPU",
        "local_key_hint": "No API key needed",
        "capture_prompt": "Press keys...",
        "no_history": "No transcriptions yet.",
        "no_logs": "No logs yet. Errors will appear here.",
    },
    "Russian": {
        "subtitle": "ИИ голосовой ввод",
        "api_key_lbl": "API ключ:",
        "paste_btn": "Вставить", "show_btn": "Показать", "hide_btn": "Скрыть",
        "settings_lbl": "Настройки",
        "mode_lbl": "Режим:",
        "provider_lbl": "Провайдер:",
        "model_lbl": "Модель:",
        "device_lbl": "Устройство:", "device_gpu": "Видеокарта", "device_cpu": "Процессор",
        "hotkey_lbl": "Хоткей:", "hotkey_change": "Изменить",
        "language_lbl": "Язык:",
        "autostart_chk": "Запуск с Windows",
        "history_btn": "История", "logs_btn": "Логи",
        "copy_sel": "Копировать", "select_all": "Выделить всё",
        "hint_ptt": "Держи  [{name}]  для записи   |   Отпусти для вставки",
        "hint_vad": "Голосовая активация — просто говори",
        "status_ready": "Готово",
        "status_recording": "Запись...",
        "status_processing": "Обработка...",
        "status_pasted": "Вставлено!",
        "status_no_audio": "Нет аудио.",
        "status_api_key": "Сначала введи API ключ!",
        "status_api_error": "Ошибка API",
        "status_insert_failed": "Не вставлено, текст в «Истории»",
        "status_empty": "Пустой ответ.",
        "status_ready_in": "Готово через {n}с",
        "status_retry": "Повтор {attempt}/{max} через {n}с...",
        "status_cancelled": "Отменено — запиши снова",
        "status_wait": "Подождите...",
        "status_model_loading": "Подготовка локальной модели...",
        "status_model_error": "Ошибка локальной модели",
        "status_fallback": "Локальная модель недоступна. Используется {provider}...",
        "status_gpu_fallback": "Видеокарта недоступна, работает процессор",
        "local_key_hint": "API ключ не нужен",
        "capture_prompt": "Нажмите...",
        "no_history": "Записей пока нет.",
        "no_logs": "Логов пока нет.",
    },
    "Ukrainian": {
        "subtitle": "ШІ голосовий ввід",
        "api_key_lbl": "API ключ:",
        "paste_btn": "Вставити", "show_btn": "Показати", "hide_btn": "Приховати",
        "settings_lbl": "Налаштування",
        "mode_lbl": "Режим:",
        "provider_lbl": "Провайдер:",
        "model_lbl": "Модель:",
        "device_lbl": "Пристрій:", "device_gpu": "Відеокарта", "device_cpu": "Процесор",
        "hotkey_lbl": "Хоткей:", "hotkey_change": "Змінити",
        "language_lbl": "Мова:",
        "autostart_chk": "Запуск з Windows",
        "history_btn": "Історія", "logs_btn": "Логи",
        "copy_sel": "Копіювати", "select_all": "Виділити все",
        "hint_ptt": "Тримай  [{name}]  для запису   |   Відпусти для вставки",
        "hint_vad": "Голосова активація — просто говори",
        "status_ready": "Готово",
        "status_recording": "Запис...",
        "status_processing": "Обробка...",
        "status_pasted": "Вставлено!",
        "status_no_audio": "Немає аудіо.",
        "status_api_key": "Спочатку введи API ключ!",
        "status_api_error": "Помилка API",
        "status_insert_failed": "Не вставлено, текст в «Історії»",
        "status_empty": "Порожня відповідь.",
        "status_ready_in": "Готово через {n}с",
        "status_retry": "Повтор {attempt}/{max} через {n}с...",
        "status_cancelled": "Скасовано — запиши знову",
        "status_wait": "Зачекайте...",
        "status_model_loading": "Підготовка локальної моделі...",
        "status_model_error": "Помилка локальної моделі",
        "status_fallback": "Локальна модель недоступна. Використовується {provider}...",
        "status_gpu_fallback": "Відеокарта недоступна, працює процесор",
        "local_key_hint": "API ключ не потрібен",
        "capture_prompt": "Натисніть...",
        "no_history": "Записів поки немає.",
        "no_logs": "Логів поки немає.",
    },
}

# =============================================================================
# Modifier key sets for pynput
# =============================================================================

_MODIFIER_KEYS = {
    keyboard.Key.ctrl_l, keyboard.Key.ctrl_r,
    keyboard.Key.alt_l, keyboard.Key.alt_r,
    keyboard.Key.shift_l, keyboard.Key.shift_r,
}

_SPECIAL_KEY_NAMES = {
    keyboard.Key.f1: "F1", keyboard.Key.f2: "F2", keyboard.Key.f3: "F3",
    keyboard.Key.f4: "F4", keyboard.Key.f5: "F5", keyboard.Key.f6: "F6",
    keyboard.Key.f7: "F7", keyboard.Key.f8: "F8", keyboard.Key.f9: "F9",
    keyboard.Key.f10: "F10", keyboard.Key.f11: "F11", keyboard.Key.f12: "F12",
    keyboard.Key.space: "Space", keyboard.Key.tab: "Tab",
    keyboard.Key.enter: "Enter", keyboard.Key.backspace: "Backspace",
    keyboard.Key.delete: "Delete", keyboard.Key.insert: "Insert",
    keyboard.Key.home: "Home", keyboard.Key.end: "End",
    keyboard.Key.page_up: "PageUp", keyboard.Key.page_down: "PageDown",
    keyboard.Key.up: "Up", keyboard.Key.down: "Down",
    keyboard.Key.left: "Left", keyboard.Key.right: "Right",
    keyboard.Key.pause: "Pause", keyboard.Key.scroll_lock: "ScrollLock",
    keyboard.Key.print_screen: "PrintScreen", keyboard.Key.caps_lock: "CapsLock",
    keyboard.Key.num_lock: "NumLock",
}


# =============================================================================
# Hotkey helpers
# =============================================================================

def _is_modifier(key) -> bool:
    return key in _MODIFIER_KEYS


def _modifier_name(key) -> str:
    if key in (keyboard.Key.ctrl_l, keyboard.Key.ctrl_r):
        return "Ctrl"
    if key in (keyboard.Key.alt_l, keyboard.Key.alt_r):
        return "Alt"
    if key in (keyboard.Key.shift_l, keyboard.Key.shift_r):
        return "Shift"
    return ""


def _key_to_name(key) -> str:
    if key in _SPECIAL_KEY_NAMES:
        return _SPECIAL_KEY_NAMES[key]
    if hasattr(key, "char") and key.char:
        return key.char.upper()
    if hasattr(key, "vk") and key.vk:
        return f"VK{key.vk}"
    return str(key)


def _parse_hotkey_str(hotkey_str: str):
    parts = [p.strip() for p in hotkey_str.split("+")]
    mod_names = {"Ctrl", "Alt", "Shift"}
    modifiers = set()
    key_parts = []
    for p in parts:
        if p in mod_names:
            modifiers.add(p)
        else:
            key_parts.append(p)
    key_name = "+".join(key_parts) if key_parts else ""
    key_obj = None
    for k, name in _SPECIAL_KEY_NAMES.items():
        if name.lower() == key_name.lower():
            key_obj = k
            break
    if key_obj is None and len(key_name) == 1:
        key_obj = keyboard.KeyCode.from_char(key_name.lower())
    if key_obj is None:
        key_obj = keyboard.Key.f8
    return key_obj, modifiers


# =============================================================================
# Helpers
# =============================================================================

# Значок программы по макету владельца 2026-12-08: белый микрофон на зелёном скруглённом квадрате.
# Во время записи краснеет только головка микрофона (его слово), подставка остаётся белой;
# во время распознавания головка жёлтая — как статус «Обработка».
ICON_GREEN_TOP = (52, 145, 96)
ICON_GREEN_BOTTOM = (36, 108, 73)
ICON_STAND_COLOR = (255, 255, 255)
ICON_CAPSULE_COLORS = {
    "idle": (255, 255, 255),
    "recording": (236, 64, 58),
    "processing": (255, 170, 40),
}
ICON_ICO_SIZES = [256, 128, 64, 48, 32, 24, 16]
WINDOW_ICON_SIZES = [64, 48, 32, 24, 16]

# Окно по макету владельца 2026-12-08: тёмно-серая основа, поля с тонкой рамкой, зелёный —
# только главная кнопка, отметка «Настроек» и галочка. Цвета сняты с макета.
UI_BG = "#2d2e32"
UI_FIELD = "#37383c"
UI_FIELD_HOVER = "#424348"
UI_ENTRY = "#3c3d42"
UI_BORDER = "#4a4b50"
UI_SEPARATOR = "#3f4044"
UI_TEXT = "#e3e4e6"
UI_TEXT_MUTED = "#8f9095"
UI_TEXT_DISABLED = "#86878c"
UI_ACCENT = "#3a7f59"
UI_ACCENT_HOVER = "#45906a"
UI_BUTTON_GREEN = "#558352"
UI_BUTTON_GREEN_HOVER = "#629460"
UI_MENU_BG = "#2f3034"
UI_MENU_HOVER = "#46474c"
UI_LABEL_WIDTH = 102
UI_FIELD_SHORT = 225
UI_FIELD_LONG = 258
HOTKEY_CHOICES = [f"F{n}" for n in range(1, 13)]
TRAY_ICON_SIZE = 32   # Windows уменьшает значок трея до 16-32 точек: рисуем сразу мелкую форму
_ICON_CACHE: dict = {}


def _draw_app_icon(size: int, state: str = "idle"):
    """Микрофон на зелёном квадрате; рисуется вчетверо крупнее и уменьшается, чтобы края были гладкими."""
    cached = _ICON_CACHE.get((size, state))
    if cached is not None:
        return cached
    ss = 4
    s = size * ss
    column = Image.new("RGB", (1, s))
    for y in range(s):
        t = y / max(1, s - 1)
        column.putpixel((0, y), tuple(round(a + (b - a) * t) for a, b in zip(ICON_GREEN_TOP, ICON_GREEN_BOTTOM)))
    mask = Image.new("L", (s, s), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, s - 1, s - 1], radius=round(s * 0.22), fill=255)
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    img.paste(column.resize((s, s)), (0, 0), mask)

    d = ImageDraw.Draw(img)
    stand = ICON_STAND_COLOR + (255,)
    capsule = ICON_CAPSULE_COLORS.get(state, ICON_CAPSULE_COLORS["idle"]) + (255,)
    # Доли стороны квадрата. Крупный значок повторяет макет; мелкому (трей, заголовок окна) микрофон
    # крупнее и линии толще, иначе на 16-24 точках дуга сливается с головкой.
    if size >= 48:
        g = dict(stroke=0.052, arc_half=0.215, arc_mid=0.47, arc_bottom=0.69, base_y=0.78,
                 base_half=0.13, cap_half=0.11, cap_top=0.18, cap_bottom=0.585)
    else:
        g = dict(stroke=0.09, arc_half=0.27, arc_mid=0.44, arc_bottom=0.70, base_y=0.85,
                 base_half=0.18, cap_half=0.115, cap_top=0.1, cap_bottom=0.56)
    w = max(ss, round(s * g["stroke"]))
    half = w / 2
    cx = s / 2
    # Держатель: нижняя половина эллипса, концы на высоте середины головки.
    arc_l, arc_r = s * (0.5 - g["arc_half"]), s * (0.5 + g["arc_half"])
    arc_mid, arc_bottom = s * g["arc_mid"], s * g["arc_bottom"]
    d.arc([arc_l, 2 * arc_mid - arc_bottom, arc_r, arc_bottom], 0, 180, fill=stand, width=w)
    for x in (arc_l + half, arc_r - half):
        d.ellipse([x - half, arc_mid - half, x + half, arc_mid + half], fill=stand)
    base_y = s * g["base_y"]
    d.rectangle([cx - half, arc_bottom - w, cx + half, base_y], fill=stand)
    d.rounded_rectangle([s * (0.5 - g["base_half"]), base_y - half, s * (0.5 + g["base_half"]), base_y + half],
                        radius=half, fill=stand)
    cap_half = s * g["cap_half"]
    d.rounded_rectangle([cx - cap_half, s * g["cap_top"], cx + cap_half, s * g["cap_bottom"]],
                        radius=cap_half, fill=capsule)

    icon = img.resize((size, size), Image.LANCZOS)
    _ICON_CACHE[(size, state)] = icon
    return icon


def _create_tray_image(state: str = "idle"):
    return _draw_app_icon(TRAY_ICON_SIZE, state)


def _generate_ico_file():
    """icon.ico для исполняемого файла: тот же значок в покое, все стандартные размеры Windows."""
    out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "icon.ico")
    frames = [_draw_app_icon(size) for size in ICON_ICO_SIZES]
    frames[0].save(out, format="ICO", append_images=frames[1:], sizes=[(n, n) for n in ICON_ICO_SIZES])
    print(f"Icon saved: {out}")


def _draw_line_icon(kind: str, size: int = 40):
    """Белые контурные значки кнопок (клавиатура, часы, документ) — как на макете владельца."""
    ss = 4
    s = size * ss
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    color = (236, 237, 239, 255)
    w = round(s * 0.075)
    if kind == "keyboard":
        d.rounded_rectangle([s * 0.06, s * 0.2, s * 0.94, s * 0.8], radius=s * 0.1, outline=color, width=w)
        key = s * 0.075
        for row, y in enumerate((s * 0.37, s * 0.5)):
            for i in range(5):
                x = s * (0.24 + i * 0.13) + (s * 0.065 if row else 0)
                if row and i == 4:
                    continue
                d.rectangle([x - key / 2, y - key / 2, x + key / 2, y + key / 2], fill=color)
        d.rounded_rectangle([s * 0.3, s * 0.6, s * 0.7, s * 0.6 + w], radius=w / 2, fill=color)
    elif kind == "clock":
        d.ellipse([s * 0.08, s * 0.08, s * 0.92, s * 0.92], outline=color, width=w)
        c = s / 2
        d.rounded_rectangle([c - w / 2, s * 0.25, c + w / 2, c + w / 2], radius=w / 2, fill=color)
        d.line([c, c, s * 0.66, s * 0.62], fill=color, width=w)
        d.ellipse([s * 0.66 - w / 2, s * 0.62 - w / 2, s * 0.66 + w / 2, s * 0.62 + w / 2], fill=color)
    else:  # document
        d.rounded_rectangle([s * 0.18, s * 0.06, s * 0.82, s * 0.94], radius=s * 0.08, outline=color, width=w)
        for y in (0.32, 0.5, 0.68):
            d.rounded_rectangle([s * 0.34, s * y - w / 2, s * 0.66, s * y + w / 2], radius=w / 2, fill=color)
    return img.resize((size, size), Image.LANCZOS)


def _rms(data: bytes) -> float:
    count = len(data) // 2
    if count == 0:
        return 0.0
    shorts = struct.unpack(f"<{count}h", data)
    return math.sqrt(sum(s * s for s in shorts) / count)


def _trim_pcm_silence(pcm_bytes: bytes) -> bytes:
    """Обрезать только крайние тишину и шум, сохранив небольшой запас вокруг речи."""
    if not pcm_bytes or np is None:
        return pcm_bytes

    samples = np.frombuffer(pcm_bytes, dtype="<i2")
    if samples.size < int(SAMPLE_RATE * 0.15):
        return b""

    frame_samples = int(SAMPLE_RATE * 0.02)
    frame_count = (samples.size + frame_samples - 1) // frame_samples
    padded = np.pad(samples, (0, frame_count * frame_samples - samples.size))
    frames = padded.reshape(frame_count, frame_samples).astype(np.float32)
    levels = np.sqrt(np.mean(frames * frames, axis=1))

    noise_floor = float(np.percentile(levels, 20))
    threshold = max(90.0, min(350.0, noise_floor * 2.5))
    active = np.flatnonzero(levels >= threshold)
    if active.size == 0:
        return b""

    lead_padding = int(SAMPLE_RATE * 0.12)
    tail_padding = int(SAMPLE_RATE * 0.18)
    start = max(0, int(active[0]) * frame_samples - lead_padding)
    end = min(samples.size, (int(active[-1]) + 1) * frame_samples + tail_padding)
    return samples[start:end].tobytes()


def _merge_close_segments(segments, min_gap: int, max_length: int) -> list:
    """Склеить соседние речевые отрезки с паузой короче min_gap: заминка внутри слова не режет фразу."""
    merged: list = []
    for start, end in segments:
        if merged and start - merged[-1][1] < min_gap and end - merged[-1][0] <= max_length:
            merged[-1] = (merged[-1][0], end)
        else:
            merged.append((start, end))
    return merged


def _pad_encoder_input(asr, frames: int):
    """Дополнять признаки нулями до frames кадров; истинная длина уходит кодировщику без изменений.

    Выход кодировщика обрезается по истинной длине, поэтому декодер не видит дополненных кадров.
    Вход длиннее frames (записи до 23 с в него укладываются) идёт как есть — медленнее, но верно.
    """
    encode = asr._encode

    def padded(features, features_lens):
        missing = frames - features.shape[-1]
        if missing > 0:
            features = np.pad(features, ((0, 0), (0, 0), (0, missing)))
        encoder_out, encoder_lens = encode(features, features_lens)
        return encoder_out[:, : int(encoder_lens.max())], encoder_lens

    asr._encode = padded


def _clean_transcript(text: str, provider: str) -> str:
    """Нормализовать пробелы и убрать только известную отдельную концовку Whisper."""
    cleaned = re.sub(r"[\t\r\n ]+", " ", text or "").strip()
    if provider != "Groq" or not cleaned:
        return cleaned

    for phrase in GROQ_HALLUCINATION_TAILS:
        pattern = rf"(?:^|(?<=[.!?…]))\s*{re.escape(phrase)}[.!?…]*$"
        cleaned = re.sub(pattern, "", cleaned, flags=re.IGNORECASE).rstrip()
    return cleaned


def _file_sha256(path: str) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as source:
        for chunk in iter(lambda: source.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _is_autostart_enabled() -> bool:
    try:
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Run",
            0, winreg.KEY_READ,
        )
        winreg.QueryValueEx(key, APP_NAME)
        winreg.CloseKey(key)
        return True
    except FileNotFoundError:
        return False


def _set_autostart(enable: bool):
    key = winreg.OpenKey(
        winreg.HKEY_CURRENT_USER,
        r"Software\Microsoft\Windows\CurrentVersion\Run",
        0, winreg.KEY_SET_VALUE,
    )
    if enable:
        winreg.SetValueEx(key, APP_NAME, 0, winreg.REG_SZ, f'"{EXE_PATH}" --delayed')
    else:
        try:
            winreg.DeleteValue(key, APP_NAME)
        except FileNotFoundError:
            pass
    winreg.CloseKey(key)


def _get_window_title(user32, hwnd) -> str:
    length = user32.GetWindowTextLengthW(hwnd) + 1
    buf = ctypes.create_unicode_buffer(length)
    user32.GetWindowTextW(hwnd, buf, length)
    return buf.value


# =============================================================================
# Win32 constants
# =============================================================================

KEYEVENTF_KEYUP = 0x0002
KEYEVENTF_UNICODE = 0x0004
INPUT_KEYBOARD = 1
# Клавиши-модификаторы: пока одна из них зажата, набранный символ стал бы сочетанием (Ctrl+буква).
MODIFIER_KEYS = (0x10, 0x11, 0x12, 0x5B, 0x5C)    # Shift, Ctrl, Alt, левая и правая Win
MODIFIER_WAIT_MS = 2000
MODIFIER_POLL_MS = 50
# Диктовка набирается порциями: окно успевает принять символы, интерфейс программы не замирает.
TYPE_CHUNK_UNITS = 40
TYPE_CHUNK_GAP_MS = 15


class _KEYBDINPUT(ctypes.Structure):
    _fields_ = [("wVk", ctypes.wintypes.WORD), ("wScan", ctypes.wintypes.WORD),
                ("dwFlags", ctypes.wintypes.DWORD), ("time", ctypes.wintypes.DWORD),
                ("dwExtraInfo", ctypes.c_size_t)]


class _MOUSEINPUT(ctypes.Structure):
    _fields_ = [("dx", ctypes.wintypes.LONG), ("dy", ctypes.wintypes.LONG),
                ("mouseData", ctypes.wintypes.DWORD), ("dwFlags", ctypes.wintypes.DWORD),
                ("time", ctypes.wintypes.DWORD), ("dwExtraInfo", ctypes.c_size_t)]


class _HARDWAREINPUT(ctypes.Structure):
    _fields_ = [("uMsg", ctypes.wintypes.DWORD), ("wParamL", ctypes.wintypes.WORD),
                ("wParamH", ctypes.wintypes.WORD)]


class _INPUTUNION(ctypes.Union):
    _fields_ = [("mi", _MOUSEINPUT), ("ki", _KEYBDINPUT), ("hi", _HARDWAREINPUT)]


class _INPUT(ctypes.Structure):
    """INPUT целиком, с объединением всех трёх видов: SendInput сверяет размер (40 байт на x64).

    Прежняя попытка с SendInput провалилась тихо из-за неверного размера структуры на x64.
    """
    _fields_ = [("type", ctypes.wintypes.DWORD), ("u", _INPUTUNION)]


_SEND_INPUT = None


def _send_input_fn():
    """SendInput со своими типами: отдельный WinDLL не делит прототипы с другими модулями."""
    global _SEND_INPUT
    if _SEND_INPUT is None:
        fn = ctypes.WinDLL("user32", use_last_error=True).SendInput
        fn.restype = ctypes.wintypes.UINT
        fn.argtypes = [ctypes.wintypes.UINT, ctypes.POINTER(_INPUT), ctypes.c_int]
        _SEND_INPUT = fn
    return _SEND_INPUT


def _typing_units(text: str) -> list:
    """Единицы UTF-16 для набора. Перевод строки нажал бы Enter (в чатах это отправка),
    табуляция увела бы фокус: оба становятся пробелом."""
    clean = re.sub(r"\r\n|[\r\n\t]", " ", text)
    data = clean.encode("utf-16-le")
    return [int.from_bytes(data[i:i + 2], "little") for i in range(0, len(data), 2)]


def _typing_chunks(units: list, size: int = TYPE_CHUNK_UNITS) -> list:
    """Порции, не разрывающие суррогатную пару (символ вне BMP — две единицы подряд)."""
    chunks, start = [], 0
    while start < len(units):
        end = min(start + size, len(units))
        if end < len(units) and 0xD800 <= units[end - 1] <= 0xDBFF:
            end += 1
        chunks.append(units[start:end])
        start = end
    return chunks


def _unicode_inputs(units: list):
    """По паре событий на единицу UTF-16: нажатие и отпускание с KEYEVENTF_UNICODE."""
    events = (_INPUT * (2 * len(units)))()
    for i, unit in enumerate(units):
        for j, flags in enumerate((KEYEVENTF_UNICODE, KEYEVENTF_UNICODE | KEYEVENTF_KEYUP)):
            event = events[2 * i + j]
            event.type = INPUT_KEYBOARD
            event.u.ki.wVk = 0
            event.u.ki.wScan = unit
            event.u.ki.dwFlags = flags
    return events


# =============================================================================
# Application
# =============================================================================

def _tinyasr_dll_path() -> str:
    """tinyasr.dll: в собранной программе — среди распакованных файлов, иначе рядом с voice_typer.py."""
    return os.path.join(getattr(sys, "_MEIPASS", APP_DIR), TINYASR_DLL_NAME)


class _TinyAsrModel:
    """Распознавание Телеграма через C-интерфейс tinyasr (include/tinyasr.h его репозитория).

    Модели общие, а объект одной записи (tinyasr_file) не потокобезопасен, поэтому каждый вызов
    создаёт и освобождает свой. Длинную запись движок сам режет встроенным Silero VAD.
    """

    # Telegram Desktop подкладывает 160 мс тишины, когда речь начинается сразу (speech_transcriber.cpp,
    # «Keep the first word», 2026-11-30): без неё движок теряет первое слово. Замер 2026-12-07 на 81
    # записи голоса владельца: без подкладки 54 ошибки на 1814 слов, с подкладкой 42 (GigaAM — 55).
    LEAD_SAMPLES = 160 * SAMPLE_RATE // 1000

    def __init__(self, dll_path: str, asr_bytes: bytes, vad_bytes: bytes, threads: int, langs: str):
        lib = ctypes.CDLL(dll_path)
        handle, size = ctypes.c_void_p, ctypes.c_size_t
        lib.tinyasr_version.restype = ctypes.c_uint32
        lib.tinyasr_version.argtypes = []
        lib.tinyasr_load.restype = handle
        lib.tinyasr_load.argtypes = [ctypes.c_char_p, size, ctypes.c_char_p, size, ctypes.c_char_p, size]
        lib.tinyasr_free.restype = None
        lib.tinyasr_free.argtypes = [handle]
        lib.tinyasr_set_threads.restype = None
        lib.tinyasr_set_threads.argtypes = [handle, ctypes.c_uint32]
        lib.tinyasr_file_new.restype = handle
        lib.tinyasr_file_new.argtypes = [handle, ctypes.POINTER(ctypes.c_float), size, ctypes.c_char_p, ctypes.c_uint32]
        lib.tinyasr_file_next.restype = ctypes.c_char_p
        lib.tinyasr_file_next.argtypes = [handle]
        lib.tinyasr_file_free.restype = None
        lib.tinyasr_file_free.argtypes = [handle]

        err = ctypes.create_string_buffer(512)
        models = lib.tinyasr_load(asr_bytes, len(asr_bytes), vad_bytes, len(vad_bytes), err, len(err))
        if not models:
            raise RuntimeError(f"tinyasr_load failed: {err.value.decode('utf-8', 'replace')}")
        lib.tinyasr_set_threads(models, threads)
        self._lib = lib
        self._models = models
        self._langs = langs.encode("ascii")
        self.version = lib.tinyasr_version()

    def recognize(self, waveform, sample_rate: int = SAMPLE_RATE) -> str:
        if sample_rate != SAMPLE_RATE:
            raise ValueError(f"tinyasr expects {SAMPLE_RATE} Hz audio, got {sample_rate}")
        pcm = np.concatenate([np.zeros(self.LEAD_SAMPLES, dtype=np.float32),
                              np.asarray(waveform, dtype=np.float32)])
        pass_handle = self._lib.tinyasr_file_new(
            self._models, pcm.ctypes.data_as(ctypes.POINTER(ctypes.c_float)), pcm.size, self._langs, 0
        )
        if not pass_handle:
            raise RuntimeError("tinyasr_file_new failed")
        words = []
        try:
            while True:
                piece = self._lib.tinyasr_file_next(pass_handle)
                if piece is None:
                    break
                words.extend(word["text"] for word in json.loads(piece.decode("utf-8")))
        finally:
            self._lib.tinyasr_file_free(pass_handle)
        return " ".join(word for word in words if word.strip())

    def __del__(self):
        models, self._models = getattr(self, "_models", None), None
        if models:
            try:
                self._lib.tinyasr_free(models)
            except Exception:
                pass


class _TinyAsrLong:
    """Длинный путь для tinyasr: движок сам делит запись, поэтому весь текст — один отрезок."""

    def __init__(self, model: _TinyAsrModel):
        self._model = model

    def recognize(self, waveform, sample_rate: int = SAMPLE_RATE) -> list:
        return [SimpleNamespace(text=self._model.recognize(waveform, sample_rate=sample_rate))]


class _LiveTranscription:
    """Черновик распознавания, который копится во время записи Push-to-Talk."""

    def __init__(self, frames: list):
        self.frames = frames             # тот же список, куда пишет поток микрофона
        self.texts: list[str] = []       # тексты закрытых отрезков по порядку записи
        self.consumed_frames = 0         # сколько блоков с начала записи уже распознано
        self.failed = False
        self.stop = threading.Event()
        self.thread = None

    def usable(self) -> bool:
        return not self.failed


class VoiceTyperApp:

    def __init__(self):
        self.is_recording = False
        self._key_held = False
        self._processing_lock = threading.Lock()
        self._vad_jobs = queue.Queue()
        self._vad_processing_thread = None
        self.audio_frames: list[bytes] = []
        self.stream = None
        self._target_hwnd = None
        self._cooldown_until = 0.0
        self._user32 = ctypes.windll.user32
        self._listener = None
        self._tray_icon = None
        self._vad_stop = threading.Event()
        self._cancel_retry = threading.Event()
        self._shutdown = threading.Event()
        self._vad_thread = None
        self._record_thread = None
        self._record_until = None   # Push-to-Talk: до какого момента дописывать звук после отпускания
        self._live = None

        # Локальная модель грузится один раз и остаётся в памяти между диктовками.
        self._local_model = None
        self._local_vad_model = None
        self._local_long_model = None
        self._local_state = "not_started"
        self._local_error = ""
        self._local_ready = threading.Event()
        self._local_load_thread = None
        self._local_state_lock = threading.Lock()
        self._local_device = DEFAULT_LOCAL_DEVICE   # выбранное устройство
        self._local_loaded_device = ""              # выбор, под который собрана текущая модель
        self._local_engine = DEFAULT_LOCAL_ENGINE   # выбранная локальная модель: GigaAM или Телеграм
        self._local_loaded_engine = ""              # модель, которая сейчас загружена
        self._local_loader_busy = False             # поток загрузки жив; смену устройства он подхватит сам

        # Провайдеры транскрипции — Gemini и Groq хранятся независимо
        self._provider = DEFAULT_PROVIDER
        self._gemini_client = None
        self._groq_client = None
        self._gemini_api_key = ""
        self._groq_api_key = ""
        self._gemini_model = DEFAULT_GEMINI_MODEL
        self._groq_model = DEFAULT_GROQ_MODEL

        # Hotkey state
        self._hotkey_key = keyboard.Key.f8
        self._hotkey_modifiers: set = set()
        self._pressed_modifiers: set = set()
        self._capture_modifiers: set = set()

        # UI / mode state
        self._ui_lang = "English"
        self._mode = "Push-to-Talk"
        self._status_key = "status_ready"
        self._status_fmt = {}

        # History
        self._history: list[dict] = []
        self._load_history()

        # PyAudio с retry при автозапуске
        self.audio = None
        for attempt in range(3):
            try:
                self.audio = pyaudio.PyAudio()
                break
            except Exception:
                if attempt < 2:
                    time.sleep(5)
        if self.audio is None:
            self.audio = pyaudio.PyAudio()

        # GUI
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.root = ctk.CTk()
        self.root.title(WINDOW_TITLE)
        self.root.geometry("480x570")
        self.root.resizable(False, False)
        self.root.protocol("WM_DELETE_WINDOW", self._minimize_to_tray)
        self._window_icon_photos = {}
        self._window_icon_state = None
        self._tray_state = "idle"

        self._build_gui()
        self._build_overlay()
        self._apply_window_icon()
        # CustomTkinter через 200 мс ставит окну свой значок — возвращаем наш поверх него.
        self.root.after(400, self._reapply_window_icon)
        self._load_settings()
        self._apply_mode()
        self._start_tray()
        if self._provider == LOCAL_PROVIDER:
            self._start_local_model_load()

        self.root.withdraw()

    # =====================================================================
    # System Tray
    # =====================================================================

    def _start_tray(self):
        menu = pystray.Menu(
            pystray.MenuItem("Show / Hide", self._tray_toggle, default=True),
            pystray.MenuItem("Exit", self._tray_exit),
        )
        self._tray_icon = pystray.Icon(APP_NAME, _create_tray_image(), WINDOW_TITLE, menu)
        threading.Thread(target=self._tray_icon.run, daemon=True).start()

    def _tray_toggle(self, icon=None, item=None):
        self.root.after(0, self._toggle_window)

    def _tray_exit(self, icon=None, item=None):
        self.root.after(0, self._quit_app)

    def _toggle_window(self):
        if self.root.state() == "withdrawn":
            self.root.deiconify()
            self.root.lift()
            self.root.focus_force()
        else:
            self.root.withdraw()

    def _minimize_to_tray(self):
        self.root.withdraw()

    def _quit_app(self):
        self._shutdown.set()
        self._vad_stop.set()
        self.is_recording = False
        if self._live:
            self._live.stop.set()
        if self._listener:
            self._listener.stop()
        if self._vad_thread and self._vad_thread.is_alive():
            self._vad_thread.join(timeout=2)
        if self._record_thread and self._record_thread.is_alive():
            self._record_thread.join(timeout=2)
        if self.stream:
            try:
                self.stream.stop_stream()
                self.stream.close()
            except Exception:
                pass
        if self.audio:
            self.audio.terminate()
        if self._tray_icon:
            self._tray_icon.stop()
        self.root.destroy()

    # =====================================================================
    # Localization helpers
    # =====================================================================

    def _s(self, key: str, **fmt) -> str:
        """Получить строку текущего языка по ключу."""
        text = UI_STRINGS.get(self._ui_lang, UI_STRINGS["English"]).get(key, key)
        return text.format(**fmt) if fmt else text

    def _apply_ui_language(self):
        """Обновить все виджеты под текущий язык."""
        self._lbl_subtitle.configure(text=self._s("subtitle"))
        self._lbl_api_key.configure(text=self._s("api_key_lbl"))
        self._btn_paste.configure(text=self._s("paste_btn"))
        self._btn_toggle.configure(text=self._s("hide_btn" if self._key_visible else "show_btn"))
        self._lbl_settings.configure(text=self._s("settings_lbl"))
        self._lbl_mode.configure(text=self._s("mode_lbl"))
        self._lbl_provider.configure(text=self._s("provider_lbl"))
        self._lbl_model.configure(text=self._s("model_lbl"))
        self._lbl_device.configure(text=self._s("device_lbl"))
        self._device_menu.configure(values=[self._device_label(d) for d in LOCAL_DEVICES])
        self.device_var.set(self._device_label(self._local_device))
        self._lbl_hotkey.configure(text=self._s("hotkey_lbl"))
        self.hotkey_capture_btn.configure(text=self._s("hotkey_change"))
        self._lbl_language.configure(text=self._s("language_lbl"))
        self._chk_autostart.configure(text=self._s("autostart_chk"))
        self._btn_history.configure(text=self._s("history_btn"))
        self._btn_logs.configure(text=self._s("logs_btn"))
        if self._provider == LOCAL_PROVIDER:
            self.api_key_entry.configure(placeholder_text=self._s("local_key_hint"))
        self._update_hint()
        self._refresh_status()

    def _refresh_status(self):
        """Обновить статус-лейбл при смене языка."""
        text = self._s(self._status_key, **self._status_fmt)
        self.status_label.configure(text=text)

    # =====================================================================
    # GUI
    # =====================================================================

    def _font(self, size: int, weight: str = "normal"):
        return ctk.CTkFont(size=size, weight=weight)

    def _separator(self, parent, pady):
        tk.Frame(parent, height=1, bg=UI_SEPARATOR, bd=0, highlightthickness=0).pack(fill="x", pady=pady)

    def _secondary_button(self, parent, text, width, command, image=None, height=30):
        return ctk.CTkButton(
            parent, text=text, width=width, height=height, command=command, image=image,
            compound="left", corner_radius=7, border_width=1, border_color=UI_BORDER,
            fg_color=UI_FIELD, hover_color=UI_FIELD_HOVER, text_color=UI_TEXT,
            text_color_disabled=UI_TEXT_DISABLED, font=self._font(14),
        )

    def _settings_row(self, parent, label_key):
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", pady=2)
        label = ctk.CTkLabel(
            row, text=self._s(label_key), width=UI_LABEL_WIDTH, anchor="w",
            font=self._font(14), text_color=UI_TEXT,
        )
        label.pack(side="left", padx=(2, 0))
        return row, label

    def _dropdown(self, parent, variable, values, width, command):
        """Выпадающий список макета: заливка поля и тонкая рамка вокруг (у CTkOptionMenu своей рамки нет)."""
        shell = ctk.CTkFrame(
            parent, fg_color=UI_FIELD, border_width=1, border_color=UI_BORDER,
            corner_radius=7, width=width, height=28,
        )
        shell.pack(side="left")
        shell.pack_propagate(False)
        menu = ctk.CTkOptionMenu(
            shell, variable=variable, values=values, width=width - 2, height=26, corner_radius=6,
            fg_color=UI_FIELD, button_color=UI_FIELD, button_hover_color=UI_FIELD_HOVER,
            text_color=UI_TEXT, text_color_disabled=UI_TEXT_DISABLED, font=self._font(14),
            dropdown_fg_color=UI_MENU_BG, dropdown_hover_color=UI_MENU_HOVER,
            dropdown_text_color=UI_TEXT, dropdown_font=self._font(14),
            anchor="w", dynamic_resizing=False, command=command,
        )
        menu.pack(padx=1, pady=1)
        return menu

    def _build_gui(self):
        self.root.configure(fg_color=UI_BG)
        self._btn_icons = {
            kind: ctk.CTkImage(light_image=_draw_line_icon(kind), dark_image=_draw_line_icon(kind), size=(20, 20))
            for kind in ("keyboard", "clock", "document")
        }
        body = ctk.CTkFrame(self.root, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=22)

        ctk.CTkLabel(
            body, text="Voice Typer", font=self._font(29, "bold"), text_color=UI_TEXT,
        ).pack(pady=(20, 0))
        self._lbl_subtitle = ctk.CTkLabel(
            body, text=self._s("subtitle"), font=self._font(14), text_color=UI_TEXT_MUTED,
        )
        self._lbl_subtitle.pack(pady=(0, 14))
        self._separator(body, pady=0)

        # API Key
        key_frame = ctk.CTkFrame(body, fg_color="transparent")
        key_frame.pack(fill="x", pady=13)
        self._lbl_api_key = ctk.CTkLabel(
            key_frame, text=self._s("api_key_lbl"), font=self._font(14), text_color=UI_TEXT,
        )
        self._lbl_api_key.pack(side="left", padx=(2, 8))
        self.api_key_var = ctk.StringVar()
        self.api_key_entry = ctk.CTkEntry(
            key_frame, textvariable=self.api_key_var, show="•",
            placeholder_text=self._s("local_key_hint"), state="disabled",
            height=30, corner_radius=7, border_width=1, fg_color=UI_ENTRY,
            border_color=UI_BORDER, text_color=UI_TEXT, placeholder_text_color=UI_TEXT_MUTED,
            font=self._font(14),
        )
        self.api_key_entry.pack(side="left", fill="x", expand=True)
        self.api_key_entry.bind("<FocusOut>", self._on_api_key_changed)
        self.api_key_entry.bind("<Return>", self._on_api_key_changed)
        self._btn_paste = ctk.CTkButton(
            key_frame, text=self._s("paste_btn"), width=74, height=30, corner_radius=7,
            fg_color=UI_BUTTON_GREEN, hover_color=UI_BUTTON_GREEN_HOVER, text_color="#f1f5f0",
            text_color_disabled="#b9cbb7", font=self._font(14),
            command=self._paste_api_key,
        )
        self._btn_paste.pack(side="left", padx=(7, 0))
        self._key_visible = False
        self._btn_toggle = self._secondary_button(
            key_frame, text=self._s("show_btn"), width=74, command=self._toggle_key_vis,
        )
        self._btn_toggle.pack(side="left", padx=(6, 0))
        self._separator(body, pady=0)

        # Settings: заголовок с зелёной отметкой слева
        head = ctk.CTkFrame(body, fg_color="transparent")
        head.pack(fill="x", pady=(14, 7))
        ctk.CTkFrame(head, width=4, height=19, corner_radius=2, fg_color=UI_ACCENT).pack(
            side="left", padx=(2, 10),
        )
        self._lbl_settings = ctk.CTkLabel(
            head, text=self._s("settings_lbl"), font=self._font(18, "bold"), text_color=UI_TEXT,
        )
        self._lbl_settings.pack(side="left")

        settings = ctk.CTkFrame(body, fg_color="transparent")
        settings.pack(fill="x")

        # Mode
        self._row_mode, self._lbl_mode = self._settings_row(settings, "mode_lbl")
        self.mode_var = ctk.StringVar(value="Push-to-Talk")
        self._dropdown(
            self._row_mode, self.mode_var, ["Push-to-Talk", "Voice Activated"], UI_FIELD_SHORT,
            self._on_mode_changed,
        )

        # Hotkey: список частых клавиш и захват любого сочетания кнопкой «Изменить»
        self.hotkey_row, self._lbl_hotkey = self._settings_row(settings, "hotkey_lbl")
        self.hotkey_var = ctk.StringVar(value="F8")
        self._hotkey_menu = self._dropdown(
            self.hotkey_row, self.hotkey_var, list(HOTKEY_CHOICES), UI_FIELD_SHORT,
            self._on_hotkey_selected,
        )
        self.hotkey_capture_btn = self._secondary_button(
            self.hotkey_row, text=self._s("hotkey_change"), width=104, height=28,
            command=self._start_hotkey_capture, image=self._btn_icons["keyboard"],
        )
        self.hotkey_capture_btn.pack(side="left", padx=(7, 0))

        # Provider (Local / Groq / Gemini)
        r_provider, self._lbl_provider = self._settings_row(settings, "provider_lbl")
        self.provider_var = ctk.StringVar(value=DEFAULT_PROVIDER)
        self._dropdown(
            r_provider, self.provider_var, AVAILABLE_PROVIDERS, UI_FIELD_SHORT, self._on_provider_changed,
        )

        # Model (список зависит от провайдера — меняется через _on_provider_changed)
        r_model, self._lbl_model = self._settings_row(settings, "model_lbl")
        self.model_var = ctk.StringVar(value=LOCAL_MODEL_LABEL)
        self._model_menu = self._dropdown(
            r_model, self.model_var, [LOCAL_MODEL_LABEL], UI_FIELD_LONG, self._on_model_changed,
        )

        # Device — где работает локальная модель (для облачных провайдеров меню отключено)
        r_device, self._lbl_device = self._settings_row(settings, "device_lbl")
        self.device_var = ctk.StringVar(value=self._device_label(self._local_device))
        self._device_menu = self._dropdown(
            r_device, self.device_var, [self._device_label(d) for d in LOCAL_DEVICES], UI_FIELD_LONG,
            self._on_device_changed,
        )

        # Language (UI language)
        r_language, self._lbl_language = self._settings_row(settings, "language_lbl")
        self.language_var = ctk.StringVar(value="English")
        self._dropdown(
            r_language, self.language_var, ["English", "Russian", "Ukrainian"], UI_FIELD_LONG,
            self._on_language_changed,
        )

        # Autostart
        self.autostart_var = ctk.BooleanVar(value=False)
        self._chk_autostart = ctk.CTkCheckBox(
            settings, text=self._s("autostart_chk"), variable=self.autostart_var,
            command=self._on_autostart_changed, checkbox_width=24, checkbox_height=24,
            corner_radius=6, border_width=2, border_color=UI_BORDER, fg_color=UI_ACCENT,
            hover_color=UI_ACCENT_HOVER, checkmark_color="#ffffff", text_color=UI_TEXT,
            font=self._font(14),
        )
        self._chk_autostart.pack(anchor="w", padx=(2, 0), pady=(6, 11))
        self._separator(body, pady=0)

        # Hint
        self.hint_label = ctk.CTkLabel(
            body, text="", font=self._font(14), text_color=UI_TEXT_MUTED,
        )
        self.hint_label.pack(pady=(12, 2))

        # Status: цветная точка и текст одного цвета
        status_row = ctk.CTkFrame(body, fg_color="transparent")
        status_row.pack(pady=(0, 8))
        self._status_dot = ctk.CTkLabel(
            status_row, text="●", font=self._font(17), text_color="#4CAF50",
        )
        self._status_dot.pack(side="left", padx=(0, 8))
        self.status_label = ctk.CTkLabel(
            status_row, text=self._s("status_ready"),
            font=self._font(18, "bold"), text_color="#4CAF50",
        )
        self.status_label.pack(side="left")

        # History + Logs
        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x", pady=(0, 20))
        btn_row.grid_columnconfigure((0, 1), weight=1, uniform="buttons")
        self._btn_history = self._secondary_button(
            btn_row, text=self._s("history_btn"), width=200, height=32,
            command=self._show_history, image=self._btn_icons["clock"],
        )
        self._btn_history.grid(row=0, column=0, sticky="ew", padx=(0, 7))
        self._btn_logs = self._secondary_button(
            btn_row, text=self._s("logs_btn"), width=200, height=32,
            command=self._show_logs, image=self._btn_icons["document"],
        )
        self._btn_logs.grid(row=0, column=1, sticky="ew", padx=(7, 0))

    def _apply_window_icon(self, state: str = "idle"):
        """Значок окна (заголовок и панель задач) — тот же, что в трее, со своим состоянием."""
        if self._window_icon_state == state:
            return
        photos = self._window_icon_photos.get(state)
        if photos is None:
            photos = [ImageTk.PhotoImage(_draw_app_icon(size, state), master=self.root)
                      for size in WINDOW_ICON_SIZES]
            self._window_icon_photos[state] = photos
        try:
            self.root.wm_iconphoto(False, *photos)
            self._window_icon_state = state
        except tk.TclError:
            pass

    def _reapply_window_icon(self):
        self._window_icon_state = None
        self._apply_window_icon(self._tray_state)

    # =====================================================================
    # Overlay (History / Logs)
    # =====================================================================

    def _build_overlay(self):
        self._overlay_frame = ctk.CTkFrame(self.root, corner_radius=0, fg_color=UI_BG)
        header = ctk.CTkFrame(self._overlay_frame, fg_color="transparent")
        header.pack(fill="x", padx=14, pady=(12, 8))
        self._overlay_title = ctk.CTkLabel(
            header, text="", font=self._font(19, "bold"), text_color=UI_TEXT,
        )
        self._overlay_title.pack(side="left")
        self._secondary_button(
            header, text="✕", width=34, height=30, command=self._close_overlay,
        ).pack(side="right")

        # Обычный tkinter.Text — надёжное выделение и Ctrl+C
        text_frame = tk.Frame(self._overlay_frame, bg=UI_FIELD, highlightthickness=1,
                              highlightbackground=UI_BORDER, highlightcolor=UI_BORDER)
        text_frame.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        scrollbar = ctk.CTkScrollbar(text_frame, fg_color=UI_FIELD, button_color=UI_BORDER,
                                     button_hover_color=UI_TEXT_DISABLED)
        scrollbar.pack(side="right", fill="y")
        self._overlay_text = tk.Text(
            text_frame,
            font=("Consolas", 12),
            wrap="word",
            bg=UI_FIELD,
            fg=UI_TEXT,
            insertbackground=UI_TEXT,
            selectbackground=UI_ACCENT,
            selectforeground="white",
            yscrollcommand=scrollbar.set,
            relief="flat",
            borderwidth=0,
            padx=4,
            pady=4,
        )
        self._overlay_text.pack(side="left", fill="both", expand=True)
        scrollbar.configure(command=self._overlay_text.yview)
        # Readonly: блокировать редактирование, разрешить выделение и копирование
        self._overlay_text.bind("<Key>", self._on_overlay_key)
        self._overlay_text.bind("<Control-c>", self._on_overlay_copy)
        self._overlay_text.bind("<Control-a>", self._on_overlay_select_all)
        # Правая кнопка мыши — контекстное меню
        self._overlay_text.bind("<Button-3>", self._on_overlay_rclick)
        self._overlay_menu = tk.Menu(self._overlay_text, tearoff=0)

    def _on_overlay_key(self, event):
        """Readonly: блокировать редактирование, разрешить навигацию и Ctrl+комбинации."""
        # Пропустить модификаторы
        if event.keysym in ('Control_L', 'Control_R', 'Shift_L', 'Shift_R',
                            'Alt_L', 'Alt_R', 'Caps_Lock'):
            return
        # Ctrl+клавиша — обрабатываем по keycode (работает на ЛЮБОЙ раскладке)
        if event.state & 0x4:  # Control modifier
            if event.keycode == 67:  # физическая клавиша C
                self._do_copy()
                return "break"
            if event.keycode == 65:  # физическая клавиша A
                self._overlay_text.tag_add("sel", "1.0", "end")
                return "break"
            return
        # Навигация
        if event.keysym in ('Left', 'Right', 'Up', 'Down', 'Home', 'End',
                            'Prior', 'Next'):
            return
        return "break"

    def _on_overlay_copy(self, event):
        """Ctrl+C (латинская раскладка)."""
        self._do_copy()
        return "break"

    def _on_overlay_select_all(self, event):
        """Ctrl+A (латинская раскладка)."""
        self._overlay_text.tag_add("sel", "1.0", "end")
        return "break"

    def _do_copy(self):
        """Скопировать выделенный текст в clipboard."""
        try:
            selected = self._overlay_text.get("sel.first", "sel.last")
            self.root.clipboard_clear()
            self.root.clipboard_append(selected)
        except tk.TclError:
            pass

    def _on_overlay_rclick(self, event):
        """Правая кнопка мыши — контекстное меню."""
        menu = self._overlay_menu
        menu.delete(0, "end")
        has_sel = False
        try:
            self._overlay_text.get("sel.first", "sel.last")
            has_sel = True
        except tk.TclError:
            pass
        menu.add_command(
            label=self._s("copy_sel") if has_sel else self._s("copy_sel"),
            command=self._copy_selection,
            state="normal" if has_sel else "disabled",
        )
        menu.add_command(
            label=self._s("select_all"),
            command=lambda: self._overlay_text.tag_add("sel", "1.0", "end"),
        )
        menu.tk_popup(event.x_root, event.y_root)

    def _copy_selection(self):
        """Скопировать выделенный текст (для контекстного меню)."""
        self._do_copy()

    def _show_history(self):
        self._overlay_title.configure(text=self._s("history_btn"))
        self._overlay_text.config(state="normal")
        self._overlay_text.delete("1.0", "end")
        if not self._history:
            self._overlay_text.insert("end", self._s("no_history"))
        else:
            for entry in reversed(self._history):
                self._overlay_text.insert("end", f"[{entry['time']}]  {entry['text']}\n\n")
        self._overlay_frame.place(x=0, y=0, relwidth=1, relheight=1)
        self._overlay_frame.lift()
        self._overlay_text.focus_set()

    def _show_logs(self):
        self._overlay_title.configure(text=self._s("logs_btn"))
        self._overlay_text.config(state="normal")
        self._overlay_text.delete("1.0", "end")
        try:
            log_path = os.path.join(APP_DIR, "debug.log")
            with open(log_path, "r", encoding="utf-8") as f:
                content = f.read()
            self._overlay_text.insert("end", content if content else self._s("no_logs"))
        except Exception:
            self._overlay_text.insert("end", self._s("no_logs"))
        self._overlay_text.see("end")
        self._overlay_frame.place(x=0, y=0, relwidth=1, relheight=1)
        self._overlay_frame.lift()
        self._overlay_text.focus_set()

    def _close_overlay(self):
        self._overlay_frame.place_forget()

    # =====================================================================
    # GUI helpers
    # =====================================================================

    def _paste_api_key(self):
        try:
            self.api_key_var.set(self.root.clipboard_get().strip())
            self._on_api_key_changed(None)
        except Exception:
            pass

    def _toggle_key_vis(self):
        self._key_visible = not self._key_visible
        self.api_key_entry.configure(show="" if self._key_visible else "•")
        self._btn_toggle.configure(text=self._s("hide_btn" if self._key_visible else "show_btn"))

    def _on_model_changed(self, value):
        if self._provider == LOCAL_PROVIDER:
            engine = next((e for e in LOCAL_ENGINES if LOCAL_ENGINE_LABELS[e] == value), None)
            if engine is None:
                return
            with self._local_state_lock:
                if engine == self._local_engine:
                    return
                self._local_engine = engine
            self._log("info", f"Local model changed to: {engine}")
            self._apply_provider_ui()
            self._auto_save()
            self._start_local_model_load()
            return
        if self._provider == "Groq":
            self._groq_model = value
        else:
            self._gemini_model = value
        self._log("info", f"{self._provider} model changed to: {value}")
        self._auto_save()

    def _on_provider_changed(self, value):
        self._provider = value
        self._log("info", f"Provider changed to: {value}")
        self._apply_provider_ui()
        if value == LOCAL_PROVIDER:
            self._start_local_model_load()
        self._auto_save()

    def _device_label(self, device: str) -> str:
        return self._s("device_gpu" if device == LOCAL_DEVICE_GPU else "device_cpu")

    def _on_device_changed(self, value):
        device = next((d for d in LOCAL_DEVICES if self._device_label(d) == value), None)
        if device is None:
            return
        with self._local_state_lock:
            if device == self._local_device:
                return
            self._local_device = device
        self._log("info", f"Local device changed to: {device}")
        self._auto_save()
        if self._provider == LOCAL_PROVIDER:
            self._start_local_model_load()

    def _apply_provider_ui(self):
        # Модель Телеграма работает только на процессоре — выбор устройства относится к GigaAM.
        device_choice = self._provider == LOCAL_PROVIDER and self._local_engine == LOCAL_ENGINE_GIGAAM
        self._device_menu.configure(state="normal" if device_choice else "disabled")
        if self._provider == LOCAL_PROVIDER:
            self._model_menu.configure(values=[LOCAL_ENGINE_LABELS[e] for e in LOCAL_ENGINES])
            self.model_var.set(LOCAL_ENGINE_LABELS[self._local_engine])
            self.api_key_var.set("")
            self.api_key_entry.configure(
                state="disabled", placeholder_text=self._s("local_key_hint")
            )
            self._btn_paste.configure(state="disabled")
            self._btn_toggle.configure(state="disabled")
            if self._local_state == "ready":
                self._set_status("status_ready", "#4CAF50")
            elif self._local_state == "failed":
                self._set_status("status_model_error", "#F44336")
            else:
                self._set_status("status_model_loading", "#FF9800", tray_state="processing")
            return

        self.api_key_entry.configure(state="normal")
        self._btn_paste.configure(state="normal")
        self._btn_toggle.configure(state="normal")
        if self._provider == "Groq":
            self._model_menu.configure(values=GROQ_MODELS)
            self.model_var.set(self._groq_model)
            self.api_key_var.set(self._groq_api_key)
            self.api_key_entry.configure(placeholder_text="Paste your Groq API key (gsk_...)")
            active_client = self._groq_client
        else:
            self._model_menu.configure(values=GEMINI_MODELS)
            self.model_var.set(self._gemini_model)
            self.api_key_var.set(self._gemini_api_key)
            self.api_key_entry.configure(placeholder_text="Paste your Gemini API key (AIza...)")
            active_client = self._gemini_client
        if active_client:
            self._set_status("status_ready", "#4CAF50")
        else:
            self._set_status("status_api_key", "#F44336")

    def _on_mode_changed(self, value):
        if value == "Voice Activated":
            self.hotkey_row.pack_forget()
        else:
            self.hotkey_row.pack(fill="x", pady=2, after=self._row_mode)
        self._mode = value
        self._apply_mode()
        self._update_hint()
        self._auto_save()

    def _on_language_changed(self, value):
        self._ui_lang = value
        self._apply_ui_language()
        self._auto_save()

    def _on_autostart_changed(self):
        self._auto_save()

    def _on_api_key_changed(self, event):
        if self._provider == LOCAL_PROVIDER:
            return
        api_key = self.api_key_var.get().strip()
        if api_key:
            if self._provider == "Groq":
                self._groq_api_key = api_key
                self._configure_groq(api_key)
            else:
                self._gemini_api_key = api_key
                self._configure_gemini(api_key)
            self._set_status("status_ready", "#4CAF50")
        self._auto_save()

    def _auto_save(self):
        try:
            with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
                json.dump({
                    "settings_version": SETTINGS_VERSION,
                    "provider": self.provider_var.get(),
                    "local_device": self._local_device,
                    "local_model": self._local_engine,
                    "gemini_api_key": self._gemini_api_key,
                    "groq_api_key": self._groq_api_key,
                    "gemini_model": self._gemini_model,
                    "groq_model": self._groq_model,
                    "hotkey": self.hotkey_var.get(),
                    "language": self.language_var.get(),
                    "mode": self.mode_var.get(),
                }, f, indent=2)
        except IOError:
            pass
        try:
            _set_autostart(self.autostart_var.get())
        except Exception:
            pass

    def _update_hint(self):
        if self._mode == "Voice Activated":
            self.hint_label.configure(text=self._s("hint_vad"))
        else:
            name = self.hotkey_var.get()
            self.hint_label.configure(text=self._s("hint_ptt", name=name))

    def _set_status(self, key: str, color: str = "gray", tray_state: str = None, **fmt):
        """Установить статус по ключу локализации."""
        self._status_key = key
        self._status_fmt = dict(fmt)
        text = self._s(key, **fmt)
        self.status_label.configure(text=text, text_color=color)
        self._status_dot.configure(text_color=color)
        # Определяем состояние трея
        if tray_state:
            state = tray_state
        elif "recording" in key:
            state = "recording"
        elif "processing" in key or "pasted" in key or "ready_in" in key or "wait" in key:
            state = "processing"
        else:
            state = "idle"
        self._set_tray_state(state)

    def _set_tray_state(self, state: str):
        """Значок в трее и у окна: во время записи краснеет головка микрофона. Только главный поток."""
        self._tray_state = state
        self._apply_window_icon(state)
        if self._tray_icon:
            try:
                self._tray_icon.icon = _create_tray_image(state)
            except Exception:
                pass

    def _ui(self, fn):
        if not self._shutdown.is_set():
            self.root.after(0, fn)

    def _log(self, level: str, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        try:
            log_path = os.path.join(APP_DIR, "debug.log")
            with open(log_path, "a", encoding="utf-8") as f:
                f.write(f"[{ts}] [{level.upper()}] {msg}\n")
        except Exception:
            pass

    # =====================================================================
    # Hotkey capture
    # =====================================================================

    def _start_hotkey_capture(self):
        self._hotkey_before_capture = self.hotkey_var.get()
        self.hotkey_var.set(self._s("capture_prompt"))
        self.hotkey_capture_btn.configure(state="disabled")
        self._capture_modifiers = set()

        def on_press(key):
            if key == keyboard.Key.esc:
                self.root.after(0, self._cancel_hotkey_capture)
                return False
            if _is_modifier(key):
                self._capture_modifiers.add(_modifier_name(key))
                return
            key_name = _key_to_name(key)
            mods = sorted(self._capture_modifiers)
            hotkey_str = "+".join(mods + [key_name]) if mods else key_name
            self.root.after(0, lambda k=key, m=mods, s=hotkey_str: self._apply_captured_hotkey(k, m, s))
            return False

        capture_listener = keyboard.Listener(on_press=on_press)
        capture_listener.daemon = True
        capture_listener.start()

    def _cancel_hotkey_capture(self):
        current = self.hotkey_var.get()
        if current == self._s("capture_prompt"):
            # Список клавиш показывает значение: после отмены — прежняя клавиша, а не всегда F8.
            self.hotkey_var.set(getattr(self, "_hotkey_before_capture", "") or "F8")
        self.hotkey_capture_btn.configure(state="normal")

    def _sync_hotkey_menu(self):
        """В списке клавиш F1-F12; сочетание, пойманное кнопкой «Изменить», добавляется в его конец."""
        current = self.hotkey_var.get()
        extra = [current] if current and current not in HOTKEY_CHOICES else []
        self._hotkey_menu.configure(values=HOTKEY_CHOICES + extra)

    def _on_hotkey_selected(self, value):
        key, mods = _parse_hotkey_str(value)
        self._apply_captured_hotkey(key, sorted(mods), value)

    def _apply_captured_hotkey(self, key, mods: list, hotkey_str: str):
        self._hotkey_key = key
        self._hotkey_modifiers = set(mods)
        self.hotkey_var.set(hotkey_str)
        self._sync_hotkey_menu()
        self.hotkey_capture_btn.configure(state="normal")
        self._pressed_modifiers.clear()
        self._apply_mode()
        self._auto_save()
        self._update_hint()
        self._log("info", f"Hotkey changed to: {hotkey_str}")

    # =====================================================================
    # History persistence
    # =====================================================================

    def _load_history(self):
        if os.path.exists(HISTORY_FILE):
            try:
                with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                    self._history = json.load(f)
            except (json.JSONDecodeError, IOError):
                self._history = []

    def _save_history_entry(self, text: str):
        entry = {"time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "text": text}
        self._history.append(entry)
        if len(self._history) > 500:
            self._history = self._history[-500:]
        try:
            with open(HISTORY_FILE, "w", encoding="utf-8") as f:
                json.dump(self._history, f, ensure_ascii=False, indent=1)
        except IOError:
            pass

    # =====================================================================
    # Settings persistence
    # =====================================================================

    def _load_settings(self):
        data = {}
        if os.path.exists(SETTINGS_FILE):
            try:
                with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
            except (json.JSONDecodeError, IOError):
                pass

        # Миграция старого формата: api_key → gemini_api_key, model → gemini_model
        if "api_key" in data and "gemini_api_key" not in data:
            data["gemini_api_key"] = data.pop("api_key")
        if "model" in data and "gemini_model" not in data:
            data["gemini_model"] = data.pop("model")

        self._gemini_api_key = data.get("gemini_api_key", "")
        self._groq_api_key = data.get("groq_api_key", "")

        # Миграция старых имён моделей Gemini
        gemini_model = data.get("gemini_model", DEFAULT_GEMINI_MODEL)
        if gemini_model == "gemini-3-flash":
            gemini_model = "gemini-3-flash-preview"
        if gemini_model in GEMINI_MODELS:
            self._gemini_model = gemini_model

        groq_model = data.get("groq_model", DEFAULT_GROQ_MODEL)
        if groq_model in GROQ_MODELS:
            self._groq_model = groq_model

        try:
            settings_version = int(data.get("settings_version", 0))
        except (TypeError, ValueError):
            settings_version = 0

        provider = data.get("provider", DEFAULT_PROVIDER)
        if provider not in AVAILABLE_PROVIDERS:
            provider = DEFAULT_PROVIDER
        # Однократный переход старых установок на бесплатный локальный движок.
        if settings_version < SETTINGS_VERSION:
            provider = LOCAL_PROVIDER
        self._provider = provider
        self.provider_var.set(provider)
        # Нет поля в старых настройках — видеокарта; без неё загрузка сама перейдёт на процессор.
        device = data.get("local_device", DEFAULT_LOCAL_DEVICE)
        self._local_device = device if device in LOCAL_DEVICES else DEFAULT_LOCAL_DEVICE
        engine = data.get("local_model", DEFAULT_LOCAL_ENGINE)
        self._local_engine = engine if engine in LOCAL_ENGINES else DEFAULT_LOCAL_ENGINE
        self._apply_provider_ui()

        hotkey_str = data.get("hotkey", "F8")
        self._hotkey_key, self._hotkey_modifiers = _parse_hotkey_str(hotkey_str)
        self.hotkey_var.set(hotkey_str)
        self._sync_hotkey_menu()

        # Language = UI language; old "Auto" → "English"
        lang = data.get("language", "English")
        if lang not in UI_STRINGS:
            lang = "English"
        self.language_var.set(lang)
        self._ui_lang = lang

        mode = data.get("mode", "Push-to-Talk")
        if mode in ("Push-to-Talk", "Voice Activated"):
            self.mode_var.set(mode)
        self._mode = self.mode_var.get()

        self.autostart_var.set(_is_autostart_enabled())
        self._on_mode_changed(self._mode)

        # Конфигурируем оба клиента если ключи есть — пользователь может переключаться между ними
        if self._gemini_api_key:
            self._configure_gemini(self._gemini_api_key)
        if self._groq_api_key:
            self._configure_groq(self._groq_api_key)

        active_client = self._groq_client if provider == "Groq" else self._gemini_client
        if provider != LOCAL_PROVIDER and active_client:
            self._set_status("status_ready", "#4CAF50")

        self._apply_ui_language()
        self._update_hint()

    def _configure_gemini(self, api_key: str):
        try:
            self._gemini_client = genai.Client(api_key=api_key)
        except Exception as e:
            self._log("error", f"Gemini configure failed: {e}")
            self._gemini_client = None

    def _configure_groq(self, api_key: str):
        if not GROQ_AVAILABLE:
            self._log("error", "groq package not installed — run: pip install groq")
            self._groq_client = None
            return
        try:
            self._groq_client = Groq(api_key=api_key)
        except Exception as e:
            self._log("error", f"Groq configure failed: {e}")
            self._groq_client = None

    # =====================================================================
    # Local GigaAM model
    # =====================================================================

    def _local_choice_loaded(self, engine: str, device: str) -> bool:
        """Совпадает ли выбор (модель и устройство) с тем, под который собрана модель; у модели
        Телеграма устройство одно — процессор, поэтому для неё сверяется только сама модель."""
        if engine != self._local_engine:
            return False
        return engine == LOCAL_ENGINE_TINYASR or device == self._local_device

    def _start_local_model_load(self):
        with self._local_state_lock:
            if self._local_loader_busy:
                return  # поток загрузки сверит выбранные модель и устройство перед выходом
            if self._local_state == "ready" and self._local_choice_loaded(
                self._local_loaded_engine, self._local_loaded_device
            ):
                return
            # Смена устройства у готовой модели: прежняя продолжает распознавать, пока грузится новая.
            if self._local_state != "ready":
                self._local_state = "loading"
                self._local_error = ""
                self._local_ready.clear()
            self._local_loader_busy = True

        if self._provider == LOCAL_PROVIDER:
            self._set_status("status_model_loading", "#FF9800", tray_state="processing")
        self._local_load_thread = threading.Thread(
            target=self._load_local_model,
            name="VoiceTyperLocalModel",
            daemon=True,
        )
        self._local_load_thread.start()

    def _ensure_local_model_files(self, directory, repo, revision, files, url_template=None):
        os.makedirs(directory, exist_ok=True)
        for filename, expected_hash in files.items():
            target = os.path.join(directory, filename)
            if os.path.isfile(target) and _file_sha256(target) == expected_hash:
                continue
            if self._shutdown.is_set():
                raise RuntimeError("application is shutting down")

            temp_path = target + ".download"
            if url_template:
                url = url_template.format(repo=repo, revision=revision, filename=filename)
            else:
                url = f"https://huggingface.co/{repo}/resolve/{revision}/{filename}?download=true"
            self._log("info", f"Downloading local model file: {filename}")
            try:
                request = urllib.request.Request(url, headers={"User-Agent": "VoiceTyper/2"})
                with urllib.request.urlopen(request, timeout=60) as response, open(temp_path, "wb") as output:
                    while True:
                        chunk = response.read(1024 * 1024)
                        if not chunk:
                            break
                        if self._shutdown.is_set():
                            raise RuntimeError("application is shutting down")
                        output.write(chunk)

                actual_hash = _file_sha256(temp_path)
                if actual_hash != expected_hash:
                    raise RuntimeError(f"checksum mismatch for {filename}")
                os.replace(temp_path, target)
            finally:
                if os.path.exists(temp_path):
                    try:
                        os.remove(temp_path)
                    except OSError:
                        pass

    def _load_local_model(self):
        # Модель или устройство могли сменить во время загрузки: тогда модель собирается заново. Флаг
        # загрузчика снимается под тем же замком, где сверяется выбор, чтобы смена в этот момент не потерялась.
        try:
            while True:
                engine, device = self._local_engine, self._local_device
                self._load_local_model_on(device)
                with self._local_state_lock:
                    if self._local_choice_loaded(engine, device) or self._shutdown.is_set():
                        self._local_loader_busy = False
                        return
                self._log(
                    "info",
                    f"Local choice changed during load, reloading {self._local_engine} on {self._local_device}",
                )
        except BaseException:
            with self._local_state_lock:
                self._local_loader_busy = False
            raise

    @staticmethod
    def _local_session_options(gpu: bool):
        options = ort.SessionOptions()
        options.intra_op_num_threads = LOCAL_ASR_THREADS
        options.add_session_config_entry("session.intra_op.allow_spinning", "0")
        if gpu:
            # DirectML не поддерживает шаблоны памяти и параллельное выполнение графа.
            options.enable_mem_pattern = False
            options.execution_mode = ort.ExecutionMode.ORT_SEQUENTIAL
        return options

    def _load_gigaam(self, device: str, cpu_options):
        """GigaAM на выбранном устройстве. Возвращает (модель, фактическое устройство)."""
        if device == LOCAL_DEVICE_GPU:
            if LOCAL_GPU_PROVIDER not in ort.get_available_providers():
                self._log("warn", "Local GPU unavailable: DirectML runtime is not installed, using CPU")
            else:
                try:
                    model = onnx_asr.load_model(
                        LOCAL_MODEL_NAME,
                        LOCAL_MODEL_DIR,
                        quantization=LOCAL_MODEL_QUANTIZATION,
                        providers=[LOCAL_GPU_PROVIDER, "CPUExecutionProvider"],
                        sess_options=self._local_session_options(gpu=True),
                    )
                    self._prepare_gpu_asr(model)
                    return model, LOCAL_DEVICE_GPU
                except Exception as e:
                    self._log("warn", f"Local GPU load failed, using CPU: {str(e)[:300]}")
        model = onnx_asr.load_model(
            LOCAL_MODEL_NAME,
            LOCAL_MODEL_DIR,
            quantization=LOCAL_MODEL_QUANTIZATION,
            providers=["CPUExecutionProvider"],
            sess_options=cpu_options,
        )
        return model, LOCAL_DEVICE_CPU

    def _prepare_gpu_asr(self, model):
        """Кодировщик на видеокарте с входом одной длины; декодер и joint RNN-T — на процессор.

        onnx-asr 0.12.0 создаёт все три сессии с одними провайдерами, поэтому две мелкие
        пересоздаются здесь (закрытые поля GigaamV2Rnnt; версия onnx-asr закреплена в requirements).
        Без этих полей модель остаётся рабочей, только медленнее.
        """
        asr = getattr(model, "asr", None)
        if asr is None or not all(hasattr(asr, name) for name in ("_decoder", "_joiner", "_encode")):
            self._log("warn", "Local GPU: RNN-T layout not found, running without GPU tuning")
            return
        options = ort.SessionOptions()
        options.intra_op_num_threads = 1
        suffix = f".{LOCAL_MODEL_QUANTIZATION}" if LOCAL_MODEL_QUANTIZATION else ""
        prefix = os.path.join(LOCAL_MODEL_DIR, "v3_e2e_rnnt")
        asr._decoder = ort.InferenceSession(f"{prefix}_decoder{suffix}.onnx", options, providers=["CPUExecutionProvider"])
        asr._joiner = ort.InferenceSession(f"{prefix}_joint{suffix}.onnx", options, providers=["CPUExecutionProvider"])
        _pad_encoder_input(asr, LOCAL_GPU_FEATURE_FRAMES)
        # Первый запуск закрепляет быструю длину — делаем его сразу, а не на первой фразе.
        model.recognize(np.zeros(SAMPLE_RATE, dtype=np.float32), sample_rate=SAMPLE_RATE)

    def _load_tinyasr(self) -> "_TinyAsrModel":
        """Модель Телеграма: файлы с закреплённой ревизии GitHub по SHA-256, затем загрузка в tinyasr.dll."""
        self._ensure_local_model_files(
            TINYASR_MODEL_DIR,
            TINYASR_REPO,
            TINYASR_REVISION,
            TINYASR_FILES,
            url_template=TINYASR_URL_TEMPLATE,
        )
        with open(os.path.join(TINYASR_MODEL_DIR, TINYASR_ASR_FILE), "rb") as f:
            asr_bytes = gzip.decompress(f.read())
        with open(os.path.join(TINYASR_MODEL_DIR, TINYASR_VAD_FILE), "rb") as f:
            vad_bytes = gzip.decompress(f.read())
        return _TinyAsrModel(_tinyasr_dll_path(), asr_bytes, vad_bytes, LOCAL_ASR_THREADS, TINYASR_LANGS)

    def _load_local_model_on(self, device: str):
        engine = self._local_engine
        name = LOCAL_ENGINE_NAMES[engine]
        if not LOCAL_ASR_AVAILABLE:
            self._finish_local_model_error("onnx-asr or numpy package is not installed", name)
            return

        started = time.perf_counter()
        try:
            session_options = self._local_session_options(gpu=False)
            if engine == LOCAL_ENGINE_TINYASR:
                model, active_device = self._load_tinyasr(), LOCAL_DEVICE_CPU
                long_model = _TinyAsrLong(model)   # длинную запись движок делит сам
            else:
                self._ensure_local_model_files(
                    LOCAL_MODEL_DIR,
                    LOCAL_MODEL_REPO,
                    LOCAL_MODEL_REVISION,
                    LOCAL_MODEL_FILES,
                )
                model, active_device = self._load_gigaam(device, session_options)
                long_model = None

            # Silero VAD нужен обеим моделям: по нему режется живое распознавание во время записи,
            # а у GigaAM ещё и длинная запись.
            vad_model = None
            try:
                self._ensure_local_model_files(
                    LOCAL_VAD_DIR,
                    LOCAL_VAD_REPO,
                    LOCAL_VAD_REVISION,
                    LOCAL_VAD_FILES,
                )
                vad_model = onnx_asr.load_vad(
                    "silero",
                    LOCAL_VAD_DIR,
                    providers=["CPUExecutionProvider"],
                    sess_options=session_options,
                )
                if long_model is None:
                    long_model = model.with_vad(vad_model, batch_size=1, **LOCAL_VAD_OPTIONS)
            except Exception as e:
                self._log("warn", f"Local VAD unavailable: {str(e)[:300]}")

            if self._shutdown.is_set():
                return
            with self._local_state_lock:
                self._local_model = model
                self._local_vad_model = vad_model
                self._local_long_model = long_model
                self._local_loaded_device = device
                self._local_loaded_engine = engine
                self._local_state = "ready"
                self._local_error = ""
                self._local_ready.set()

            elapsed = time.perf_counter() - started
            if engine == LOCAL_ENGINE_TINYASR:
                self._log(
                    "info",
                    f"Local tinyasr ready in {elapsed:.2f}s, version={model.version} langs={TINYASR_LANGS} "
                    f"threads={LOCAL_ASR_THREADS} revision={TINYASR_REVISION[:7]}",
                )
            else:
                encoder = getattr(getattr(model, "asr", None), "_encoder", None)
                encoder_providers = encoder.get_providers() if encoder is not None else "?"
                self._log(
                    "info",
                    f"Local GigaAM ready in {elapsed:.2f}s, requested={device} active={active_device} "
                    f"encoder={encoder_providers}",
                )
            gpu_fallback = (engine == LOCAL_ENGINE_GIGAAM and device == LOCAL_DEVICE_GPU
                            and active_device != LOCAL_DEVICE_GPU)
            if not self._shutdown.is_set():
                self._ui(lambda: (self._set_status("status_gpu_fallback", "#FF9800") if gpu_fallback
                                  else self._set_status("status_ready", "#4CAF50"))
                         if self._provider == LOCAL_PROVIDER else None)
        except Exception as e:
            with self._local_state_lock:
                keep_previous = self._local_state == "ready"
                same_engine = self._local_loaded_engine == engine
            if keep_previous:
                # Не удалась только смена модели или устройства: прежняя модель продолжает работать.
                # Не загрузилась другая модель — статус ошибки: иначе диктовка молча шла бы прежней.
                self._log("error", f"Local {name} reload on {device} failed, previous model kept: {str(e)[:300]}")
                status, color = ("status_ready", "#4CAF50") if same_engine else ("status_model_error", "#F44336")
                if not self._shutdown.is_set():
                    self._ui(lambda: self._set_status(status, color)
                             if self._provider == LOCAL_PROVIDER else None)
                return
            self._finish_local_model_error(str(e), name)

    def _finish_local_model_error(self, error: str, name: str = "GigaAM"):
        with self._local_state_lock:
            self._local_state = "failed"
            self._local_error = error[:500]
            self._local_ready.set()
        self._log("error", f"Local {name} load failed: {error[:500]}")
        if not self._shutdown.is_set():
            self._ui(lambda: self._set_status("status_model_error", "#F44336")
                     if self._provider == LOCAL_PROVIDER else None)

    # =====================================================================
    # Mode switching
    # =====================================================================

    def _apply_mode(self):
        if self._key_held:
            self._on_key_release(self._hotkey_key)
        self._vad_stop.set()
        if self._vad_thread and self._vad_thread.is_alive():
            self._vad_thread.join(timeout=3)

        if self._listener:
            self._listener.stop()
            self._listener = None

        self._pressed_modifiers.clear()

        if self._mode == "Voice Activated":
            self._start_vad()
        else:
            self._start_hotkey_listener()

        self._log("info", f"Mode: {self._mode}")

    # =====================================================================
    # Push-to-Talk
    # =====================================================================

    def _start_hotkey_listener(self):
        self._listener = keyboard.Listener(
            on_press=self._on_key_press,
            on_release=self._on_key_release,
        )
        self._listener.daemon = True
        self._listener.start()

    def _on_key_press(self, key):
        if _is_modifier(key):
            self._pressed_modifiers.add(_modifier_name(key))
            return

        if key != self._hotkey_key:
            return
        if self._pressed_modifiers != self._hotkey_modifiers:
            return

        # Если cooldown — не начинать запись, показать сколько ждать
        if time.time() < self._cooldown_until:
            remaining = int(self._cooldown_until - time.time()) + 1
            self._ui(lambda r=remaining: self._set_status(
                "status_ready_in", "#FF9800", tray_state="processing", n=r
            ))
            return

        if self._key_held:
            return
        # Если идёт retry — отменить его, lock освободится сам
        if not self._processing_lock.acquire(blocking=False):
            self._cancel_retry.set()
            return
        # Владение передаётся обработчику при отпускании клавиши. Между записью,
        # завершением live и вставкой не может вклиниться другая транскрипция.

        self._target_hwnd = self._user32.GetForegroundWindow()
        self._log("info", f"PTT start, target: {_get_window_title(self._user32, self._target_hwnd)}")
        self._key_held = True
        self.is_recording = True
        self._record_until = None
        self.audio_frames = []
        self._record_thread = threading.Thread(
            target=self._record_loop,
            name="VoiceTyperRecording",
            daemon=True,
        )
        self._record_thread.start()
        self._live = self._start_live_transcription(self.audio_frames)
        self._ui(lambda: self._set_status("status_recording", "#F44336"))

    def _on_key_release(self, key):
        if _is_modifier(key):
            self._pressed_modifiers.discard(_modifier_name(key))
            return
        if key != self._hotkey_key or not self._key_held:
            return
        self._key_held = False
        # Запись не обрывается по клавише: поток микрофона дописывает хвост и сам выходит,
        # статус «Обработка» он ставит сам; обработчик ждёт его завершения.
        self._record_until = time.monotonic() + PTT_RELEASE_TAIL_SECONDS
        live, self._live = self._live, None
        if live is not None:
            live.stop.set()
        threading.Thread(
            target=lambda: self._process_and_paste(wait_for_recording=True, live=live, lock_owned=True),
            name="VoiceTyperProcessing",
            daemon=True,
        ).start()

    # =====================================================================
    # Voice Activated (VAD)
    # =====================================================================

    def _start_vad(self):
        if self._vad_processing_thread is None or not self._vad_processing_thread.is_alive():
            self._vad_processing_thread = threading.Thread(
                target=self._process_vad_jobs, name="VoiceTyperVADProcessing", daemon=True,
            )
            self._vad_processing_thread.start()
        # Старый поток сохраняет свой сигнал остановки при быстром переключении режима.
        self._vad_stop = threading.Event()
        self._vad_thread = threading.Thread(target=self._vad_loop, args=(self._vad_stop,), daemon=True)
        self._vad_thread.start()
        self._log("info", "VAD started")

    def _process_vad_jobs(self):
        while not self._shutdown.is_set():
            try:
                frames, hwnd = self._vad_jobs.get(timeout=0.2)
            except queue.Empty:
                continue
            try:
                self._process_and_paste(frames=frames, hwnd=hwnd)
            finally:
                self._vad_jobs.task_done()

    def _vad_loop(self, stop):
        try:
            stream = self.audio.open(
                format=AUDIO_FORMAT, channels=CHANNELS,
                rate=SAMPLE_RATE, input=True,
                frames_per_buffer=CHUNK_SIZE,
            )
        except Exception as e:
            self._log("error", f"VAD mic: {e}")
            self._ui(lambda: self._set_status("status_api_error", "#F44336"))
            return

        recording = False
        frames: list[bytes] = []
        silence_start = 0.0
        speech_start = 0.0
        target_hwnd = None

        try:
            while not stop.is_set() and not self._shutdown.is_set():
                try:
                    data = stream.read(CHUNK_SIZE, exception_on_overflow=False)
                except Exception:
                    if stop.wait(0.1):
                        break
                    continue

                level = _rms(data)

                if not recording:
                    if level > VAD_SPEECH_THRESHOLD:
                        fg = self._user32.GetForegroundWindow()
                        title = _get_window_title(self._user32, fg)
                        if title == WINDOW_TITLE:
                            continue
                        recording = True
                        frames = [data]
                        speech_start = time.time()
                        target_hwnd = fg
                        silence_start = 0.0
                        self._log("info", f"VAD speech detected, target: {title}")
                        self._ui(lambda: self._set_status("status_recording", "#F44336"))
                else:
                    frames.append(data)
                    if level < VAD_SPEECH_THRESHOLD:
                        if silence_start == 0.0:
                            silence_start = time.time()
                        elif time.time() - silence_start >= VAD_SILENCE_TIMEOUT:
                            recording = False
                            duration = time.time() - speech_start
                            if duration >= VAD_MIN_SPEECH_DURATION:
                                # Единственный обработчик сохраняет порядок и окно каждой фразы.
                                # Этот список больше не меняется потоком микрофона.
                                self._vad_jobs.put((frames, target_hwnd))
                                self._ui(lambda: self._set_status("status_processing", "#FF9800"))
                            else:
                                self._ui(lambda: self._set_status("status_ready", "#4CAF50"))
                            frames = []
                            silence_start = 0.0
                    else:
                        silence_start = 0.0
        finally:
            stream.stop_stream()
            stream.close()
            if recording and frames and not self._shutdown.is_set():
                self._vad_jobs.put((frames, target_hwnd))

    # =====================================================================
    # Audio recording (Push-to-Talk only)
    # =====================================================================

    def _record_loop(self):
        try:
            self.stream = self.audio.open(
                format=AUDIO_FORMAT, channels=CHANNELS,
                rate=SAMPLE_RATE, input=True,
                frames_per_buffer=CHUNK_SIZE,
            )
            while self.is_recording:
                data = self.stream.read(CHUNK_SIZE, exception_on_overflow=False)
                self.audio_frames.append(data)
                until = self._record_until
                if until is not None and time.monotonic() >= until:
                    break
            self._ui(lambda: self._set_status("status_processing", "#FF9800"))
        except Exception as e:
            self._ui(lambda: self._set_status("status_api_error", "#F44336"))
            self._log("error", f"Record: {e}")
        finally:
            self.is_recording = False
            if self.stream:
                try:
                    self.stream.stop_stream()
                    self.stream.close()
                except Exception:
                    pass
                self.stream = None

    # =====================================================================
    # Live transcription during Push-to-Talk recording
    # =====================================================================

    def _start_live_transcription(self, frames: list):
        """Запустить распознавание закрытых отрезков, пока клавиша ещё зажата. None = обычный путь."""
        if self._provider != LOCAL_PROVIDER or np is None:
            return None
        if self._local_state != "ready" or self._local_model is None or self._local_vad_model is None:
            return None
        live = _LiveTranscription(frames)
        live.thread = threading.Thread(
            target=self._live_transcribe_loop,
            args=(live,),
            name="VoiceTyperLive",
            daemon=True,
        )
        live.thread.start()
        return live

    def _live_transcribe_loop(self, live: "_LiveTranscription"):
        try:
            while not live.stop.wait(LIVE_POLL_SECONDS):
                self._live_transcribe_step(live)
        except Exception as e:
            live.failed = True
            self._log("error", f"Live transcription failed: {str(e)[:300]}")

    def _local_speech_segments(self, waveform) -> list:
        """Границы речевых отрезков (в отсчётах) по Silero VAD с теми же настройками, что у длинного пути."""
        segments = self._local_vad_model.segment_batch(
            waveform[None, :],
            np.array([waveform.size], dtype=np.int64),
            SAMPLE_RATE,
            **LOCAL_VAD_OPTIONS,
        )
        return [(int(start), int(end)) for start, end in next(iter(segments))]

    def _live_transcribe_step(self, live: "_LiveTranscription"):
        """Распознать отрезки, после которых уже записана тишина; открытый хвост остаётся на потом."""
        base = live.consumed_frames
        window_frames = math.ceil(LIVE_MAX_WINDOW_SECONDS * SAMPLE_RATE / CHUNK_SIZE)
        pending = live.frames[base:base + window_frames]
        if not pending:
            return
        if sum(len(f) for f in pending) < int(LIVE_MIN_PENDING_SECONDS * SAMPLE_RATE) * 2:
            return

        waveform = np.frombuffer(b"".join(pending), dtype="<i2").astype(np.float32) / 32768.0
        segments = _merge_close_segments(
            self._local_speech_segments(waveform),
            int(LIVE_MIN_GAP_SECONDS * SAMPLE_RATE),
            int(LOCAL_VAD_OPTIONS["max_speech_duration_s"] * SAMPLE_RATE),
        )
        guard = int(LIVE_TAIL_GUARD_SECONDS * SAMPLE_RATE)
        closed = [(s, e) for s, e in segments if e <= waveform.size - guard]
        if not closed:
            # Сдвигаем окно через ведущую тишину, сохраняя запас перед открытой речью.
            # VAD может пропустить короткое слово: непустой по уровню звук сначала
            # проверяем обычным ASR, как короткую диктовку, и только потом пропускаем.
            safe_samples = min(
                max(0, (segments[0][0] if segments else waveform.size) - guard),
                int(LOCAL_VAD_OPTIONS["max_speech_duration_s"] * SAMPLE_RATE),
            )
            frame_ends = np.cumsum([len(f) for f in pending])
            advance = int(np.searchsorted(frame_ends, safe_samples * 2, side="right"))
            if advance and not live.stop.is_set():
                pcm = _trim_pcm_silence(b"".join(pending[:advance]))
                if pcm:
                    short = np.frombuffer(pcm, dtype="<i2").astype(np.float32) / 32768.0
                    text = str(self._local_model.recognize(short, sample_rate=SAMPLE_RATE)).strip()
                    if text:
                        live.texts.append(text)
                live.consumed_frames = base + advance
            return

        frame_ends = np.cumsum([len(f) for f in pending])  # байтовые границы блоков микрофона
        started = time.perf_counter()
        done = 0
        for start, end in closed:
            if live.stop.is_set():
                break
            text = str(self._local_model.recognize(waveform[start:end], sample_rate=SAMPLE_RATE)).strip()
            if text:
                live.texts.append(text)
            live.consumed_frames = base + int(np.searchsorted(frame_ends, end * 2, side="right"))
            done += 1
        if done:
            self._log(
                "info",
                f"Live: +{done} segments asr={time.perf_counter() - started:.2f}s "
                f"consumed={live.consumed_frames * CHUNK_SIZE / SAMPLE_RATE:.1f}s texts={len(live.texts)}",
            )

    # =====================================================================
    # Transcription & paste
    # =====================================================================

    def _wait_for_worker(self, worker, label, warn_after):
        if worker is None or worker is threading.current_thread():
            return True
        deadline = time.monotonic() + warn_after
        warned = False
        while worker.is_alive():
            worker.join(timeout=0.1)
            if self._shutdown.is_set():
                return False
            if worker.is_alive() and not warned and time.monotonic() >= deadline:
                self._log("warn", f"{label} is still running; waiting without starting another transcription")
                warned = True
        return True

    def _process_and_paste(self, frames=None, hwnd=None, wait_for_recording=False, live=None, lock_owned=False):
        if not lock_owned:
            while not self._processing_lock.acquire(timeout=0.1):
                if self._shutdown.is_set():
                    return
        try:
            if self._shutdown.is_set():
                return
            if wait_for_recording:
                if not self._wait_for_worker(self._record_thread, "Recording worker", 2):
                    return
            if live is not None:
                live.stop.set()
                if not self._wait_for_worker(live.thread, "Live worker", LIVE_JOIN_TIMEOUT_SECONDS):
                    return
            while time.time() < self._cooldown_until:
                if self._shutdown.wait(0.1):
                    return
            frames_to_process = list(self.audio_frames if frames is None else frames)
            target_hwnd = self._target_hwnd if hwnd is None else hwnd
            self._do_transcribe(frames_to_process, target_hwnd, live)
        except Exception as e:
            self._log("error", f"Transcription failed: {str(e)[:300]}")
            self._ui(lambda: self._set_status("status_model_error", "#F44336"))
        finally:
            self._processing_lock.release()

    def _do_transcribe(self, frames, target_hwnd, live=None):
        if not frames:
            self._ui(lambda: self._set_status("status_no_audio", "#FF9800"))
            return

        provider = self._provider
        active_client = self._groq_client if provider == "Groq" else self._gemini_client
        if provider != LOCAL_PROVIDER and not active_client:
            self._ui(lambda: self._set_status("status_api_key", "#F44336"))
            return

        # Всё, что живое распознавание уже закрыло во время записи, повторно не распознаётся.
        prefix_text = ""
        tail_frames = frames
        if live is not None and live.usable() and live.consumed_frames > 0:
            prefix_text = " ".join(live.texts)
            tail_frames = frames[live.consumed_frames:]
            self._log(
                "info",
                f"Live: {len(live.texts)} texts ready before release, "
                f"tail={len(tail_frames) * CHUNK_SIZE / SAMPLE_RATE:.1f}s of {len(frames) * CHUNK_SIZE / SAMPLE_RATE:.1f}s",
            )

        pcm_bytes = _trim_pcm_silence(b"".join(tail_frames))
        if not pcm_bytes:
            if prefix_text:
                self._finish_transcription(prefix_text, LOCAL_PROVIDER, target_hwnd)
            else:
                self._ui(lambda: self._set_status("status_no_audio", "#FF9800"))
            return

        buf = io.BytesIO()
        with wave.open(buf, "wb") as wf:
            wf.setnchannels(CHANNELS)
            wf.setsampwidth(self.audio.get_sample_size(AUDIO_FORMAT))
            wf.setframerate(SAMPLE_RATE)
            wf.writeframes(pcm_bytes)
        audio_bytes = buf.getvalue()

        actual_provider = provider
        if provider == LOCAL_PROVIDER:
            text = self._call_local(pcm_bytes)
            if text is None:
                actual_provider, text = self._call_online_fallback(audio_bytes)
                if text is None:
                    if self._local_state == "loading":
                        self._ui(lambda: self._set_status(
                            "status_model_loading", "#FF9800", tray_state="processing"
                        ))
                    else:
                        self._ui(lambda: self._set_status("status_model_error", "#F44336"))
                    return
        elif provider == "Groq":
            text = self._call_groq(audio_bytes)
        else:
            text = self._call_gemini(audio_bytes)

        if text is None:
            if not prefix_text:
                return  # Статус уже установлен внутри _call_* (cancelled / api_error)
            self._log("warn", "Tail transcription failed, pasting the live part only")
            text = ""

        text = _clean_transcript(text, actual_provider)
        if prefix_text:
            text = f"{prefix_text} {text}".strip()
        self._finish_transcription(text, actual_provider, target_hwnd)

    def _finish_transcription(self, text: str, actual_provider: str, target_hwnd):
        if not text:
            self._ui(lambda: self._set_status("status_empty", "#FF9800"))
            return

        self._save_history_entry(text)
        self._log("info", f"Transcribed ({actual_provider}) {len(text)} chars: '{text[:60]}'")

        pasted = threading.Event()
        def paste():
            try:
                self._paste_pipeline(text, target_hwnd, on_done=pasted.set)
            except Exception as e:
                self._log("error", f"Paste failed: {str(e)[:300]}")
                pasted.set()
        self._ui(paste)
        # Не отдаём clipboard следующей фразе до завершения предыдущей вставки.
        while not pasted.wait(0.1):
            if self._shutdown.is_set():
                break

    def _call_local(self, pcm_bytes: bytes):
        """Локальное распознавание. None означает, что нужен запасной провайдер."""
        if self._local_state == "not_started":
            self._ui(self._start_local_model_load)
        if self._local_state != "ready":
            self._local_ready.wait(timeout=LOCAL_MODEL_WAIT_SECONDS)
        # Одна выборка под замком: короткий и длинный путь и имя в журнале — от одной загруженной модели.
        with self._local_state_lock:
            model, long_model = self._local_model, self._local_long_model
            name = LOCAL_ENGINE_NAMES.get(self._local_loaded_engine, LOCAL_ENGINE_NAMES[LOCAL_ENGINE_GIGAAM])
        if self._local_state != "ready" or model is None:
            self._log("warn", f"Local {name} unavailable, state={self._local_state}")
            return None

        try:
            waveform = np.frombuffer(pcm_bytes, dtype="<i2").astype(np.float32) / 32768.0
            duration = waveform.size / SAMPLE_RATE
            started = time.perf_counter()
            if duration <= LOCAL_DIRECT_MAX_SECONDS:
                text = model.recognize(waveform, sample_rate=SAMPLE_RATE)
                segment_count = 1
            else:
                if long_model is None:
                    self._log("warn", "Local VAD unavailable for long transcription")
                    return None
                segments = list(long_model.recognize(waveform, sample_rate=SAMPLE_RATE))
                text = " ".join(segment.text.strip() for segment in segments if segment.text.strip())
                segment_count = len(segments)
            elapsed = time.perf_counter() - started
            self._log(
                "info",
                f"Local {name}: audio={duration:.2f}s asr={elapsed:.2f}s segments={segment_count}",
            )
            return str(text).strip()
        except Exception as e:
            self._log("error", f"Local {name} transcription failed: {str(e)[:500]}")
            return None

    def _call_online_fallback(self, audio_bytes: bytes):
        if self._groq_client:
            self._ui(lambda: self._set_status(
                "status_fallback", "#FF9800", tray_state="processing", provider="Groq"
            ))
            self._log("warn", "Local GigaAM fallback to Groq")
            return "Groq", self._call_groq(audio_bytes, language="ru")
        if self._gemini_client:
            self._ui(lambda: self._set_status(
                "status_fallback", "#FF9800", tray_state="processing", provider="Gemini"
            ))
            self._log("warn", "Local GigaAM fallback to Gemini")
            return "Gemini", self._call_gemini(audio_bytes)
        return LOCAL_PROVIDER, None

    def _call_gemini(self, audio_bytes: bytes):
        """Транскрипция через Gemini с fallback по моделям. None = все упали."""
        MAX_ROUNDS = 2
        ROUND_DELAY = 10
        self._cancel_retry.clear()

        models_to_try = list(GEMINI_MODELS)
        current_idx = 0
        for i, m in enumerate(models_to_try):
            if m == self._gemini_model:
                current_idx = i
                break
        models_to_try = models_to_try[current_idx:] + models_to_try[:current_idx]

        for round_num in range(MAX_ROUNDS):
            if round_num > 0:
                self._log("info", f"Gemini: all models exhausted, waiting {ROUND_DELAY}s before round {round_num+1}")
                for remaining in range(ROUND_DELAY, 0, -1):
                    if self._cancel_retry.is_set():
                        self._log("info", "Retry cancelled by user")
                        self._ui(lambda: self._set_status(
                            "status_cancelled", "#FF9800", tray_state="idle"))
                        return None
                    n = remaining
                    self._ui(lambda n=n: self._set_status(
                        "status_retry", "#FF9800", tray_state="processing",
                        attempt=round_num+1, n=n, max=MAX_ROUNDS,
                    ))
                    time.sleep(1)

            for model_name in models_to_try:
                if self._cancel_retry.is_set():
                    self._log("info", "Retry cancelled by user")
                    self._ui(lambda: self._set_status(
                        "status_cancelled", "#FF9800", tray_state="idle"))
                    return None
                try:
                    self._log("info", f"Trying Gemini model: {model_name}")
                    response = self._gemini_client.models.generate_content(
                        model=model_name,
                        contents=[
                            genai_types.Part.from_bytes(data=audio_bytes, mime_type="audio/wav"),
                            "Transcribe this audio.",
                        ],
                        config=genai_types.GenerateContentConfig(
                            system_instruction=BASE_SYSTEM_INSTRUCTION,
                        ),
                    )
                    text = response.text.strip()
                    self._cooldown_until = time.time() + MIN_API_INTERVAL
                    if model_name != self._gemini_model:
                        self._log("info", f"Gemini fallback succeeded on {model_name}")
                    return text
                except Exception as e:
                    err = str(e)[:200]
                    self._log("error", f"Gemini API error ({model_name}): {err}")
                    continue

        self._log("error", "All Gemini models exhausted after all rounds")
        self._ui(lambda: self._set_status("status_api_error", "#F44336"))
        self.root.after(2500, lambda: self._ui(
            lambda: self._set_status("status_ready", "#4CAF50", tray_state="idle")))
        return None

    def _call_groq(self, audio_bytes: bytes, language: str = None):
        """Транскрипция через Groq Whisper с fallback по моделям. None = все упали."""
        MAX_ROUNDS = 2
        ROUND_DELAY = 10
        self._cancel_retry.clear()

        models_to_try = list(GROQ_MODELS)
        if self._groq_model in models_to_try:
            idx = models_to_try.index(self._groq_model)
            models_to_try = models_to_try[idx:] + models_to_try[:idx]

        for round_num in range(MAX_ROUNDS):
            if round_num > 0:
                self._log("info", f"Groq: all models exhausted, waiting {ROUND_DELAY}s before round {round_num+1}")
                for remaining in range(ROUND_DELAY, 0, -1):
                    if self._cancel_retry.is_set():
                        self._log("info", "Retry cancelled by user")
                        self._ui(lambda: self._set_status(
                            "status_cancelled", "#FF9800", tray_state="idle"))
                        return None
                    n = remaining
                    self._ui(lambda n=n: self._set_status(
                        "status_retry", "#FF9800", tray_state="processing",
                        attempt=round_num+1, n=n, max=MAX_ROUNDS,
                    ))
                    time.sleep(1)

            for model_name in models_to_try:
                if self._cancel_retry.is_set():
                    self._log("info", "Retry cancelled by user")
                    self._ui(lambda: self._set_status(
                        "status_cancelled", "#FF9800", tray_state="idle"))
                    return None
                try:
                    self._log("info", f"Trying Groq model: {model_name}")
                    request = {
                        "file": ("audio.wav", audio_bytes),
                        "model": model_name,
                        "response_format": "text",
                        "temperature": 0,
                    }
                    if language:
                        request["language"] = language
                    response = self._groq_client.audio.transcriptions.create(
                        **request,
                    )
                    # Groq возвращает str для response_format="text", иначе object с .text
                    if isinstance(response, str):
                        text = response.strip()
                    else:
                        text = response.text.strip()
                    self._cooldown_until = time.time() + MIN_API_INTERVAL
                    if model_name != self._groq_model:
                        self._log("info", f"Groq fallback succeeded on {model_name}")
                    return text
                except Exception as e:
                    err = str(e)[:200]
                    self._log("error", f"Groq API error ({model_name}): {err}")
                    continue

        self._log("error", "All Groq models exhausted after all rounds")
        self._ui(lambda: self._set_status("status_api_error", "#F44336"))
        self.root.after(2500, lambda: self._ui(
            lambda: self._set_status("status_ready", "#4CAF50", tray_state="idle")))
        return None

    # ------------------------------------------------------------------
    # Вставка: диктовка набирается в окно как ввод с клавиатуры (SendInput, KEYEVENTF_UNICODE).
    # Буфер обмена не используется вовсе: скопированное пользователем в нём не меняется
    # (решение владельца 2026-10-06). Всё ниже работает только на главном потоке интерфейса.
    # ------------------------------------------------------------------

    def _paste_pipeline(self, text, hwnd, on_done=None):
        user32 = self._user32

        def send():
            try:
                self._type_text(text, on_done=on_done)
            except Exception as e:
                self._log("error", f"Typing failed: {str(e)[:300]}")
                self._set_status("status_insert_failed", "#F44336")
                if on_done:
                    on_done()

        current_fg = user32.GetForegroundWindow()
        fg_title = _get_window_title(user32, current_fg)
        self._log("info", f"Current foreground: '{fg_title}' (hwnd={current_fg})")

        if hwnd and user32.IsWindow(hwnd):
            target_title = _get_window_title(user32, hwnd)
            self._log("info", f"Target: '{target_title}' (hwnd={hwnd})")
            if current_fg != hwnd:
                result = user32.SetForegroundWindow(hwnd)
                self._log("info", f"SetForegroundWindow: {'OK' if result else 'FAIL'}")
                self.root.after(150, send)
                return
        else:
            self._log("info", "No specific target, typing into current foreground")

        self.root.after(50, send)

    def _send_input(self, count, events, size) -> int:
        return _send_input_fn()(count, events, size)

    def _modifiers_down(self) -> bool:
        get_state = self._user32.GetAsyncKeyState
        return any(get_state(key) & 0x8000 for key in MODIFIER_KEYS)

    def _type_text(self, text, on_done=None, waited_ms: int = 0):
        # Зажатый Ctrl/Alt/Shift/Win превратил бы символы в сочетания: ждём отпускания, не дольше 2 с.
        if waited_ms < MODIFIER_WAIT_MS and self._modifiers_down():
            self.root.after(MODIFIER_POLL_MS,
                            lambda: self._type_text(text, on_done, waited_ms + MODIFIER_POLL_MS))
            return
        if waited_ms >= MODIFIER_WAIT_MS:
            self._log("warn", "Typing: modifier keys still held after 2 s, typing anyway")
        user32 = self._user32
        fg = user32.GetForegroundWindow()
        units = _typing_units(text)
        self._log("info", f"Typing {len(units)} chars → '{_get_window_title(user32, fg)}' (hwnd={fg})")
        self._type_chunks(_typing_chunks(units), 0, len(units), on_done)

    def _type_chunks(self, chunks, index, total, on_done):
        if index >= len(chunks):
            self._log("info", f"Typed {total} chars")
            self._set_status("status_pasted", "#4CAF50", tray_state="idle")
            self.root.after(1500, lambda: self._set_status("status_ready", "#4CAF50", tray_state="idle"))
            if on_done:
                self.root.after(50, on_done)
            return
        events = _unicode_inputs(chunks[index])
        sent = self._send_input(len(events), events, ctypes.sizeof(_INPUT))
        if sent != len(events):
            error = ctypes.get_last_error()
            typed = sum(len(chunk) for chunk in chunks[:index])
            self._log("error", f"SendInput inserted {sent}/{len(events)} events after {typed} chars "
                               f"(error {error}); text stays in History")
            self._set_status("status_insert_failed", "#F44336")
            if on_done:
                on_done()
            return
        self.root.after(TYPE_CHUNK_GAP_MS,
                        lambda: self._type_chunks(chunks, index + 1, total, on_done))

    def _cooldown_tick(self):
        remaining = self._cooldown_until - time.time()
        if remaining > 0.5:
            secs = int(remaining) + 1
            self._set_status("status_ready_in", "#FF9800", tray_state="processing", n=secs)
            self.root.after(1000, self._cooldown_tick)
        else:
            self._set_status("status_ready", "#4CAF50", tray_state="idle")

    # =====================================================================
    # Lifecycle
    # =====================================================================

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    if "--make-icon" in sys.argv:
        _generate_ico_file()
        sys.exit(0)

    if "--delayed" in sys.argv:
        time.sleep(10)

    app = VoiceTyperApp()
    app.run()
