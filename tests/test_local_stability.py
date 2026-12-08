"""Opt-in local model check, without microphone, clipboard or network.

Set VOICETYPER_STABILITY_WAV to a Russian 16 kHz mono PCM16 WAV, then run:
python -B -m unittest discover -s tests -p test_local_stability.py -v
The fixture should contain the words 'проверка' and 'записи'.
"""
import ctypes
import json
import math
import os
from pathlib import Path
import sys
import threading
import time
from types import SimpleNamespace
import unittest
import wave

import numpy as np

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import voice_typer as vt


@unittest.skipUnless(os.environ.get("VOICETYPER_STABILITY_WAV"), "local audio fixture not requested")
class LocalStabilityTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        # Keep the test below interactive work in Windows scheduling priority.
        ctypes.windll.kernel32.SetPriorityClass(ctypes.windll.kernel32.GetCurrentProcess(), 0x4000)
        with wave.open(os.environ["VOICETYPER_STABILITY_WAV"], "rb") as source:
            if (source.getframerate(), source.getnchannels(), source.getsampwidth()) != (16000, 1, 2):
                raise ValueError("Fixture must be 16 kHz mono PCM16")
            cls.speech = source.readframes(source.getnframes())
        cls.app = app = vt.VoiceTyperApp.__new__(vt.VoiceTyperApp)
        app._shutdown = threading.Event()
        app._local_state_lock = threading.Lock()
        app._local_ready = threading.Event()
        app._local_state = "not_started"
        # VOICETYPER_STABILITY_DEVICE=GPU проверяет путь видеокарты; по умолчанию процессор.
        app._local_device = os.environ.get("VOICETYPER_STABILITY_DEVICE", vt.LOCAL_DEVICE_CPU)
        app._local_loaded_device = ""
        # VOICETYPER_STABILITY_ENGINE=tinyasr проверяет модель Телеграма; по умолчанию GigaAM.
        app._local_engine = os.environ.get("VOICETYPER_STABILITY_ENGINE", vt.LOCAL_ENGINE_GIGAAM)
        app._local_loaded_engine = ""
        app._local_loader_busy = True
        app._provider = vt.LOCAL_PROVIDER
        app._groq_client = app._gemini_client = None
        app.audio = SimpleNamespace(get_sample_size=lambda _: 2)
        app._ui = lambda callback: None
        app._log = lambda level, message: print(f"{level}: {message}", flush=True)
        def require_cached(directory, repo, revision, files, url_template=None):
            # Do not repair/download models during an offline stability test.
            for filename, metadata in files.items():
                path = Path(directory) / filename
                if not path.is_file():
                    raise FileNotFoundError(path)
        app._ensure_local_model_files = require_cached
        app._load_local_model()
        if app._local_state != "ready" or app._local_vad_model is None:
            raise RuntimeError("Cached local model and VAD must load successfully")

    def run_audio(self, pcm, live_mode):
        app = self.app
        result = []
        app._finish_transcription = lambda text, provider, hwnd: result.append(text)
        chunk_bytes = vt.CHUNK_SIZE * 2
        frames = [pcm[n:n + chunk_bytes] for n in range(0, len(pcm), chunk_bytes)]
        started = time.perf_counter()
        live = None
        max_window = 0
        original_segments = app._local_speech_segments
        def measured_segments(waveform):
            nonlocal max_window
            max_window = max(max_window, waveform.size)
            return original_segments(waveform)
        app._local_speech_segments = measured_segments
        try:
            if live_mode:
                live = vt._LiveTranscription([])
                # Feed accumulated audio in five-second steps, as during capture.
                stride = math.ceil(5 * vt.SAMPLE_RATE / vt.CHUNK_SIZE)
                for n in range(0, len(frames), stride):
                    live.frames.extend(frames[n:n + stride])
                    app._live_transcribe_step(live)
                live.stop.set()
            app._do_transcribe(frames, 0, live)
        finally:
            app._local_speech_segments = original_segments
        text = " ".join(result)
        consumed = live.consumed_frames * vt.CHUNK_SIZE / vt.SAMPLE_RATE if live else 0
        print(json.dumps({
            "audio_seconds": round(len(pcm) / 32000, 2), "live": live_mode,
            "elapsed_seconds": round(time.perf_counter() - started, 2),
            "consumed_seconds": round(consumed, 2), "chars": len(text),
            "max_vad_window_seconds": round(max_window / vt.SAMPLE_RATE, 3),
        }), flush=True)
        if live_mode:
            self.assertLessEqual(max_window, 30 * vt.SAMPLE_RATE + vt.CHUNK_SIZE)
        return text.lower(), consumed

    def test_short_russian_phrase(self):
        text, _ = self.run_audio(self.speech, False)
        self.assertIn("проверка", text)
        self.assertIn("записи", text)

    def test_five_minutes_of_russian_speech(self):
        phrase = self.speech + bytes(32000)
        repetitions = math.ceil(300 * 32000 / len(phrase))
        text, consumed = self.run_audio(phrase * repetitions, True)
        self.assertGreater(consumed, 270)
        self.assertGreaterEqual(text.count("проверка"), repetitions - 1)
        self.assertGreaterEqual(text.count("записи"), repetitions - 1)

    def test_five_minutes_of_silence(self):
        text, consumed = self.run_audio(bytes(300 * 32000), True)
        self.assertEqual(text, "")
        self.assertGreater(consumed, 270)

    def test_leading_silence_then_continuous_speech(self):
        speech = vt._trim_pcm_silence(self.speech)
        repetitions = math.ceil(90 * 32000 / len(speech))
        text, consumed = self.run_audio(bytes(12 * 32000) + speech * repetitions, True)
        self.assertGreater(consumed, 65)
        self.assertIn("проверка", text)
        self.assertIn("записи", text)

    def test_long_path_without_live_worker(self):
        phrase = self.speech + bytes(32000)
        repetitions = math.ceil(90 * 32000 / len(phrase))
        text, _ = self.run_audio(phrase * repetitions, False)
        self.assertGreaterEqual(text.count("проверка"), repetitions - 1)


if __name__ == "__main__":
    unittest.main()
