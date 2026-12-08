import threading
import heapq
import queue
import time
import unittest
from unittest.mock import patch
from types import SimpleNamespace
from pathlib import Path
import sys

import numpy as np

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import voice_typer


class AudioPreparationTests(unittest.TestCase):
    def test_silence_is_rejected(self):
        silence = np.zeros(voice_typer.SAMPLE_RATE, dtype=np.int16)
        self.assertEqual(voice_typer._trim_pcm_silence(silence.tobytes()), b"")

    def test_edge_silence_is_trimmed_with_speech_padding(self):
        sample_rate = voice_typer.SAMPLE_RATE
        tone = (
            np.sin(np.arange(sample_rate // 2) * 2 * np.pi * 440 / sample_rate) * 3000
        ).astype(np.int16)
        padded = np.concatenate(
            [
                np.zeros(sample_rate // 2, dtype=np.int16),
                tone,
                np.zeros(sample_rate, dtype=np.int16),
            ]
        )

        trimmed = voice_typer._trim_pcm_silence(padded.tobytes())
        duration = len(trimmed) / 2 / sample_rate

        self.assertGreater(duration, 0.65)
        self.assertLess(duration, 0.90)


class TranscriptCleanupTests(unittest.TestCase):
    def test_known_groq_tail_is_removed_only_as_separate_final_sentence(self):
        source = "Основной текст. Продолжение следует..."
        self.assertEqual(voice_typer._clean_transcript(source, "Groq"), "Основной текст.")

    def test_local_text_is_not_semantically_changed(self):
        source = "Основной текст. Продолжение следует..."
        self.assertEqual(voice_typer._clean_transcript(source, "Local"), source)

    def test_words_inside_real_sentence_are_not_removed(self):
        source = "И дальше продолжение следует."
        self.assertEqual(voice_typer._clean_transcript(source, "Groq"), source)


class RecordingLifecycleTests(unittest.TestCase):
    def test_processing_waits_for_last_recording_frame(self):
        app = voice_typer.VoiceTyperApp.__new__(voice_typer.VoiceTyperApp)
        app._processing_lock = threading.Lock()
        app._shutdown = threading.Event()
        app._cooldown_until = 0
        app.audio_frames = [b"first"]
        app._target_hwnd = 17
        app._log = lambda *_: None
        captured = {}

        def finish_recording():
            time.sleep(0.03)
            app.audio_frames.append(b"last")

        app._record_thread = threading.Thread(target=finish_recording)
        app._record_thread.start()
        app._do_transcribe = lambda frames, hwnd, live=None: captured.update(frames=frames, hwnd=hwnd)

        app._process_and_paste(wait_for_recording=True)

        self.assertEqual(captured["frames"], [b"first", b"last"])
        self.assertEqual(captured["hwnd"], 17)

    def test_processing_stops_live_worker_before_transcription(self):
        app = voice_typer.VoiceTyperApp.__new__(voice_typer.VoiceTyperApp)
        app._processing_lock = threading.Lock()
        app._shutdown = threading.Event()
        app._cooldown_until = 0
        app.audio_frames = [b"a", b"b"]
        app._target_hwnd = 5
        app._record_thread = None
        app._log = lambda *_: None
        captured = {}

        live = voice_typer._LiveTranscription(app.audio_frames)
        live.thread = threading.Thread(target=lambda: live.stop.wait(5))
        live.thread.start()
        app._do_transcribe = lambda frames, hwnd, live=None: captured.update(live=live)

        app._process_and_paste(wait_for_recording=True, live=live)

        self.assertIs(captured["live"], live)
        self.assertFalse(live.thread.is_alive())
        self.assertTrue(live.usable())


class _FakeStream:
    """Микрофон стенда: блок звука на каждое чтение, как PyAudio, только быстрее."""

    def __init__(self, delay=0.01):
        self.delay = delay
        self.reads = 0

    def read(self, size, exception_on_overflow=False):
        time.sleep(self.delay)
        self.reads += 1
        return b"\x00\x00" * size

    def stop_stream(self):
        pass

    def close(self):
        pass


class ReleaseTailTests(unittest.TestCase):
    """После отпускания клавиши микрофон дописывает хвост: концовка фразы не обрезается (2026-12-08)."""

    def _make_app(self, stream):
        app = voice_typer.VoiceTyperApp.__new__(voice_typer.VoiceTyperApp)
        app.audio = SimpleNamespace(open=lambda **kwargs: stream)
        app.stream = None
        app.audio_frames = []
        app.is_recording = True
        app._record_until = None
        app._key_held = True
        app._live = None
        app._hotkey_key = voice_typer.keyboard.Key.f8
        app._log = lambda *_: None
        app.statuses = []
        app._ui = lambda callback: app.statuses.append(callback)
        app._set_status = lambda key, *args, **kwargs: None
        app._process_and_paste = lambda **kwargs: None
        return app

    def test_recording_continues_after_release_for_tail(self):
        stream = _FakeStream()
        app = self._make_app(stream)
        with patch.object(voice_typer, "PTT_RELEASE_TAIL_SECONDS", 0.2):
            recorder = threading.Thread(target=app._record_loop)
            recorder.start()
            time.sleep(0.1)
            before = stream.reads
            released = time.monotonic()
            app._on_key_release(app._hotkey_key)
            recorder.join(2)
            stopped = time.monotonic() - released
        self.assertFalse(recorder.is_alive())
        # Старое поведение: обрыв на первом же чтении после отпускания (1 блок).
        self.assertGreaterEqual(stream.reads - before, 10)
        self.assertGreaterEqual(stopped, 0.19)
        self.assertLess(stopped, 0.6)
        self.assertEqual(len(app.audio_frames), stream.reads)
        self.assertFalse(app.is_recording)
        self.assertFalse(app._key_held)

    def test_release_tail_default_is_short(self):
        self.assertGreaterEqual(voice_typer.PTT_RELEASE_TAIL_SECONDS, 0.5)
        self.assertLessEqual(voice_typer.PTT_RELEASE_TAIL_SECONDS, 1.0)

    def test_shutdown_during_tail_stops_microphone_at_once(self):
        stream = _FakeStream()
        app = self._make_app(stream)
        with patch.object(voice_typer, "PTT_RELEASE_TAIL_SECONDS", 5.0):
            recorder = threading.Thread(target=app._record_loop)
            recorder.start()
            time.sleep(0.05)
            app._on_key_release(app._hotkey_key)
            time.sleep(0.05)
            app.is_recording = False     # так выход из программы останавливает запись
            recorder.join(1)
        self.assertFalse(recorder.is_alive())

    def test_new_press_starts_without_old_deadline(self):
        app = self._make_app(_FakeStream())
        app._record_until = time.monotonic() - 10
        app._key_held = False
        app._hotkey_modifiers = app._pressed_modifiers = set()
        app._cooldown_until = 0
        app._processing_lock = threading.Lock()
        app._cancel_retry = threading.Event()
        app._user32 = SimpleNamespace(GetForegroundWindow=lambda: 17)
        started = threading.Event()
        app._record_loop = started.set
        app._start_live_transcription = lambda frames: None
        with patch.object(voice_typer, "_get_window_title", return_value="Test"):
            app._on_key_press(app._hotkey_key)
        self.assertTrue(started.wait(1))
        self.assertIsNone(app._record_until)
        self.assertTrue(app.is_recording)


class HotkeyMenuTests(unittest.TestCase):
    def _make_app(self, current):
        app = voice_typer.VoiceTyperApp.__new__(voice_typer.VoiceTyperApp)
        value = {"v": current}
        app.hotkey_var = SimpleNamespace(get=lambda: value["v"], set=lambda v: value.update(v=v))
        menu = {}
        app._hotkey_menu = SimpleNamespace(configure=lambda **kwargs: menu.update(kwargs))
        app.hotkey_capture_btn = SimpleNamespace(configure=lambda **kwargs: None)
        app._pressed_modifiers = set()
        app._apply_mode = lambda: None
        app._auto_save = lambda: None
        app._update_hint = lambda: None
        app._log = lambda *_: None
        return app, menu, value

    def test_choosing_function_key_sets_hotkey(self):
        app, menu, value = self._make_app("F8")
        app._on_hotkey_selected("F9")
        self.assertEqual(app._hotkey_key, voice_typer.keyboard.Key.f9)
        self.assertEqual(app._hotkey_modifiers, set())
        self.assertEqual(value["v"], "F9")
        self.assertEqual(menu["values"], voice_typer.HOTKEY_CHOICES)

    def test_captured_combination_appears_in_list(self):
        app, menu, value = self._make_app("F8")
        app._apply_captured_hotkey(voice_typer.keyboard.KeyCode.from_char("q"), ["Ctrl"], "Ctrl+Q")
        self.assertEqual(menu["values"], voice_typer.HOTKEY_CHOICES + ["Ctrl+Q"])
        self.assertEqual(app._hotkey_modifiers, {"Ctrl"})


class AppIconTests(unittest.TestCase):
    def test_only_capsule_turns_red_while_recording(self):
        idle = np.asarray(voice_typer._draw_app_icon(256, "idle")).astype(int)
        rec = np.asarray(voice_typer._draw_app_icon(256, "recording")).astype(int)
        changed = np.argwhere(np.abs(idle - rec).sum(axis=2) > 30)
        # Меняется только головка: верхняя половина значка, середина по ширине; подставка и фон те же.
        self.assertGreater(len(changed), 1000)
        self.assertLess(changed[:, 0].max(), 256 * 0.6)
        self.assertGreater(changed[:, 1].min(), 256 * 0.35)
        self.assertLess(changed[:, 1].max(), 256 * 0.65)
        r, g, b, _ = rec[90, 128]
        self.assertGreater(r, 200)
        self.assertLess(g, 100)

    def test_idle_icon_is_white_mic_on_green(self):
        icon = np.asarray(voice_typer._draw_app_icon(256, "idle")).astype(int)
        self.assertTrue((icon[90, 128, :3] > 240).all())          # головка белая
        r, g, b, a = icon[20, 128]
        self.assertGreater(g, r + 40)                             # фон зелёный
        self.assertEqual(a, 255)


class LocalDeviceTests(unittest.TestCase):
    """Выбор устройства: видеокарта с откатом на процессор, перезагрузка модели при смене."""

    def _make_app(self, device):
        app = voice_typer.VoiceTyperApp.__new__(voice_typer.VoiceTyperApp)
        app._shutdown = threading.Event()
        app._local_state_lock = threading.Lock()
        app._local_ready = threading.Event()
        app._local_state = "not_started"
        app._local_error = ""
        app._local_device = device
        app._local_loaded_device = ""
        app._local_engine = voice_typer.LOCAL_ENGINE_GIGAAM
        app._local_loaded_engine = ""
        app._local_loader_busy = False
        app._provider = voice_typer.LOCAL_PROVIDER
        app.logs = []
        app._log = lambda level, message: app.logs.append((level, message))
        app._ui = lambda callback: None
        app._set_status = lambda *args, **kwargs: None
        return app

    def _fake_load_model(self, calls, fail_gpu=False):
        def load_model(name, path, quantization=None, providers=None, sess_options=None):
            calls.append(list(providers))
            if fail_gpu and providers[0] == voice_typer.LOCAL_GPU_PROVIDER:
                raise RuntimeError("DirectML device lost")
            return SimpleNamespace(asr=None, providers=list(providers))
        return load_model

    def test_gpu_request_uses_directml_encoder(self):
        app = self._make_app(voice_typer.LOCAL_DEVICE_GPU)
        calls, moved = [], []
        app._prepare_gpu_asr = lambda model: moved.append(model)
        with patch.object(voice_typer.ort, "get_available_providers",
                          return_value=["DmlExecutionProvider", "CPUExecutionProvider"]), \
             patch.object(voice_typer.onnx_asr, "load_model", self._fake_load_model(calls)):
            model, active = app._load_gigaam(voice_typer.LOCAL_DEVICE_GPU, None)
        self.assertEqual(active, voice_typer.LOCAL_DEVICE_GPU)
        self.assertEqual(calls, [["DmlExecutionProvider", "CPUExecutionProvider"]])
        self.assertEqual(moved, [model])

    def test_gpu_without_directml_falls_back_to_cpu(self):
        app = self._make_app(voice_typer.LOCAL_DEVICE_GPU)
        calls = []
        with patch.object(voice_typer.ort, "get_available_providers", return_value=["CPUExecutionProvider"]), \
             patch.object(voice_typer.onnx_asr, "load_model", self._fake_load_model(calls)):
            _, active = app._load_gigaam(voice_typer.LOCAL_DEVICE_GPU, None)
        self.assertEqual(active, voice_typer.LOCAL_DEVICE_CPU)
        self.assertEqual(calls, [["CPUExecutionProvider"]])
        self.assertTrue(any("DirectML runtime is not installed" in m for _, m in app.logs))

    def test_gpu_load_failure_falls_back_to_cpu(self):
        app = self._make_app(voice_typer.LOCAL_DEVICE_GPU)
        calls = []
        app._prepare_gpu_asr = lambda model: None
        with patch.object(voice_typer.ort, "get_available_providers",
                          return_value=["DmlExecutionProvider", "CPUExecutionProvider"]), \
             patch.object(voice_typer.onnx_asr, "load_model", self._fake_load_model(calls, fail_gpu=True)):
            _, active = app._load_gigaam(voice_typer.LOCAL_DEVICE_GPU, None)
        self.assertEqual(active, voice_typer.LOCAL_DEVICE_CPU)
        self.assertEqual(calls[-1], ["CPUExecutionProvider"])
        self.assertTrue(any("DirectML device lost" in m for _, m in app.logs))

    def test_cpu_request_never_touches_directml(self):
        app = self._make_app(voice_typer.LOCAL_DEVICE_CPU)
        calls = []
        with patch.object(voice_typer.onnx_asr, "load_model", self._fake_load_model(calls)):
            _, active = app._load_gigaam(voice_typer.LOCAL_DEVICE_CPU, None)
        self.assertEqual(active, voice_typer.LOCAL_DEVICE_CPU)
        self.assertEqual(calls, [["CPUExecutionProvider"]])

    def test_device_change_during_load_reloads_on_new_device(self):
        app = self._make_app(voice_typer.LOCAL_DEVICE_GPU)
        app._local_loader_busy = True
        loaded = []

        def load_on(device):
            loaded.append(device)
            if len(loaded) == 1:
                app._local_device = voice_typer.LOCAL_DEVICE_CPU  # смена выбора посреди загрузки
        app._load_local_model_on = load_on

        app._load_local_model()

        self.assertEqual(loaded, [voice_typer.LOCAL_DEVICE_GPU, voice_typer.LOCAL_DEVICE_CPU])
        self.assertFalse(app._local_loader_busy)

    def test_ready_model_keeps_serving_while_new_device_loads(self):
        app = self._make_app(voice_typer.LOCAL_DEVICE_CPU)
        app._local_state = "ready"
        app._local_loaded_device = voice_typer.LOCAL_DEVICE_GPU
        app._local_ready.set()
        started = threading.Event()
        release = threading.Event()

        def load_on(device):
            started.set()
            release.wait(5)
        app._load_local_model_on = load_on

        app._start_local_model_load()
        self.assertTrue(started.wait(5))
        self.assertEqual(app._local_state, "ready")   # прежняя модель доступна для распознавания
        self.assertTrue(app._local_ready.is_set())
        first_loader = app._local_load_thread
        app._start_local_model_load()                   # повторный запрос не создаёт второй загрузчик
        self.assertIs(app._local_load_thread, first_loader)
        release.set()
        app._local_load_thread.join(5)
        self.assertFalse(app._local_loader_busy)

    def test_gpu_encoder_input_is_padded_to_one_length_with_true_length(self):
        seen = []

        def encode(features, lens):
            seen.append((features.shape, features[..., -1].any(), lens.tolist()))
            return np.ones((1, features.shape[-1] // 4, 8), dtype=np.float32), lens // 4
        asr = SimpleNamespace(_encode=encode)
        voice_typer._pad_encoder_input(asr, 64)

        features = np.ones((1, 4, 40), dtype=np.float32)
        out, out_lens = asr._encode(features, np.array([40]))

        self.assertEqual(seen, [((1, 4, 64), False, [40])])  # дополнено нулями, длина истинная
        self.assertEqual(out.shape, (1, 10, 8))                # декодер не видит дополненных кадров
        self.assertEqual(out_lens.tolist(), [10])
        long_input = np.ones((1, 4, 80), dtype=np.float32)
        asr._encode(long_input, np.array([80]))
        self.assertEqual(seen[-1][0], (1, 4, 80))              # длиннее предела — как есть

    def test_ready_model_on_same_device_is_not_reloaded(self):
        app = self._make_app(voice_typer.LOCAL_DEVICE_GPU)
        app._local_state = "ready"
        app._local_loaded_device = voice_typer.LOCAL_DEVICE_GPU
        app._local_loaded_engine = voice_typer.LOCAL_ENGINE_GIGAAM
        app._load_local_model_on = lambda device: self.fail("model must not reload")
        app._start_local_model_load()
        self.assertFalse(app._local_loader_busy)

    def test_model_switch_reloads_ready_model(self):
        app = self._make_app(voice_typer.LOCAL_DEVICE_GPU)
        app._local_state = "ready"
        app._local_loaded_device = voice_typer.LOCAL_DEVICE_GPU
        app._local_loaded_engine = voice_typer.LOCAL_ENGINE_GIGAAM
        app._local_engine = voice_typer.LOCAL_ENGINE_TINYASR
        loaded = []
        app._load_local_model_on = lambda device: loaded.append((app._local_engine, device))
        app._start_local_model_load()
        app._local_load_thread.join(5)
        self.assertEqual(loaded, [(voice_typer.LOCAL_ENGINE_TINYASR, voice_typer.LOCAL_DEVICE_GPU)])
        self.assertFalse(app._local_loader_busy)

    def test_ready_telegram_model_ignores_device_choice(self):
        app = self._make_app(voice_typer.LOCAL_DEVICE_CPU)
        app._local_state = "ready"
        app._local_engine = voice_typer.LOCAL_ENGINE_TINYASR
        app._local_loaded_engine = voice_typer.LOCAL_ENGINE_TINYASR
        app._local_loaded_device = voice_typer.LOCAL_DEVICE_GPU   # загружена при другом выборе устройства
        app._load_local_model_on = lambda device: self.fail("Telegram model runs on CPU only, no reload")
        app._start_local_model_load()
        self.assertFalse(app._local_loader_busy)

    def test_model_change_during_load_reloads_new_model(self):
        app = self._make_app(voice_typer.LOCAL_DEVICE_GPU)
        app._local_loader_busy = True
        loaded = []

        def load_on(device):
            loaded.append(app._local_engine)
            if len(loaded) == 1:
                app._local_engine = voice_typer.LOCAL_ENGINE_TINYASR   # смена модели посреди загрузки
        app._load_local_model_on = load_on

        app._load_local_model()

        self.assertEqual(loaded, [voice_typer.LOCAL_ENGINE_GIGAAM, voice_typer.LOCAL_ENGINE_TINYASR])
        self.assertFalse(app._local_loader_busy)


class TinyAsrWrapperTests(unittest.TestCase):
    """Обёртка движка Телеграма: подкладка тишины, сбор слов, длинный путь одним отрезком."""

    def _make_model(self, pieces):
        seen = {}
        queue_ = list(pieces)

        def file_new(models, pcm, n, langs, beam):
            seen.update(n=n, langs=langs, beam=beam, head=[pcm[i] for i in range(n)][:3],
                        lead=[pcm[i] for i in range(voice_typer._TinyAsrModel.LEAD_SAMPLES)],
                        first=pcm[voice_typer._TinyAsrModel.LEAD_SAMPLES])
            return 7

        lib = SimpleNamespace(
            tinyasr_file_new=file_new,
            tinyasr_file_next=lambda handle: queue_.pop(0) if queue_ else None,
            tinyasr_file_free=lambda handle: seen.update(freed=handle),
            tinyasr_free=lambda models: None,
        )
        model = voice_typer._TinyAsrModel.__new__(voice_typer._TinyAsrModel)
        model._lib, model._models, model._langs = lib, 1, b"ru"
        return model, seen

    def test_recognize_prepends_lead_silence_and_joins_words(self):
        pieces = ['[{"text":"Привет,","start":0.2,"end":0.5},{"text":"мир.","start":0.5,"end":0.9}]'.encode(),
                  '[{"text":"\\n","start":1,"end":1},{"text":"Ещё","start":1.1,"end":1.4}]'.encode("utf-8")]
        model, seen = self._make_model(pieces)
        audio = np.full(1600, 0.5, dtype=np.float32)

        text = model.recognize(audio, sample_rate=voice_typer.SAMPLE_RATE)

        self.assertEqual(text, "Привет, мир. Ещё")
        self.assertEqual(seen["n"], 1600 + voice_typer._TinyAsrModel.LEAD_SAMPLES)
        self.assertEqual(voice_typer._TinyAsrModel.LEAD_SAMPLES, 2560)   # 160 мс, как в Telegram Desktop
        self.assertFalse(any(seen["lead"]))
        self.assertAlmostEqual(seen["first"], 0.5)
        self.assertEqual((seen["langs"], seen["beam"], seen["freed"]), (b"ru", 0, 7))

    def test_recognize_rejects_other_sample_rate(self):
        model, _ = self._make_model([])
        with self.assertRaises(ValueError):
            model.recognize(np.zeros(10, dtype=np.float32), sample_rate=8000)

    def test_long_path_returns_single_segment(self):
        model = SimpleNamespace(recognize=lambda waveform, sample_rate: "весь текст")
        segments = voice_typer._TinyAsrLong(model).recognize(np.zeros(5, dtype=np.float32))
        self.assertEqual([s.text for s in segments], ["весь текст"])


def _frames_from_pcm(pcm: bytes) -> list[bytes]:
    step = voice_typer.CHUNK_SIZE * 2
    return [pcm[i:i + step] for i in range(0, len(pcm), step)]


class LiveTranscriptionTests(unittest.TestCase):
    """Живое распознавание во время записи: закрытые отрезки уходят в текст, открытый хвост ждёт отпускания."""

    def _make_app(self, segments_by_call, texts):
        app = voice_typer.VoiceTyperApp.__new__(voice_typer.VoiceTyperApp)
        app._log = lambda *_: None
        calls = []

        def speech_segments(waveform):
            calls.append(waveform.size)
            return segments_by_call.pop(0)

        class FakeModel:
            def __init__(self):
                self.seen = []

            def recognize(self, waveform, sample_rate=16000):
                self.seen.append(waveform.size)
                return texts.pop(0)

        app._local_speech_segments = speech_segments
        app._local_model = FakeModel()
        return app, calls

    def test_short_recording_is_not_split(self):
        # Записи короче порога живой нарезки распознаются целиком, как раньше.
        sample_rate = voice_typer.SAMPLE_RATE
        frames = _frames_from_pcm(np.zeros(sample_rate * 18, dtype=np.int16).tobytes())
        app, calls = self._make_app([[]], [])
        live = voice_typer._LiveTranscription(frames)

        app._live_transcribe_step(live)

        self.assertEqual(calls, [])
        self.assertEqual(live.consumed_frames, 0)

    def test_short_pause_inside_phrase_does_not_cut_it(self):
        # Заминка короче 1 с («бу... будет») склеивается с продолжением, пауза от 1 с режет.
        sample_rate = voice_typer.SAMPLE_RATE
        merged = voice_typer._merge_close_segments(
            [(0, sample_rate * 3), (sample_rate * 3 + sample_rate // 2, sample_rate * 6),
             (sample_rate * 8, sample_rate * 9)],
            sample_rate, sample_rate * 22,
        )
        self.assertEqual(merged, [(0, sample_rate * 6), (sample_rate * 8, sample_rate * 9)])

    def test_merge_respects_max_segment_length(self):
        sample_rate = voice_typer.SAMPLE_RATE
        merged = voice_typer._merge_close_segments(
            [(0, sample_rate * 21), (sample_rate * 21 + 100, sample_rate * 30)],
            sample_rate, sample_rate * 22,
        )
        self.assertEqual(merged, [(0, sample_rate * 21), (sample_rate * 21 + 100, sample_rate * 30)])

    def test_closed_segments_are_consumed_and_open_tail_is_kept(self):
        sample_rate = voice_typer.SAMPLE_RATE
        total = sample_rate * 24
        frames = _frames_from_pcm(np.zeros(total, dtype=np.int16).tobytes())
        closed_end = sample_rate * 5
        open_start = sample_rate * 8
        app, calls = self._make_app(
            [[(sample_rate, closed_end), (open_start, total)]],
            ["первый отрезок"],
        )
        live = voice_typer._LiveTranscription(frames)

        app._live_transcribe_step(live)

        self.assertEqual(calls, [total])
        self.assertEqual(live.texts, ["первый отрезок"])
        self.assertEqual(app._local_model.seen, [closed_end - sample_rate])
        # Указатель округляется вниз до границы блока: ни один отсчёт речи не теряется,
        # а в хвост может попасть меньше одного блока (64 мс) тишины из запаса отрезка.
        consumed_samples = live.consumed_frames * voice_typer.CHUNK_SIZE
        self.assertGreater(consumed_samples, closed_end - voice_typer.CHUNK_SIZE)
        self.assertLessEqual(consumed_samples, closed_end)
        self.assertLess(consumed_samples, open_start)

    def test_next_step_starts_after_consumed_frames(self):
        sample_rate = voice_typer.SAMPLE_RATE
        first_total = sample_rate * 24
        frames = _frames_from_pcm(np.zeros(first_total, dtype=np.int16).tobytes())
        app, calls = self._make_app(
            [[(0, sample_rate * 4)], [(sample_rate, sample_rate * 3)]],
            ["раз", "два"],
        )
        live = voice_typer._LiveTranscription(frames)
        app._live_transcribe_step(live)
        first_consumed = live.consumed_frames

        frames.extend(_frames_from_pcm(np.zeros(sample_rate * 10, dtype=np.int16).tobytes()))
        app._live_transcribe_step(live)

        self.assertEqual(live.texts, ["раз", "два"])
        window = int(np.ceil(voice_typer.LIVE_MAX_WINDOW_SECONDS * sample_rate / voice_typer.CHUNK_SIZE))
        self.assertEqual(calls[1], sum(len(f) for f in frames[first_consumed:first_consumed + window]) // 2)
        self.assertGreater(live.consumed_frames, first_consumed)

    def test_worker_failure_marks_live_unusable(self):
        sample_rate = voice_typer.SAMPLE_RATE
        frames = _frames_from_pcm(np.zeros(sample_rate * 24, dtype=np.int16).tobytes())
        app = voice_typer.VoiceTyperApp.__new__(voice_typer.VoiceTyperApp)
        app._log = lambda *_: None

        def broken(_waveform):
            raise RuntimeError("vad broke")

        app._local_speech_segments = broken
        live = voice_typer._LiveTranscription(frames)
        live.stop = type("Once", (), {"wait": staticmethod(lambda _t: False), "is_set": staticmethod(lambda: False)})()

        app._live_transcribe_loop(live)

        self.assertTrue(live.failed)
        self.assertFalse(live.usable())


class StabilityRegressionTests(unittest.TestCase):
    def make_app(self):
        app = voice_typer.VoiceTyperApp.__new__(voice_typer.VoiceTyperApp)
        app._processing_lock = threading.Lock()
        app._shutdown = threading.Event()
        app._cooldown_until = 0
        app._record_thread = None
        app.audio_frames = [b"audio"]
        app._target_hwnd = 17
        app._log = lambda *_: None
        app._ui = lambda callback: None
        app._vad_jobs = queue.Queue()
        return app

    def test_slow_live_worker_is_not_replaced_after_timeout(self):
        app = self.make_app()
        release = threading.Event()
        warned = threading.Event()
        transcribed = threading.Event()
        live = voice_typer._LiveTranscription(app.audio_frames)
        live.thread = threading.Thread(target=release.wait, daemon=True)
        live.thread.start()
        app._log = lambda *_: warned.set()
        app._do_transcribe = lambda *_: transcribed.set()
        processor = threading.Thread(target=app._process_and_paste, kwargs={"live": live}, daemon=True)
        try:
            with patch.object(voice_typer, "LIVE_JOIN_TIMEOUT_SECONDS", 0.01):
                processor.start()
                self.assertTrue(warned.wait(1))
                self.assertFalse(transcribed.is_set())
                self.assertTrue(app._processing_lock.locked())
                self.assertFalse(live.failed)
                release.set()
                processor.join(2)
            self.assertFalse(processor.is_alive())
            self.assertTrue(transcribed.is_set())
            self.assertFalse(app._processing_lock.locked())
        finally:
            app._shutdown.set()
            release.set()
            processor.join(2)
            live.thread.join(2)

    def test_busy_processor_preserves_second_phrase(self):
        app = self.make_app()
        entered, release, second_done = threading.Event(), threading.Event(), threading.Event()
        processed = []
        def transcribe(frames, hwnd, live=None):
            if frames == [b"one"]:
                entered.set()
                release.wait(2)
            processed.append((frames, hwnd))
        app._do_transcribe = transcribe
        first = threading.Thread(target=app._process_and_paste, kwargs={"frames": [b"one"], "hwnd": 17})
        def second_run():
            app._process_and_paste(frames=[b"two"], hwnd=18)
            second_done.set()
        second = threading.Thread(target=second_run)
        try:
            first.start()
            self.assertTrue(entered.wait(1))
            second.start()
            self.assertFalse(second_done.wait(0.15))
            release.set()
            first.join(2)
            second.join(2)
            self.assertEqual(processed, [([b"one"], 17), ([b"two"], 18)])
        finally:
            release.set()
            app._shutdown.set()
            first.join(2)
            if second.ident:
                second.join(2)

    def test_shutdown_interrupts_wait_without_starting_fallback(self):
        app = self.make_app()
        release = threading.Event()
        live = voice_typer._LiveTranscription(app.audio_frames)
        live.thread = threading.Thread(target=release.wait)
        live.thread.start()
        calls = []
        app._do_transcribe = lambda *_: calls.append(True)
        worker = threading.Thread(target=app._process_and_paste, kwargs={"live": live})
        try:
            worker.start()
            app._shutdown.set()
            worker.join(1)
            self.assertFalse(worker.is_alive())
            self.assertEqual(calls, [])
        finally:
            release.set()
            live.thread.join(1)
            worker.join(1)

    def test_live_scanner_bounds_work_and_advances_through_long_silence(self):
        app = self.make_app()
        seen = []
        app._local_speech_segments = lambda waveform: seen.append(waveform.size) or []
        block = bytes(voice_typer.CHUNK_SIZE * 2)
        frames = [block] * (voice_typer.SAMPLE_RATE * 320 // voice_typer.CHUNK_SIZE)
        live = voice_typer._LiveTranscription(frames)
        for _ in range(20):
            app._live_transcribe_step(live)
        self.assertGreater(live.consumed_frames * voice_typer.CHUNK_SIZE / voice_typer.SAMPLE_RATE, 300)
        self.assertLessEqual(max(seen), voice_typer.SAMPLE_RATE * 30 + voice_typer.CHUNK_SIZE)
        self.assertLessEqual(len(seen), 16)

    def test_leading_silence_does_not_pin_live_window(self):
        app = self.make_app()
        rate = voice_typer.SAMPLE_RATE
        frames = _frames_from_pcm(np.zeros(rate * 120, dtype=np.int16).tobytes())
        live = voice_typer._LiveTranscription(frames)
        def segments(waveform):
            start = max(0, 12 * rate - live.consumed_frames * voice_typer.CHUNK_SIZE)
            end = min(start + 22 * rate, waveform.size)
            return [(start, end)]
        app._local_speech_segments = segments
        app._local_model = SimpleNamespace(recognize=lambda *args, **kwargs: "речь")
        for _ in range(10):
            app._live_transcribe_step(live)
        self.assertGreater(live.consumed_frames * voice_typer.CHUNK_SIZE, 90 * rate)
        self.assertGreater(len(live.texts), 3)

    def test_word_rejected_by_vad_is_checked_before_advancing(self):
        app = self.make_app()
        pcm = np.zeros(voice_typer.SAMPLE_RATE * 30, dtype=np.int16)
        pcm[16000:19200] = 10000
        app._local_speech_segments = lambda waveform: []
        calls = []
        app._local_model = SimpleNamespace(recognize=lambda waveform, **kwargs: calls.append(waveform.size) or "да")
        live = voice_typer._LiveTranscription(_frames_from_pcm(pcm.tobytes()))
        app._live_transcribe_step(live)
        self.assertEqual(live.texts, ["да"])
        self.assertEqual(len(calls), 1)
        self.assertGreater(live.consumed_frames, 0)

    def test_mode_switch_never_clears_old_microphone_stop(self):
        app = self.make_app()
        old_stop = threading.Event()
        app._vad_stop = old_stop
        app._vad_thread = SimpleNamespace(is_alive=lambda: True, join=lambda timeout: None)
        app._listener = None
        app._key_held = False
        app._pressed_modifiers = set()
        app._mode = "Voice Activated"
        seen = []
        app._start_vad = lambda: seen.append(old_stop.is_set())
        app._apply_mode()
        self.assertEqual(seen, [True])
        self.assertTrue(old_stop.is_set())

    def test_vad_queue_preserves_order_and_target_windows(self):
        app = self.make_app()
        processed = []
        all_done = threading.Event()
        def transcribe(frames, hwnd, live=None):
            processed.append((frames, hwnd))
            if len(processed) == 20:
                all_done.set()
        app._do_transcribe = transcribe
        worker = threading.Thread(target=app._process_vad_jobs)
        try:
            app._processing_lock.acquire()
            worker.start()
            for n in range(20):
                app._vad_jobs.put(([bytes([n])], 100 + n))
            self.assertFalse(all_done.wait(0.1))
            app._processing_lock.release()
            self.assertTrue(all_done.wait(2))
            self.assertEqual(processed, [([bytes([n])], 100 + n) for n in range(20)])
        finally:
            app._shutdown.set()
            worker.join(2)

    def test_ptt_owns_processing_until_recording_finishes(self):
        app = self.make_app()
        app._hotkey_key = voice_typer.keyboard.Key.f8
        app._hotkey_modifiers = app._pressed_modifiers = set()
        app._key_held = False
        app._cancel_retry = threading.Event()
        app._user32 = SimpleNamespace(GetForegroundWindow=lambda: 17)
        release = threading.Event()
        done = threading.Event()
        app._record_loop = lambda: release.wait(2)
        app._start_live_transcription = lambda frames: None
        app._do_transcribe = lambda *_: done.set()
        try:
            with patch.object(voice_typer, "_get_window_title", return_value="Test"):
                app._on_key_press(app._hotkey_key)
                self.assertTrue(app._processing_lock.locked())
                original = app._record_thread
                app._on_key_release(app._hotkey_key)
                app._on_key_press(app._hotkey_key)
                self.assertIs(app._record_thread, original)
                self.assertFalse(done.is_set())
                release.set()
                self.assertTrue(done.wait(2))
        finally:
            release.set()
            app._shutdown.set()
            if app._record_thread:
                app._record_thread.join(2)

    def test_processing_waits_for_paste_completion(self):
        app = self.make_app()
        app._save_history_entry = lambda text: None
        callbacks = queue.Queue()
        app._ui = callbacks.put
        completion = []
        app._paste_pipeline = lambda text, hwnd, on_done: completion.append(on_done)
        finished = threading.Event()
        def run():
            app._finish_transcription("текст", "Local", 17)
            finished.set()
        worker = threading.Thread(target=run)
        try:
            worker.start()
            callbacks.get(timeout=1)()
            self.assertFalse(finished.wait(0.1))
            completion[0]()
            self.assertTrue(finished.wait(1))
        finally:
            app._shutdown.set()
            worker.join(1)

    def test_typing_completion_releases_next_phrase(self):
        h = _TypingHarness(self)
        h.type_text("текст")
        self.assertEqual(h.completed, [])
        h.run_all()
        self.assertEqual(h.completed, ["текст"])
        self.assertGreater(h.completed_at[0], h.sent_at[-1])


class _TypingHarness:
    """Набор диктовки с управляемыми таймерами after() и фальшивым SendInput."""

    def __init__(self, test, foreground=17, send_result=None, modifier_polls=0):
        self.timers = []
        self.now = 0
        self._order = 0
        self.sent_units = []        # единицы UTF-16 по порядку нажатий
        self.sent_flags = []        # флаги каждого события
        self.sent_at = []           # момент каждого вызова SendInput
        self.send_calls = 0
        self.statuses = []
        self.completed = []
        self.completed_at = []
        self.foreground = foreground
        self.focus_calls = []
        self.send_result = send_result
        self.modifier_polls = modifier_polls    # сколько опросов подряд модификатор ещё зажат
        app = voice_typer.VoiceTyperApp.__new__(voice_typer.VoiceTyperApp)
        app._log = lambda *_: None
        app._shutdown = threading.Event()
        app.root = SimpleNamespace(after=self.after)    # без clipboard_*: обращение к буферу Tk упало бы
        app._user32 = SimpleNamespace(
            GetForegroundWindow=lambda: self.foreground,
            IsWindow=lambda hwnd: True,
            SetForegroundWindow=self.set_foreground,
            GetAsyncKeyState=self.key_state,
        )
        app._set_status = lambda key, *args, **kwargs: self.statuses.append(key)
        app._send_input = self.send_input
        self.app = app
        test.enterContext(patch.object(voice_typer, "_get_window_title", return_value="Test"))
        # Любое обращение к системному буферу во время вставки — провал теста.
        user32 = voice_typer.ctypes.windll.user32
        for name in ("OpenClipboard", "EmptyClipboard", "SetClipboardData", "GetClipboardData"):
            test.enterContext(patch.object(user32, name, side_effect=AssertionError(f"{name} called")))

    def after(self, delay, callback):
        self._order += 1
        heapq.heappush(self.timers, (self.now + delay, self._order, callback))

    def set_foreground(self, hwnd):
        self.focus_calls.append((self.now, hwnd))
        self.foreground = hwnd
        return 1

    def key_state(self, key):
        if key == 0x11 and self.modifier_polls > 0:     # Ctrl
            self.modifier_polls -= 1
            return 0x8000
        return 0

    def send_input(self, count, events, size):
        self.send_calls += 1
        self.sent_at.append(self.now)
        assert size == voice_typer.ctypes.sizeof(voice_typer._INPUT)
        assert count == len(events)
        for event in events:
            assert event.type == voice_typer.INPUT_KEYBOARD and event.u.ki.wVk == 0
            self.sent_flags.append(event.u.ki.dwFlags)
            if not event.u.ki.dwFlags & voice_typer.KEYEVENTF_KEYUP:
                self.sent_units.append(event.u.ki.wScan)
        return count if self.send_result is None else self.send_result

    def typed_text(self):
        return b"".join(u.to_bytes(2, "little") for u in self.sent_units).decode("utf-16-le")

    def type_text(self, text, hwnd=17):
        def done():
            self.completed.append(text)
            self.completed_at.append(self.now)
        self.app._paste_pipeline(text, hwnd, on_done=done)

    def run_all(self, limit_ms=60_000):
        while self.timers:
            if self.timers[0][0] > limit_ms:
                raise AssertionError("таймеры не заканчиваются: бесконечное ожидание")
            self.now, _, callback = heapq.heappop(self.timers)
            callback()


class TypingInsertTests(unittest.TestCase):
    """Диктовка набирается в окно через SendInput и не касается буфера обмена (решение 2026-10-06)."""

    def test_text_is_typed_as_unicode_pairs_without_clipboard(self):
        h = _TypingHarness(self)
        h.type_text("Ссылка: https://genesis-pw.net/?a=1&b=«2»")
        h.run_all()
        self.assertEqual(h.typed_text(), "Ссылка: https://genesis-pw.net/?a=1&b=«2»")
        down = voice_typer.KEYEVENTF_UNICODE
        up = voice_typer.KEYEVENTF_UNICODE | voice_typer.KEYEVENTF_KEYUP
        self.assertEqual(h.sent_flags, [down, up] * len(h.sent_units))
        self.assertIn("status_pasted", h.statuses)
        self.assertEqual(len(h.completed), 1)

    def test_newlines_and_tabs_become_spaces(self):
        # Enter в чате отправил бы сообщение, Tab увёл бы фокус.
        h = _TypingHarness(self)
        h.type_text("первая\r\nвторая\nтретья\tчетвёртая")
        h.run_all()
        self.assertEqual(h.typed_text(), "первая вторая третья четвёртая")

    def test_long_text_goes_in_chunks_without_splitting_surrogates(self):
        text = "а" * 39 + "😀" + "б" * 100
        h = _TypingHarness(self)
        h.type_text(text)
        h.run_all()
        self.assertEqual(h.typed_text(), text)
        self.assertGreater(h.send_calls, 1)
        units = voice_typer._typing_units(text)
        for chunk in voice_typer._typing_chunks(units):
            self.assertFalse(0xD800 <= chunk[-1] <= 0xDBFF, "порция обрывает суррогатную пару")
        # Следующая порция уходит только после паузы: окно успевает принять символы.
        self.assertTrue(all(b > a for a, b in zip(h.sent_at, h.sent_at[1:])))

    def test_blocked_input_leaves_text_in_history_with_status(self):
        h = _TypingHarness(self, send_result=0)
        h.type_text("текст")
        h.run_all()
        self.assertEqual(h.send_calls, 1)
        self.assertIn("status_insert_failed", h.statuses)
        self.assertNotIn("status_pasted", h.statuses)
        self.assertEqual(h.completed, ["текст"])

    def test_waits_for_modifier_release_before_typing(self):
        h = _TypingHarness(self, modifier_polls=3)
        h.type_text("текст")
        h.run_all()
        self.assertEqual(h.typed_text(), "текст")
        self.assertGreaterEqual(h.sent_at[0], 3 * voice_typer.MODIFIER_POLL_MS)

    def test_stuck_modifier_does_not_block_forever(self):
        h = _TypingHarness(self, modifier_polls=10_000)
        h.type_text("текст")
        h.run_all()
        self.assertEqual(h.typed_text(), "текст")
        self.assertLessEqual(h.sent_at[0], voice_typer.MODIFIER_WAIT_MS + 500)

    def test_focus_returns_to_target_before_typing(self):
        h = _TypingHarness(self, foreground=99)
        h.type_text("текст", hwnd=17)
        h.run_all()
        self.assertEqual([hwnd for _, hwnd in h.focus_calls], [17])
        self.assertGreater(h.sent_at[0], h.focus_calls[0][0])
        self.assertEqual(h.typed_text(), "текст")

    def test_input_structure_matches_windows_size(self):
        expected = 40 if voice_typer.ctypes.sizeof(voice_typer.ctypes.c_void_p) == 8 else 28
        self.assertEqual(voice_typer.ctypes.sizeof(voice_typer._INPUT), expected)


if __name__ == "__main__":
    unittest.main()
