import threading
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

    def test_clipboard_restore_precedes_next_phrase(self):
        app = self.make_app()
        actions, timers = [], []
        app._user32 = SimpleNamespace(GetForegroundWindow=lambda: 17, keybd_event=lambda *args: None)
        app.root = SimpleNamespace(after=lambda delay, callback: timers.append((delay, callback)))
        app._set_status = lambda *args, **kwargs: None
        app._restore_clipboard = lambda text: actions.append("restore")
        with patch.object(voice_typer, "_get_window_title", return_value="Test"):
            app._send_paste_keys(17, "original", lambda: actions.append("next"))
        self.assertEqual(actions, [])
        next(callback for delay, callback in timers if delay == 300)()
        self.assertEqual(actions, ["restore", "next"])


if __name__ == "__main__":
    unittest.main()
