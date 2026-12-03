"""Conversación reutilizable en la preparación y en el sistema clásico."""
from collections import deque
from datetime import datetime
import subprocess
import threading
import tkinter as tk
from tkinter import ttk

from ..constants import RESOURCE_DIR


NAVY = "#082858"
TEAL = "#00A889"
BACKGROUND = "#F3F7F9"
MUTED = "#5B6878"
AVATARS = RESOURCE_DIR / "parte_visual" / "NEXI" / "avatares_web"


class SpeechPlayback:
    script = """
    Add-Type -AssemblyName System.Speech
    [Console]::InputEncoding = [Text.Encoding]::UTF8
    $voice = New-Object System.Speech.Synthesis.SpeechSynthesizer
    try {
        $spanish = $voice.GetInstalledVoices() | Where-Object {
            $_.Enabled -and $_.VoiceInfo.Culture.TwoLetterISOLanguageName -eq 'es'
        } | Select-Object -First 1
        if ($spanish) { $voice.SelectVoice($spanish.VoiceInfo.Name) }
        $voice.Speak([Console]::In.ReadToEnd())
    } finally { $voice.Dispose() }
    """

    def __init__(self, text):
        self.lock = threading.Lock()
        self.cancelled = False
        self.failed = False
        self.process = None
        self.thread = threading.Thread(target=self.run, args=(text,), daemon=True)
        self.thread.start()

    def run(self, text):
        try:
            with self.lock:
                if self.cancelled:
                    return
                self.process = subprocess.Popen(
                    ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", self.script],
                    stdin=subprocess.PIPE, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
                process = self.process
            try:
                process.communicate(text.encode("utf-8"), timeout=120)
            except subprocess.TimeoutExpired:
                self.terminate(process)
                process.communicate()
                self.failed = True
            else:
                self.failed = process.returncode != 0
        except (OSError, subprocess.SubprocessError):
            self.failed = True
        finally:
            with self.lock:
                self.process = None

    @staticmethod
    def terminate(process):
        if process.poll() is None:
            try:
                process.kill()
            except OSError:
                if process.poll() is None:
                    raise

    def cancel(self):
        with self.lock:
            self.cancelled = True
            if self.process is not None:
                self.terminate(self.process)


class ChatView(tk.Frame):
    def __init__(self, parent, send, attach=None, voice=False, save_voice=None, stop=None):
        super().__init__(parent, bg=BACKGROUND)
        self.images = {}
        self.bubbles = []
        self.activity = None
        self.speaking = None
        self.audio_queue = deque()
        self.animation_timer = self.audio_timer = self.scroll_timer = None
        self.resize_timer = None
        self.preview_row = None
        self.preview_text = None
        self.last_reply = ""
        self.voice = tk.BooleanVar(self, voice)
        self.save_voice = save_voice

        header = tk.Frame(self, bg=NAVY)
        header.pack(fill="x")
        self.avatar(header, "10_Bienvenida", 60, NAVY).pack(side="left", padx=(12, 8), pady=8)
        title = tk.Frame(header, bg=NAVY)
        title.pack(side="left", fill="x", expand=True)
        tk.Label(title, text="NexoBot", bg=NAVY, fg="white",
                 font=("Segoe UI", 16, "bold")).pack(anchor="w")
        tk.Label(title, text="Asistente de costeo ABC", bg=NAVY, fg="#B5EDE2",
                 font=("Segoe UI", 9)).pack(anchor="w")

        transcript = tk.Frame(self, bg=BACKGROUND)
        transcript.pack(fill="both", expand=True, pady=(1, 0))
        self.canvas = tk.Canvas(transcript, bg=BACKGROUND, highlightthickness=0)
        self.canvas.pack(side="left", fill="both", expand=True)
        bar = ttk.Scrollbar(transcript, command=self.canvas.yview)
        bar.pack(side="right", fill="y")
        self.canvas.configure(yscrollcommand=bar.set)
        self.messages = tk.Frame(self.canvas, bg=BACKGROUND)
        self.body = self.canvas.create_window(0, 0, anchor="nw", window=self.messages)
        self.messages.bind("<Configure>", lambda _e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", self.resize)
        self.canvas.bind("<MouseWheel>", self.scroll)

        self.progress_row = tk.Frame(self, bg="#EAF8F5")
        self.avatar(self.progress_row, "03_Pensando", 27, "#EAF8F5").pack(side="left", padx=(8, 0))
        self.progress = tk.Label(self.progress_row, bg="#EAF8F5", fg=NAVY, anchor="w", padx=10,
                                 pady=4, font=("Segoe UI", 9, "bold"))
        self.progress.pack(side="left", fill="x", expand=True)
        if stop:
            ttk.Button(self.progress_row, text="Detener análisis", command=stop).pack(side="right", padx=6)
        composer = tk.Frame(self, bg="white", padx=6, pady=6)
        composer.pack(fill="x")
        self.composer = composer
        if attach:
            ttk.Button(composer, text="Adjuntar Excel", command=attach).pack(side="left", padx=(0, 4))
        self.entry = ttk.Entry(composer)
        self.entry.pack(side="left", fill="x", expand=True)
        self.entry.bind("<Return>", lambda _e: send())
        ttk.Button(composer, text="Enviar", command=send).pack(side="left", padx=(5, 0))
        audio = tk.Frame(self, bg=BACKGROUND)
        audio.pack(fill="x")
        ttk.Checkbutton(audio, text="Leer respuestas en voz alta", variable=self.voice,
                        command=self.change_voice).pack(side="left")
        ttk.Button(audio, text="Escuchar", command=lambda: self.read(self.last_reply)).pack(side="right")
        self.stop_audio_button = ttk.Button(audio, text="Detener audio", command=self.stop_audio)
        self.voice_status = tk.Label(self, bg=BACKGROUND, fg=MUTED, font=("Segoe UI", 9))
        self.voice_status.pack(fill="x")

    def avatar(self, parent, pose, size, background):
        key = (pose, size)
        if key not in self.images:
            try:
                from PIL import Image, ImageTk
                with Image.open(AVATARS / f"Nexi_{pose}.png") as source:
                    avatar = source.convert("RGBA")
                avatar.thumbnail((size, size), Image.Resampling.LANCZOS)
                self.images[key] = ImageTk.PhotoImage(avatar, master=self)
            except (ImportError, OSError, tk.TclError):
                self.images[key] = None
        photo = self.images[key]
        return tk.Label(parent, image=photo, text="" if photo else "N", bg=background,
                        fg=TEAL, font=("Segoe UI", 14, "bold"))

    def resize(self, event):
        self.canvas.itemconfigure(self.body, width=event.width)
        for message in self.bubbles:
            message.configure(width=min(self.wrap(),message.bubble_width))
        self.queue_reflow()

    def wrap(self):
        return max(12, min(100, (int(self.canvas.winfo_width() * .83) - 68) // 9))

    def queue_reflow(self):
        if self.resize_timer is None:
            self.resize_timer = self.after_idle(self.reflow)

    def reflow(self):
        self.resize_timer = None
        for message in self.bubbles:
            self.fit_message(message)

    @staticmethod
    def fit_message(message):
        lines = message.count("1.0", "end-1c", "displaylines")
        message.configure(height=(lines[0] if lines else 0) + 1)

    def scroll(self, event):
        self.canvas.yview_scroll(-int(event.delta / 120), "units")
        return "break"

    def append(self, role, text, label=None, timestamp=None, announce=False):
        row, message = self.bubble(role, text, label, timestamp)
        if role == "NexoBot":
            self.last_reply = text
            if announce and self.voice.get():
                self.read(text)
        return row, message

    def bubble(self, role, text, label=None, timestamp=None):
        outgoing = role == "Usuario"
        background = "#DAE9FF" if outgoing else "#EAF8F5"
        row = tk.Frame(self.messages, bg=BACKGROUND, padx=8, pady=5)
        row.pack(fill="x")
        if role == "NexoBot":
            self.avatar(row, "04_Explicando", 33, BACKGROUND).pack(side="left", anchor="n", padx=(0, 4))
        card = tk.Frame(row, bg=background, padx=10, pady=5)
        card.pack(side="right" if outgoing else "left")
        heading = tk.Label(card, text=label or role, bg=background, fg=NAVY,
                           font=("Segoe UI", 9, "bold"))
        heading.pack(anchor="w")
        message = tk.Text(card, bg=background, fg=NAVY, bd=0, highlightthickness=0,
                          width=self.wrap(), height=1, wrap="word", font=("Segoe UI", 10),
                          selectbackground=NAVY, selectforeground="white", cursor="xterm", exportselection=False)
        self.set_message(message, text)
        message.pack(anchor="w", pady=(2, 0))
        message.bind("<Configure>", lambda _e: self.fit_message(message))
        message.bind("<Control-c>", lambda _e: self.copy_selection(message))
        stamp = tk.Label(card, text=timestamp or "", bg=background, fg=MUTED, font=("Segoe UI", 8))
        if timestamp:
            stamp.pack(anchor="e")
        self.bubbles.append(message)
        for widget in (self.messages, row, card, heading, message, stamp):
            widget.bind("<MouseWheel>", self.scroll)
        if self.scroll_timer is None:
            self.scroll_timer = self.after_idle(self.scroll_to_end)
        return row, message

    def set_message(self,message,text):
        self.set_width(message,text)
        message.configure(state="normal")
        message.delete("1.0", "end")
        message.insert("1.0", text)
        message.configure(state="disabled")

    def set_width(self,message,text):
        message.bubble_width=max(12,max((len(line) for line in text.splitlines()),default=0))
        message.configure(width=min(self.wrap(),message.bubble_width))

    @staticmethod
    def copy_selection(message):
        if message.tag_ranges("sel"):
            message.clipboard_clear()
            message.clipboard_append(message.get("sel.first", "sel.last"))
        return "break"

    def preview(self, text):
        if self.preview_row is None:
            self.preview_row, self.preview_text = self.bubble("NexoBot", text)
        else:
            prior = self.preview_text.get("1.0", "end-1c")
            if text.startswith(prior):
                self.set_width(self.preview_text,text)
                self.preview_text.configure(state="normal")
                self.preview_text.insert("end-1c", text[len(prior):])
                self.preview_text.configure(state="disabled")
            else:
                self.set_message(self.preview_text, text)
        self.fit_message(self.preview_text)
        if self.scroll_timer is None:
            self.scroll_timer = self.after_idle(self.scroll_to_end)

    def clear_preview(self):
        if self.preview_row is not None:
            self.bubbles.remove(self.preview_text)
            self.preview_row.destroy()
            self.preview_row = self.preview_text = None

    def reset(self):
        self.clear_preview()
        for child in self.messages.winfo_children():
            child.destroy()
        self.bubbles.clear()
        self.last_reply = ""
        self.stop_audio()

    def working(self, stage=None):
        if self.animation_timer is not None:
            self.after_cancel(self.animation_timer)
            self.animation_timer = None
        self.activity = stage
        self.entry.state(["disabled"] if stage else ["!disabled"])
        if stage:
            self.progress_row.pack(fill="x", before=self.composer)
            self.animate(0, stage)
        else:
            self.progress_row.pack_forget()
            self.clear_preview()

    def animate(self, step, stage):
        if self.activity == stage:
            self.progress.configure(text=f"NexoBot · {stage}{'.' * (step % 3 + 1)}")
            self.animation_timer = self.after(450, self.animate, step + 1, stage)

    def scroll_to_end(self):
        self.scroll_timer = None
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        self.canvas.yview_moveto(1)

    def change_voice(self):
        if not self.voice.get():
            self.stop_audio()
        if self.save_voice:
            self.save_voice(self.voice.get())

    def read(self, text):
        if not text:
            return
        self.audio_queue.append(text)
        if self.audio_timer is None:
            self.play_next()

    def play_next(self):
        if not self.audio_queue:
            self.stop_audio_button.pack_forget()
            return
        self.voice_status.configure(text="")
        self.stop_audio_button.pack(side="right", padx=6)
        text = self.audio_queue.popleft()
        playback = self.speaking = SpeechPlayback(text)
        self.audio_timer = self.after(80, self.check_voice, playback)

    def check_voice(self, playback):
        if playback is not self.speaking:
            return
        self.audio_timer = None
        if playback.thread.is_alive():
            self.audio_timer = self.after(80, self.check_voice, playback)
            return
        self.speaking = None
        if playback.failed:
            self.audio_queue.clear()
            self.voice_status.configure(text="Windows no pudo reproducir la voz.")
        self.play_next()

    def stop_audio(self):
        self.audio_queue.clear()
        if self.audio_timer is not None:
            self.after_cancel(self.audio_timer)
            self.audio_timer = None
        playback, self.speaking = self.speaking, None
        if playback is not None:
            playback.cancel()
        self.stop_audio_button.pack_forget()

    def destroy(self):
        self.stop_audio()
        for timer in (self.animation_timer, self.scroll_timer, self.resize_timer):
            if timer is not None:
                self.after_cancel(timer)
        super().destroy()


def timestamp():
    return datetime.now().strftime("%H:%M")
