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


def speak(text, on_error):
    """Windows speech reads message text from stdin; chat never becomes a command."""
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
    try:
        subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script],
            input=text.encode("utf-8"), capture_output=True, check=True, timeout=120,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except (OSError, subprocess.SubprocessError):
        on_error()


class ChatView(tk.Frame):
    def __init__(self, parent, send, attach=None, voice=False, save_voice=None):
        super().__init__(parent, bg=BACKGROUND)
        self.images = {}
        self.bubbles = []
        self.activity = None
        self.speaking = None
        self.audio_queue = deque()
        self.animation_timer = self.audio_timer = self.scroll_timer = None
        self.last_reply = ""
        self.voice_error = threading.Event()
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
        for label in self.bubbles:
            label.configure(wraplength=self.wrap())

    def wrap(self):
        return max(120, int(self.canvas.winfo_width() * .78) - 30)

    def scroll(self, event):
        self.canvas.yview_scroll(-int(event.delta / 120), "units")
        return "break"

    def append(self, role, text, label=None, timestamp=None, announce=False):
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
        message = tk.Label(card, text=text, bg=background, fg=NAVY, justify="left",
                           wraplength=self.wrap(), font=("Segoe UI", 10))
        message.pack(anchor="w", pady=(2, 0))
        stamp = tk.Label(card, text=timestamp or "", bg=background, fg=MUTED, font=("Segoe UI", 8))
        if timestamp:
            stamp.pack(anchor="e")
        self.bubbles.append(message)
        for widget in (self.messages, row, card, heading, message, stamp):
            widget.bind("<MouseWheel>", self.scroll)
        if self.scroll_timer is None:
            self.scroll_timer = self.after_idle(self.scroll_to_end)
        if role == "NexoBot":
            self.last_reply = text
            if announce and self.voice.get():
                self.read(text)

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
            self.audio_queue.clear()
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
            return
        self.voice_status.configure(text="")
        self.voice_error.clear()
        text = self.audio_queue.popleft()
        self.speaking = threading.Thread(target=speak, args=(text, self.voice_error.set), daemon=True)
        self.speaking.start()
        self.audio_timer = self.after(200, self.check_voice)

    def check_voice(self):
        self.audio_timer = None
        if self.voice_error.is_set():
            self.audio_queue.clear()
            self.voice_status.configure(text="Windows no pudo reproducir la voz.")
        elif self.speaking.is_alive():
            self.audio_timer = self.after(200, self.check_voice)
        else:
            self.play_next()

    def destroy(self):
        for timer in (self.animation_timer, self.audio_timer, self.scroll_timer):
            if timer is not None:
                self.after_cancel(timer)
        super().destroy()


def timestamp():
    return datetime.now().strftime("%H:%M")
