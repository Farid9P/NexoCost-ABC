"""Conversación reutilizable en la preparación y en el sistema clásico."""
from collections import deque
from datetime import datetime
import re
import subprocess
import threading
import tkinter as tk
from tkinter import font, ttk

from ..constants import RESOURCE_DIR
from ..nexobot.dictation import record_microphone
from ..nexobot.requests import Requests


NAVY = "#082858"
TEAL = "#00A889"
BACKGROUND = "#F3F7F9"
MUTED = "#5B6878"
AVATARS = RESOURCE_DIR / "parte_visual" / "NEXI" / "avatares_web"
BOLD = re.compile(r'\*\*([^*\n]+)\*\*')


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
    def __init__(self, parent, send, attach=None, voice=False, save_voice=None, stop=None, *, transcribe=None, on_dictation_done=None):
        super().__init__(parent, bg=BACKGROUND)
        self.images = {}
        self.bubbles = []
        self.activity = None
        self.speaking = None
        self.audio_queue = deque()
        self.animation_timer = self.audio_timer = self.scroll_timer = None
        self.resize_timer = None
        self.transcript_width = None
        self.message_font = font.Font(root=self, family='Segoe UI', size=10)
        self.bold_font = self.message_font.copy()
        self.bold_font.configure(weight='bold')
        self.preview_row = None
        self.preview_text = None
        self.last_reply = ""
        self.voice = tk.BooleanVar(self, voice)
        self.save_voice = save_voice
        self.transcribe = transcribe
        self.on_dictation_done = on_dictation_done
        self.dictation = Requests()
        self.dictation_stop = None
        self.dictation_timer = None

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
        composer = tk.Frame(self, bg="white", padx=8, pady=7)
        composer.pack(fill="x", pady=(4, 0))
        self.composer = composer
        editor = tk.Frame(composer, bg='#F7FAFF', highlightbackground='#B9CBE1', highlightthickness=1)
        editor.pack(fill='x')
        self.entry = tk.Text(editor, height=3, width=1, wrap='word', undo=True, padx=8, pady=6,
                             bd=0, highlightthickness=0, bg='#F7FAFF', fg=NAVY, insertbackground=NAVY,
                             font=self.message_font)
        self.entry.pack(side='left', fill='both', expand=True)
        scrollbar = ttk.Scrollbar(editor, orient='vertical', command=self.entry.yview)
        scrollbar.pack(side='right', fill='y')
        self.entry.configure(yscrollcommand=scrollbar.set)
        self.entry.bind('<FocusIn>', lambda _event: editor.configure(highlightbackground=TEAL))
        self.entry.bind('<FocusOut>', lambda _event: editor.configure(highlightbackground='#B9CBE1'))
        self.entry.bind('<Return>', lambda _event: self.send_draft(send))
        self.entry.bind('<KP_Enter>', lambda _event: self.send_draft(send))
        self.entry.bind('<Shift-Return>', self.newline)
        self.entry.bind('<Shift-KP_Enter>', self.newline)

        actions = tk.Frame(composer, bg='white')
        actions.pack(fill='x', pady=(6, 0))
        if attach:
            ttk.Button(actions, text='Adjuntar Excel', command=attach).pack(side='left', padx=(0, 4))
        self.send_button = ttk.Button(actions, text='Enviar', command=lambda: self.send_draft(send))
        self.send_button.pack(side='right')
        self.mic_button = ttk.Button(actions, text='🎙 Dictar', command=self.start_dictation)
        self.stop_dictation_button = ttk.Button(actions, text='■ Detener', command=self.finish_dictation)
        if transcribe is not None:
            self.mic_button.pack(side='left')
        self.composer_status = tk.Label(composer, text='Enter para enviar · Shift + Enter para una línea nueva',
                                        bg='white', fg=MUTED, font=('Segoe UI', 9), anchor='w', justify='left')
        self.composer_status.pack(fill='x', pady=(4, 0))
        composer.bind('<Configure>', lambda event: self.composer_status.configure(wraplength=max(100, event.width - 16)))
        audio = tk.Frame(self, bg=BACKGROUND)
        audio.pack(fill="x")
        ttk.Checkbutton(audio, text="Leer respuestas en voz alta", variable=self.voice,
                        command=self.change_voice).pack(side="left")
        ttk.Button(audio, text="Escuchar", command=lambda: self.read(self.last_reply)).pack(side="right")
        self.stop_audio_button = ttk.Button(audio, text="Detener audio", command=self.stop_audio)
        self.voice_status = tk.Label(self, bg=BACKGROUND, fg=MUTED, font=("Segoe UI", 9))
        self.voice_status.pack(fill="x")

    def draft(self):
        return self.entry.get('1.0', 'end-1c')

    def clear_draft(self):
        self.entry.delete('1.0', 'end')
        self.entry.edit_reset()

    def send_draft(self, send):
        if not self.activity and self.dictation.current is None and self.draft().strip():
            send()
        return 'break'

    def newline(self, _event):
        if not self.activity:
            if self.entry.tag_ranges('sel'):
                self.entry.delete('sel.first', 'sel.last')
            self.entry.insert('insert', '\n')
            self.entry.see('insert')
        return 'break'

    def start_dictation(self):
        if self.activity or self.dictation.current or self.transcribe is None:
            return
        self.stop_audio()
        stop = self.dictation_stop = threading.Event()
        transcribe = self.transcribe
        self.mic_button.pack_forget()
        self.stop_dictation_button.pack(side='left')
        self.send_button.state(['disabled'])
        self.composer_status.configure(text='Abriendo micrófono…')

        def work(request, publish):
            data, seconds = record_microphone(stop, lambda: publish('Escuchando… Pulsa Detener para transcribir con OpenAI.'))
            if not stop.is_set():
                publish('Se alcanzó el máximo de 2 minutos. Pulsa Detener para transcribir.')
                stop.wait()
            request.check()
            publish('Transcribiendo con OpenAI…')
            return transcribe(data, seconds, request_state=request)

        self.dictation.start(work, self.insert_transcript)
        self.dictation_timer = self.after(70, self.poll_dictation)

    def finish_dictation(self):
        if self.dictation_stop is not None:
            self.dictation_stop.set()
            self.stop_dictation_button.state(['disabled'])
            self.composer_status.configure(text='Cerrando el micrófono y preparando la transcripción…')

    def poll_dictation(self):
        self.dictation_timer = None
        self.dictation.drain(self.dictation_progress, self.dictation_finished)
        if self.dictation.current is not None:
            self.dictation_timer = self.after(70, self.poll_dictation)

    def dictation_progress(self, text):
        if self.dictation_stop is not None and self.dictation_stop.is_set() and text.startswith('Escuchando'):
            return
        if text.startswith('Transcribiendo'):
            self.stop_dictation_button.state(['disabled'])
        self.composer_status.configure(text=text)

    def dictation_finished(self, callback, text, error, _started):
        self.cancel_dictation()
        if error or not text:
            self.composer_status.configure(text=error or 'El dictado no produjo texto. Intenta de nuevo.')
        else:
            callback(text)
        if self.on_dictation_done:
            self.on_dictation_done()

    def insert_transcript(self, text):
        before = self.draft()
        separator = '\n' if before and not before.endswith('\n') else ''
        self.entry.insert('end-1c', separator + text)
        self.entry.focus_set()
        self.entry.mark_set('insert', 'end-1c')
        self.entry.see('insert')
        self.composer_status.configure(text='Dictado listo. Revisa o edita el mensaje antes de enviarlo.')

    def cancel_dictation(self):
        self.dictation.cancel()
        if self.dictation_stop is not None:
            self.dictation_stop.set()
            self.dictation_stop = None
        if self.dictation_timer is not None:
            self.after_cancel(self.dictation_timer)
            self.dictation_timer = None
        self.stop_dictation_button.pack_forget()
        self.stop_dictation_button.state(['!disabled'])
        if self.transcribe is not None:
            self.mic_button.pack(side='left')
        self.send_button.state(['disabled'] if self.activity else ['!disabled'])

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
        if event.width == self.transcript_width:
            return
        self.transcript_width = event.width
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

    def fit_message(self, message):
        # Text.count(displaylines) can stall on Windows while Tk is laying out a bubble.
        bold = bool(message.tag_ranges('respuesta_clave'))
        measure = self.bold_font.measure if bold else self.message_font.measure
        width = max(1, int(message.cget('width')) * self.message_font.measure('0') - 8)
        text = message.get('1.0', 'end-1c')
        if getattr(message, 'last_layout', None) == (width, text, bold):
            return
        message.last_layout = (width, text, bold)
        space_width = measure(' ')
        height = 0
        for paragraph in text.split('\n'):
            height += 1
            used = 0
            for word in paragraph.split(' '):
                pixels = measure(word)
                space = space_width if used else 0
                if used and used + space + pixels > width:
                    height += 1
                    used = 0
                    space = 0
                if pixels > width:
                    extra, pixels = divmod(pixels - 1, width)
                    height += extra
                    pixels += 1
                used += space + pixels
        if height != int(message.cget('height')):
            message.configure(height=max(1,height))

    def scroll(self, event):
        self.canvas.yview_scroll(-int(event.delta / 120), "units")
        return "break"

    def append(self, role, text, label=None, timestamp=None, announce=False):
        row, message = self.bubble(role, text, label, timestamp)
        if role == "NexoBot":
            self.last_reply = BOLD.sub(r'\1', text)
            if announce and self.voice.get():
                self.read(self.last_reply)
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
                          width=self.wrap(), height=1, wrap="word", font=self.message_font,
                          selectbackground=NAVY, selectforeground="white", cursor="xterm", exportselection=False)
        message.is_reply = role == 'NexoBot'
        message.tag_configure('respuesta_clave', font=self.bold_font)
        self.set_message(message, text)
        message.pack(anchor="w", pady=(2, 0))
        def fit_on_width_change(event):
            if event.width != getattr(message, 'measured_width', None):
                message.measured_width = event.width
                self.queue_reflow()

        message.bind('<Configure>', fit_on_width_change)
        self.queue_reflow()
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
        self.set_width(message, BOLD.sub(r'\1',text) if message.is_reply else text)
        message.configure(state="normal")
        message.delete("1.0", "end")
        end = 0
        if message.is_reply:
            for match in BOLD.finditer(text):
                message.insert('end-1c', text[end:match.start()], ())
                message.insert('end-1c', match[1], 'respuesta_clave')
                end = match.end()
        message.insert('end-1c', text[end:], ())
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
        self.cancel_dictation()

    def working(self, stage=None):
        if self.animation_timer is not None:
            self.after_cancel(self.animation_timer)
            self.animation_timer = None
        self.activity = stage
        if stage and self.dictation.current:
            self.cancel_dictation()
        self.entry.configure(state='disabled' if stage else 'normal')
        for button in (self.send_button, self.mic_button):
            button.state(['disabled'] if stage else ['!disabled'])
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
        if not text or self.dictation.current is not None:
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
        self.cancel_dictation()
        self.stop_audio()
        for timer in (self.animation_timer, self.scroll_timer, self.resize_timer):
            if timer is not None:
                self.after_cancel(timer)
        super().destroy()


def timestamp():
    return datetime.now().strftime("%H:%M")
