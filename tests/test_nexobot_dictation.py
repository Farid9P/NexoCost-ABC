"""Regresiones del editor, el dictado y las respuestas destacadas."""
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Event
from time import monotonic, sleep
import tkinter as tk
import unittest
from unittest.mock import Mock, patch

from app.nexobot.client import Client
from app.nexobot.local_answers import answer
from app.nexobot.requests import Request
from app.ui.nexobot_chat import ChatView


class DictationTests(unittest.TestCase):
    def test_draft_remains_editable_and_is_only_sent_explicitly(self):
        root = tk.Tk()
        root.withdraw()
        ready = Event()
        sent = []
        transcribe = Mock(return_value='¿Cuál fue el margen bruto?')

        def record(stop, on_ready):
            ready.set()
            on_ready()
            if not stop.wait(3):
                raise TimeoutError('El botón Detener no señaló el fin de la grabación.')
            return b'WAV de prueba', 2

        try:
            chat = ChatView(root, lambda: sent.append(chat.draft()), transcribe=transcribe)
            chat.pack()
            self.assertEqual(chat.entry.cget('wrap'), 'word')
            chat.entry.insert('1.0', 'Compara los datos.')
            chat.newline(None)
            self.assertEqual(chat.draft(), 'Compara los datos.\n')
            with patch('app.ui.nexobot_chat.record_microphone', side_effect=record):
                chat.mic_button.invoke()
                self.assertTrue(ready.wait(2))
                transcribe.assert_not_called()
                chat.stop_dictation_button.invoke()
                deadline = monotonic() + 3
                while chat.dictation.current and monotonic() < deadline:
                    root.update()
                    sleep(.01)
            transcribe.assert_called_once()
            self.assertEqual(chat.draft(), 'Compara los datos.\n¿Cuál fue el margen bruto?')
            self.assertFalse(sent)
            chat.entry.insert('end-1c', ' En el periodo activo.')
            chat.send_button.invoke()
            self.assertTrue(sent[0].endswith('En el periodo activo.'))

            _, message = chat.append('NexoBot', '**Margen bruto: 25 %.**\n\nCalculado con las ventas netas.')
            start, end = message.tag_ranges('respuesta_clave')
            self.assertEqual(message.get(start, end), 'Margen bruto: 25 %.')
            self.assertNotIn('**', message.get('1.0', 'end'))
            _, user_message = chat.append('Usuario', 'Asteriscos **literales**')
            self.assertIn('**literales**', user_message.get('1.0', 'end'))
        finally:
            root.destroy()

    def test_transcription_sends_audio_and_updates_estimated_cost(self):
        with TemporaryDirectory() as directory:
            client = Client(Path(directory))
            with patch('app.nexobot.client.get_key', return_value='key-for-test'), patch(
                    'app.nexobot.client.urllib.request.urlopen', return_value=BytesIO(b'{"text":"Saldo de enero"}')) as post:
                result = client.transcribe(b'RIFF-WAV', 30, request_state=Request())
            self.assertEqual(result, 'Saldo de enero')
            request = post.call_args.args[0]
            self.assertTrue(request.full_url.endswith('/audio/transcriptions'))
            self.assertIn(b'RIFF-WAV', request.data)
            self.assertAlmostEqual(client.usage(), 0.0015)

    def test_precise_local_answers_highlight_cost_and_margin(self):
        result = {'periodo': '2010-07', 'moneda': 'PEN', 'objetos': [
            {'Objeto': 'Pieza A', 'Costo total': '44'}, {'Objeto': 'Pieza B', 'Costo total': '80'}],
            'estado_resultados': [{'Objeto': 'Pieza A', 'Ventas': '100', 'Margen bruto': '25'}]}
        self.assertIn('**Pieza B registró el mayor costo total: PEN 80.00.**',
                      answer('¿Cuál es el objeto de mayor costo?', result))
        self.assertIn('**Pieza A obtuvo un margen bruto de 25.00% (PEN 25.00).**',
                      answer('¿Cuál es la rentabilidad de Pieza A?', result))
        self.assertIsNone(answer('¿Cuál es la rentabilidad de este objeto?', result))
