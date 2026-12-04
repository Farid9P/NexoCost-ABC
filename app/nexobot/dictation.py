"""Capture the default Windows microphone as a WAV in memory."""
import ctypes as ct
from ctypes import wintypes as win
from io import BytesIO
import sys
import wave


RATE = 16000
SAMPLE_BYTES = 2
MAX_SECONDS = 120


class WaveFormat(ct.Structure):
    _fields_ = [('format', win.WORD), ('channels', win.WORD), ('rate', win.DWORD),
                ('bytes_per_second', win.DWORD), ('block_size', win.WORD),
                ('bits', win.WORD), ('extra', win.WORD)]


class WaveHeader(ct.Structure):
    _fields_ = [('data', ct.c_void_p), ('capacity', win.DWORD), ('recorded', win.DWORD),
                ('user', ct.c_size_t), ('flags', win.DWORD), ('loops', win.DWORD),
                ('next', ct.c_void_p), ('reserved', ct.c_size_t)]


def record_microphone(stop, ready):
    if sys.platform != 'win32':
        raise ValueError('El dictado con micrófono está disponible en Windows.')
    audio = ct.WinDLL('winmm')
    audio.waveInOpen.argtypes = [ct.POINTER(win.HANDLE), win.UINT, ct.POINTER(WaveFormat),
                                 ct.c_size_t, ct.c_size_t, win.DWORD]
    handle = win.HANDLE()
    audio_format = WaveFormat(1, 1, RATE, RATE * SAMPLE_BYTES, SAMPLE_BYTES, 16, 0)
    buffer = ct.create_string_buffer((MAX_SECONDS + 1) * RATE * SAMPLE_BYTES)
    header = WaveHeader(ct.addressof(buffer), len(buffer))
    header_size = ct.sizeof(header)
    prepared = False

    def check(code):
        if code:
            raise ValueError(f'Windows no pudo abrir o grabar el micrófono ({code}). Revisa el dispositivo y sus permisos.')

    check(audio.waveInOpen(ct.byref(handle), 0xFFFFFFFF, ct.byref(audio_format), 0, 0, 0))
    try:
        check(audio.waveInPrepareHeader(handle, ct.byref(header), header_size))
        prepared = True
        check(audio.waveInAddBuffer(handle, ct.byref(header), header_size))
        check(audio.waveInStart(handle))
        ready()
        stop.wait(MAX_SECONDS)
    finally:
        audio.waveInReset(handle)
        if prepared:
            audio.waveInUnprepareHeader(handle, ct.byref(header), header_size)
        audio.waveInClose(handle)

    length = header.recorded - header.recorded % SAMPLE_BYTES
    if length < RATE * SAMPLE_BYTES // 4:
        raise ValueError('La grabación fue demasiado breve. Intenta dictar otra vez.')
    samples = buffer[:length]
    if not any(memoryview(samples).cast('h')):
        raise ValueError('El micrófono no captó sonido. Revisa el dispositivo e intenta dictar otra vez.')
    output = BytesIO()
    with wave.open(output, 'wb') as wav:
        wav.setparams((1, SAMPLE_BYTES, RATE, 0, 'NONE', 'not compressed'))
        wav.writeframes(samples)
    return output.getvalue(), length / (RATE * SAMPLE_BYTES)
