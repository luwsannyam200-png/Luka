"""Jingle Bells — морин хуурт зориулсан фонограм (F мажор).

Гаргах файлууд:
  jingle_bells_F_ayatai.mp3   — фонограм + үндсэн ая сулхан (бэлтгэлд/тоглолтод)
  jingle_bells_F_ayagui.mp3   — зөвхөн фонограм (ая байхгүй)

Бүтэц (4/4, 112 bpm):
  4 цохилт тоолуур → Оршил (4 хэмжүүр) → Бадаг 1 → Дахилт →
  Бадаг 2 → Дахилт → Дахилт (төгсгөл) → Төгсгөлийн аккорд

Ажиллуулах: python3 make_backing.py   (numpy, ffmpeg хэрэгтэй)
"""
import subprocess
import wave
from pathlib import Path

import numpy as np

SR = 44100
BPM = 112
BEAT = 60.0 / BPM
BAR = 4  # beats per bar
OUT = Path(__file__).resolve().parent

NOTE_IDX = {"C": 0, "C#": 1, "Db": 1, "D": 2, "Eb": 3, "E": 4, "F": 5,
            "F#": 6, "Gb": 6, "G": 7, "Ab": 8, "A": 9, "Bb": 10, "B": 11}


def midi(name):
    pitch, octave = name[:-1], int(name[-1])
    return 12 * (octave + 1) + NOTE_IDX[pitch]


def hz(m):
    return 440.0 * 2 ** ((m - 69) / 12)


# ---------------------------------------------------------------- melody
# (нот, цохилтын урт)
VERSE = [
    ("C4", 1), ("A4", 1), ("G4", 1), ("F4", 1), ("C4", 3), ("C4", .5), ("C4", .5),
    ("C4", 1), ("A4", 1), ("G4", 1), ("F4", 1), ("D4", 4),
    ("D4", 1), ("Bb4", 1), ("A4", 1), ("G4", 1), ("E4", 4),
    ("C5", 1), ("C5", 1), ("Bb4", 1), ("G4", 1), ("A4", 4),
    ("C4", 1), ("A4", 1), ("G4", 1), ("F4", 1), ("C4", 4),
    ("C4", 1), ("A4", 1), ("G4", 1), ("F4", 1), ("D4", 3), ("D4", 1),
    ("D4", 1), ("Bb4", 1), ("A4", 1), ("G4", 1), ("C5", 1), ("C5", 1), ("C5", 1), ("C5", 1),
    ("D5", 1), ("C5", 1), ("Bb4", 1), ("G4", 1), ("F4", 2), ("C5", 2),
]
CHORUS_A = [
    ("A4", 1), ("A4", 1), ("A4", 2), ("A4", 1), ("A4", 1), ("A4", 2),
    ("A4", 1), ("C5", 1), ("F4", 1.5), ("G4", .5), ("A4", 4),
    ("Bb4", 1), ("Bb4", 1), ("Bb4", 1.5), ("Bb4", .5), ("Bb4", 1), ("A4", 1), ("A4", 1), ("A4", .5), ("A4", .5),
]
CHORUS = (CHORUS_A + [("A4", 1), ("G4", 1), ("G4", 1), ("A4", 1), ("G4", 2), ("C5", 2)]
          + CHORUS_A + [("C5", 1), ("C5", 1), ("Bb4", 1), ("G4", 1), ("F4", 4)])

# ---------------------------------------------------------------- chords (1 per bar)
CH = {
    "F": ["F", "A", "C"], "Bb": ["Bb", "D", "F"], "C": ["C", "E", "G"],
    "C7": ["C", "E", "Bb"], "Gm": ["G", "Bb", "D"], "G7": ["G", "B", "F"],
    "Dm": ["D", "F", "A"],
}
VERSE_CH = ["F", "F", "F", "Bb", "Gm", "C", "C7", "F",
            "F", "F", "F", "Bb", "Gm", "C7", "C7", "C7"]
CHORUS_CH = ["F", "F", "F", "F", "Bb", "F", "G7", "C7",
             "F", "F", "F", "F", "Bb", "F", "C7", "F"]
INTRO_CH = ["Bb", "F", "C7", "C7"]


def check(mel, nbars):
    assert abs(sum(d for _, d in mel) - nbars * BAR) < 1e-9, sum(d for _, d in mel)


check(VERSE, 16)
check(CHORUS, 16)

# ---------------------------------------------------------------- arrangement
sections = []  # (name, chords, melody or None)
sections.append(("intro", INTRO_CH, None))
sections.append(("verse", VERSE_CH, VERSE))
sections.append(("chorus", CHORUS_CH, CHORUS))
sections.append(("verse", VERSE_CH, VERSE))
sections.append(("chorus", CHORUS_CH, CHORUS))
sections.append(("chorus", CHORUS_CH, CHORUS))

COUNT_IN = 4  # beats
total_bars = sum(len(c) for _, c, _ in sections)
END_BEATS = 6  # last held chord tail
total_sec = (COUNT_IN + total_bars * BAR + END_BEATS) * BEAT + 3.0
N = int(total_sec * SR)

acc = np.zeros(N)
bass = np.zeros(N)
bells = np.zeros(N)
mel = np.zeros(N)
rng = np.random.default_rng(7)


def t_idx(beat):
    return int(round(beat * BEAT * SR))


def add(buf, start_beat, sig):
    i = t_idx(start_beat)
    j = min(N, i + len(sig))
    buf[i:j] += sig[: j - i]


def piano(f, dur, vel=1.0):
    n = int((dur + 0.8) * SR)
    t = np.arange(n) / SR
    s = np.zeros(n)
    for k, a in enumerate([1.0, 0.5, 0.25, 0.12, 0.06], start=1):
        if f * k > 8000:
            break
        s += a * np.sin(2 * np.pi * f * k * t) * np.exp(-t * (2.2 + 1.3 * k))
    env = np.minimum(1, t / 0.004)
    rel = np.clip(1 - (t - dur) / 0.25, 0, 1)
    return vel * s * env * rel


def bass_note(f, dur, vel=1.0):
    n = int((dur + 0.3) * SR)
    t = np.arange(n) / SR
    s = np.sin(2 * np.pi * f * t) + 0.35 * np.sin(4 * np.pi * f * t) + 0.1 * np.sin(6 * np.pi * f * t)
    env = np.minimum(1, t / 0.008) * np.exp(-t * 2.0)
    rel = np.clip(1 - (t - dur) / 0.08, 0, 1)
    return vel * s * env * rel


def sleigh(vel=1.0):
    n = int(0.18 * SR)
    t = np.arange(n) / SR
    noise = rng.standard_normal(n)
    hp = np.diff(np.diff(noise, prepend=0), prepend=0)  # crude high-pass
    jingle = sum(np.sin(2 * np.pi * f * t + rng.uniform(0, 6)) for f in (5200, 6300, 7400, 8100))
    s = (0.5 * hp + 0.6 * jingle) * np.exp(-t * 28) * np.minimum(1, t / 0.003)
    return vel * s


def stick(vel=1.0):
    n = int(0.06 * SR)
    t = np.arange(n) / SR
    s = (np.sin(2 * np.pi * 1800 * t) + 0.5 * rng.standard_normal(n)) * np.exp(-t * 90)
    return vel * s


def soft_lead(f, dur, vel=1.0):
    """Сулхан, зөөлөн 'флейт/хийл' маягийн дуу — морин хуурыг дарахгүй."""
    n = int((dur + 0.25) * SR)
    t = np.arange(n) / SR
    vib = 0.004 * np.sin(2 * np.pi * 5.2 * t) * np.minimum(1, t / 0.35)
    phase = 2 * np.pi * f * np.cumsum(1 + vib) / SR
    s = np.sin(phase) + 0.28 * np.sin(2 * phase) + 0.12 * np.sin(3 * phase) + 0.05 * np.sin(4 * phase)
    att = np.minimum(1, t / 0.04)
    sustain = np.where(t < dur, 1 - 0.15 * np.minimum(1, t / max(dur, 0.1)), 0.85)
    rel = np.clip(1 - (t - dur * 0.95) / 0.18, 0, 1)
    return vel * s * att * sustain * rel


def voicing(name):
    """Аккордыг C4–A4 орчим байрлуулна."""
    notes = []
    for p in CH[name]:
        m = 12 * 5 + NOTE_IDX[p]  # octave 4
        while m < midi("Bb3"):
            m += 12
        while m > midi("A4"):
            m -= 12
        notes.append(m)
    return sorted(notes)


def root_m(name, octave=2):
    return 12 * (octave + 1) + NOTE_IDX[CH[name][0]]


def fifth_m(name):
    m = root_m(name) + 7
    return m if m <= midi("C3") else m - 12


# ---------------------------------------------------------------- render
# count-in: 4 sticks
for b in range(COUNT_IN):
    add(bells, b, stick(0.9 if b == 0 else 0.6))

beat = COUNT_IN
for name, chords, melody in sections:
    sec_start = beat
    for bi, ch in enumerate(chords):
        b0 = sec_start + bi * BAR
        intro_soft = 0.8 if name == "intro" else 1.0
        # bass: oom on 1 & 3 (root, fifth)
        add(bass, b0, bass_note(hz(root_m(ch)), 0.95, intro_soft))
        add(bass, b0 + 2, bass_note(hz(fifth_m(ch)), 0.95, 0.85 * intro_soft))
        # piano: pah on 2 & 4, plus light pad on 1
        vs = voicing(ch)
        for m in vs:
            add(acc, b0, piano(hz(m), 0.9, 0.22 * intro_soft))
            add(acc, b0 + 1, piano(hz(m), 0.45, 0.35 * intro_soft))
            add(acc, b0 + 3, piano(hz(m), 0.45, 0.35 * intro_soft))
            add(acc, b0 + 2.5, piano(hz(m + 12), 0.3, 0.12 * intro_soft))
        # sleigh bells on 8ths, accent on 2 & 4
        for e in range(8):
            accent = 1.0 if e in (2, 6) else 0.45
            add(bells, b0 + e * 0.5, sleigh(accent * (0.7 if name == "intro" else 1.0)))
    if melody:
        mb = sec_start
        for note, d in melody:
            add(mel, mb, soft_lead(hz(midi(note)), d * BEAT))
            mb += d
    beat += len(chords) * BAR

# Final held F chord + bell shake
final_vs = [midi("F3"), midi("A3"), midi("C4"), midi("F4"), midi("A4")]
for m in final_vs:
    add(acc, beat, piano(hz(m), END_BEATS * BEAT, 0.4))
add(bass, beat, bass_note(hz(midi("F2")), END_BEATS * BEAT * 0.8, 1.0))
for k in range(16):
    add(bells, beat + k * 0.125, sleigh(0.6 * (1 - k / 20)))
add(mel, beat, soft_lead(hz(midi("F4")), END_BEATS * BEAT * 0.7, 0.8))


# ---------------------------------------------------------------- reverb + mix
def reverb(x, secs=1.6, wet=0.18):
    n = int(secs * SR)
    t = np.arange(n) / SR
    ir = rng.standard_normal(n) * np.exp(-t * 4.0)
    ir[0] = 0
    ir /= np.sqrt(np.sum(ir ** 2))
    L = 1 << int(np.ceil(np.log2(len(x) + n)))
    y = np.fft.irfft(np.fft.rfft(x, L) * np.fft.rfft(ir, L), L)[: len(x)]
    return x + wet * y


def norm(x):
    return x / (np.max(np.abs(x)) + 1e-9)


band = 0.55 * norm(acc) + 0.55 * norm(bass) + 0.16 * norm(bells)
melody_track = 0.22 * norm(mel)  # ~ -10 dB зөөлөн


def write(path_mp3, sig):
    sig = reverb(sig)
    sig = 0.89 * sig / np.max(np.abs(sig))  # ~ -1 dBFS
    fade = int(2.0 * SR)
    sig[-fade:] *= np.linspace(1, 0, fade)
    pcm = (sig * 32767).astype(np.int16)
    wav = path_mp3.with_suffix(".wav")
    with wave.open(str(wav), "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(SR)
        w.writeframes(pcm.tobytes())
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-i", str(wav),
                    "-ac", "2", "-b:a", "192k", str(path_mp3)], check=True)
    wav.unlink()
    print(path_mp3.name, f"{len(sig) / SR:.1f} сек")


write(OUT / "jingle_bells_F_ayatai.mp3", band + melody_track)
write(OUT / "jingle_bells_F_ayagui.mp3", band)
