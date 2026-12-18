"""Jingle Bells — морин хуурт зориулсан цоглог фонограм (F мажор).

Гаргах файлууд:
  jingle_bells_F_ayatai.mp3   — фонограм + морин хуурын дуугаар үндсэн ая
  jingle_bells_F_ayagui.mp3   — зөвхөн фонограм (ая байхгүй, амьдаар тоглоход)

Хэмнэл: морин төвөргөөн (ТУМ та-ка) — туурай, басс, хонх бүгд дагана.
Бүтэц (4/4, 160 bpm):
  4 цохилт тоолуур → Оршил (4 хэмжүүр) → Бадаг 1 → Дахилт →
  Бадаг 2 → Дахилт → Дахилт (төгсгөл) → Төгсгөлийн цохилт

Ажиллуулах: python3 make_backing.py   (numpy, ffmpeg хэрэгтэй)
"""
import subprocess
import wave
from pathlib import Path

import numpy as np

SR = 44100
BPM = 160
BEAT = 60.0 / BPM
BAR = 4
OUT = Path(__file__).resolve().parent
rng = np.random.default_rng(7)

NOTE_IDX = {"C": 0, "C#": 1, "Db": 1, "D": 2, "Eb": 3, "E": 4, "F": 5,
            "F#": 6, "Gb": 6, "G": 7, "Ab": 8, "A": 9, "Bb": 10, "B": 11}


def midi(name):
    return 12 * (int(name[-1]) + 1) + NOTE_IDX[name[:-1]]


def hz(m):
    return 440.0 * 2 ** ((m - 69) / 12)


# ---------------------------------------------------------------- melody (нот, цохилт)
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
# Оршилд хонхон дуугаар тоглох жижиг ая (дахилтын төгсгөл)
INTRO_GLOCK = [("Bb5", 1), ("Bb5", 1), ("Bb5", 1.5), ("Bb5", .5), ("Bb5", 1), ("A5", 1), ("A5", 1), ("A5", .5), ("A5", .5),
               ("C6", 1), ("C6", 1), ("Bb5", 1), ("G5", 1), ("C6", 4)]

CH = {
    "F": ["F", "A", "C"], "Bb": ["Bb", "D", "F"], "C": ["C", "E", "G"],
    "C7": ["C", "E", "Bb"], "Gm": ["G", "Bb", "D"], "G7": ["G", "B", "F"],
}
VERSE_CH = ["F", "F", "F", "Bb", "Gm", "C", "C7", "F",
            "F", "F", "F", "Bb", "Gm", "C7", "C7", "C7"]
CHORUS_CH = ["F", "F", "F", "F", "Bb", "F", "G7", "C7",
             "F", "F", "F", "F", "Bb", "F", "C7", "F"]
INTRO_CH = ["Bb", "F", "C7", "C7"]

for m, n in ((VERSE, 16), (CHORUS, 16), (INTRO_GLOCK, 4)):
    assert abs(sum(d for _, d in m) - n * BAR) < 1e-9

SECTIONS = [("intro", INTRO_CH, None), ("verse", VERSE_CH, VERSE), ("chorus", CHORUS_CH, CHORUS),
            ("verse", VERSE_CH, VERSE), ("chorus", CHORUS_CH, CHORUS), ("chorus", CHORUS_CH, CHORUS)]
COUNT_IN = 4
END_BEATS = 4
total_beats = COUNT_IN + sum(len(c) for _, c, _ in SECTIONS) * BAR + END_BEATS
N = int((total_beats * BEAT + 3.0) * SR)

tracks = {k: np.zeros(N) for k in ("piano", "bass", "drums", "bells", "glock", "khuur")}


def add(name, beat, sig):
    i = int(round(beat * BEAT * SR))
    j = min(N, i + len(sig))
    tracks[name][i:j] += sig[: j - i]


def tvec(sec):
    return np.arange(int(sec * SR)) / SR


# ---------------------------------------------------------------- instruments
def piano(f, dur, vel):
    t = tvec(dur + 0.5)
    s = sum(a * np.sin(2 * np.pi * f * k * t) * np.exp(-t * (2.5 + 1.6 * k))
            for k, a in enumerate([1.0, 0.55, 0.3, 0.15, 0.08], 1) if f * k < 9000)
    return vel * s * np.minimum(1, t / 0.003) * np.clip(1 - (t - dur) / 0.12, 0, 1)


def bass_note(f, dur, vel):
    t = tvec(dur + 0.1)
    s = np.sin(2 * np.pi * f * t) + 0.45 * np.sin(4 * np.pi * f * t) + 0.15 * np.sin(6 * np.pi * f * t)
    return vel * s * np.minimum(1, t / 0.005) * np.exp(-t * 3.0) * np.clip(1 - (t - dur) / 0.05, 0, 1)


def kick(vel):
    t = tvec(0.35)
    f = 50 + 110 * np.exp(-t * 30)
    return vel * np.sin(2 * np.pi * np.cumsum(f) / SR) * np.exp(-t * 9)


def snare(vel):
    t = tvec(0.22)
    noise = np.diff(rng.standard_normal(len(t)), prepend=0)
    tone = np.sin(2 * np.pi * 190 * t) * np.exp(-t * 25)
    return vel * (0.7 * noise * np.exp(-t * 18) + 0.6 * tone)


def clap(vel):
    t = tvec(0.2)
    noise = np.diff(rng.standard_normal(len(t)), prepend=0)
    env = sum(np.exp(-np.clip(t - d, 0, None) * 60) * (t >= d) for d in (0, 0.01, 0.02)) * np.exp(-t * 12)
    return vel * noise * env


def hat(vel, open_=False):
    t = tvec(0.25 if open_ else 0.05)
    noise = np.diff(np.diff(rng.standard_normal(len(t)), prepend=0), prepend=0)
    return vel * noise * np.exp(-t * (14 if open_ else 80))


def crash(vel):
    t = tvec(2.0)
    noise = np.diff(np.diff(rng.standard_normal(len(t)), prepend=0), prepend=0)
    return vel * noise * np.exp(-t * 2.2) * np.minimum(1, t / 0.002)


def sleigh(vel):
    t = tvec(0.15)
    hp = np.diff(np.diff(rng.standard_normal(len(t)), prepend=0), prepend=0)
    jingle = sum(np.sin(2 * np.pi * f * t + rng.uniform(0, 6)) for f in (5200, 6300, 7400, 8100))
    return vel * (0.5 * hp + 0.6 * jingle) * np.exp(-t * 30) * np.minimum(1, t / 0.003)


def stick(vel):
    t = tvec(0.06)
    return vel * (np.sin(2 * np.pi * 1800 * t) + 0.5 * rng.standard_normal(len(t))) * np.exp(-t * 90)


def glock(f, dur, vel):
    t = tvec(dur + 1.0)
    s = np.sin(2 * np.pi * f * t) * np.exp(-t * 3) + 0.25 * np.sin(2 * np.pi * f * 2.76 * t) * np.exp(-t * 9)
    return vel * s * np.minimum(1, t / 0.002)


def morin_khuur(f, dur, f_prev, vel):
    """Морин хуурын (нумтай чавхдаст) дуу: хурц гармоник, их биеийн резонанс,
    нумын шуугиан, хойшлогдсон вибрато, нотын хоорондох гулсалт."""
    t = tvec(dur + 0.2)
    n = len(t)
    glide = np.exp(-t / 0.025)  # өмнөх нотоос гулсаж орно
    start_ratio = (f_prev / f) if f_prev else 1.0
    start_ratio = np.clip(start_ratio, 0.94, 1.06)
    vib = 0.0055 * np.sin(2 * np.pi * 5.6 * t + rng.uniform(0, 6)) * np.clip((t - 0.12) / 0.25, 0, 1)
    inst = f * (1 + (start_ratio - 1) * glide) * (1 + vib)
    phase = 2 * np.pi * np.cumsum(inst) / SR
    s = np.zeros(n)
    for k in range(1, 40):
        fk = f * k
        if fk > 9000:
            break
        # их биеийн формант (≈ 280, 700, 1500, 2800 Гц)
        body = (1.0 * np.exp(-((fk - 280) / 120) ** 2) + 0.9 * np.exp(-((fk - 700) / 220) ** 2)
                + 0.6 * np.exp(-((fk - 1500) / 400) ** 2) + 0.45 * np.exp(-((fk - 2800) / 700) ** 2) + 0.12)
        s += (body / k ** 0.85) * np.sin(k * phase)
    # нумын шуугиан (эхлэлд илүү)
    noise = np.diff(rng.standard_normal(n), prepend=0)
    bow = noise * (0.05 + 0.25 * np.exp(-t / 0.05))
    pressure = 1 + 0.06 * np.sin(2 * np.pi * 2.3 * t + rng.uniform(0, 6))  # нумын даралт
    att = np.minimum(1, t / 0.05) ** 1.5
    rel = np.clip(1 - (t - dur) / 0.12, 0, 1)
    swell = 0.85 + 0.15 * np.minimum(1, t / max(dur * 0.6, 0.05))
    return vel * (s + bow) * att * rel * pressure * swell


def voicing(name, lo="A3", hi="A4"):
    out = []
    for p in CH[name]:
        m = 60 + NOTE_IDX[p]
        while m < midi(lo):
            m += 12
        while m > midi(hi):
            m -= 12
        out.append(m)
    return sorted(out)


def root(name, octave=2):
    return 12 * (octave + 1) + NOTE_IDX[CH[name][0]]


def hoof(vel, high=True):
    """Морины туурайн 'тах' — модон, хонхорхой дуу (кокос хальс шиг)."""
    t = tvec(0.09)
    f0 = 1050 if high else 760
    tone = np.sin(2 * np.pi * f0 * t) + 0.5 * np.sin(2 * np.pi * f0 * 1.6 * t)
    click = np.diff(rng.standard_normal(len(t)), prepend=0) * np.exp(-t * 300)
    return vel * (tone * np.exp(-t * 55) + 0.4 * click)


# Морин төвөргөөн: цохилт бүрт "ТАХ . та-ка" (0, ¾-ийн өмнө 2 богино) → TУМ та-ка TУМ та-ка
GALLOP = ((0.0, 1.0), (0.5, 0.55), (0.75, 0.7))

# ---------------------------------------------------------------- render
# Тоолуур: 1 хэмжүүр туурайн төвөргөөн (цохилт бүр онцлогтой)
for b in range(COUNT_IN):
    for off, v in GALLOP:
        add("drums", b + off, hoof(v * (1.0 if off == 0 else 0.8), high=(off != 0.5)))

beat = COUNT_IN
for sname, chords, melody in SECTIONS:
    s0 = beat
    nb = len(chords)
    add("drums", s0, crash(0.6))
    for bi, ch in enumerate(chords):
        b0 = s0 + bi * BAR
        last_bar = bi == nb - 1
        r, fifth = root(ch), root(ch) + 7
        # Басс: төвөргөөн хэмнэл — цохилт бүрт ТУМ та-ка (1,3 дээр үндэс, 2,4 дээр квинт)
        for beat_i in range(4):
            base = r if beat_i % 2 == 0 else fifth
            add("bass", b0 + beat_i, bass_note(hz(base), 0.4 * BEAT, 1.0))
            add("bass", b0 + beat_i + 0.5, bass_note(hz(base), 0.2 * BEAT, 0.6))
            add("bass", b0 + beat_i + 0.75, bass_note(hz(base + (12 if beat_i % 2 else 0)), 0.2 * BEAT, 0.7))
        # Төгөлдөр хуур: 1, 3 дээр аккорд, 2, 4-ийн өмнө төвөргөөн "та-ка"
        vs = voicing(ch)
        for m in vs:
            for off, v, d in ((0, .35, .8), (1, .3, .35), (1.5, .2, .2), (1.75, .25, .2),
                              (2, .32, .8), (3, .3, .35), (3.5, .2, .2), (3.75, .25, .2)):
                add("piano", b0 + off, piano(hz(m + (12 if off in (1, 3) else 0)), d * BEAT, v))
        # Бөмбөр + туурай
        if last_bar:
            add("drums", b0, kick(1.0))
            add("drums", b0 + 1, snare(0.8))
            for k in range(8):
                add("drums", b0 + 2 + k * 0.25, snare(0.35 + 0.08 * k))
            for beat_i in range(2):
                for off, v in GALLOP:
                    add("drums", b0 + beat_i + off, hoof(v, high=(off != 0.5)))
        else:
            for off in (0, 2):
                add("drums", b0 + off, kick(1.0))
            for off in (1, 3):
                add("drums", b0 + off, snare(0.6))
                add("drums", b0 + off, clap(0.4))
            for beat_i in range(4):
                for off, v in GALLOP:
                    add("drums", b0 + beat_i + off, hoof(v, high=(off != 0.5)))
        # Чарганы хонх: туурайн хэмнэлийг дагана
        for beat_i in range(4):
            for off, v in GALLOP:
                acc = 1.0 if (off == 0 and beat_i % 2) else 0.6
                add("bells", b0 + beat_i + off, sleigh(v * acc))
    if sname == "intro":
        mb = s0
        for note, d in INTRO_GLOCK:
            add("glock", mb, glock(hz(midi(note)), d * BEAT, 0.8))
            mb += d
    if melody:
        mb, prev = s0, None
        for note, d in melody:
            f = hz(midi(note))
            legato = 0.92 if d >= 1 else 0.85
            add("khuur", mb, morin_khuur(f, d * BEAT * legato, prev, 1.0))
            prev = f
            mb += d
    beat += nb * BAR

# Төгсгөл: F аккордоор "та-да!"
add("drums", beat, crash(1.0))
add("drums", beat, kick(1.0))
for m in (midi("F3"), midi("A3"), midi("C4"), midi("F4"), midi("A4"), midi("C5")):
    add("piano", beat, piano(hz(m), END_BEATS * BEAT, 0.45))
add("bass", beat, bass_note(hz(midi("F2")), END_BEATS * BEAT * 0.8, 1.0))
add("glock", beat, glock(hz(midi("F6")), 2.0, 0.7))
for k in range(12):
    add("bells", beat + k * 0.125, sleigh(0.7 * (1 - k / 14)))
add("khuur", beat, morin_khuur(hz(midi("F4")), END_BEATS * BEAT * 0.9, hz(midi("G4")), 1.0))


# ---------------------------------------------------------------- mix
def reverb(x, secs=1.4, wet=0.14):
    n = int(secs * SR)
    t = np.arange(n) / SR
    ir = rng.standard_normal(n) * np.exp(-t * 4.5)
    ir[0] = 0
    ir /= np.sqrt(np.sum(ir ** 2))
    L = 1 << int(np.ceil(np.log2(len(x) + n)))
    return x + wet * np.fft.irfft(np.fft.rfft(x, L) * np.fft.rfft(ir, L), L)[: len(x)]


def norm(x):
    return x / (np.max(np.abs(x)) + 1e-9)


band = (0.42 * norm(tracks["piano"]) + 0.55 * norm(tracks["bass"]) + 0.45 * norm(tracks["drums"])
        + 0.13 * norm(tracks["bells"]) + 0.22 * norm(tracks["glock"]))
khuur = 0.5 * norm(reverb(tracks["khuur"], 1.8, 0.25))


def write(path_mp3, sig):
    sig = reverb(sig, wet=0.1)
    sig = np.tanh(1.4 * sig / np.max(np.abs(sig)))  # зөөлөн компресс → илүү "чанга, цоглог"
    sig = 0.89 * sig / np.max(np.abs(sig))
    fade = int(1.5 * SR)
    sig[-fade:] *= np.linspace(1, 0, fade)
    wav = path_mp3.with_suffix(".wav")
    with wave.open(str(wav), "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(SR)
        w.writeframes((sig * 32767).astype(np.int16).tobytes())
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-i", str(wav),
                    "-ac", "2", "-b:a", "192k", str(path_mp3)], check=True)
    wav.unlink()
    print(path_mp3.name, f"{len(sig) / SR:.1f} сек")


write(OUT / "jingle_bells_F_ayatai.mp3", band + khuur)
write(OUT / "jingle_bells_F_ayagui.mp3", band)
