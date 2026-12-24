# Usage: python3 make_samesong_audio.py  ->  audio/samesong_mix.mp3
# Twinkle, Twinkle, Little Star (traditional, public domain tune) as a music box, plus one pop per element on the beat.
import math, os, struct, subprocess, tempfile, wave
R, DUR, START, BEAT = 48000, 9, .1, .53
music, pops = [0.0] * (DUR * R), [0.0] * (DUR * R)
def bell(t, midi, g, decay):
    f, s0 = 440 * 2 ** ((midi - 69) / 12), int(t * R)
    for n in range(min(int(2.6 * R), len(music) - s0)):
        x = n / R
        music[s0 + n] += g * min(1, x / .003) * (math.sin(2 * math.pi * f * x) * math.exp(-x * decay) + .3 * math.sin(4 * math.pi * f * x) * math.exp(-x * decay * 1.8) + .1 * math.sin(2 * math.pi * 5.4 * f * x) * math.exp(-x * 16))
C, D, E, F, G, A = 72, 74, 76, 77, 79, 81
for beat, note in zip([0, 1, 2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13, 14], [C, C, G, G, A, A, G, F, F, E, E, D, D, C]):
    bell(START + beat * BEAT, note, 1, 2.6)
CH = {'C': (48, 60, 64), 'F': (53, 60, 65), 'G': (55, 59, 65)}
for i, c in enumerate('CCFCFCGC'):  # one chord every two beats: bass, then the chord
    bell(START + 2 * i * BEAT, CH[c][0], .5, 2.2)
    for n in CH[c][1:]:
        bell(START + (2 * i + 1) * BEAT, n, .24, 3)
CUES = {0: (300, .9), 2: (360, 1), 3: (240, .8), 4: (270, .9), 5: (400, .7), 6: (440, .85), 7: (500, .85), 8: (380, .7), 9: (560, 1), 10: (340, .9), 11: (460, .6), 12: (300, 1), 14: (560, .5), 15: (420, .5)}
for beat, (f, g) in CUES.items():
    ph, s0 = 0, int((START + beat * BEAT + .02) * R)
    for n in range(int(.16 * R)):
        x = n / R
        ph += 2 * math.pi * f * (1 + 1.9 * (1 - math.exp(-x * 38))) / R
        pops[s0 + n] += g * (math.sin(ph) + .22 * math.sin(2 * ph)) * min(1, x / .0015) * math.exp(-x * 36)
def save(o, path):
    m = max(map(abs, o))
    with wave.open(path, 'wb') as w:
        w.setnchannels(1); w.setsampwidth(2); w.setframerate(R)
        w.writeframes(b''.join(struct.pack('<h', int(v / m * .7 * 32767)) for v in o))
with tempfile.TemporaryDirectory() as d:
    save(music, d + '/m.wav'); save(pops, d + '/p.wav')
    subprocess.run(['ffmpeg', '-y', '-v', 'error', '-i', d + '/m.wav', '-i', d + '/p.wav', '-filter_complex',
        '[0]aecho=.9:.5:45|90:.22|.12,volume=.5,afade=t=out:st=8.3:d=0.7[m];[m][1]amix=inputs=2:normalize=0,volume=10dB,alimiter=limit=.8:level=0,aformat=channel_layouts=stereo', '-b:a', '192k', 'audio/samesong_mix.mp3'], check=True)
