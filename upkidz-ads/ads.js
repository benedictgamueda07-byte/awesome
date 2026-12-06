// =====================================================================
//  UpKidz video ads — ALL COPY LIVES HERE. Edit text, then re-render.
//  Coordinates: 1000 x 1000 design canvas (x,y = element center).
//  Markup in text: *yellow*  _blue_  ~coral~  ^mint^   | = line break
//  Times are in seconds, relative to the scene start.
// =====================================================================

window.BRAND = {
  logoHtml: 'Up<b>Kidz</b><span class="arr">▲</span>',
  footer: 'UPKIDZ TUTORIAL SERVICES · ENROLL NOW',
};

const CTA_BUTTON = 'Message us →';   // e.g. 'Enroll now →', 'Book a free assessment →'

window.ADS = {

  // -------------------------------------------------------------------
  // AD 1 — Parent quiz (like the reference "Anong next move mo?")  ~40s
  // -------------------------------------------------------------------
  quiz: {
    duration: 40,
    scenes: [
      { start: 0, end: 5.2, els: [
        { type: 'pill', text: 'Parent Quiz', x: 500, y: 150 },
        { type: 'title', text: 'Anak mo, nag-hohomework|_pero ayaw matapos..._', size: 56, x: 500, y: 255, w: 900, anim: 'words', at: .3 },
        { type: 'note', icon: '⏰', text: '<span class="big">2 oras</span>nakaupo na', x: 330, y: 480, w: 322, rot: -5, at: 1.4, anim: 'drop', bg: 'var(--blue)', color: '#fff' },
        { type: 'note', icon: '📄', text: '<span class="big">1 page</span>pa lang tapos', x: 660, y: 500, w: 322, rot: 4, at: 2.0, anim: 'drop', bg: 'var(--yellow)' },
        { type: 'title', text: 'Anong gagawin|*mo?*', size: 72, x: 500, y: 760, w: 900, anim: 'words', at: 3.0 },
      ]},
      { start: 5.2, end: 12.4, els: [
        { type: 'title', text: 'Anong gagawin *mo?*', size: 58, x: 500, y: 140, w: 900, anim: 'fade', dur: .3 },
        { type: 'option', letter: 'A', text: 'Pagalitan para matuto', x: 500, y: 290, w: 874, anim: 'left', at: .4 },
        { type: 'option', letter: 'B', text: 'Ikaw na lang ang gumawa', x: 500, y: 410, w: 874, anim: 'left', at: 1.3 },
        { type: 'option', letter: 'C', text: 'Bigyan ng gadget para tumahimik', x: 500, y: 530, w: 874, anim: 'left', at: 2.2 },
        { type: 'option', letter: 'D', text: 'Hanapan ng tamang paraan ng pagtuturo', x: 500, y: 650, w: 874, anim: 'left', at: 3.1, hl: 5.6 },
        { type: 'hand', text: 'May sagot ka na?', size: 44, x: 500, y: 790, at: 4.0, anim: 'up' },
        { type: 'cursor', at: 4.2, path: [[4.2, 760, 900], [5.4, 640, 655]], clicks: [5.5] },
      ]},
      { start: 12.4, end: 18.2, els: [
        { type: 'hand', text: 'Ang totoo...', size: 52, x: 500, y: 220, anim: 'up' },
        { type: 'note', text: '<span style="font-family:Baloo;font-weight:800;font-size:1.35em;line-height:1.05;display:block;text-transform:uppercase">Hindi tamad<br>ang bata.</span>', x: 500, y: 410, w: 644, rot: -3, at: .8, anim: 'pop', bg: 'var(--yellow)' },
        { type: 'title', text: 'Minsan, *iba lang ang paraan*|niya ng pag-aaral.', size: 50, x: 500, y: 680, w: 900, anim: 'words', at: 2.2 },
      ]},
      { start: 18.2, end: 25.6, els: [
        { type: 'hand', text: 'Sa', size: 44, x: 500, y: 140, anim: 'fade' },
        { type: 'title', text: 'UpKidz *Tutorial Services,*', size: 60, x: 500, y: 205, w: 900, anim: 'words', at: .2 },
        { type: 'note', icon: '🧑‍🏫', text: 'Patient na tutor,<br><span class="b">sanay sa bata</span>', x: 245, y: 470, w: 334, rot: -5, at: 1.4, anim: 'drop' },
        { type: 'note', icon: '🎯', text: 'Turo na <span class="b">bagay sa learning style</span> ni anak', x: 520, y: 500, w: 334, rot: 3, at: 2.2, anim: 'drop', bg: 'var(--yellow)' },
        { type: 'note', icon: '📝', text: 'Homework help<br>+ review sa <span class="b">exams</span>', x: 790, y: 465, w: 310, rot: -2, at: 3.0, anim: 'drop' },
        { type: 'title', text: 'Kami na ang *bahala.*', size: 58, x: 500, y: 790, w: 900, anim: 'words', at: 4.4 },
      ]},
      { start: 25.6, end: 32, els: [
        { type: 'title', text: 'Ang resulta|para kay *anak:*', size: 60, x: 500, y: 190, w: 900, anim: 'words' },
        { type: 'option', letter: '✓', text: 'Mas <b>confident</b> sa klase', x: 500, y: 390, w: 805, anim: 'right', at: 1.0, hl: 1.4 },
        { type: 'option', letter: '✓', text: 'Mas maayos na <b>study habits</b>', x: 500, y: 510, w: 805, anim: 'right', at: 1.9, hl: 2.3 },
        { type: 'option', letter: '✓', text: 'Hindi na <b>stress</b> ang homework time', x: 500, y: 630, w: 805, anim: 'right', at: 2.8, hl: 3.2 },
        { type: 'hand', text: '(para sa inyong dalawa 💛)', size: 40, x: 500, y: 770, at: 4.0, anim: 'up' },
      ]},
      { start: 32, end: 35.2, els: [
        { type: 'pill', text: 'Final Question', x: 500, y: 300 },
        { type: 'title', text: 'Ready na ba si anak|mag-*level up?*', size: 76, x: 500, y: 480, w: 940, anim: 'words', at: .3 },
      ]},
      { start: 35.2, end: 40, els: [
        { type: 'pill', text: '📚 Now Enrolling', x: 500, y: 230 },
        { type: 'title', text: 'Enroll na|sa *UpKidz!*', size: 88, x: 500, y: 390, w: 940, anim: 'words', at: .2, noExit: true },
        { type: 'note', text: 'I-message kami para sa schedule at rates.', x: 500, y: 600, w: 598, rot: -2, at: 1.2, anim: 'pop', size: 40, noExit: true },
        { type: 'button', text: CTA_BUTTON, x: 500, y: 770, at: 1.9, anim: 'pop', pulse: true, noExit: true },
        { type: 'cursor', at: 2.6, path: [[2.6, 800, 960], [3.6, 560, 780]], clicks: [3.8], noExit: true },
      ]},
    ],
  },

  // -------------------------------------------------------------------
  // AD 2 — Subjects reveal loop (like the reference speaker cards)  ~9s
  // -------------------------------------------------------------------
  subjects: {
    duration: 9,
    scenes: [
      { start: 0, end: 9, els: [
        { type: 'title', text: 'Tutorial para sa|*batang nangangarap*', size: 60, x: 500, y: 165, w: 920, anim: 'words', noExit: true },
        { type: 'hand', text: 'tulong sa bawat subject — isa-isa, hanggang gets na', size: 34, x: 500, y: 262, at: .8, anim: 'fade', noExit: true },
        { type: 'polaroid', num: '01', icon: '📖', text: 'Reading', sub: 'Phonics & comprehension', bg: 'var(--blue)', x: 215, y: 470, w: 250, rot: -5, at: 1.2, noExit: true },
        { type: 'polaroid', num: '02', icon: '🔢', text: 'Math', sub: 'From basics to problem solving', bg: 'var(--yellow)', x: 500, y: 455, w: 250, rot: 2, at: 1.8, noExit: true },
        { type: 'polaroid', num: '03', icon: '🔬', text: 'Science', sub: 'Masaya pag naiintindihan', bg: 'var(--blue)', x: 785, y: 470, w: 250, rot: 5, at: 2.4, noExit: true },
        { type: 'polaroid', num: '04', icon: '🗣️', text: 'English', sub: 'Speaking & grammar', bg: 'var(--yellow)', x: 215, y: 775, w: 250, rot: 4, at: 3.0, noExit: true },
        { type: 'polaroid', num: '05', icon: '🇵🇭', text: 'Filipino', sub: 'Pagbasa at pagsulat', bg: 'var(--blue)', x: 500, y: 790, w: 250, rot: -3, at: 3.6, noExit: true },
        { type: 'polaroid', num: '06', icon: '✍️', text: 'Homework', sub: 'Help & exam review', bg: 'var(--yellow)', x: 785, y: 775, w: 250, rot: -5, at: 4.2, noExit: true },
      ]},
    ],
  },

  // -------------------------------------------------------------------
  // AD 3 — "Pamilyar ba 'to?" pain points -> CTA  ~16s
  // -------------------------------------------------------------------
  painpoints: {
    duration: 16,
    scenes: [
      { start: 0, end: 8.6, els: [
        { type: 'pill', text: 'Parents, pamilyar ba \'to?', x: 500, y: 140 },
        { type: 'note', text: '"Mama, <span class="b">hindi ko gets!</span>" 😩', x: 290, y: 330, w: 414, rot: -6, at: .6, anim: 'drop', size: 48 },
        { type: 'note', text: '10PM na, <b>homework pa rin</b> 🌙', x: 700, y: 360, w: 391, rot: 5, at: 1.6, anim: 'drop', size: 48, bg: 'var(--yellow)' },
        { type: 'note', text: 'Ikaw na ang <b>nag-aaral ulit</b> ng lessons 😅', x: 300, y: 610, w: 414, rot: 3, at: 2.6, anim: 'drop', size: 45, bg: 'var(--blue)', color: '#fff' },
        { type: 'note', text: 'Kinakabahan sa <span class="b">exams</span> 📝', x: 700, y: 640, w: 379, rot: -4, at: 3.6, anim: 'drop', size: 48 },
        { type: 'title', text: 'Hindi ka *nag-iisa.*', size: 64, x: 500, y: 860, w: 900, anim: 'words', at: 5.0 },
      ]},
      { start: 8.6, end: 16, els: [
        { type: 'hand', text: 'Hayaan mong tulungan ka namin.', size: 46, x: 500, y: 200, anim: 'up', noExit: true },
        { type: 'title', text: 'Up<span class="y">Kidz</span>|_Tutorial Services_', size: 96, x: 500, y: 385, w: 940, anim: 'pop', at: .5, noExit: true },
        { type: 'note', text: 'Para sa batang mas <b>confident</b>, at magulang na mas <b>panatag.</b>', x: 500, y: 600, w: 690, rot: -2, at: 1.4, anim: 'pop', size: 42, bg: 'var(--yellow)', noExit: true },
        { type: 'button', text: CTA_BUTTON, x: 500, y: 790, at: 2.4, anim: 'pop', pulse: true, noExit: true },
        { type: 'cursor', at: 3.2, path: [[3.2, 820, 960], [4.2, 560, 800]], clicks: [4.4], noExit: true },
      ]},
    ],
  },
};
