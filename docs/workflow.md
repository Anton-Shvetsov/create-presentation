# Making a good talk

This is the process behind decks that work well, such as a 7–10 minute classroom talk
about a research paper for non-specialists. Adapt the numbers to your case.

The talk lives in `talk/deck.yaml` (docs/deck-file.md). The storyline, sources and speech
below all end up in that one file, which you keep editing until the talk is ready.

## 1. Storyline first

Write and agree on the outline before any code:

- audience, language level, length, language of the slides, theme;
- one line per slide: **title**, the **takeaway** (the one thing to remember) and **what
  is shown** (diagram, numbers, quote, picture);
- for a paper talk: problem → what they did → what they found → why it matters → limits →
  summary;
- about one slide per minute; 6–10 content slides for 7–10 minutes.

If an agent writes the deck, it presents this outline and asks for confirmation.

## 2. Sources from the start

- Every content slide has a short `source:` footer: author, year, and section or figure.
  Define the long source strings once in `vars:`.
- Exact places (section, figure, quotation) go into `notes:`, which appear in the speaker
  notes.
- A `references` slide lists the full references. They are also added to `speech.md`.
- Mark your own illustrations as such, for example with a caption reading
  "Illustration: …".
- Every number on a slide must be traceable to a place in a source.

## 3. Slides

- One idea per slide; the takeaway line states it.
- Prefer a diagram, a big number or a quote to a list of bullets.
- Use `warm` for the problem or unwanted thing and `accent` for the solution or key term.
  Use colour sparingly.
- Keep text large: body 15–19 pt, numbers 38 pt and up.

## 4. Speech

- Write `speech:` for every slide in plain spoken language. For B1–B2 listeners, use short
  sentences and explain every term once.
- `speech.md` shows the word count and the estimated time (115 wpm in English, 100 in
  Russian). Aim for the target length minus about 10 % for pauses.

## 5. Review loop

1. `create-presentation build talk/`
2. Open `talk/out/build/render/slide-NN.png` and check each slide: overflow, overlap,
   alignment, empty areas, contrast, glyphs, and consistent sizes across slides.
3. Fix, rebuild, look again.
4. Present from `presentation.pdf`, which looks the same everywhere. Use
   `presentation.pptx` with its notes for editing and presenter view.
