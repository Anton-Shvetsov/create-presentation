# Building on a designer's template

A designer's `.pptx` usually has a slide master and layouts (background, logo, fonts),
plus a few **designed sample slides** such as a title, section dividers and a closing
slide. create-presentation uses both:

- content slides are created on one of the template's layouts, so the master's
  background, logos and footer graphics appear automatically;
- designed slides are **cloned** from the samples, and only their text and pictures are
  replaced. The designer's formatting stays;
- the original sample slides are removed from the output (`keep_samples = true` keeps them).

## Steps

1. Inventory the template:

   ```sh
   create-presentation inspect brand.pptx
   ```

   It lists the slide size, every layout with its placeholders, and every sample slide
   with its shapes: name, kind, position in inches and a text preview. Use the
   sample-slide numbers with `deck.clone(n, …)` and the shape names in its `text=`,
   `images=` and `delete=`.

2. Make a theme from it once (docs/themes.md):

   ```sh
   create-presentation theme from-template brand.pptx --out themes/brand
   create-presentation theme preview themes/brand/brand.toml
   ```

   Or write `[template] file = "brand.pptx"` into an existing theme yourself.

3. Use it in a deck:

   ```yaml
   theme: themes/brand/brand.toml
   slides:
     - clone: 1                              # the designed title slide
       title: Title                          # heading in speech.md
       text: {TextBox 30: Talk title, TextBox 2051: Speaker}
       delete: [Группа 2053]
       speech: Good afternoon …
     - content: A content slide              # on the theme's content layout
       source: …
       body: …
     - content: Another layout
       layout: Two Content                   # any layout by name
     - clone: 19                             # e.g. the designed closing slide
   ```

   In Python: `deck.clone(1, text={...}, delete=[...])`, `deck.content(..., layout="Two Content")`.

## clone() details

- `text={name: "one line"}` or `{name: ["line 1", "line 2"]}`. The first paragraph and its
  first run are the model for every line, so font, size and colour stay as designed.
- `images={name: "photo.jpg"}` puts the picture into the frame of the named picture,
  cropped to fill it, at the same z-order position.
- `delete=[name, …]` removes shapes, including groups.
- Shapes inside groups are found by name too.
- A cloned slide has no page indicator unless you pass `page=True` (templates usually
  have their own).

## Content slides on a template

- The theme's `[template] content_layout` picks the layout; `layout=` overrides it per slide.
- Titles are drawn with the theme's title font and colour at the grid position. Set
  `title_placeholder = true` to fill the layout's own title placeholder instead.
- To put the source line into a layout's footer placeholder, set
  `source_placeholder = <idx>` (the idx comes from `inspect`).
- Placeholders that stay empty are removed, so "Click to add text" never shows.
- The slide background comes from the template; `[colors] background` is not applied.
