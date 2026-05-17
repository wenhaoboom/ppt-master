## canvas
- viewBox: 0 0 1280 720
- format: PPT 16:9

## colors
- bg: #FFFFFF
- surface: #F5F7FA
- primary: #2B5B84
- accent: #3A8FB7
- secondary_accent: #6BA368
- text: #1A1A1A
- text_secondary: #5C5C5C
- border: #E0E4E8

## typography
- font_family: Microsoft YaHei, PingFang SC, sans-serif
- title_family: Cambria, SimSun, serif
- code_family: Consolas, "Courier New", monospace
- body: 20
- title: 28
- cover_title: 40
- subtitle: 22
- annotation: 14

## icons
- library: tabler-outline
- stroke_width: 2
- inventory: droplet, microscope, flask, chart-bar, map-pin, target, list-check, eye, alert-triangle, search

## page_rhythm
- P01: anchor
- P02: dense
- P03: dense
- P04: dense
- P05: breathing

## forbidden
- Mixing icon libraries
- rgba()
- `<style>`, `class`, `<foreignObject>`, `textPath`, `@font-face`, `<animate*>`, `<script>`, `<iframe>`, `<symbol>`+`<use>`
- `<g opacity>` (set opacity on each child element individually)
- HTML named entities in text — write as raw Unicode; XML reserved chars must be escaped as &amp; &lt; &gt; &quot; &apos;
