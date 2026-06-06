# The Butterfly Effect — slide deck 🦋

A lighthearted, image-first presentation about the beauty of the butterfly effect:
tiny, silly causes that snowball into world-changing consequences.

**Deliverable:** [`The-Butterfly-Effect.pptx`](./The-Butterfly-Effect.pptx) — 31 slides, 16:9 widescreen.

## What's inside
- **Intro** — what the butterfly effect is (butterfly + dominoes).
- **Example 1 — "How a World War accidentally created Anime."**
  WW2 → a shattered postwar Japan → one artist's comics to cheer people up →
  recovery → the manga & anime explosion (→ 👀).
- **Example 2 — "How a murdered dog led to 9/11 & ISIS."**
  A 1950s Texas dog → a vengeful young Charlie Wilson → his political career →
  funding fighters via Pakistan → the chain that ends at Al-Qaeda and ISIS.
- **Closing** — be kind to butterflies (and dogs).

Each beat gets its own slide, carried mostly by a custom illustration with one short
caption line, so the story flows visually. The heavier historical moments are handled
with restrained, tasteful, non-graphic artwork.

## Assets
All artwork is original, generated for this deck, and lives in [`assets/`](./assets).

## Rebuilding
The deck is assembled from the images by a small helper script:

```bash
pip install python-pptx Pillow
python3 build_deck.py   # -> The-Butterfly-Effect.pptx
```
