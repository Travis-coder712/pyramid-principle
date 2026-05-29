# The Pyramid Principle

A standalone, one-and-done learning module on Barbara Minto's Pyramid Principle —
lead with the answer, structure ideas into a pyramid, open with SCQA, keep groups MECE.

Live at: https://travis-coder712.github.io/pyramid-principle/

## What's here

- `index.html` — the whole module. No build step, no dependencies, no tracking.
  Concepts, a before/after worked example, interactive SCQA + pyramid builders
  (with an AI-critique prompt generator), and a downloadable toolkit.
- `downloads/Pyramid-Principle-Toolkit.pptx` — 6 reusable, fill-in slide templates.
- `scripts/build-toolkit.js` — regenerates the .pptx via `pptxgenjs`.
- `.github/workflows/deploy.yml` — auto-deploys to GitHub Pages on push to `main`.

## Regenerating the toolkit

```bash
npm install            # installs pptxgenjs
node scripts/build-toolkit.js
```

## Editing

Edit `index.html` directly, commit, and push. GitHub Actions deploys within a minute or two.

## Part of Studio

Linked from https://travis-coder712.github.io/studio/
