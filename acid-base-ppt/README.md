# Acid–Base Concepts: pastel presentation

| File | What it is |
|---|---|
| `Acid_Base_Concepts_Enhanced.pptx` | The redesigned deck: 21 slides, pastel "pH scale" theme, speaker notes on every slide, fully editable |
| `Acid_Base_Concepts_Enhanced.pdf` | The same deck as a PDF, for phones or printing |
| `Acid_Base_Concepts_Original_Converted.pptx` | Step 1: a plain, editable PPTX conversion of the original 20-slide PDF |
| `preview.jpg` | All enhanced slides on one page |

## What changed in the enhanced deck

- **Theme from the topic:** every colour is a pastel version of the universal-indicator pH scale.
  The six speakers walk along it, from Speaker 1 (acidic pink) to Speaker 6 (basic lavender).
  The dots next to each speaker chip show where you are in the talk.
- **All original content kept**, rebuilt as diagrams: definition cards, colour-coded equations,
  conjugate-pair brackets, Lewis electron-pair arrows, strong vs weak beakers, a Ka/Kb fraction view.
- **Chemistry added:** everyday acids and bases (stomach acid, car batteries, vinegar, soap, limewater),
  oxide reactions, worked examples for each limitation, molecule drawings (H₃O⁺, BF₃, AlCl₃),
  and a real titration curve (10 mL 0.1 M HCl vs 0.1 M NaOH, a native chart computed from the chemistry).
- **One bonus slide (slide 3, "Acids and Bases Around Us"):** a pH scale with everyday items.
  Delete it if you want to keep the original 20 slides.
- **Speaker notes:** a short script for each slide, under the slide in PowerPoint's Notes pane.
- To use real names, edit the "Speaker 1…6" chips on the title slide, the closing slide and each slide's footer.

## Rebuilding

```bash
cd build
npm install
npm run build        # writes both decks to build/out/
```

The `build/` scripts draw the illustrations (`assets.js`), the original conversion (`build_original.js`)
and the enhanced deck (`build_enhanced.js`). They use Calibri, with Cambria Math for the ⇌ arrow.
