# Harbinger Card Conversion Handover

## Goal

Analyze whether 4e-style Harbinger cards can be generated from the 3.5e sources:

- `001_Harbinger.pdf`
- `Harbinger Skirmish Cards.pdf`
- `HarbingerCards.xlsx`

Focus example: `Cleric of Yondalla`.

## Main findings

- `HarbingerCards.xlsx` is the best source for generation. It is structured, row-based, and already maps each creature to an image.
- `Harbinger Skirmish Cards.pdf` was not useful for direct extraction in this session because text was not easily machine-readable.
- The split 4e PDF page `harbinger4_cards_split/001_Harbinger_1.pdf` does contain extractable text in compressed streams.
- The 4e card is not a literal restatement of the 3.5e card. It is a conversion/adaptation.

## Cleric of Yondalla source data

From `HarbingerCards.tsv` line 39 and workbook row 39:

- Num: `2`
- Name: `Cleric of Yondalla`
- Alignment: `LG`
- Price: `14`
- Level: `2`
- Speed: `3`
- AC: `23`
- HP: `15`
- Melee Atk: `0`
- Melee Dmg: `5`
- Size: `S`
- Type: `Humanoid`
- SubType: `Halfling`
- Cmdr Lvl: `3`
- Cmdr Effect: `Attack +2 against larger creatures. WARBAND BUILDING: Halflings of any faction are legal in your warband.`
- Spec 1: `Save`, value `+4`
- Spec 2: `Turn Undead`, level `2`, qty `1`
- Spell 1: `cure light wounds`, qty `2`, range `touch`, effect `heal 5 hp`
- Spell 2: `magic weapon`, qty `1`, range `touch`, effect `attack +1, ignore DR`

## Workbook structure

Workbook sheets:

- `Stats`
- `PicShapeMap`

Important detail:

- Cell `E39` in `Stats` is a rich-value image cell, not plain text.
- `PicShapeMap` row 39 maps the card to:
  - `CardNum=2`
  - `CardName=Cleric of Yondalla`
  - `ImagePath=inputs/images/creature_pics/02_Cleric_of_Yondalla.jpg`

The workbook zip internals show that the image is stored through Excel rich data metadata. For `E39`, `vm="38"` maps to `xl/media/image39.png`.

## 4e split-page findings

File analyzed:

- `harbinger4_cards_split/001_Harbinger_1.pdf`

The page contains multiple cards. The `Cleric of Yondalla` card text was extracted from a decompressed PDF stream.

Recovered 4e-style card contents for `Cleric of Yondalla`:

- Cost: `14`
- AC: `21`
- Level: `3`
- Speed: `5`
- HP: `30`
- DEF: `15`
- Card number: `2/80`
- Attack action: `Short Sword: +10 vs AC; 10 Damage`
- Special power: `Tower Shield: +2 AC and +2 DEF against R attacks.`
- Champion rating: `Champion 1`
- Warband Building: `All Halfling creatures are legal in your warband.`
- Champion use text 1: `Use at start of round. Until end of round, each ally has +2 Attack and +5 M Damage against Medium or larger enemies.`
- Champion use text 2: `Use when a Halfling ally hits a Medium or larger enemy. That ally heals 15 HP.`
- Abilities: `Good`, `Halfling`, `Divine`

## Interpretation

This confirms the 4e card is generated through a conversion layer, not direct layout from 3.5e text:

- `LG` becomes `Good`
- `Halfling` is preserved
- commander text is expanded into 4e-style champion powers
- 3.5e spells and specials are selectively transformed or omitted
- combat stats are rebalanced for the 4e-style card format

## Background/frame finding

The card background is raster, not vector.

- The PDF page contains many `/Subtype /Image` XObjects.
- Extracted JPEG assets include:
  - `pdf_extract_page1/obj_26.jpg`
  - `pdf_extract_page1/obj_59.jpg`
- These are card-frame/background images.
- Text and some layout are drawn separately in PDF commands on top.

So the page composition is hybrid:

- background/frame: raster image
- miniature art: raster image
- labels and rules text: PDF text/vector instructions

## Useful extracted assets

- Creature art:
  - `creature_pics/02_Cleric_of_Yondalla.jpg`
- Extracted PDF card pieces:
  - `pdf_extract_page1/obj_26.jpg`
  - `pdf_extract_page1/obj_30.jpg`
  - `pdf_extract_page1/obj_48.jpg`
  - `pdf_extract_page1/obj_59.jpg`
  - `pdf_extract_page1/obj_63.jpg`
  - `pdf_extract_page1/obj_102.jpg`

## Suggested next steps

1. Build a field-mapping document from `HarbingerCards.xlsx` to the 4e card schema.
2. Decide which 3.5e fields map directly and which require inference or rebalance.
3. Extract more cards from the split PDFs to derive consistent conversion rules.
4. Recreate the card template with:
   - raster frame/background
   - source creature art
   - generated text blocks
5. If needed, generate a prototype for `Cleric of Yondalla` first.

## Commands/techniques that worked

- Parsing `.xlsx` as zip XML with Python stdlib
- Decompressing PDF `FlateDecode` streams with Python `zlib`
- Extracting JPEG XObjects from the split PDF

## Limitations hit in this session

- `rg` was not runnable in this environment
- Office COM automation was unavailable in this session
- no convenient local PDF renderer/text extractor library was installed
- direct text extraction from the original unsplit PDFs was not successful
