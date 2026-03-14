# HarbingerCards.xlsx Analysis

Generated from `C:\Users\anato\source\repos\github.com\Anatoliy.Savchak\harbinger\inputs\excel\HarbingerCards.xlsx`.

## Workbook Summary

- Workbook sheets: Stats, PicShapeMap
- Creature rows in `Stats`: 80
- `Stats` headers: 56 columns (`A` through `BD`)
- `PicShapeMap` rows: 80
- Price range: 3 to 62
- HP range: 5 to 70
- Distinct speed values: 3, 4, 6, 8, 10, F8
- Workbook row order is descending by Price and is not card-number order.

## Sheets

| Sheet | XML Path | Rows | Columns |
| --- | --- | ---: | ---: |
| Stats | `xl/worksheets/sheet1.xml` | 81 | 56 |
| PicShapeMap | `xl/worksheets/sheet2.xml` | 81 | 6 |

## Stats Sheet Structure

### Core Fields (`A:U`)

| Excel | Workbook Header | Logical Field | Notes |
| --- | --- | --- | --- |
| A | Num | Num | Printed card number used in the PDF (`01/80` through `80/80`). |
| B | Name | Name | Creature name as printed on the card. |
| C | Alig | Alig | Alignment abbreviation. |
| D | Price | Price | Point cost. |
| E | Pic | Pic | Image placeholder cell. In the workbook this is a rich-value image cell, not normal text. |
| F | Level | Level | Creature level. |
| G | Speed | Speed | Speed value from the source card. |
| H | AC | AC | Armor Class. |
| I | HP | HP | Hit points. |
| J | Melee Atk | Melee Atk | Primary melee attack bonus. |
| K | Melee Dmg | Melee Dmg | Primary melee damage or damage expression. |
| L | M Atk2 | M Atk2 | Secondary melee attack bonus when a creature has multiple attacks. |
| M | Ranged Atk | Ranged Atk | Primary ranged attack bonus. |
| N | Ranged Dmg | Ranged Dmg | Primary ranged damage or damage expression. |
| O | Mag Atk | Mag Atk | Flag for magical attacks. |
| P | Size | Size | Size abbreviation (`S`, `M`, `L`, `H`). |
| Q | Type | Type | Creature type. |
| R | SubType | SubType | Creature subtype, if any. |
| S | Cmdr Lvl | Cmdr Lvl | Commander rating/level. |
| T | Cmdr Effect | Cmdr Effect | Commander effect text. |
| U | U | U | Unique flag. |

### Special Ability Slots (`V:AU`)

| Excel | Workbook Header | Logical Field | Notes |
| --- | --- | --- | --- |
| V | Difficult | Difficult |  |
| W | Spec 1 | Spec 1 | Special ability name. |
| X | Spec Lvl 1 | Spec Lvl 1 | Special ability numeric modifier or rating. |
| Y | Spec Qty 1 | Spec Qty 1 | Uses/checkbox count associated with the special ability. |
| Z | Spec Info 1 | Spec Info 1 | Freeform note for the special ability. |
| AA | Spec 2 | Spec 2 | Special ability name. |
| AB | Spec Lvl 2 | Spec Lvl 2 | Special ability numeric modifier or rating. |
| AC | Spec Qty 2 | Spec Qty 2 | Uses/checkbox count associated with the special ability. |
| AD | Spec Info 2 | Spec Info 2 | Freeform note for the special ability. |
| AE | Spec 3 | Spec 3 | Special ability name. |
| AF | Spec Lvl 3 | Spec Lvl 3 | Special ability numeric modifier or rating. |
| AG | Spec Qty 3 | Spec Qty 3 | Uses/checkbox count associated with the special ability. |
| AH | Spec Info 3 | Spec Info 3 | Freeform note for the special ability. |
| AI | Spec 4 | Spec 4 | Special ability name. |
| AJ | Spec Lvl 4 | Spec Lvl 4 | Special ability numeric modifier or rating. |
| AK | Spec Qty 4 | Spec Qty 4 | Uses/checkbox count associated with the special ability. |
| AL | Spec Info 4 | Spec Info 4 | Freeform note for the special ability. |
| AM | Spell 1 | Spell 1 | Spell name. |
| AN | Spell Qty 1 | Spell Qty 1 | Spell uses/checkbox count. |
| AO | Spell Range 1 | Spell Range 1 | Spell range. |
| AP | Spell DC 1 | Spell DC 1 | Spell save DC. |
| AQ | Spell Eff 1 | Spell Eff 1 | Spell effect text. |
| AR | Spell Lvl 1 | Spell Lvl 1 | Spell level. |
| AS | Spell 2 | Spell 2 | Spell name. |
| AT | Spell Qty 2 | Spell Qty 2 | Spell uses/checkbox count. |
| AU | Spell Range 2 | Spell Range 2 | Spell range. |
| AV | Spell DC 2 | Spell DC 2 | Spell save DC. |

### Spell Slots (`AV:BD`)

| Excel | Workbook Header | Logical Field | Notes |
| --- | --- | --- | --- |
| AW | Spell Eff 2 | Spell Eff 2 | Spell effect text. |
| AX | Spell Lvl 2 | Spell Lvl 2 | Spell level. |
| AY | Spell 3 | Spell 3 | Spell name. |
| AZ | Spell Qty 2 | Spell Qty 3 | Spell uses/checkbox count. |
| BA | Spell Range 2 | Spell Range 3 | Spell range. |
| BB | Spell DC 2 | Spell DC 3 | Spell save DC. |
| BC | Spell Eff 2 | Spell Eff 3 | Spell effect text. |
| BD | Spell Lvl 2 | Spell Lvl 3 | Spell level. |

## Pic/Image Notes

- `Stats!E2:E81` is not plain text data. Those cells contain rich-value image placeholders that surface as `#VALUE!` plus a `vm` metadata index in the sheet XML.
- `PicShapeMap` is the reliable lookup table for creature art. It maps workbook rows and card numbers to source image paths, plus an unlabeled status column whose values are `OK` in this workbook.
- Image path existence flags in `PicShapeMap`: 80 present, 0 missing.
- The workbook headers for columns `AZ:BD` are mislabeled as spell-2 subfields. For automation, treat them logically as `Spell Qty 3`, `Spell Range 3`, `Spell DC 3`, `Spell Eff 3`, and `Spell Lvl 3`.

## Data Notes

- Commander creatures: 13
- Unique creatures: 8
- Creatures with subtype populated: 48
- Creatures with ranged attacks: 13

### Alignment Counts

| Alignment | Count |
| --- | ---: |
| CE | 22 |
| CG | 17 |
| LE | 15 |
| LG | 13 |
| LE/CE | 5 |
| ANY | 4 |
| LG/LE | 2 |
| CG/CE | 1 |
| LG/CG | 1 |

### Type Counts

| Type | Count |
| --- | ---: |
| Humanoid | 47 |
| Undead | 8 |
| Outsider | 6 |
| Monstrous Humanoid | 5 |
| Animal | 3 |
| Magical Beast | 3 |
| Aberration | 2 |
| Elemental | 2 |
| Giant | 2 |
| Dragon | 1 |
| Plant | 1 |

## Sample Records

| Num | Name | Price | HP | Type | SubType | Image Path |
| ---: | --- | ---: | ---: | --- | --- | --- |
| 1 | Cleric of Order | 24 | 25 | Humanoid | Human | C:\Users\anato\source\repos\anatoliysavchak\Dnd\Harbinger\creature_pics\01_Cleric_of_Order.jpg |
| 2 | Cleric of Yondalla | 14 | 15 | Humanoid | Halfling | C:\Users\anato\source\repos\anatoliysavchak\Dnd\Harbinger\creature_pics\02_Cleric_of_Yondalla.jpg |
| 15 | Arcane Archer | 48 | 40 | Humanoid | Elf | C:\Users\anato\source\repos\anatoliysavchak\Dnd\Harbinger\creature_pics\15_Arcane_Archer.jpg |
| 49 | Medusa | 62 | 35 | Monstrous Humanoid |  | C:\Users\anato\source\repos\anatoliysavchak\Dnd\Harbinger\creature_pics\49_Medusa.jpg |
| 80 | Worg | 11 | 30 | Magical Beast |  | C:\Users\anato\source\repos\anatoliysavchak\Dnd\Harbinger\creature_pics\80_Worg.jpg |

## Recommended Parsing Rules

- Join rows by `Num` / `CardNum`, not by workbook row order.
- Read `PicShapeMap.ImagePath` instead of trusting the `Pic` cell value.
- Normalize columns `AZ:BD` to the spell-3 logical fields before programmatic use.
- Expect sparse optional fields. Empty cells are common across commander, special-ability, and spell slots.
