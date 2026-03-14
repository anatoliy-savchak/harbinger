from __future__ import annotations

import re
import shutil
from pathlib import Path

from openpyxl import load_workbook
from pypdf import PdfReader

REPO_ROOT = Path(__file__).resolve().parents[3]
PROJECT_ROOT = Path(__file__).resolve().parents[1]
PDF_PATH = REPO_ROOT / 'inputs' / 'pdf' / 'Harbinger Skirmish Cards.pdf'
XLSX_PATH = PROJECT_ROOT / 'deliverables' / 'HarbingerCards.xlsx'
BACKUP_PATH = PROJECT_ROOT / 'working' / 'HarbingerCards.backup.xlsx'
NUM_WORDS = {'1st': 1, '2nd': 2, '3rd': 3, '4th': 4, '5th': 5, '6th': 6, '7th': 7, '8th': 8, '9th': 9}


def normalize_text(text: str) -> str:
    text = text.replace('\xa9', '').replace('\xa0', ' ')
    text = re.sub(r'\s+', ' ', text).strip()
    text = re.sub(r'\b([A-Z]) (?=[a-z])', r'\1', text)
    text = re.sub(r'\s+([,.;)])', r'\1', text)
    text = re.sub(r'([(])\s+', r'\1', text)
    text = text.replace(' ’s', '’s')
    return text


def split_top_level(text: str, separators: set[str]) -> list[str]:
    parts = []
    current = []
    depth = 0
    for char in text:
        if char == '(':
            depth += 1
        elif char == ')' and depth > 0:
            depth -= 1
        if depth == 0 and char in separators:
            piece = ''.join(current).strip()
            if piece:
                parts.append(piece)
            current = []
            continue
        current.append(char)
    piece = ''.join(current).strip()
    if piece:
        parts.append(piece)
    return parts


def parse_type(type_line: str):
    text = type_line.replace('TYPE:', '').strip()
    subtype = None
    if '(' in text and ')' in text:
        main, subtype = text.split('(', 1)
        text = main.strip()
        subtype = subtype.rstrip(')').strip()
    size = 'M'
    for word, short in {'Small': 'S', 'Large': 'L', 'Huge': 'H', 'Medium': 'M'}.items():
        if text.startswith(f'{word} '):
            size = short
            text = text[len(word):].strip()
            break
    return size, text or None, subtype or None


def parse_attack(line: str):
    text = line.replace('RANGED ATTACK:', '').replace('MELEE ATTACK:', '').strip()
    if text in {'—', '-', ''}:
        return None, None, None, None
    match = re.match(r'\+?([0-9/+-]+)(?:,\s*range\s*([0-9]+)\s*❑?)?\s*\(([^)]*)\)', text)
    if not match:
        cleaned = text.replace('+', '')
        return cleaned or None, None, None, None
    bonuses_text, inline_range, damage_text = match.groups()
    bonuses = [b for b in bonuses_text.replace('+', '').split('/') if b]
    first = int(bonuses[0]) if bonuses and bonuses[0].lstrip('-').isdigit() else (bonuses[0] if bonuses else None)
    second = None
    if len(bonuses) > 1:
        remainder = bonuses[1:]
        second = int(remainder[0]) if len(remainder) == 1 and remainder[0].lstrip('-').isdigit() else '/'.join(remainder)
    magical = 1 if 'magic' in damage_text.lower() else None
    damage_text = re.sub(r'\s*magic\b', '', damage_text, flags=re.IGNORECASE).strip()
    damage = int(damage_text) if damage_text.isdigit() else damage_text
    if inline_range:
        first = f'{first}, range {inline_range}'
    return first, damage, second, magical


def extract_sections(desc: str):
    commander = re.search(r'COMMANDER EFFECT:\s*(.*?)(?=(SPECIAL ABILITIES:|SPELLS:|$))', desc)
    specials = re.search(r'SPECIAL ABILITIES:\s*(.*?)(?=(SPELLS:|$))', desc)
    spells = re.search(r'SPELLS:\s*(.*)$', desc)
    return (
        commander.group(1).strip() if commander else None,
        specials.group(1).strip() if specials else None,
        spells.group(1).strip() if spells else None,
    )


def split_abilities(text: str):
    replaced = re.sub(r'\.\s+', '; ', text.strip()).rstrip('.')
    return [part.strip() for part in split_top_level(replaced, {';'}) if part.strip()]


def parse_ability(text: str):
    qty = text.count('❑') or None
    cleaned = text.replace('❑', '').strip()
    info = None
    info_match = re.search(r'\((.*)\)$', cleaned)
    if info_match:
        info = info_match.group(1).strip()
        cleaned = cleaned[:info_match.start()].strip()
    level = None
    level_match = re.match(r'^(.*?)(?:\s+([+-]?\d+))$', cleaned)
    if level_match and level_match.group(1).strip() not in {'Requires Commander Ally'}:
        base = level_match.group(1).strip()
        candidate = level_match.group(2).strip()
        if not re.search(r'\b(?:Attack|Damage|Resistance|Shield|Fear|Fight|Building)\b$', base):
            level = int(candidate) if candidate.lstrip('+-').isdigit() and not candidate.startswith('+') else candidate
            cleaned = base
    return {'name': cleaned or None, 'level': level, 'qty': qty, 'info': info}


def parse_spells(text: str):
    spells = []
    for segment in split_top_level(text.rstrip('.'), {';'}):
        match = re.match(r'(?:(?:Sorcerer Spells:\s*)?(\d(?:st|nd|rd|th)))—\s*(.*)$', segment.strip())
        if not match:
            if spells:
                extra = segment.strip()
                spells[-1]['effect'] = f"{spells[-1]['effect']}; {extra}" if spells[-1]['effect'] else extra
            continue
        level_word, spell_text = match.groups()
        level = NUM_WORDS[level_word]
        for spell_part in split_top_level(spell_text, {','}):
            qty = spell_part.count('❑') or None
            cleaned = spell_part.replace('❑', '').strip()
            range_value = None
            dc = None
            effect = None
            info_match = re.search(r'\((.*)\)$', cleaned)
            if info_match:
                inside = info_match.group(1).strip()
                cleaned = cleaned[:info_match.start()].strip()
                effects = []
                for token in split_top_level(inside, {';'}):
                    token = token.strip()
                    dc_match = re.match(r'DC\s+(\d+)$', token)
                    range_match = re.match(r'range\s+(.+)$', token, flags=re.IGNORECASE)
                    if dc_match:
                        dc = int(dc_match.group(1))
                    elif range_match:
                        range_value = range_match.group(1).strip()
                    elif token in {'touch', 'sight', 'self', 'cone', 'your warband'}:
                        range_value = token
                    elif token:
                        effects.append(token)
                effect = '; '.join(effects) or None
            spells.append({'name': cleaned or None, 'qty': qty, 'range': range_value, 'dc': dc, 'effect': effect, 'level': level})
    return spells


def ability_to_text(item):
    parts = [item['name'] or '']
    if item['level'] is not None:
        parts.append(str(item['level']))
    text = ' '.join([p for p in parts if p]).strip()
    if item['qty'] is not None:
        text += f" x{item['qty']}"
    if item['info']:
        text += f" ({item['info']})"
    return text.strip()


def spell_to_text(item):
    details = []
    if item['range']:
        details.append(str(item['range']))
    if item['effect']:
        details.append(str(item['effect']))
    if item['dc'] is not None:
        details.append(f"DC {item['dc']}")
    text = item['name'] or ''
    if item['qty'] is not None:
        text += f" x{item['qty']}"
    if details:
        text += f" ({'; '.join(details)})"
    if item['level'] is not None:
        text += f" [Lvl {item['level']}]"
    return text.strip()


def parse_cards():
    text = '\n'.join((page.extract_text() or '') for page in PdfReader(str(PDF_PATH)).pages)
    chunks = [chunk.strip() for chunk in text.split('LVL:') if chunk.strip()]
    cards = []
    for index, chunk in enumerate(chunks, start=1):
        lines = [line.strip() for line in chunk.splitlines() if line.strip()]
        point_index = lines.index('POINTS')
        stat_start = next(i for i in range(point_index + 1, len(lines)) if re.fullmatch(r'\d+', lines[i]))
        desc = normalize_text(' '.join(lines[point_index + 1:stat_start]))
        stat_lines = lines[stat_start:]
        level = int(stat_lines[0])
        melee_line = stat_lines[1]
        ranged_line = stat_lines[2]
        type_line = stat_lines[3]
        ac = int(stat_lines[4])
        speed = stat_lines[5]
        hp = int(stat_lines[6])
        card_number_index = next(i for i, line in enumerate(stat_lines) if re.match(r'^\d{2}/80\b', line))
        name_lines = stat_lines[7:card_number_index]
        commander_line = None
        if name_lines and name_lines[-1].startswith('COMMANDER '):
            commander_line = name_lines.pop()
        name = normalize_text(' '.join(name_lines))
        alignment = stat_lines[card_number_index + 1]
        price = int(stat_lines[card_number_index + 2])
        commander_level = int(commander_line.split()[1]) if commander_line else None
        melee_atk, melee_dmg, melee_atk2, melee_magic = parse_attack(melee_line)
        ranged_atk, ranged_dmg, _, ranged_magic = parse_attack(ranged_line)
        size, creature_type, subtype = parse_type(type_line)
        commander_effect, specials_text, spells_text = extract_sections(desc)
        abilities = [parse_ability(item) for item in split_abilities(specials_text)] if specials_text else []
        unique = 1 if any(item['name'] == 'Unique' for item in abilities) else None
        abilities = [item for item in abilities if item['name'] != 'Unique']
        spells = parse_spells(spells_text) if spells_text else []
        cards.append({
            'Num': index,
            'Name': name,
            'Alig': alignment,
            'Price': price,
            'Level': level,
            'Speed': speed,
            'AC': ac,
            'HP': hp,
            'Melee Atk': melee_atk,
            'Melee Dmg': melee_dmg,
            'M Atk2': melee_atk2,
            'Ranged Atk': ranged_atk,
            'Ranged Dmg': ranged_dmg,
            'Mag Atk': melee_magic or ranged_magic,
            'Size': size,
            'Type': creature_type,
            'SubType': subtype,
            'Cmdr Lvl': commander_level,
            'Cmdr Effect': commander_effect,
            'U': unique,
            'abilities': abilities,
            'spells': spells,
        })
    return cards


def validate_names(cards, ws):
    mismatches = []
    for row in range(2, ws.max_row + 1):
        expected = normalize_text(str(ws.cell(row, 2).value or ''))
        actual = normalize_text(str(cards[row - 2]['Name']))
        if expected.lower() != actual.lower():
            mismatches.append((row - 1, expected, actual))
    return mismatches


def write_cards(cards):
    shutil.copy2(XLSX_PATH, BACKUP_PATH)
    wb = load_workbook(XLSX_PATH)
    ws = wb['Stats']
    header_map = {ws.cell(1, col).value: col for col in range(1, ws.max_column + 1)}
    mismatches = validate_names(cards, ws)
    if mismatches:
        raise SystemExit(f'Name mismatch: {mismatches[:5]}')
    for row in range(2, ws.max_row + 1):
        card = cards[row - 2]
        simple_fields = ['Num', 'Name', 'Alig', 'Price', 'Level', 'Speed', 'AC', 'HP', 'Melee Atk', 'Melee Dmg', 'M Atk2', 'Ranged Atk', 'Ranged Dmg', 'Mag Atk', 'Size', 'Type', 'SubType', 'Cmdr Lvl', 'Cmdr Effect', 'U']
        for field in simple_fields:
            ws.cell(row, header_map[field]).value = card[field]
        for idx in range(1, 5):
            ws.cell(row, header_map[f'Spec {idx}']).value = None
            ws.cell(row, header_map[f'Spec Lvl {idx}']).value = None
            ws.cell(row, header_map[f'Spec Qty {idx}']).value = None
            ws.cell(row, header_map[f'Spec Info {idx}']).value = None
        for idx in range(1, 4):
            base_col = header_map[f'Spell {idx}']
            for offset in range(0, 6):
                ws.cell(row, base_col + offset).value = None
        abilities = list(card['abilities'])
        if len(abilities) > 4:
            extra = '; '.join(ability_to_text(item) for item in abilities[4:])
            abilities = abilities[:4]
            abilities[-1]['info'] = f"{abilities[-1]['info']}; Extra: {extra}" if abilities[-1]['info'] else f"Extra: {extra}"
        spells = list(card['spells'])
        if len(spells) > 3:
            extra = '; '.join(spell_to_text(item) for item in spells[3:])
            spells = spells[:3]
            spells[-1]['effect'] = f"{spells[-1]['effect']}; Extra spells: {extra}" if spells[-1]['effect'] else f"Extra spells: {extra}"
        for idx, ability in enumerate(abilities, start=1):
            ws.cell(row, header_map[f'Spec {idx}']).value = ability['name']
            ws.cell(row, header_map[f'Spec Lvl {idx}']).value = ability['level']
            ws.cell(row, header_map[f'Spec Qty {idx}']).value = ability['qty']
            ws.cell(row, header_map[f'Spec Info {idx}']).value = ability['info']
        for idx, spell in enumerate(spells, start=1):
            base_col = header_map[f'Spell {idx}']
            ws.cell(row, base_col).value = spell['name']
            ws.cell(row, base_col + 1).value = spell['qty']
            ws.cell(row, base_col + 2).value = spell['range']
            ws.cell(row, base_col + 3).value = spell['dc']
            ws.cell(row, base_col + 4).value = spell['effect']
            ws.cell(row, base_col + 5).value = spell['level']
    wb.save(XLSX_PATH)
    wb.close()


def main():
    cards = parse_cards()
    write_cards(cards)
    print(f'Updated {XLSX_PATH.name} with {len(cards)} cards. Backup: {BACKUP_PATH.name}')


if __name__ == '__main__':
    main()

