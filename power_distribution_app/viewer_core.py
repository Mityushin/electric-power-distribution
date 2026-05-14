"""Визуализатор электрощита ЧР41 — реальные SVG-компоненты EKF Averes / PROxima."""

import openpyxl, json, re, os, base64, webbrowser, html
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
EXCEL_PATH = PROJECT_ROOT / 'Электрощиток ЧР41.xlsx'
MAIN_SHEET_NAMES = ['Проектируемый электощит (миним)']
SVG_DIR = PROJECT_ROOT / 'shapes'
SVG_TEXT_REPLACEMENTS = {
    "curve": r'(?<=>)\s*C16\s*(?=</tspan>)',
    "amp": r'(?<=>)\s*25A\s*(?=</tspan>)',
    "leakage_ma": r'(?<=>)\s*30mA\s*(?=</tspan>)',
    "leakage_a": r'(?<=>)\s*0\.03A\s*(?=</tspan>)',
}

# ── Цвета подмножеств ──────────────────────────────────────────────────────
COLOR_MAP = {
    'Красный':    '#e74c3c',
    'Черный':     '#2c3e50',
    'Оранжевый':  '#e67e22',
    'Синий':      '#3498db',
    'Голубой':    '#38bdf8',
    'Желтый':     '#f59e0b',
    'Зеленый':    '#27ae60',
    'Фиолетовый': '#8b5cf6',
}

# ── Маппинг типов устройств на SVG-шейпы по DIN-размеру ───────────────────
DEVICE_SHAPES_BY_DIN = {
    'АВ': {
        1: 'AV6-1P',
        2: 'AV6-2P',
        3: 'AV6-3P',
        4: 'AV6-4P',
    },
    'АВДТ': {
        1: 'DVA6-1P',
        2: 'DVA6-2P',
    },
    'УЗО': {
        2: 'DV-2P-A',
        4: 'DV-4P-A',
    },
    'ВН': {
        1: 'AVN-1P',
        2: 'AVN-2P',
        3: 'AVN-3P',
        4: 'AVN-4P',
    },
    'Контактор': {
        1: 'КМ-1P',
        2: 'КМ-2P',
        3: 'КМ-3P',
    },
    'Реле напряжения': {
        2: 'RVb',
    },
    'Счетчик дублирующий': {
        4: 'METER',
    },
    'УЗДП': {
        2: 'DVA6-2P',
    },
}

# Запасной выбор, если "Размер модуля, DIN" не заполнен
DEVICE_SHAPES_FALLBACK = {
    # (device_type, высокий_ток)
    ('АВ',   False): ('AV6-1P',   1),
    ('АВ',   True):  ('AV6-2P',   2),
    ('АВДТ', False): ('DVA6-1P',  2),
    ('АВДТ', True):  ('DVA6-2P',  2),
    ('УЗО',  False): ('DV-2P-A',  2),
    ('УЗО',  True):  ('DV-4P-A',  4),
    ('ВН',   False): ('AVN-2P',   2),
    ('ВН',   True):  ('AVN-2P',   2),
    ('Контактор',         None): ('КМ-2P', 2),
    ('Реле напряжения',   None): ('RVb',   2),
    ('Счетчик дублирующий', None): ('METER', 4),
}

MOD_W  = 48    # px на 1 DIN-модуль
MOD_H  = 210   # высота корпуса прибора в px
SCREW  = 16    # высота клеммы сверху/снизу
LABEL_H = 20   # цветная наклейка сверху
GAP_T  = 4     # зазор между наклейкой и корпусом
BELOW  = 38    # текст снизу
RAIL_H = SCREW + LABEL_H + GAP_T + MOD_H + SCREW + BELOW  # итого на один ряд
RAIL_BETWEEN = 24   # промежуток между рейками

# ── Вспомогательные функции ────────────────────────────────────────────────

def clean(v):
    if v is None: return None
    s = str(v).strip()
    return None if s in ('', '-', ' -') else s

def svg_to_datauri(name: str, amp: int | None = None, leakage: int | None = None) -> str:
    path = SVG_DIR / f'{name}.svg'
    if not path.exists():
        return ''
    text = path.read_text(encoding='utf-8')
    if amp is not None:
        text = re.sub(SVG_TEXT_REPLACEMENTS["curve"], f'C{amp}', text)
        text = re.sub(SVG_TEXT_REPLACEMENTS["amp"], f'{amp}A', text)
    if leakage is not None:
        # Увеличиваем кегль уставки (в SVG исходно 6pt — слишком мелко)
        text = re.sub(
            r'(font-size=")6\.0000("(?:[^>]+)>\s*(?:30mA|0\.03A)\s*)(?=</tspan>)',
            r'\g<1>11.0000\g<2>',
            text,
        )
        text = re.sub(SVG_TEXT_REPLACEMENTS["leakage_ma"], f'{leakage}mA', text)
        # DVA6: утечка в амперах (0.03A = 30мА)
        leakage_a = f'{leakage / 1000:g}A'
        text = re.sub(SVG_TEXT_REPLACEMENTS["leakage_a"], leakage_a, text)
    b64 = base64.b64encode(text.encode('utf-8')).decode()
    return f'data:image/svg+xml;base64,{b64}'

def make_meter_svg() -> str:
    """Простой SVG заглушка для счётчика."""
    return '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 192 226">
  <rect x="1" y="1" width="190" height="224" fill="#f8f8f8" stroke="#555" stroke-width="1.5" rx="4"/>
  <rect x="10" y="10" width="172" height="90" fill="#111" stroke="#444" rx="3"/>
  <text x="96" y="55" text-anchor="middle" font-family="monospace" font-size="20" fill="#00e040">kWh</text>
  <text x="96" y="82" text-anchor="middle" font-family="monospace" font-size="12" fill="#6f6">00000.0</text>
  <rect x="12" y="110" width="168" height="20" fill="#ddd" stroke="#999" rx="2"/>
  <text x="96" y="124" text-anchor="middle" font-family="Arial" font-size="10" fill="#333">СЧЁТЧИК ДУБЛИРУЮЩИЙ</text>
  <circle cx="96" cy="165" r="25" fill="#e8e8e8" stroke="#777" stroke-width="1.5"/>
  <circle cx="96" cy="165" r="7" fill="#aaa"/>
  <line x1="96" y1="165" x2="96" y2="145" stroke="#333" stroke-width="2"/>
  <rect x="8" y="198" width="176" height="22" fill="#1a1a8a" rx="3"/>
  <text x="96" y="213" text-anchor="middle" font-family="Arial" font-size="9" fill="white" font-weight="bold">EKF</text>
</svg>'''

def make_psu_svg(modules: int = 4) -> str:
    w = modules * MOD_W
    h = MOD_H
    cx = w / 2
    return f'''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}">
  <defs>
    <linearGradient id="psuBody" x1="0" y1="0" x2="1" y2="0">
      <stop offset="0%"   stop-color="#2a2a2a"/>
      <stop offset="40%"  stop-color="#3a3a3a"/>
      <stop offset="100%" stop-color="#222222"/>
    </linearGradient>
    <linearGradient id="psuTop" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0%"   stop-color="#505050"/>
      <stop offset="100%" stop-color="#2a2a2a"/>
    </linearGradient>
  </defs>
  <!-- Корпус -->
  <rect x="1" y="1" width="{w-2}" height="{h-2}" fill="url(#psuBody)" stroke="#111" stroke-width="1" rx="3"/>
  <!-- Верхняя полоса -->
  <rect x="1" y="1" width="{w-2}" height="22" fill="url(#psuTop)" rx="3"/>
  <!-- Надпись БП -->
  <text x="{cx}" y="16" text-anchor="middle" font-family="Arial" font-size="12" font-weight="bold" fill="#e0e0e0" letter-spacing="1">БП</text>
  <!-- Мощность и напряжение -->
  <text x="{cx}" y="50" text-anchor="middle" font-family="Arial" font-size="14" font-weight="bold" fill="#f0f0f0">50W</text>
  <text x="{cx}" y="70" text-anchor="middle" font-family="Arial" font-size="11" fill="#aaaaaa">12–24 V DC</text>
  <!-- LED индикатор -->
  <circle cx="{w-14}" cy="12" r="5" fill="#00cc44" opacity="0.9"/>
  <circle cx="{w-14}" cy="12" r="3" fill="#00ff55"/>
  <!-- Регулятор напряжения (потенциометр) -->
  <circle cx="{cx}" cy="115" r="18" fill="#1a1a1a" stroke="#555" stroke-width="1.5"/>
  <circle cx="{cx}" cy="115" r="12" fill="#333"/>
  <line x1="{cx}" y1="115" x2="{cx}" y2="100" stroke="#aaa" stroke-width="2" stroke-linecap="round"/>
  <text x="{cx}" y="143" text-anchor="middle" font-family="Arial" font-size="8" fill="#777">ADJ</text>
  <!-- Клеммный блок снизу -->
  <rect x="8" y="{h-42}" width="{w-16}" height="22" fill="#1a1a1a" stroke="#444" stroke-width="0.8" rx="2"/>
  {''.join(
    f'<rect x="{8 + i*((w-16)/5):.0f}" y="{h-40}" width="{(w-16)/5 - 3:.0f}" height="18" fill="#2d2d2d" stroke="#555" stroke-width="0.6" rx="1"/>'
    for i in range(5)
  )}
  <!-- Метки клемм -->
  <text x="{8 + (w-16)*0.1:.0f}" y="{h-26}" text-anchor="middle" font-family="Arial" font-size="7" fill="#888">L</text>
  <text x="{8 + (w-16)*0.3:.0f}" y="{h-26}" text-anchor="middle" font-family="Arial" font-size="7" fill="#888">N</text>
  <text x="{8 + (w-16)*0.5:.0f}" y="{h-26}" text-anchor="middle" font-family="Arial" font-size="7" fill="#666">⏚</text>
  <text x="{8 + (w-16)*0.7:.0f}" y="{h-26}" text-anchor="middle" font-family="Arial" font-size="7" fill="#cc4444">+</text>
  <text x="{8 + (w-16)*0.9:.0f}" y="{h-26}" text-anchor="middle" font-family="Arial" font-size="7" fill="#4488cc">–</text>
  <!-- DIN-зацеп снизу -->
  <rect x="{cx-20}" y="{h-16}" width="40" height="10" fill="#111" stroke="#444" stroke-width="0.8" rx="1"/>
  <rect x="{cx-14}" y="{h-18}" width="28" height="4" fill="#333" rx="1"/>
</svg>'''

def make_smart_relay_svg(modules: int = 2) -> str:
    w = modules * MOD_W
    h = MOD_H
    cx = w / 2
    return f'''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}">
  <defs>
    <linearGradient id="srBody" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0%"   stop-color="#f0f4f8"/>
      <stop offset="100%" stop-color="#d8e0ea"/>
    </linearGradient>
  </defs>
  <rect x="1" y="1" width="{w-2}" height="{h-2}" fill="url(#srBody)" stroke="#8899aa" stroke-width="1.2" rx="3"/>
  <!-- Верхняя полоса с надписью -->
  <rect x="1" y="1" width="{w-2}" height="22" fill="#2563eb" rx="3"/>
  <text x="{cx}" y="15" text-anchor="middle" font-family="Arial" font-size="9" font-weight="bold" fill="#ffffff" letter-spacing="0.5">РЕЛЕ</text>
  <!-- Wi-Fi иконка -->
  <g transform="translate({cx},{50})">
    <path d="M -10 0 Q 0 -10 10 0" fill="none" stroke="#2563eb" stroke-width="2" stroke-linecap="round"/>
    <path d="M -6 3 Q 0 -4 6 3" fill="none" stroke="#2563eb" stroke-width="2" stroke-linecap="round"/>
    <circle cx="0" cy="7" r="2.5" fill="#2563eb"/>
  </g>
  <!-- Надпись SMART -->
  <text x="{cx}" y="80" text-anchor="middle" font-family="Arial" font-size="8" fill="#64748b" letter-spacing="1">SMART</text>
  <!-- Схема реле (контакты) -->
  <line x1="{cx-18}" y1="105" x2="{cx-8}" y2="105" stroke="#334155" stroke-width="2" stroke-linecap="round"/>
  <circle cx="{cx-8}" cy="105" r="2.5" fill="none" stroke="#334155" stroke-width="1.5"/>
  <circle cx="{cx+8}" cy="105" r="2.5" fill="none" stroke="#334155" stroke-width="1.5"/>
  <line x1="{cx-8}" y1="103" x2="{cx+6}" y2="97" stroke="#334155" stroke-width="1.8" stroke-linecap="round"/>
  <line x1="{cx+8}" y1="105" x2="{cx+18}" y2="105" stroke="#334155" stroke-width="2" stroke-linecap="round"/>
  <!-- Катушка -->
  <rect x="{cx-10}" y="115" width="20" height="12" fill="none" stroke="#64748b" stroke-width="1.2" rx="2"/>
  <line x1="{cx}" y1="115" x2="{cx}" y2="108" stroke="#64748b" stroke-width="1.2"/>
  <!-- LED статус -->
  <circle cx="{w-14}" cy="12" r="4" fill="#22c55e"/>
  <circle cx="{w-14}" cy="12" r="2.2" fill="#4ade80"/>
  <!-- Клеммы снизу -->
  <rect x="8" y="{h-36}" width="{w-16}" height="16" fill="#1e293b" stroke="#334155" stroke-width="0.8" rx="2"/>
  {''.join(
    f'<rect x="{10 + i*((w-20)/4):.0f}" y="{h-34}" width="{(w-20)/4 - 3:.0f}" height="12" fill="#2d3748" stroke="#4a5568" stroke-width="0.6" rx="1"/>'
    for i in range(4)
  )}
</svg>'''

def make_busbar_svg(modules: int = 1) -> str:
    w = modules * MOD_W
    return f'''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} 20">
  <rect x="0" y="6" width="{w}" height="8" fill="#c8a000" stroke="#8a6a00" stroke-width="0.5" rx="1"/>
  <line x1="4" y1="3" x2="4" y2="17" stroke="#8a6a00" stroke-width="1"/>
  <line x1="{w-4}" y1="3" x2="{w-4}" y2="17" stroke="#8a6a00" stroke-width="1"/>
</svg>'''

def plastron_icon_svg(icon: str | None, cx: float, cy: float, color: str = "#ffffff", scale: float = 1.0) -> str:
    """Мини-иконки на наклейках пластрона (SVG-примитивы вместо текста)."""
    icon_key = (icon or "").strip().lower()
    if not icon_key:
        icon_key = "todo"

    def g(body: str) -> str:
        return f'<g class="plastron" transform="translate({cx:.1f},{cy:.1f}) scale({scale:.2f})">{body}</g>'

    if "лампоч" in icon_key:
        return g(f'<circle cx="0" cy="-2.4" r="3.3" fill="none" stroke="{color}" stroke-width="1.2"/>'
                 f'<rect x="-1.7" y="1.2" width="3.4" height="1.8" fill="none" stroke="{color}" stroke-width="1"/>')
    if "розет" in icon_key:
        return g(f'<circle cx="0" cy="-0.5" r="3.3" fill="none" stroke="{color}" stroke-width="1.2"/>'
                 f'<circle cx="-1.2" cy="-0.7" r="0.45" fill="{color}"/>'
                 f'<circle cx="1.2" cy="-0.7" r="0.45" fill="{color}"/>')
    if "снежин" in icon_key:
        return g(f'<line x1="-3" y1="-3" x2="3" y2="3" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="-3" y1="3" x2="3" y2="-3" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="-4" y1="0" x2="4" y2="0" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="0" y1="-4" x2="0" y2="4" stroke="{color}" stroke-width="1"/>')
    if "wi-fi" in icon_key or "wifi" in icon_key:
        return g(f'<path d="M -4 1 Q 0 -3 4 1" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<path d="M -2.5 1.4 Q 0 -1.2 2.5 1.4" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<circle cx="0" cy="2.6" r="0.8" fill="{color}"/>')
    if "network" in icon_key:
        return g(f'<circle cx="-3" cy="-1.5" r="1.1" fill="{color}"/><circle cx="3" cy="-1.5" r="1.1" fill="{color}"/>'
                 f'<circle cx="0" cy="2.8" r="1.1" fill="{color}"/><line x1="-2.1" y1="-0.7" x2="-0.7" y2="1.7" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="2.1" y1="-0.7" x2="0.7" y2="1.7" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="-1.9" y1="-1.5" x2="1.9" y2="-1.5" stroke="{color}" stroke-width="1"/>')
    if "кондиционер" in icon_key:
        return g(f'<rect x="-4.2" y="-2.7" width="8.4" height="3.2" rx="1" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<path d="M -2 1 C -2 2.7 -1 3.2 0 3.8 C 1 3.2 2 2.7 2 1" fill="none" stroke="{color}" stroke-width="1"/>')
    if "propeller" in icon_key:
        return g(f'<circle cx="0" cy="0" r="0.9" fill="{color}"/>'
                 f'<path d="M0,0 L4,-1.2 Q2.8,1.4 0,0 Z" fill="{color}"/>'
                 f'<path d="M0,0 L-3.2,2.6 Q-1.0,2.7 0,0 Z" fill="{color}"/>'
                 f'<path d="M0,0 L-0.8,-4 Q1.1,-2.8 0,0 Z" fill="{color}"/>')
    if "молния" in icon_key or "shield protect" in icon_key:
        return g(f'<path d="M -1.3 -4 L 1.2 -4 L -0.2 -0.8 L 2.2 -0.8 L -2 4 L -0.7 0.9 L -2.8 0.9 Z" fill="{color}"/>')
    if "калькулятор" in icon_key:
        return g(f'<rect x="-3.5" y="-4.1" width="7" height="8.2" rx="1" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<rect x="-2.4" y="-2.8" width="4.8" height="1.5" fill="{color}" opacity="0.9"/>')
    if "fireman" in icon_key:
        return g(f'<path d="M0,-4 C2,-2.5 2.5,-1 1,0.6 C0.6,1.2 0.3,2.2 1.2,3.3 C-0.5,2.8 -1.6,1.7 -1.4,0.5 C-1.2,-0.7 -0.2,-1.4 0,-2.4 Z" fill="{color}"/>')
    if "hot floor" in icon_key:
        return g(f'<path d="M -3.8 2 C -2.4 0.7 -1 0.7 0.4 2 C 1.8 3.3 3.2 3.3 4.2 2" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<path d="M -3.8 -0.5 C -2.4 -1.8 -1 -1.8 0.4 -0.5 C 1.8 0.8 3.2 0.8 4.2 -0.5" fill="none" stroke="{color}" stroke-width="1"/>')
    if "стиральные машины" in icon_key:
        return g(f'<rect x="-4" y="-4" width="8" height="8" rx="1" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<circle cx="0" cy="0.8" r="2" fill="none" stroke="{color}" stroke-width="1"/>')
    if "балкон" in icon_key:
        return g(f'<rect x="-4" y="-2.8" width="8" height="5.6" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="-2.5" y1="-2.8" x2="-2.5" y2="2.8" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="0" y1="-2.8" x2="0" y2="2.8" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="2.5" y1="-2.8" x2="2.5" y2="2.8" stroke="{color}" stroke-width="1"/>')
    if "мастер-выключатель" in icon_key or icon_key == "i/o":
        return g(f'<circle cx="0" cy="0" r="3.2" fill="none" stroke="{color}" stroke-width="1.1"/>'
                 f'<line x1="0" y1="-4.2" x2="0" y2="-0.2" stroke="{color}" stroke-width="1.1"/>')
    if "3 лампоч" in icon_key:
        return g(f'<circle cx="-2.6" cy="-0.7" r="1.2" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<circle cx="0" cy="-1.4" r="1.2" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<circle cx="2.6" cy="-0.7" r="1.2" fill="none" stroke="{color}" stroke-width="1"/>')
    if "3 розет" in icon_key:
        return g(f'<circle cx="-2.8" cy="-0.5" r="1.2" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<circle cx="0" cy="-0.5" r="1.2" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<circle cx="2.8" cy="-0.5" r="1.2" fill="none" stroke="{color}" stroke-width="1"/>')
    if "i-house" in icon_key or "palm tree" in icon_key:
        return g(f'<path d="M -3.2 0.8 L 0 -2.8 L 3.2 0.8 V 3.2 H -3.2 Z" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<path d="M 1.2 -2.8 C 2.3 -3.1 3.0 -2.4 3.4 -1.2" fill="none" stroke="{color}" stroke-width="1"/>')
    if "варочн" in icon_key:
        return g(f'<circle cx="-2" cy="-2" r="1.4" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<circle cx="2" cy="-2" r="1.4" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<circle cx="-2" cy="2" r="1.4" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<circle cx="2" cy="2" r="1.4" fill="none" stroke="{color}" stroke-width="1"/>')
    if "духов" in icon_key:
        return g(f'<rect x="-4" y="-4" width="8" height="8" rx="0.5" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<rect x="-2.5" y="-0.8" width="5" height="3.6" rx="0.4" fill="none" stroke="{color}" stroke-width="0.8"/>'
                 f'<circle cx="-2.5" cy="-2.8" r="0.6" fill="{color}"/>'
                 f'<circle cx="0" cy="-2.8" r="0.6" fill="{color}"/>'
                 f'<circle cx="2.5" cy="-2.8" r="0.6" fill="{color}"/>')
    if "душ" in icon_key:
        return g(f'<path d="M -2 -4 L -2 -2.2 Q 0 -1.2 2 -2.2 L 2 -4 Z" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<circle cx="-1" cy="-0.2" r="0.5" fill="{color}"/>'
                 f'<circle cx="1" cy="-0.2" r="0.5" fill="{color}"/>'
                 f'<circle cx="-1.5" cy="1.5" r="0.5" fill="{color}"/>'
                 f'<circle cx="0.5" cy="1.5" r="0.5" fill="{color}"/>'
                 f'<circle cx="1.5" cy="3.0" r="0.5" fill="{color}"/>')
    if "полотенц" in icon_key:
        return g(f'<line x1="-3.5" y1="-4" x2="-3.5" y2="4" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="3.5" y1="-4" x2="3.5" y2="4" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="-3.5" y1="-2.8" x2="3.5" y2="-2.8" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="-3.5" y1="0" x2="3.5" y2="0" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="-3.5" y1="2.8" x2="3.5" y2="2.8" stroke="{color}" stroke-width="1"/>')
    if "растени" in icon_key:
        return g(f'<line x1="0" y1="4" x2="0" y2="-0.5" stroke="{color}" stroke-width="1"/>'
                 f'<path d="M 0 0 C 0 -4 4 -3.5 3.5 -0.5 C 3 1.5 0 1.5 0 0 Z" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<path d="M 0 -1 C 0 -4 -3.5 -3 -3 -0.5 C -2.5 1 0 0.5 0 -1 Z" fill="none" stroke="{color}" stroke-width="1"/>')
    if "щит" in icon_key:
        return g(f'<rect x="-3.5" y="-4" width="7" height="8" rx="0.5" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="-2" y1="-2" x2="2" y2="-2" stroke="{color}" stroke-width="0.9"/>'
                 f'<line x1="-2" y1="0" x2="2" y2="0" stroke="{color}" stroke-width="0.9"/>'
                 f'<line x1="-2" y1="2" x2="2" y2="2" stroke="{color}" stroke-width="0.9"/>')
    if "водонагрев" in icon_key:
        return g(f'<path d="M 0 -4 C -3 -1 -3 1.5 0 3.5 C 3 1.5 3 -1 0 -4 Z" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<path d="M -1.5 1.2 Q 0 -0.2 1.5 1.2" fill="none" stroke="{color}" stroke-width="1"/>')
    if "две капли" in icon_key:
        return g(f'<path d="M -2.2 -4 Q -3.8 -1.5 -3.8 0.5 C -3.8 2.5 -0.6 2.5 -0.6 0.5 C -0.6 -1.5 -2.2 -4 -2.2 -4 Z" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<path d="M 2.2 -1.5 Q 0.8 0.6 0.8 2.2 C 0.8 3.8 3.6 3.8 3.6 2.2 C 3.6 0.6 2.2 -1.5 2.2 -1.5 Z" fill="none" stroke="{color}" stroke-width="1"/>')
    if "220" in icon_key or "ac =>" in icon_key or "dc" in icon_key:
        return g(f'<path d="M -4 0.5 Q -3 -1.5 -2 0.5 Q -1 2.5 0 0.5" fill="none" stroke="{color}" stroke-width="1"/>'
                 f'<line x1="0.8" y1="-1" x2="3.8" y2="-1" stroke="{color}" stroke-width="0.9"/>'
                 f'<line x1="0.8" y1="1" x2="3.8" y2="1" stroke="{color}" stroke-width="0.9"/>'
                 f'<polyline points="3,-2.2 4,-1 3,0.2" fill="none" stroke="{color}" stroke-width="0.9"/>')
    if "todo" in icon_key:
        return g(f'<circle cx="0" cy="0" r="3.2" fill="none" stroke="{color}" stroke-width="1.1"/>'
                 f'<text x="0" y="2.3" text-anchor="middle" font-size="5.2" fill="{color}" font-family="Arial">?</text>')
    return g(f'<circle cx="0" cy="0" r="2.4" fill="{color}"/>')

# ── Загрузка данных из Excel ───────────────────────────────────────────────

def load_data(excel_path: str | Path | None = None, sheet_name: str | None = None):
    source_path = Path(excel_path) if excel_path else EXCEL_PATH
    wb = openpyxl.load_workbook(source_path)
    if sheet_name is None:
        for name in MAIN_SHEET_NAMES:
            if name in wb.sheetnames:
                sheet_name = name
                break
        else:
            sheet_name = wb.sheetnames[0]
    ws = wb[sheet_name]
    headers = list(next(ws.iter_rows(min_row=2, max_row=2, values_only=True)))
    header_names = [clean(h) or f'Колонка {i+1}' for i, h in enumerate(headers)]

    def row_to_map(row_values):
        row_map = {}
        for i, key in enumerate(header_names):
            v = row_values[i] if i < len(row_values) else None
            if isinstance(v, float) and v.is_integer():
                v = int(v)
            row_map[key] = clean(v) if isinstance(v, str) else v
        return row_map

    def as_number(v):
        return v if isinstance(v, (int, float)) else None

    devices = []
    for row_no, row in enumerate(ws.iter_rows(min_row=3, values_only=True), start=3):
        row_data = row_to_map(row)
        if not clean(row_data.get('Устройство')):   # нет типа устройства — пустая строка
            continue
        breaker = as_number(row_data.get('Номин. ток, A'))
        leakage = as_number(row_data.get('Уставка тока утечки, mA'))
        power = as_number(row_data.get('Мощность потребителя, Ватт'))
        devices.append({
            'row_no':      row_no,
            'shield':      clean(row_data.get('Щит')),
            'note':        clean(row_data.get('Примечание')),
            'link':        clean(row_data.get('Ссылка')),
            'subset':      clean(row_data.get('Подмножество')),
            'device':      clean(row_data.get('Устройство')),
            'purpose':     clean(row_data.get('Предназначение')),
            'location':    clean(row_data.get('Расположение в щите')),
            'color':       clean(row_data.get('Цвет наклейки для подмножества')),
            'icon':        clean(row_data.get('Иконка на наклейке для устройства')),
            'parent':      clean(row_data.get('Родитель')),
            'cable_in':    clean(row_data.get('Тип входящего кабеля')),
            'section_in':  as_number(row_data.get('Сечение входящего кабеля, кв')),
            'consumer':    clean(row_data.get('Конечный потребитель')),
            'consumer_num':clean(row_data.get('Оригинальный label потребителя')),
            'marking':     clean(row_data.get('Маркировка')),
            'cable_out':   clean(row_data.get('Тип исходящего кабеля')),
            'section_out': as_number(row_data.get('Сечение исходящее, кв')),
            'power_w':     int(power)   if isinstance(power,   (int,float)) else None,
            'breaker_a':   int(breaker) if isinstance(breaker, (int,float)) else None,
            'leakage_ma':  int(leakage) if isinstance(leakage, (int,float)) else None,
            'din_size':    as_number(row_data.get('Размер модуля, DIN')),
            'all_fields':  row_data,
        })

    edges = _build_edges_from_dependencies(devices)
    return devices, edges, headers

# ── Генерация SVG панели ───────────────────────────────────────────────────

def get_shape_info(d):
    """Вернуть (shape_key, modules_wide) для устройства."""
    dev  = d.get('device', '') or ''
    amp  = d.get('breaker_a') or 0
    high = amp >= 40
    din_size = d.get('din_size')

    if dev == 'Гребенчатая шина':
        return 'BUSBAR', 0         # не отображаем как физический модуль

    if dev == '<Empty>':
        mods = int(round(din_size)) if isinstance(din_size, (int, float)) and din_size > 0 else 1
        return 'EMPTY', mods       # резервируем место, ничего не рисуем

    if dev == 'Источник питания':
        mods = int(round(din_size)) if isinstance(din_size, (int, float)) and din_size > 0 else 4
        return 'PSU', mods

    if dev == 'Умное реле':
        mods = int(round(din_size)) if isinstance(din_size, (int, float)) and din_size > 0 else 2
        return 'SMART_RELAY', mods

    # 1) Основной путь: размер и модель из колонки "Размер модуля, DIN"
    if isinstance(din_size, (int, float)) and din_size > 0:
        mods = int(round(din_size))
        by_mod = DEVICE_SHAPES_BY_DIN.get(dev, {})
        if mods in by_mod:
            return by_mod[mods], mods
        # Если конкретной модели нет, оставляем корректную ширину и берём базовую модель.
        if by_mod:
            fallback_mod = min(by_mod.keys(), key=lambda m: abs(m - mods))
            return by_mod[fallback_mod], mods

    # 2) Запасной путь: старое поведение по типу/номиналу
    # Если din_size задан, используем его для mods даже при fallback-шейпе
    din_mods = int(round(din_size)) if isinstance(din_size, (int, float)) and din_size > 0 else None
    for (dtype, flag), (skey, mods) in DEVICE_SHAPES_FALLBACK.items():
        if flag is None:
            if dev == dtype:
                return skey, din_mods if din_mods else mods
        elif dev == dtype and flag == high:
            return skey, din_mods if din_mods else mods
        elif dev == dtype and not flag and not high:
            return skey, din_mods if din_mods else mods

    return 'AV6-1P', din_mods if din_mods else 1  # fallback

def _norm_name(v: str | None) -> str:
    if not v:
        return ''
    s = str(v).lower().replace('ё', 'е')
    s = re.sub(r'\(.*?\)', '', s)
    s = re.sub(r'[^\w\s]+', ' ', s, flags=re.UNICODE)
    return ' '.join(s.split())

def _split_parent_refs(raw: str | None) -> list[str]:
    if not raw:
        return []
    return [p.strip() for p in re.split(r'[;,]', raw) if p and p.strip()]


def _compact_norm_token(v: str | None) -> str:
    return _norm_name(v).replace(' ', '')

def _device_aliases(d: dict) -> set[str]:
    aliases = set()
    dev = clean(d.get('device'))
    purpose = clean(d.get('purpose'))
    consumer = clean(d.get('consumer'))
    subset = clean(d.get('subset'))

    def add(val):
        n = _norm_name(val)
        if n:
            aliases.add(n)

    add(dev)
    add(purpose)
    add(consumer)
    if dev and purpose:
        add(f'{dev} {purpose}')
        add(f'{dev} — {purpose}')
    if dev and consumer:
        add(f'{dev} {consumer}')
        add(f'{dev} — {consumer}')
    if dev and subset:
        add(f'{dev} {subset}')
        add(f'{dev} — {subset}')
    return aliases

def _build_edges_from_dependencies(devices: list[dict]) -> list[dict]:
    """Автопостроение связей по полю "Родитель" и алиасам модулей."""
    alias_to_name: dict[str, str] = {}

    for d in devices:
        canonical = clean(d.get('purpose')) or clean(d.get('consumer')) or clean(d.get('device'))
        if not canonical:
            continue
        for alias in _device_aliases(d):
            if alias not in alias_to_name:
                alias_to_name[alias] = canonical

    edges: list[dict] = []
    seen: set[tuple[str, str]] = set()
    for d in devices:
        parent_raw = clean(d.get('parent'))
        if not parent_raw:
            continue
        child_name = clean(d.get('purpose')) or clean(d.get('consumer')) or clean(d.get('device'))
        if not child_name:
            continue
        parent_candidates = [p.strip() for p in re.split(r'[;,]', parent_raw) if p and p.strip()]
        if not parent_candidates:
            parent_candidates = [parent_raw]

        for parent_item in parent_candidates:
            parent_norm = _norm_name(parent_item)
            parent_name = alias_to_name.get(parent_norm, parent_item)
            key = (_norm_name(parent_name), _norm_name(child_name))
            if not key[0] or not key[1] or key in seen:
                continue
            seen.add(key)

            edges.append({
                'from': parent_name,
                'to': child_name,
                'subset': clean(d.get('subset')),
                'device': clean(d.get('device')),
                'consumer': clean(d.get('consumer')),
                'load_a': None,
                'breaker_a': d.get('breaker_a'),
                'leakage_ma': d.get('leakage_ma'),
                'comment': 'auto: parent dependency',
            })
    return edges

def render_panel(devices, edges):
    """Отрисовать SVG электрощита."""
    # Кешируем data-URI по (shape_key, amp)
    uri_cache = {}
    AMP_SHAPES = {'AV6-1P', 'AV6-2P', 'AV6-3P', 'AV6-4P',
                  'DVA6-1P', 'DVA6-2P',
                  'AVN-1P', 'AVN-2P', 'AVN-3P', 'AVN-4P'}
    RCD_SHAPES = {'DV-2P-A', 'DV-2P-B', 'DV-2P-C', 'DV-4P-A', 'DV-4P-B', 'DV-4P-C',
                  'DVA6-1P', 'DVA6-2P'}
    def get_uri(shape_key, amp=None, leakage=None):
        use_amp     = amp     if shape_key in AMP_SHAPES | RCD_SHAPES else None
        use_leakage = leakage if shape_key in RCD_SHAPES               else None
        cache_key = (shape_key, use_amp, use_leakage)
        if cache_key not in uri_cache:
            if shape_key == 'METER':
                svg_text = make_meter_svg()
                b64 = base64.b64encode(svg_text.encode()).decode()
                uri_cache[cache_key] = f'data:image/svg+xml;base64,{b64}'
            elif shape_key == 'PSU':
                svg_text = make_psu_svg()
                b64 = base64.b64encode(svg_text.encode()).decode()
                uri_cache[cache_key] = f'data:image/svg+xml;base64,{b64}'
            elif shape_key == 'SMART_RELAY':
                svg_text = make_smart_relay_svg()
                b64 = base64.b64encode(svg_text.encode()).decode()
                uri_cache[cache_key] = f'data:image/svg+xml;base64,{b64}'
            else:
                uri_cache[cache_key] = svg_to_datauri(shape_key, use_amp, use_leakage)
        return uri_cache[cache_key]

    # Группируем по DIN-рейкам (только физические устройства)
    DIN_ORDER = ['DIN #1', 'DIN #2', 'DIN #3', 'DIN #4', 'DIN #5', 'DIN #6']
    din_groups: dict[str, list] = {k: [] for k in DIN_ORDER}
    for i, d in enumerate(devices):
        loc = d.get('location', '')
        if loc in din_groups:
            shape_key, mods = get_shape_info(d)
            if mods == 0:
                continue  # пропускаем гребёнки
            global_idx = d.get('_idx', i)
            din_groups[loc].append({**d, '_idx': global_idx, '_shape': shape_key, '_mods': mods})

    y_off = 62   # вертикальное смещение текущей рейки

    # Единая модульная ширина поля для всех реек (ближе к реальному щиту)
    # Щит фиксирован на 14 модулей: позиции 0–14 (красные границы на 0 и 14)
    nominal_mods = 14
    rail_inner_w = nominal_mods * MOD_W
    rail_widths = {k: rail_inner_w for k in DIN_ORDER}

    # Габариты корпуса щита
    cabinet_pad = 28
    total_w = rail_inner_w + cabinet_pad * 2 + 80
    n_rails = len([k for k in DIN_ORDER if din_groups[k]])
    total_h = y_off + n_rails * (RAIL_H + RAIL_BETWEEN) + 44

    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" '
        f'xmlns:xlink="http://www.w3.org/1999/xlink" '
        f'width="{total_w}" height="{total_h}" '
        f'style="background:#edf1f5;font-family:Arial,sans-serif">'
    ]
    cabinet_x = 24
    cabinet_y = 18
    cabinet_w = total_w - 48
    cabinet_h = total_h - 30
    plate_x = cabinet_x + 12
    plate_y = cabinet_y + 12
    plate_w = cabinet_w - 24
    plate_h = cabinet_h - 24
    parts.extend([
        f'<rect x="{cabinet_x}" y="{cabinet_y}" width="{cabinet_w}" height="{cabinet_h}" '
        f'fill="#d8dde5" rx="14" stroke="#8f98a6" stroke-width="2"/>',
        f'<rect x="{plate_x}" y="{plate_y}" width="{plate_w}" height="{plate_h}" '
        f'fill="#eef2f6" rx="8" stroke="#b2bdcb" stroke-width="1.2"/>',
    ])

    placed = []   # физические устройства с координатами
    for din_name in DIN_ORDER:
        grp = din_groups.get(din_name, [])
        if not grp:
            continue

        rail_w = rail_widths[din_name]
        x_start = (total_w - rail_w) // 2

        # Фон рейки (металлическая планка DIN)
        rail_y = y_off + LABEL_H + GAP_T
        parts.append(
            f'<rect x="{x_start-22}" y="{rail_y-6}" width="{rail_w+44}" height="{MOD_H + SCREW*2 + 14}" '
            f'fill="#dde3eb" rx="5" stroke="#bbc5d1" stroke-width="1"/>'
        )
        # Вертикальные кабель-каналы по краям рейки
        parts.append(
            f'<rect x="{x_start-20}" y="{rail_y-2}" width="12" height="{MOD_H + SCREW*2 + 6}" '
            f'fill="#f5f7fa" stroke="#c7d0db" stroke-width="1" rx="2"/>'
        )
        parts.append(
            f'<rect x="{x_start+rail_w+8}" y="{rail_y-2}" width="12" height="{MOD_H + SCREW*2 + 6}" '
            f'fill="#f5f7fa" stroke="#c7d0db" stroke-width="1" rx="2"/>'
        )
        # DIN-рейка (горизонтальная шина)
        ry = rail_y + SCREW + MOD_H//2 - 3
        parts.append(
            f'<rect x="{x_start-4}" y="{ry}" width="{rail_w+8}" height="7" '
            f'fill="#8d99a7" rx="0.9"/>'
        )
        parts.append(
            f'<rect x="{x_start-4}" y="{ry+2}" width="{rail_w+8}" height="3" '
            f'fill="#c7d2de" rx="0.4"/>'
        )
        # Перфорация DIN-рейки
        hole_step = MOD_W // 2
        for hx in range(x_start + 10, x_start + rail_w - 8, hole_step):
            parts.append(
                f'<circle cx="{hx}" cy="{ry+3.5}" r="1.0" fill="#738294" opacity="0.8"/>'
            )

        # Подпись рейки — выше полосы наклеек
        parts.append(
            f'<text x="{x_start}" y="{y_off - 5}" '
            f'font-size="12" font-weight="bold" fill="#6b7280" letter-spacing="1">'
            f'{din_name}</text>'
        )

        # Рабочая зона между оранжевыми линиями — 12 модулей (позиции 1–13).
        # Если устройств не вмещается, начинаем от красной линии (позиция 0).
        non_empty_mods = sum(d['_mods'] for d in grp if d['_shape'] != 'EMPTY')
        orange_zone_mods = 12  # позиции 1..13
        overflow_rail = non_empty_mods > orange_zone_mods
        if overflow_rail:
            x_cur = x_start  # от красной линии (позиция 0)
        else:
            x_cur = x_start + MOD_W  # от оранжевой линии (позиция 1)

        for d in grp:
            shape_key = d['_shape']
            mods      = d['_mods']
            dev_w     = mods * MOD_W
            dev_x     = x_cur
            dev_y     = rail_y + SCREW   # y-позиция тела модуля

            if shape_key == 'EMPTY':
                if not overflow_rail:
                    x_cur += dev_w
                continue

            uri = get_uri(shape_key, d.get('breaker_a'), d.get('leakage_ma'))

            # ── SVG-изображение компонента ────────────────────────────────
            if uri:
                parts.append(
                    f'<image href="{uri}" x="{dev_x}" y="{dev_y}" '
                    f'width="{dev_w}" height="{MOD_H}" '
                    f'preserveAspectRatio="xMidYMid meet" '
                    f'data-idx="{d["_idx"]}" style="cursor:pointer"/>'
                )
            else:
                parts.append(
                    f'<rect x="{dev_x}" y="{dev_y}" width="{dev_w}" height="{MOD_H}" '
                    f'fill="#334" stroke="#556" stroke-width="1" rx="3"/>'
                )

            # Метка из колонки "Маркировка" на модуле (зона прозрачной крышки)
            mark = d.get('marking')
            if mark:
                mark = str(mark)
                badge_w = max(20, min(dev_w - 8, 8 + len(mark) * 6))
                badge_h = 12
                badge_x = dev_x + (dev_w - badge_w) / 2
                # Маркировка ниже рычажка: в нижней части лицевой зоны модуля.
                badge_y = dev_y + MOD_H * 0.83 - badge_h / 2
                parts.append(
                    f'<rect x="{badge_x:.1f}" y="{badge_y:.1f}" width="{badge_w:.1f}" height="{badge_h}" '
                    f'fill="#facc15" rx="3" opacity="0.96" stroke="#ffffff" stroke-opacity="0.45" stroke-width="0.8"/>'
                )
                parts.append(
                    f'<text x="{dev_x + dev_w//2}" y="{badge_y + 8.8:.1f}" '
                    f'text-anchor="middle" font-size="10" font-weight="bold" fill="#111827">{mark}</text>'
                )

            # ── Кликабельный прозрачный оверлей ──────────────────────────
            parts.append(
                f'<rect class="dev-overlay" data-idx="{d["_idx"]}" '
                f'x="{dev_x}" y="{rail_y - 6}" width="{dev_w}" height="{MOD_H + SCREW*2 + 14}" '
                f'fill="transparent" stroke="transparent" stroke-width="2" rx="3" '
                f'style="cursor:pointer"/>'
            )

            placed.append({
                'data_idx': d['_idx'],
                'x': dev_x,
                'y': dev_y,
                'w': dev_w,
                'h': MOD_H,
                'rail_y': rail_y,
                'shape': d.get('_shape', ''),
                'subset': d.get('subset'),
                'device': d.get('device'),
                'purpose': d.get('purpose'),
                'consumer': d.get('consumer'),
                'consumer_num': d.get('consumer_num'),
                'icon': d.get('icon'),
                'color': d.get('color'),
                'parent': d.get('parent'),
                'marking': d.get('marking'),
                'leakage_ma': d.get('leakage_ma'),
            })

            x_cur += dev_w

        y_off += RAIL_H + RAIL_BETWEEN

    rows = {}
    for p in placed:
        rows.setdefault(round(p['rail_y'], 1), []).append(p)
    win_side_inset = 0
    win_top_inset = 46
    win_bottom_inset = 46

    # Однополюсные формфакторы: только фазный проводник, нейтраль — напрямую на шину
    _SINGLE_POLE_SHAPES = {'AV6-1P', 'AVN-1P', 'КМ-1P'}

    def _wire_conductors(child, parent_idx: int = 0):
        """Вернуть список проводников: (color, xoff, force_top_route)."""
        if isinstance(child, dict):
            child_shape = child.get('shape', '')
            child_device = child.get('device') or ''
        else:
            child_shape = str(child or '')
            child_device = ''
        if child_shape in _SINGLE_POLE_SHAPES:
            return [('#d62828', 0.0, False)]  # только фаза, по центру

        conductors = [('#d62828', -3.5, False), ('#1d4ed8', 3.5, False)]  # фаза + нейтраль

        # Для 2P/3P контактора:
        # первый родитель -> силовые L+N, остальные -> только управляющая фаза сверху.
        if child_device == 'Контактор' and child_shape in {'КМ-2P', 'КМ-3P'}:
            if parent_idx == 0:
                return conductors
            return [('#d62828', -11.0, True)]

        return conductors

    # ── Коммутационные провода по графу связей ─────────────────────────────
    alias_map: dict[str, list[int]] = {}
    for i, p in enumerate(placed):
        for alias in _device_aliases(p):
            alias_map.setdefault(alias, []).append(i)

    parent_map: dict[str, list[int]] = {}
    for i, p in enumerate(placed):
        pn = _norm_name(p.get('parent'))
        if pn:
            parent_map.setdefault(pn, []).append(i)

    node_anchor: dict[str, tuple[float, float]] = {}
    for n, idxs in alias_map.items():
        xs, ys = [], []
        for idx in idxs:
            p = placed[idx]
            xs.append(p['x'] + p['w'] / 2)
            ys.append(p['y'] + p['h'] / 2)
        if xs and ys:
            node_anchor[n] = (sum(xs) / len(xs), sum(ys) / len(ys))

    for n, idxs in parent_map.items():
        if n in node_anchor:
            continue
        xs, ys = [], []
        for idx in idxs:
            p = placed[idx]
            xs.append(p['x'] + p['w'] / 2)
            ys.append(p['y'] - 22)
        if xs and ys:
            node_anchor[n] = (sum(xs) / len(xs), min(ys))

    # Виртуальные узлы внешнего питания (если отсутствуют в разметке)
    if 'шина этажная' not in node_anchor:
        node_anchor['шина этажная'] = (24.0, 30.0)
    if 'рщ этажный' not in node_anchor:
        node_anchor['рщ этажный'] = (24.0, 30.0)

    # Шины PE (заземление): две шины в верхней части щита.
    earth_bus_parts = ['<g id="earth-busbars" class="earth-bus-group">']
    top_span_left = plate_x + 28.0
    top_span_right = plate_x + plate_w - 28.0
    top_span_w = max(120.0, top_span_right - top_span_left)
    pe_w = min(220.0, top_span_w * 0.28)
    pe_h = 8.0
    pe_y = plate_y + 18.0
    # Равномерная раскладка из двух шин: центры в 1/4 и 3/4 рабочей зоны.
    pe_cx_left = top_span_left + top_span_w * 0.25
    pe_cx_right = top_span_left + top_span_w * 0.75
    for pe_cx in (pe_cx_left, pe_cx_right):
        pe_x = pe_cx - pe_w / 2
        earth_bus_parts.append(
            f'<rect x="{pe_x:.1f}" y="{pe_y:.1f}" width="{pe_w:.1f}" height="{pe_h:.1f}" '
            f'fill="#facc15" stroke="#16a34a" stroke-width="1" rx="2"/>'
        )
        # Полосы желто-зеленой PE-шины
        stripe_step = 14.0
        sx = pe_x + 6.0
        while sx < pe_x + pe_w - 4.0:
            earth_bus_parts.append(
                f'<line x1="{sx:.1f}" y1="{pe_y:.1f}" x2="{sx+8:.1f}" y2="{pe_y + pe_h:.1f}" '
                f'stroke="#16a34a" stroke-width="1.1" opacity="0.85" pointer-events="none"/>'
            )
            sx += stripe_step
    # Перемычка между двумя PE-шинами: выход вниз и заход снизу с НШВИ
    entry_y = pe_y + pe_h
    loop_y = pe_y + pe_h + 18.0
    left_end_x = pe_cx_left + pe_w / 2
    right_end_x = pe_cx_right - pe_w / 2
    earth_bus_parts.append(
        f'<path d="M {left_end_x:.1f} {entry_y:.1f} '
        f'L {left_end_x:.1f} {loop_y:.1f} '
        f'L {right_end_x:.1f} {loop_y:.1f} '
        f'L {right_end_x:.1f} {entry_y:.1f}" '
        f'stroke="#16a34a" stroke-width="4" stroke-linecap="round" stroke-linejoin="round" fill="none"/>'
    )
    earth_bus_parts.append(
        f'<path d="M {left_end_x:.1f} {entry_y:.1f} '
        f'L {left_end_x:.1f} {loop_y:.1f} '
        f'L {right_end_x:.1f} {loop_y:.1f} '
        f'L {right_end_x:.1f} {entry_y:.1f}" '
        f'stroke="#facc15" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" fill="none" opacity="0.95"/>'
    )
    # НШВИ-наконечники на концах перемычки (снизу PE-шин)
    for tx in (left_end_x, right_end_x):
        earth_bus_parts.append(
            f'<rect x="{tx-2:.1f}" y="{entry_y:.1f}" width="4" height="6" '
            f'fill="#bcc8d4" rx="0.8" stroke="rgba(0,0,0,0.18)" stroke-width="0.3" pointer-events="none"/>'
        )
        earth_bus_parts.append(
            f'<rect x="{tx-3:.1f}" y="{entry_y+5:.1f}" width="6" height="10" '
            f'fill="#16a34a" rx="1.5" stroke="rgba(0,0,0,0.3)" stroke-width="0.5" pointer-events="none"/>'
        )
    earth_bus_parts.append('</g>')

    # Нулевые шины (N) рендерим для групп, где к соединительной шине идет только фаза.
    neutral_bus_parts = ['<g id="neutral-busbars" class="neutral-bus-group">']
    neutral_bus_wire_targets: list[dict] = []
    neutral_groups: list[dict] = []

    # Отрисовка гребенчатых шин как физических элементов щита
    # Позиционируем шину по группе коммутируемых модулей (children):
    # шина над группой, в верхней зоне модулей.
    bus_alias_groups: dict[str, set[str]] = {}
    bus_parent_raw:   dict[str, str] = {}   # c_norm → Родитель
    bus_data_idx_map: dict[str, int] = {}   # c_norm → глобальный _idx
    for d in devices:
        if clean(d.get('device')) != 'Гребенчатая шина':
            continue
        canonical = (
            clean(d.get('purpose'))
            or clean(d.get('consumer'))
            or clean(d.get('marking'))
            or f'Гребенчатая шина {clean(d.get("subset")) or ""}'.strip()
        )
        c_norm = _norm_name(canonical)
        if not c_norm:
            continue
        aliases = set(_device_aliases(d))
        aliases.add(c_norm)
        # Маркировка шины (SH1, SH2...) тоже используется как ссылка родителя
        bus_marking_norm = _norm_name(clean(d.get('marking')) or '')
        if bus_marking_norm:
            aliases.add(bus_marking_norm)
        bus_alias_groups.setdefault(c_norm, set()).update(aliases)
        if clean(d.get('parent')):
            bus_parent_raw[c_norm] = clean(d.get('parent'))
        if d.get('_idx') is not None:
            bus_data_idx_map[c_norm] = d['_idx']

    bus_nodes = sorted(bus_alias_groups.keys())
    bus_parts = ['<g id="busbars" class="bus-group">']
    bus_h = SCREW - 4  # шина помещается в клеммную зону (SCREW px высотой)
    busbar_wire_targets: list[dict] = []
    for bn in bus_nodes:
        aliases = bus_alias_groups.get(bn, {bn})
        child_idxs: set[int] = set()
        for i, p in enumerate(placed):
            parent_raw = p.get('parent') or ''
            if _norm_name(parent_raw) in aliases:
                child_idxs.add(i)
                continue
            for part in _split_parent_refs(parent_raw):
                if _norm_name(part.strip()) in aliases:
                    child_idxs.add(i)
                    break

        if not child_idxs:
            continue

        children = [placed[idx] for idx in sorted(child_idxs)]
        left = min(p['x'] for p in children)
        right = max(p['x'] + p['w'] for p in children)
        top = min(p['y'] for p in children)
        bus_inset = 10.0
        bus_x = left + bus_inset
        bw = right - left - bus_inset * 2
        bus_y = top - SCREW + 2

        b_data_idx = bus_data_idx_map.get(bn, -1)
        bus_parts.append(
            f'<rect class="bus-rect" data-bus-idx="{b_data_idx}" '
            f'x="{bus_x:.1f}" y="{bus_y:.1f}" width="{bw:.1f}" height="{bus_h:.1f}" '
            f'fill="#c8a000" stroke="#8a6a00" stroke-width="1" rx="1.5" style="cursor:pointer"/>'
        )
        tooth_pad = 2.0
        if child_idxs:
            for p in children:
                tx = p['x'] + p['w'] / 2
                bus_parts.append(
                    f'<line x1="{tx:.1f}" y1="{bus_y - tooth_pad:.1f}" '
                    f'x2="{tx:.1f}" y2="{bus_y + bus_h + tooth_pad:.1f}" '
                    f'stroke="#8a6a00" stroke-width="1.2" pointer-events="none"/>'
                )
        else:
            teeth = max(2, child_cnt)
            step = bw / teeth
            for i in range(teeth + 1):
                tx = bus_x + i * step
                bus_parts.append(
                    f'<line x1="{tx:.1f}" y1="{bus_y - tooth_pad:.1f}" '
                    f'x2="{tx:.1f}" y2="{bus_y + bus_h + tooth_pad:.1f}" '
                    f'stroke="#8a6a00" stroke-width="1.2" pointer-events="none"/>'
                )
        # Прозрачный hit-area поверх шины для удобного клика
        hit_pad = 5
        bus_parts.append(
            f'<rect class="bus-hit" data-bus-idx="{b_data_idx}" '
            f'x="{bus_x - hit_pad:.1f}" y="{bus_y - hit_pad:.1f}" '
            f'width="{bw + hit_pad*2:.1f}" height="{bus_h + hit_pad*2:.1f}" '
            f'fill="transparent" rx="1.5" style="cursor:pointer"/>'
        )
        # Позиция шины для отрисовки провода от её родителя
        # Если все дочерние устройства однополюсные — шина тоже 1P (только фаза)
        bus_is_single_pole = bool(child_idxs) and all(
            placed[i].get('shape', '') in _SINGLE_POLE_SHAPES for i in child_idxs
        )
        busbar_wire_targets.append({
            'parent_raw':    bus_parent_raw.get(bn, ''),
            'data_idx':      bus_data_idx_map.get(bn, -1),
            'cx':            bus_x + bw / 2,
            'ty':            bus_y,
            'rail_y':        children[0]['rail_y'] if child_idxs else None,
            'single_pole':   bus_is_single_pole,
        })
        if bus_is_single_pole:
            n_left = min(p['x'] for p in children) + 8.0
            n_right = max(p['x'] + p['w'] for p in children) - 8.0
            n_bw_raw = n_right - n_left
            if n_bw_raw >= 18:
                neutral_groups.append({
                    'children': children,
                    'bw_raw': n_bw_raw,
                    'parent_raw': bus_parent_raw.get(bn, ''),
                })
    bus_parts.append('</g>')

    # Контуры модулей для "провода за модулем" (пунктир внутри корпуса)
    defs = ['<defs><clipPath id="clip-modules">']
    for p in placed:
        defs.append(
            f'<rect x="{p["x"]:.1f}" y="{p["y"]:.1f}" width="{p["w"]:.1f}" height="{p["h"]:.1f}" rx="2"/>'
        )
    defs.append('</clipPath></defs>')
    parts.extend(defs)

    # ── Коммутационные провода по полю "Родитель" ─────────────────────────
    # Значение поля "Родитель" = «Устройство» + «Подмножество» родителя.
    # Строим индекс: norm(device + ' ' + subset) → индекс в placed.
    # Запасной ключ — маркировка (для случаев, когда subset пуст).
    par_by_dev_sub: dict[str, int] = {}
    par_by_marking: dict[str, int] = {}
    for i, p in enumerate(placed):
        dev = p.get('device') or ''
        sub = p.get('subset') or ''
        key = _norm_name(f'{dev} {sub}' if sub else dev)
        if key and key not in par_by_dev_sub:
            par_by_dev_sub[key] = i
        mk = _norm_name(p.get('marking') or '')
        if mk:
            par_by_marking[mk] = i
            mk_compact = mk.replace(' ', '')
            if mk_compact:
                par_by_marking.setdefault(mk_compact, i)

    if placed and neutral_groups:
        pl_bottom = plate_y + plate_h - 6
        bus_h = 8.0
        by = pl_bottom - 22.0
        n = len(neutral_groups)
        span_left = plate_x + 28.0
        span_right = plate_x + plate_w - 28.0
        span_w = max(40.0, span_right - span_left)
        step = span_w / max(1, n)
        slot_centers = [span_left + step * (i + 0.5) for i in range(n)]

        layout_groups: list[dict] = []
        for ng in neutral_groups:
            parent_raw = ng.get('parent_raw') or ''
            par_idx = None
            for pname in _split_parent_refs(parent_raw):
                pn = _norm_name(pname)
                if not pn:
                    continue
                par_idx = par_by_dev_sub.get(pn)
                if par_idx is None:
                    par_idx = par_by_marking.get(pn)
                if par_idx is not None:
                    break
            if par_idx is None:
                continue
            par = placed[par_idx]
            layout_groups.append({
                'ng': ng,
                'from_idx': par.get('data_idx', -1),
                'sx': par['x'] + par['w'] / 2 + 3.5,  # N-клемма родителя шины
                'sy': par['y'] + par['h'] + 2,
            })
        if layout_groups:
            # Короткий путь: слева направо по источникам -> слева направо по слотам
            layout_groups.sort(key=lambda g: g['sx'])
            for i, lg in enumerate(layout_groups):
                ng = lg['ng']
                slot_center = slot_centers[min(i, len(slot_centers) - 1)]
                max_bus_w = max(28.0, step - 14.0)
                bw = min(ng['bw_raw'], max_bus_w)
                bx = slot_center - bw / 2

                neutral_bus_parts.append(
                    f'<rect x="{bx:.1f}" y="{by:.1f}" width="{bw:.1f}" height="{bus_h:.1f}" '
                    f'fill="#60a5fa" stroke="#1d4ed8" stroke-width="1" rx="2"/>'
                )
                teeth_y1 = by - 2.0
                teeth_y2 = by + bus_h + 2.0
                for cp in ng['children']:
                    tx = cp['x'] + cp['w'] / 2 + 3.5
                    neutral_bus_parts.append(
                        f'<line x1="{tx:.1f}" y1="{teeth_y1:.1f}" x2="{tx:.1f}" y2="{teeth_y2:.1f}" '
                        f'stroke="#1d4ed8" stroke-width="1.1" pointer-events="none"/>'
                    )

                neutral_bus_wire_targets.append({
                    'from_idx': lg['from_idx'],
                    'sx': lg['sx'],
                    'sy': lg['sy'],
                    'tx': slot_center,
                    'ty': by,
                })
    neutral_bus_parts.append('</g>')

    wire_list: list[dict] = []
    wire_parts = ['<g id="wires">']
    for child in placed:
        if child.get('device') == 'Гребенчатая шина':
            continue
        parent_raw = child.get('parent') or ''
        if not parent_raw:
            continue
        parent_refs = _split_parent_refs(parent_raw)
        for pidx, pname in enumerate(parent_refs):
            # Префикс '-' означает выход провода сверху родительского модуля
            exit_top = pname.startswith('-')
            lookup_name = pname.lstrip('-').strip()
            pn = _norm_name(lookup_name)
            if not pn:
                continue
            pi = par_by_dev_sub.get(pn)
            if pi is None:
                pi = par_by_marking.get(pn)
            if pi is None:
                pi = par_by_marking.get(pn.replace(' ', ''))
            if pi is None:
                continue
            par = placed[pi]
            if par.get('device') == 'Гребенчатая шина':
                continue

            wire_idx = len(wire_list)
            wire_list.append({
                'idx': wire_idx,
                'from_data_idx': par['data_idx'],
                'to_data_idx': child['data_idx'],
            })

            sx = par['x'] + par['w'] / 2
            tx = child['x'] + child['w'] / 2
            ty = child['y'] - 2            # вход всегда сверху ребёнка

            if exit_top:
                # Провод выходит из верхней клеммы родителя
                sy = par['y'] - 2
                # Маршрут через зону кабельного ввода над рейкой
                h_y    = par['y'] - SCREW - 12
                loop_x = None
            else:
                sy = par['y'] + par['h'] + 2   # выход снизу из родителя
                same_rail = (par['rail_y'] == child['rail_y'])
                if same_rail:
                    h_y    = par['y'] + MOD_H + SCREW + 12
                    loop_x = par['x'] + par['w'] + 4
                else:
                    h_y    = (sy + ty) / 2
                    loop_x = None

            for color, xoff, force_top_route in _wire_conductors(child, parent_idx=pidx):
                cx_s = sx + xoff
                cx_t = tx + xoff
                route_top = exit_top or force_top_route
                if not route_top and loop_x is not None:
                    # Стандартный маршрут по той же рейке: петля справа за корпусом
                    lcx       = loop_x + xoff
                    entry_top = ty - SCREW
                    path_d = (
                        f'M {cx_s:.1f} {sy:.1f} '
                        f'L {cx_s:.1f} {h_y:.1f} '
                        f'L {lcx:.1f} {h_y:.1f} '
                        f'L {lcx:.1f} {entry_top:.1f} '
                        f'L {cx_t:.1f} {entry_top:.1f} '
                        f'L {cx_t:.1f} {ty:.1f}'
                    )
                else:
                    # Выход сверху или разные рейки: простой Г-образный маршрут
                    path_d = (
                        f'M {cx_s:.1f} {sy:.1f} '
                        f'L {cx_s:.1f} {h_y:.1f} '
                        f'L {cx_t:.1f} {h_y:.1f} '
                        f'L {cx_t:.1f} {ty:.1f}'
                    )
                # Широкая прозрачная зона для клика
                wire_parts.append(
                    f'<path class="wire-hit" data-wire-idx="{wire_idx}" '
                    f'd="{path_d}" stroke="transparent" stroke-width="12" '
                    f'fill="none" style="cursor:pointer"/>'
                )
                # Основной провод (толстый)
                wire_parts.append(
                    f'<path class="wire-path" data-wire-idx="{wire_idx}" '
                    f'd="{path_d}" stroke="{color}" stroke-width="4.5" '
                    f'stroke-linecap="round" stroke-linejoin="round" '
                    f'fill="none" opacity="0.85" pointer-events="none"/>'
                )
                # Участок за корпусами — пунктиром
                wire_parts.append(
                    f'<path d="{path_d}" clip-path="url(#clip-modules)" '
                    f'stroke="{color}" stroke-width="4.5" stroke-dasharray="5 4" '
                    f'stroke-linecap="round" stroke-linejoin="round" '
                    f'fill="none" opacity="0.95" pointer-events="none"/>'
                )
                # Клеммные наконечники на родителе (штифт + гильза)
                if route_top:
                    # Наконечники направлены вверх (над модулем)
                    wire_parts.append(
                        f'<rect x="{cx_s-2:.1f}" y="{sy-6:.1f}" width="4" height="6" '
                        f'fill="#bcc8d4" rx="0.8" stroke="rgba(0,0,0,0.18)" '
                        f'stroke-width="0.3" pointer-events="none"/>'
                    )
                    wire_parts.append(
                        f'<rect x="{cx_s-3:.1f}" y="{sy-16:.1f}" width="6" height="10" '
                        f'fill="{color}" rx="1.5" stroke="rgba(0,0,0,0.3)" '
                        f'stroke-width="0.5" pointer-events="none"/>'
                    )
                else:
                    # Наконечники направлены вниз (под модулем)
                    wire_parts.append(
                        f'<rect x="{cx_s-2:.1f}" y="{sy:.1f}" width="4" height="6" '
                        f'fill="#bcc8d4" rx="0.8" stroke="rgba(0,0,0,0.18)" '
                        f'stroke-width="0.3" pointer-events="none"/>'
                    )
                    wire_parts.append(
                        f'<rect x="{cx_s-3:.1f}" y="{sy+5:.1f}" width="6" height="10" '
                        f'fill="{color}" rx="1.5" stroke="rgba(0,0,0,0.3)" '
                        f'stroke-width="0.5" pointer-events="none"/>'
                    )
                # Клеммные наконечники на ребёнке (всегда сверху)
                wire_parts.append(
                    f'<rect x="{cx_t-3:.1f}" y="{ty-15:.1f}" width="6" height="10" '
                    f'fill="{color}" rx="1.5" stroke="rgba(0,0,0,0.3)" '
                    f'stroke-width="0.5" pointer-events="none"/>'
                )
                wire_parts.append(
                    f'<rect x="{cx_t-2:.1f}" y="{ty-6:.1f}" width="4" height="6" '
                    f'fill="#bcc8d4" rx="0.8" stroke="rgba(0,0,0,0.18)" '
                    f'stroke-width="0.3" pointer-events="none"/>'
                )

    # Провода от родителя к гребенчатым шинам
    for bwt in busbar_wire_targets:
        if not bwt['parent_raw']:
            continue
        for pname in _split_parent_refs(bwt['parent_raw']):
            pn = _norm_name(pname)
            if not pn:
                continue
            pi = par_by_dev_sub.get(pn)
            if pi is None:
                pi = par_by_marking.get(pn)
            if pi is None:
                pi = par_by_marking.get(pn.replace(' ', ''))
            if pi is None:
                continue
            par = placed[pi]

            wire_idx = len(wire_list)
            wire_list.append({
                'idx': wire_idx,
                'from_data_idx': par['data_idx'],
                'to_data_idx':   bwt['data_idx'],
            })

            sx  = par['x'] + par['w'] / 2
            sy  = par['y'] + par['h'] + 2
            tx  = bwt['cx']
            ty  = bwt['ty']
            bus_rail_y = bwt['rail_y']
            same_rail = (bus_rail_y is not None and par['rail_y'] == bus_rail_y)
            if same_rail:
                h_y    = par['y'] + MOD_H + SCREW + 12
                loop_x = par['x'] + par['w'] + 4
            else:
                h_y    = (sy + ty) / 2
                loop_x = None

            bus_shape = 'AV6-1P' if bwt.get('single_pole') else 'AV6-2P'
            for color, xoff, _force_top_route in _wire_conductors(bus_shape):
                cx_s = sx + xoff
                cx_t = tx + xoff
                if same_rail:
                    lcx       = loop_x + xoff
                    entry_top = ty - SCREW   # горизонталь сверху → спуск в модуль
                    path_d = (
                        f'M {cx_s:.1f} {sy:.1f} '
                        f'L {cx_s:.1f} {h_y:.1f} '
                        f'L {lcx:.1f} {h_y:.1f} '
                        f'L {lcx:.1f} {entry_top:.1f} '
                        f'L {cx_t:.1f} {entry_top:.1f} '
                        f'L {cx_t:.1f} {ty:.1f}'
                    )
                else:
                    path_d = (
                        f'M {cx_s:.1f} {sy:.1f} '
                        f'L {cx_s:.1f} {h_y:.1f} '
                        f'L {cx_t:.1f} {h_y:.1f} '
                        f'L {cx_t:.1f} {ty:.1f}'
                    )
                wire_parts.append(
                    f'<path class="wire-hit" data-wire-idx="{wire_idx}" '
                    f'd="{path_d}" stroke="transparent" stroke-width="12" '
                    f'fill="none" style="cursor:pointer"/>'
                )
                wire_parts.append(
                    f'<path class="wire-path" data-wire-idx="{wire_idx}" '
                    f'd="{path_d}" stroke="{color}" stroke-width="4.5" '
                    f'stroke-linecap="round" stroke-linejoin="round" '
                    f'fill="none" opacity="0.85" pointer-events="none"/>'
                )
                wire_parts.append(
                    f'<path d="{path_d}" clip-path="url(#clip-modules)" '
                    f'stroke="{color}" stroke-width="4.5" stroke-dasharray="5 4" '
                    f'stroke-linecap="round" stroke-linejoin="round" '
                    f'fill="none" opacity="0.95" pointer-events="none"/>'
                )
                # 180°: штифт у модуля, гильза снаружи
                wire_parts.append(
                    f'<rect x="{cx_s-2:.1f}" y="{sy:.1f}" width="4" height="6" '
                    f'fill="#bcc8d4" rx="0.8" stroke="rgba(0,0,0,0.18)" '
                    f'stroke-width="0.3" pointer-events="none"/>'
                )
                wire_parts.append(
                    f'<rect x="{cx_s-3:.1f}" y="{sy+5:.1f}" width="6" height="10" '
                    f'fill="{color}" rx="1.5" stroke="rgba(0,0,0,0.3)" '
                    f'stroke-width="0.5" pointer-events="none"/>'
                )
                wire_parts.append(
                    f'<rect x="{cx_t-3:.1f}" y="{ty-15:.1f}" width="6" height="10" '
                    f'fill="{color}" rx="1.5" stroke="rgba(0,0,0,0.3)" '
                    f'stroke-width="0.5" pointer-events="none"/>'
                )
                wire_parts.append(
                    f'<rect x="{cx_t-2:.1f}" y="{ty-6:.1f}" width="4" height="6" '
                    f'fill="#bcc8d4" rx="0.8" stroke="rgba(0,0,0,0.18)" '
                    f'stroke-width="0.3" pointer-events="none"/>'
                )

    # Провода от УЗО к нулевым шинам (только нейтраль, синий)
    for nwt in neutral_bus_wire_targets:
        wire_idx = len(wire_list)
        wire_list.append({
            'idx': wire_idx,
            'from_data_idx': nwt['from_idx'],
            'to_data_idx': -1,
        })

        sx = nwt['sx']
        sy = nwt['sy']
        tx = nwt['tx']
        ty = nwt['ty']
        h_y = (sy + ty) / 2
        path_d = (
            f'M {sx:.1f} {sy:.1f} '
            f'L {sx:.1f} {h_y:.1f} '
            f'L {tx:.1f} {h_y:.1f} '
            f'L {tx:.1f} {ty:.1f}'
        )

        wire_parts.append(
            f'<path class="wire-hit" data-wire-idx="{wire_idx}" '
            f'd="{path_d}" stroke="transparent" stroke-width="12" '
            f'fill="none" style="cursor:pointer"/>'
        )
        wire_parts.append(
            f'<path class="wire-path" data-wire-idx="{wire_idx}" '
            f'd="{path_d}" stroke="#1d4ed8" stroke-width="4.5" '
            f'stroke-linecap="round" stroke-linejoin="round" '
            f'fill="none" opacity="0.9" pointer-events="none"/>'
        )
        wire_parts.append(
            f'<path d="{path_d}" clip-path="url(#clip-modules)" '
            f'stroke="#1d4ed8" stroke-width="4.5" stroke-dasharray="5 4" '
            f'stroke-linecap="round" stroke-linejoin="round" '
            f'fill="none" opacity="0.95" pointer-events="none"/>'
        )
        wire_parts.append(
            f'<rect x="{sx-2:.1f}" y="{sy:.1f}" width="4" height="6" '
            f'fill="#bcc8d4" rx="0.8" stroke="rgba(0,0,0,0.18)" '
            f'stroke-width="0.3" pointer-events="none"/>'
        )
        wire_parts.append(
            f'<rect x="{sx-3:.1f}" y="{sy+5:.1f}" width="6" height="10" '
            f'fill="#1d4ed8" rx="1.5" stroke="rgba(0,0,0,0.3)" '
            f'stroke-width="0.5" pointer-events="none"/>'
        )
        wire_parts.append(
            f'<rect x="{tx-3:.1f}" y="{ty-15:.1f}" width="6" height="10" '
            f'fill="#1d4ed8" rx="1.5" stroke="rgba(0,0,0,0.3)" '
            f'stroke-width="0.5" pointer-events="none"/>'
        )
        wire_parts.append(
            f'<rect x="{tx-2:.1f}" y="{ty-6:.1f}" width="4" height="6" '
            f'fill="#bcc8d4" rx="0.8" stroke="rgba(0,0,0,0.18)" '
            f'stroke-width="0.3" pointer-events="none"/>'
        )
    wire_parts.append('</g>')
    parts.extend(wire_parts)

    # ── Общий пластрон щита (один на весь щит) ────────────────────────────
    if placed:
        # Полноценный пластрон как единый кожух: закрывает клеммы/коммутацию,
        # оставляя только окна на лицевые части модулей.
        # Внешняя рамка пластрона должна следовать внутренней панели щита,
        # а не диапазону модулей.
        pl_top = plate_y + 6
        pl_bottom = plate_y + plate_h - 6
        pl_left = plate_x + 6
        pl_right = plate_x + plate_w - 6
        pl_w = pl_right - pl_left
        pl_h = pl_bottom - pl_top

        # Маска: белый = видимый пластик, черный = вырезы-окна
        mask_id = "plastron-cutouts"
        mask_parts = [
            '<defs>',
            f'<mask id="{mask_id}">',
            f'<rect x="{pl_left:.1f}" y="{pl_top:.1f}" width="{pl_w:.1f}" height="{pl_h:.1f}" fill="white"/>'
        ]
        # Геометрия сервисного окна пластрона:
        # меньше высота => клеммные зоны (сверху/снизу) гарантированно закрыты.
        for row_key in sorted(rows.keys()):
            row_items = rows[row_key]
            row_left = min(p['x'] for p in row_items) + win_side_inset
            row_right = max(p['x'] + p['w'] for p in row_items) - win_side_inset
            win_x = row_left
            win_y = row_items[0]['y'] + win_top_inset
            win_w = max(18, row_right - row_left)
            win_h = max(20, MOD_H - (win_top_inset + win_bottom_inset))
            mask_parts.append(
                f'<rect x="{win_x:.1f}" y="{win_y:.1f}" width="{win_w:.1f}" height="{win_h:.1f}" '
                f'fill="black" rx="0"/>'
            )
        mask_parts.append('</mask>')
        mask_parts.append('</defs>')
        parts.extend(mask_parts)

        parts.append(
            f'<rect class="plastron" x="{pl_left:.1f}" y="{pl_top:.1f}" width="{pl_w:.1f}" height="{pl_h:.1f}" '
            f'fill="#eef1f5" stroke="#aeb8c5" stroke-width="1.6" rx="4" mask="url(#{mask_id})"/>'
        )
        parts.append(
            f'<rect class="plastron" x="{pl_left + 2:.1f}" y="{pl_top + 2:.1f}" '
            f'width="{pl_w - 4:.1f}" height="{pl_h - 4:.1f}" fill="none" stroke="#ffffff" '
            f'stroke-width="0.75" rx="3" opacity="0.55"/>'
        )
        # Точки крепления пластрона
        fasteners = [
            (pl_left + 16, pl_top + 16),
            (pl_right - 16, pl_top + 16),
            (pl_left + 16, pl_bottom - 16),
            (pl_right - 16, pl_bottom - 16),
        ]
        for fx, fy in fasteners:
            parts.append(
                f'<circle class="plastron" cx="{fx:.1f}" cy="{fy:.1f}" r="3.2" fill="#d8dee7" stroke="#9aa7b7" stroke-width="0.8"/>'
            )
            parts.append(
                f'<line class="plastron" x1="{fx-1.7:.1f}" y1="{fy:.1f}" x2="{fx+1.7:.1f}" y2="{fy:.1f}" stroke="#8e9caf" stroke-width="0.8"/>'
            )

        # Пунктирные линии-ориентиры на пластроне (щит 15 модулей, красные на 0 и 12)
        x_start_pl = (total_w - rail_inner_w) // 2
        # Серые линии каждые 2 модуля внутри рабочей зоны (1–13), первая через 2 DIN от оранжевой
        for m in range(3, 13, 2):
            lx = x_start_pl + m * MOD_W
            parts.append(
                f'<line class="plastron" '
                f'x1="{lx:.1f}" y1="{pl_top:.1f}" '
                f'x2="{lx:.1f}" y2="{pl_bottom:.1f}" '
                f'stroke="#94a3b8" stroke-width="0.8" '
                f'stroke-dasharray="4 5" opacity="0.55"/>'
            )
        # Границы: красная(0) оранжевая(1) ... оранжевая(13) красная(14)
        for boundary_mod, bcolor, bwidth in [
            (0,  '#e74c3c', 2.0),
            (1,  '#e67e22', 1.5),
            (13, '#e67e22', 1.5),
            (14, '#e74c3c', 2.0),
        ]:
            lx = x_start_pl + boundary_mod * MOD_W
            parts.append(
                f'<line class="plastron" '
                f'x1="{lx:.1f}" y1="{pl_top:.1f}" '
                f'x2="{lx:.1f}" y2="{pl_bottom:.1f}" '
                f'stroke="{bcolor}" stroke-width="{bwidth}" '
                f'stroke-dasharray="6 4" opacity="0.8"/>'
            )

        for p in placed:
            chip_x = p['x'] + 1.5
            icon_zone_h = 44
            text_zone_h = 30   # две строки текста
            chip_h = icon_zone_h + text_zone_h
            win_bottom = p['y'] + MOD_H - win_bottom_inset
            chip_y = win_bottom + 2
            chip_w = max(14, p['w'] - 3)
            chip_color = COLOR_MAP.get(p.get('color') or '', '#64748b')
            icon_raw = str(p.get('icon') or '')

            # Перенос текста на две строки по словам
            lbl_font = 8.6
            max_chars = max(6, int(chip_w / (lbl_font * 0.58)))
            raw_text = str(p.get('purpose') or '—')
            words = raw_text.split()
            line1 = ''
            line2 = ''
            for i, w in enumerate(words):
                candidate = (line1 + ' ' + w).strip() if line1 else w
                if len(candidate) <= max_chars:
                    line1 = candidate
                else:
                    rest = ' '.join(words[i:])
                    line2 = rest if len(rest) <= max_chars else rest[:max_chars - 1] + '…'
                    break
            line1_esc = html.escape(line1 or raw_text[:max_chars])
            line2_esc = html.escape(line2)

            tx = p["x"] + p["w"] / 2
            label_cx = tx
            label_cy = chip_y + chip_h / 2
            parts.append(f'<g class="plastron" transform="translate({label_cx:.1f},{label_cy:.1f}) scale(1) translate({-label_cx:.1f},{-label_cy:.1f})">')
            parts.append(
                f'<rect class="plastron" x="{chip_x:.1f}" y="{chip_y:.1f}" width="{chip_w:.1f}" '
                f'height="{chip_h:.1f}" fill="{chip_color}" opacity="0.93" '
                f'stroke="#6b7280" stroke-width="0.6" rx="2.2"/>'
            )
            parts.append(
                f'<line class="plastron" x1="{chip_x + 1.6:.1f}" y1="{chip_y + icon_zone_h:.1f}" '
                f'x2="{chip_x + chip_w - 1.6:.1f}" y2="{chip_y + icon_zone_h:.1f}" stroke="rgba(255,255,255,0.35)" stroke-width="0.8"/>'
            )
            parts.append(plastron_icon_svg(icon_raw, tx, chip_y + icon_zone_h / 2, "#ffffff", scale=4.0))
            if line2_esc:
                parts.append(
                    f'<text class="plastron" x="{tx:.1f}" y="{chip_y + icon_zone_h + 11:.1f}" '
                    f'text-anchor="middle" font-size="{lbl_font}" font-weight="600" fill="#ffffff">{line1_esc}</text>'
                )
                parts.append(
                    f'<text class="plastron" x="{tx:.1f}" y="{chip_y + icon_zone_h + 23:.1f}" '
                    f'text-anchor="middle" font-size="{lbl_font}" font-weight="600" fill="#ffffff">{line2_esc}</text>'
                )
            else:
                parts.append(
                    f'<text class="plastron" x="{tx:.1f}" y="{chip_y + icon_zone_h + text_zone_h * 0.6:.1f}" '
                    f'text-anchor="middle" font-size="{lbl_font}" font-weight="600" fill="#ffffff">{line1_esc}</text>'
                )
            parts.append('</g>')

    # Шины поверх пластрона — всегда видны вне зависимости от состояния крышки
    parts.extend(bus_parts)
    parts.extend(earth_bus_parts)
    # Нулевые шины УЗО также рендерим поверх пластрона
    parts.extend(neutral_bus_parts)
    parts.append('</svg>')
    return '\n'.join(parts), wire_list

# ── Генерация HTML ─────────────────────────────────────────────────────────

def build_html(devices, edges, headers, extra_sheets=None):
    # Собираем все листы: первый — основной, остальные — из extra_sheets
    all_sheet_items = [{'label': 'Проектируемый', 'devices': devices, 'edges': edges,
                        'headers': headers}]
    if extra_sheets:
        for s in extra_sheets:
            d2, e2, h2 = s['data']
            all_sheet_items.append({'label': s['label'], 'devices': d2, 'edges': e2,
                                    'headers': h2})

    # Рендерим панели и собираем данные для каждого листа
    sheets_rendered = []
    for sheet in all_sheet_items:
        devs = sheet['devices']
        edgs = sheet['edges']
        for idx, d in enumerate(devs):
            d['_idx'] = idx
        sg: dict[str, list] = {}
        for d in devs:
            sn = d.get('shield') or 'Щит не указан'
            sg.setdefault(sn, []).append(d)
        snames = list(sg.keys())
        sections = []
        swires: list[dict] = []
        for sn, sd in sg.items():
            svg, wl = render_panel(sd, edgs)
            swires.extend(wl)
            sa = html.escape(sn, quote=True)
            sections.append(f'<section class="shield-block" data-shield="{sa}"><h3>{sn}</h3>{svg}</section>')
        sheets_rendered.append({
            'label': sheet['label'],
            'panelHtml': ''.join(sections),
            'shieldNames': snames,
            'devices': devs,
            'edges': edgs,
            'headers': sheet['headers'] if sheet['headers'] is not None else [],
            'wires': swires,
        })

    first = sheets_rendered[0]
    panel_html = first['panelHtml']
    shield_names = first['shieldNames']

    sheets_js = json.dumps(
        [{'label': s['label'], 'panelHtml': s['panelHtml'], 'shieldNames': s['shieldNames'],
          'devices': s['devices'], 'edges': s['edges'],
          'headers': s['headers'], 'wires': s['wires']}
         for s in sheets_rendered],
        ensure_ascii=False)
    color_js = json.dumps(COLOR_MAP, ensure_ascii=False)

    default_shield = 'Квартирный' if 'Квартирный' in shield_names else ''
    shield_options = ''.join(
        f'<option value="{html.escape(n, quote=True)}"'
        f'{" selected" if n == default_shield else ""}>'
        f'{html.escape(n)}</option>'
        for n in shield_names
    )
    sheet_btns_html = ''
    if len(sheets_rendered) > 1:
        btns = ''.join(
            f'<button class="sheet-btn{" active" if i == 0 else ""}" onclick="switchSheet({i})">'
            f'{html.escape(s["label"])}</button>'
            for i, s in enumerate(sheets_rendered)
        )
        sheet_btns_html = f'<div class="sheet-switcher">{btns}</div>'

    return f"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Электрощит ЧР41</title>
<style>
*,*::before,*::after{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;
  background:#0f172a;color:#e2e8f0;height:100vh;display:flex;flex-direction:column}}
header{{background:linear-gradient(135deg,#1e3a5f,#1a2744);padding:14px 24px;
  display:flex;align-items:center;gap:12px;border-bottom:1px solid #334155;flex-shrink:0}}
header h1{{font-size:1.2rem;font-weight:700;color:#f1f5f9}}
header span{{font-size:.8rem;color:#94a3b8;margin-left:8px}}
.body{{display:flex;flex:1;overflow:hidden}}

/* ── Левая панель — реальный щит ── */
.panel-wrap{{
  flex:1;min-width:0;overflow:hidden;
  background:#e9eef4;border-right:1px solid #c8d2de;
  padding:20px;
  display:flex;flex-direction:column;
}}
.panel-wrap h2{{font-size:.75rem;color:#5b6778;text-transform:uppercase;
  letter-spacing:.08em;margin-bottom:14px;flex-shrink:0}}
.panel-controls{{display:flex;align-items:center;gap:10px;margin:-4px 0 12px;width:100%}}
.panel-controls label{{display:flex;align-items:center;gap:6px;font-size:.78rem;color:#475569;user-select:none}}
.panel-zoom{{margin-left:auto;display:flex;align-items:center;gap:6px;flex-shrink:0;justify-content:flex-end}}
.zoom-btn{{width:28px;height:28px;border:1px solid #94a3b8;border-radius:6px;background:#f8fafc;color:#334155;
  font-size:18px;line-height:1;cursor:pointer}}
.zoom-btn:hover{{background:#eef2f7}}
.zoom-value{{min-width:46px;text-align:center;font-size:.78rem;color:#475569;font-variant-numeric:tabular-nums}}
.download-btn{{height:28px;padding:0 10px;border:1px solid #94a3b8;border-radius:6px;background:#f8fafc;color:#334155;
  font-size:.76rem;line-height:1;cursor:pointer;white-space:nowrap}}
.download-btn:hover{{background:#eef2f7}}
.panel-wrap #panel{{flex:1;min-height:0;overflow:auto}}
.panel-wrap #panel svg{{display:block;width:100%;height:auto;max-width:none;margin:0 auto}}
.panel-wrap.plastron-off .plastron{{visibility:hidden}}
.panel-wrap:not(.plastron-off) #wires{{visibility:hidden}}
.panel-wrap .bus-group{{visibility:hidden}}
.panel-wrap.plastron-off .bus-group{{visibility:visible}}
.panel-wrap .earth-bus-group{{visibility:hidden}}
.panel-wrap .neutral-bus-group{{visibility:hidden}}
.panel-wrap.plastron-off .earth-bus-group{{visibility:visible}}
.panel-wrap.plastron-off .neutral-bus-group{{visibility:visible}}
.shield-block{{margin-bottom:22px}}
.shield-block h3{{font-size:.85rem;color:#334155;font-weight:600;margin:0 0 10px}}
.panel-wrap svg rect.dev-overlay:hover{{stroke:#38bdf8!important;stroke-width:2px!important}}
.panel-wrap svg rect.dev-overlay.selected{{stroke:#38bdf8!important;stroke-width:2.5px!important;
  fill:rgba(56,189,248,.08)!important}}
.panel-wrap svg rect.bus-rect.bus-selected{{stroke:#38bdf8!important;stroke-width:2.5px!important;
  fill:#e8b800!important}}

/* ── Правая панель — детали ── */
.side{{
  width:360px;min-width:280px;display:flex;flex-direction:column;
  background:#111827;flex-shrink:0
}}
.tabs{{display:flex;background:#0f172a;border-bottom:1px solid #1e293b;padding:0 16px}}
.tab{{padding:9px 14px;font-size:.8rem;font-weight:500;color:#64748b;cursor:pointer;
  border-bottom:2px solid transparent;transition:all .15s;user-select:none}}
.tab:hover{{color:#94a3b8}}.tab.active{{color:#38bdf8;border-bottom-color:#38bdf8}}
.tab-content{{flex:1;overflow:hidden}}
.tab-pane{{display:none;height:100%;overflow:auto;padding:16px}}
.tab-pane.active{{display:block}}

/* ── Детали ── */
.detail-empty{{color:#475569;text-align:center;padding:50px 16px;font-size:.85rem}}
.dcard{{background:#1e293b;border:1px solid #334155;border-radius:10px;padding:20px}}
.dcard h3{{font-size:1rem;font-weight:700;color:#f1f5f9;
  display:flex;align-items:center;gap:8px;margin-bottom:14px}}
.detail-top{{display:flex;align-items:flex-start;justify-content:space-between;gap:10px}}
.detail-title{{display:flex;align-items:center;gap:8px;flex-wrap:wrap}}
.detail-meta{{color:#94a3b8;font-size:.72rem;margin-top:4px}}
.badge{{font-size:.7rem;font-weight:600;padding:2px 7px;border-radius:20px;
  background:#334155;color:#94a3b8}}
.badge.amp{{background:#422006;color:#fbbf24}}
.badge.rcd{{background:#0c2236;color:#38bdf8}}
.badge.pwr{{background:#1a2505;color:#86efac}}
.badge.todo{{background:#3f1d1d;color:#fca5a5}}
.badges-row{{display:flex;gap:6px;flex-wrap:wrap;margin:10px 0 12px}}
.kpis{{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:8px;margin-bottom:12px}}
.kpi{{background:#0f172a;border:1px solid #334155;border-radius:8px;padding:8px 10px}}
.kpi-k{{font-size:.64rem;color:#64748b;text-transform:uppercase;letter-spacing:.05em}}
.kpi-v{{font-size:.86rem;color:#f1f5f9;font-weight:600;margin-top:2px}}
.section{{margin-top:10px}}
.section h4{{font-size:.72rem;color:#94a3b8;text-transform:uppercase;letter-spacing:.08em;margin-bottom:8px}}
.props{{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:12px}}
.prop{{background:#0f172a;border-radius:6px;padding:8px 12px}}
.pk{{font-size:.65rem;color:#64748b;text-transform:uppercase;letter-spacing:.04em;margin-bottom:2px}}
.pv{{font-size:.82rem;color:#e2e8f0;font-weight:500}}
.risk-list{{margin-top:10px;border:1px solid #7c2d12;background:#221012;border-radius:8px;padding:10px 12px}}
.risk-list h4{{color:#fdba74;font-size:.72rem;text-transform:uppercase;letter-spacing:.08em;margin-bottom:6px}}
.risk-list ul{{padding-left:16px}}
.risk-list li{{font-size:.78rem;color:#fed7aa;margin:3px 0}}
.note{{margin-top:10px;background:#1c1c0a;border:1px solid #854d0e;
  border-radius:6px;padding:8px 12px;font-size:.78rem;color:#fde68a}}

/* ── Дерево ── */
.tree{{font-size:.8rem}}
.tree ul{{list-style:none;padding-left:18px;border-left:1px dashed #1e293b;margin-left:7px}}
.tree>ul{{border-left:none;margin-left:0;padding-left:0}}
.tnode{{display:flex;align-items:center;gap:7px;padding:3px 6px;border-radius:5px;cursor:pointer;transition:background .1s}}
.tnode:hover{{background:#1e293b}}.tnode.sel{{background:#0c2339;outline:1px solid #38bdf8}}
.tog{{width:12px;flex-shrink:0;color:#475569;font-size:.65rem}}
.nicon{{font-size:.9rem;flex-shrink:0}}
.nlabel{{flex:1;color:#cbd5e1}}
.ncons{{font-size:.72rem;color:#64748b;font-style:italic}}
.nbadge{{display:flex;gap:3px}}
.nb{{font-size:.62rem;padding:1px 4px;border-radius:3px;font-weight:600}}
.nb.amp{{background:#422006;color:#fbbf24}}.nb.rcd{{background:#0c2236;color:#38bdf8}}
.nb.ext{{background:#1e2d0f;color:#86efac}}
.allf{{margin-top:14px;border-top:1px solid #334155;padding-top:12px}}
.allf h4{{font-size:.72rem;color:#94a3b8;text-transform:uppercase;letter-spacing:.08em;margin-bottom:8px}}
.allf-row{{display:grid;grid-template-columns:1fr 1fr;gap:8px}}
.table-wrap{{display:flex;flex-direction:column;gap:10px}}
.table-wrap input{{width:100%;padding:8px 10px;border-radius:8px;border:1px solid #334155;background:#0f172a;color:#e2e8f0}}
.sheet-table{{width:100%;border-collapse:collapse;font-size:.74rem}}
.sheet-table th,.sheet-table td{{border:1px solid #334155;padding:6px 8px;vertical-align:top}}
.sheet-table th{{position:sticky;top:0;background:#0b1220;color:#93c5fd;text-align:left}}
.sheet-table tr:nth-child(odd) td{{background:#0f172a}}
.sheet-table tr:nth-child(even) td{{background:#131d31}}
/* ── Переключатель листов ── */
.sheet-switcher{{display:flex;gap:4px;margin-left:auto}}
.sheet-btn{{padding:5px 14px;border-radius:20px;border:1px solid #334155;background:transparent;
  color:#94a3b8;font-size:.78rem;font-weight:500;cursor:pointer;transition:all .15s}}
.sheet-btn:hover{{background:#1e293b;color:#e2e8f0}}
.sheet-btn.active{{background:#1e3a5f;border-color:#38bdf8;color:#38bdf8}}
</style>
</head>
<body>
<header>
  <div>
    <h1>⚡ Электрощит ЧР41
      <span id="sub">Загрузка…</span>
    </h1>
  </div>
  {sheet_btns_html}
</header>

<div class="body">
  <!-- Визуализация щита -->
  <div class="panel-wrap">
    <h2>Схема DIN-реек — компоненты EKF Averes / PROxima</h2>
    <div class="panel-controls">
      <label><input id="toggle-plastron" type="checkbox" checked/> Пластрон</label>
      <label>Щит:
        <select id="shield-filter">
          <option value="">Все</option>
          {shield_options}
        </select>
      </label>
      <div class="panel-zoom">
        <button id="download-jpeg" class="download-btn" type="button">скачать jpeg</button>
        <button id="zoom-out" class="zoom-btn" type="button" aria-label="Уменьшить">−</button>
        <span id="zoom-value" class="zoom-value">100%</span>
        <button id="zoom-in" class="zoom-btn" type="button" aria-label="Увеличить">+</button>
      </div>
    </div>
    <div id="panel">
      {panel_html}
    </div>
  </div>

  <!-- Боковая панель -->
  <div class="side">
    <nav class="tabs">
      <div class="tab active" data-tab="detail">Детали</div>
      <div class="tab" data-tab="tree">Дерево</div>
      <div class="tab" data-tab="table">Таблица</div>
    </nav>
    <div class="tab-content">
      <div class="tab-pane active" id="pane-detail">
        <div class="detail-empty">← Нажмите на устройство</div>
      </div>
      <div class="tab-pane" id="pane-tree">
        <div class="tree" id="tree-view"></div>
      </div>
      <div class="tab-pane" id="pane-table">
        <div class="table-wrap">
          <input id="table-filter" placeholder="Фильтр по любой колонке (например: DIN #2, QF7, АВДТ, 30)" />
          <div id="sheet-table"></div>
        </div>
      </div>
    </div>
  </div>
</div>

<script>
const SHEETS   = {sheets_js};
const COLOR_MAP = {color_js};

let currentSheetIdx = 0;
let devices = SHEETS[0].devices;
let edges   = SHEETS[0].edges;
let headers = SHEETS[0].headers || [];
let wires   = SHEETS[0].wires;
let zoomFactor = 1;
let fitZoom = 1;
const ZOOM_BASE = 0.5;
const ZOOM_MIN = 0.5;
const ZOOM_MAX = 2.5;
const ZOOM_STEP = 0.1;

const EMOJI = {{
  'ВН':'🔌','АВДТ':'⚡','АВ':'🔲','УЗО':'🛡','Контактор':'🔀',
  'Реле напряжения':'📡','Счетчик дублирующий':'🔢','Гребенчатая шина':'━',
}};
function emoji(t){{ return EMOJI[t]||'▪'; }}
function esc(s){{ return s?String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'):''; }}

function updateSub(){{
  const shieldCount = new Set(devices.map(d => d.shield || 'Щит не указан')).size;
  document.getElementById('sub').textContent = `${{devices.length}} устройств • ${{shieldCount}} щита(ов)`;
}}
updateSub();

/* ── Переключение листов ── */
function rebuildShieldFilter(names){{
  const sel = document.getElementById('shield-filter');
  if(!sel) return;
  sel.innerHTML = '<option value="">Все</option>' +
    names.map(n=>`<option value="${{esc(n)}}">${{esc(n)}}</option>`).join('');
}}

function switchSheet(idx){{
  if(idx === currentSheetIdx) return;
  currentSheetIdx = idx;
  const s = SHEETS[idx];
  devices = s.devices;
  edges   = s.edges;
  headers = s.headers || [];
  wires   = s.wires;
  document.getElementById('panel').innerHTML = s.panelHtml;
  rebuildShieldFilter(s.shieldNames);
  applyShieldFilter();
  clearSelection();
  document.getElementById('pane-detail').innerHTML = '<div class="detail-empty">← Нажмите на устройство</div>';
  rebuildTree();
  renderTable();
  updateSub();
  document.querySelectorAll('.sheet-btn').forEach((b,i)=>b.classList.toggle('active',i===idx));
  applyZoom();
}}

/* ── Tabs ── */
function activateTab(n){{
  document.querySelectorAll('.tab').forEach(t=>t.classList.toggle('active',t.dataset.tab===n));
  document.querySelectorAll('.tab-pane').forEach(p=>p.classList.toggle('active',p.id==='pane-'+n));
}}
document.querySelectorAll('.tab').forEach(t=>t.addEventListener('click',()=>activateTab(t.dataset.tab)));

/* ── Wire selection ── */
function selectWire(idx){{
  document.querySelectorAll('.wire-path').forEach(p=>{{
    p.setAttribute('opacity','0.85');
    p.setAttribute('stroke-width','4.5');
  }});
  if(idx===null)return;
  document.querySelectorAll(`.wire-path[data-wire-idx="${{idx}}"]`).forEach(p=>{{
    p.setAttribute('opacity','1');
    p.setAttribute('stroke-width','6.5');
  }});
  const w=wires[idx];
  const f=devices[w.from_data_idx]||{{}};
  const t=devices[w.to_data_idx]||{{}};
  const fromLabel=[f.marking,f.purpose||f.consumer||f.device].filter(Boolean).join(' — ');
  const toLabel=[t.marking,t.purpose||t.consumer||t.device].filter(Boolean).join(' — ');
  const inCable=t.cable_in&&t.section_in?`${{t.cable_in}} ${{t.section_in}} мм²`:(t.cable_in||null);
  const outCable=f.cable_out&&f.section_out?`${{f.cable_out}} ${{f.section_out}} мм²`:(f.cable_out||null);
  document.getElementById('pane-detail').innerHTML=`
    <div class="dcard">
      <h3 class="detail-title">
        <span style="display:inline-flex;gap:4px;align-items:center;margin-right:4px">
          <span style="width:13px;height:13px;border-radius:50%;background:#d62828;display:inline-block;flex-shrink:0"></span>
          <span style="width:13px;height:13px;border-radius:50%;background:#1d4ed8;display:inline-block;flex-shrink:0"></span>
        </span>Провод L + N
      </h3>
      <div class="kpis">
        <div class="kpi"><div class="kpi-k">Откуда</div><div class="kpi-v">${{esc(f.marking||f.location||'—')}}</div></div>
        <div class="kpi"><div class="kpi-k">Куда</div><div class="kpi-v">${{esc(t.marking||t.location||'—')}}</div></div>
      </div>
      <div class="section"><h4>Связь</h4>
        <div class="props">
          ${{prop('Источник',fromLabel)}}
          ${{prop('Приёмник',toLabel)}}
        </div>
      </div>
      <div class="section"><h4>Кабель</h4>
        <div class="props">
          ${{prop('Выход (из источника)',outCable)}}
          ${{prop('Вход (в приёмник)',inCable)}}
          ${{prop('DIN (откуда)',f.location)}}
          ${{prop('DIN (куда)',t.location)}}
        </div>
      </div>
    </div>`;
  activateTab('detail');
}}

function clearSelection(){{
  document.querySelectorAll('.dev-overlay').forEach(r=>r.classList.remove('selected'));
  document.querySelectorAll('.bus-rect').forEach(r=>r.classList.remove('bus-selected'));
  selectWire(null);
}}

/* ── Click on device overlay, wire, or busbar ── */
document.getElementById('panel').addEventListener('click', e=>{{
  const wireEl = e.target.closest('.wire-hit');
  if(wireEl){{
    clearSelection();
    selectWire(+wireEl.dataset.wireIdx);
    return;
  }}
  const busEl = e.target.closest('.bus-hit, .bus-rect');
  if(busEl){{
    clearSelection();
    const idx = +busEl.dataset.busIdx;
    document.querySelectorAll(`.bus-rect[data-bus-idx="${{idx}}"]`).forEach(r=>r.classList.add('bus-selected'));
    if(idx >= 0) showDetail(devices[idx]);
    activateTab('detail');
    return;
  }}
  const el = e.target.closest('[data-idx]');
  if (!el) return;
  clearSelection();
  const idx = +el.dataset.idx;
  document.querySelectorAll(`[data-idx="${{idx}}"].dev-overlay`).forEach(r=>r.classList.add('selected'));
  showDetail(devices[idx]);
  activateTab('detail');
}});

/* ── Detail pane ── */
function prop(k,v){{
  if(!v && v!==0) return '';
  return `<div class="prop"><div class="pk">${{k}}</div><div class="pv">${{esc(String(v))}}</div></div>`;
}}
function textVal(v){{
  if (v === null || v === undefined) return '';
  return String(v).trim();
}}
function hasTodo(v){{
  const t = textVal(v).toLowerCase();
  return t.includes('todo') || t.includes('уточн') || t.includes('провер');
}}
function showDetail(d){{
  const f = d.all_fields || {{}};
  const article = f['Артикул'];
  const price = f['Цена'];
  const stock = f['Наличие'];
  const link = d.link || f['Ссылка'];
  const inCable = d.cable_in && d.section_in ? `${{d.cable_in}} ${{d.section_in}} мм²` : (d.cable_in || null);
  const outCable = d.cable_out && d.section_out ? `${{d.cable_out}} ${{d.section_out}} мм²` : (d.cable_out || null);
  const c = COLOR_MAP[d.color]||'#334155';
  const dot = d.color?`<span style="display:inline-block;width:9px;height:9px;border-radius:50%;background:${{c}}"></span>`:'';
  const badges = [
    d.breaker_a  ? `<span class="badge amp">${{d.breaker_a}} A</span>` : '',
    d.leakage_ma ? `<span class="badge rcd">УЗО ${{d.leakage_ma}} мА</span>` : '',
    d.power_w    ? `<span class="badge pwr">${{d.power_w}} Вт</span>` : '',
    hasTodo(d.note) || hasTodo(link) || hasTodo(article) ? `<span class="badge todo">Нужно проверить</span>` : '',
  ].filter(Boolean).join(' ');
  const risks = [
    hasTodo(d.note) ? `Есть комментарий на проверку: ${{d.note}}` : '',
    hasTodo(link) || !textVal(link) ? 'Ссылка на товар отсутствует или не финальная' : '',
    hasTodo(article) || !textVal(article) ? 'Артикул не заполнен или требует уточнения' : '',
    hasTodo(price) || !textVal(price) ? 'Цена не подтверждена' : '',
    hasTodo(d.section_out) || !textVal(d.section_out) ? 'Не задано сечение исходящего кабеля' : '',
  ].filter(Boolean);
  document.getElementById('pane-detail').innerHTML = `
    <div class="dcard">
      <div class="detail-top">
        <div>
          <h3 class="detail-title">${{emoji(d.device)}} ${{esc(d.device)}} ${{d.subset?`<span class="badge">${{esc(d.subset)}}</span>`:''}} ${{dot}}</h3>
          <div class="detail-meta">Строка Excel №${{d.row_no}}${{d.shield ? ` • Щит: ${{esc(d.shield)}}` : ''}}</div>
        </div>
      </div>
      <div class="badges-row">${{badges}}</div>
      <div class="kpis">
        <div class="kpi"><div class="kpi-k">Маркировка</div><div class="kpi-v">${{esc(d.marking || '—')}}</div></div>
        <div class="kpi"><div class="kpi-k">Расположение</div><div class="kpi-v">${{esc(d.location || '—')}}</div></div>
        <div class="kpi"><div class="kpi-k">DIN</div><div class="kpi-v">${{esc(d.din_size ?? '—')}}</div></div>
      </div>
      ${{risks.length ? `<div class="risk-list"><h4>Что проверить</h4><ul>${{risks.map(r=>`<li>${{esc(r)}}</li>`).join('')}}</ul></div>` : ''}}
      <div class="section">
        <h4>Связи</h4>
        <div class="props">
          ${{prop('Родитель',d.parent)}}
          ${{prop('Потребитель',d.consumer)}}
          ${{prop('Назначение',d.purpose)}}
          ${{prop('Иконка',d.icon)}}
        </div>
      </div>
      <div class="section">
        <h4>Электрика и кабель</h4>
        <div class="props">
          ${{prop('Кабель ввод',inCable)}}
          ${{prop('Кабель выход',outCable)}}
          ${{prop('Автомат',d.breaker_a ? `${{d.breaker_a}} A` : null)}}
          ${{prop('Утечка',d.leakage_ma ? `${{d.leakage_ma}} мА` : null)}}
          ${{prop('Мощность',d.power_w ? `${{d.power_w}} Вт` : null)}}
        </div>
      </div>
      <div class="section">
        <h4>Закупка</h4>
        <div class="props">
          ${{prop('Артикул',article)}}
          ${{prop('Цена',price)}}
          ${{prop('Наличие',stock)}}
          ${{prop('Ссылка',link)}}
        </div>
      </div>
      <div class="allf">
        <h4>Все поля строки Excel</h4>
        <details>
          <summary style="cursor:pointer;color:#93c5fd;font-size:.78rem;margin-bottom:10px">Показать полный набор полей</summary>
          <div class="allf-row">
            ${{Object.entries(d.all_fields||{{}})
                .filter(([_,v])=>v!==null && v!==undefined && String(v).trim()!=='')
                .map(([k,v])=>`<div class="prop"><div class="pk">${{esc(k)}}</div><div class="pv">${{esc(String(v))}}</div></div>`)
                .join('')}}
          </div>
        </details>
      </div>
      ${{d.note?`<div class="note">📝 ${{esc(d.note)}}</div>`:''}}
    </div>`;
}}

function renderTable(filter=''){{
  const q = filter.trim().toLowerCase();
  const rows = devices.filter(d => {{
    if (!q) return true;
    return Object.values(d.all_fields || {{}}).some(v => String(v ?? '').toLowerCase().includes(q));
  }});
  const cols = headers.length ? headers : Array.from(new Set(rows.flatMap(d => Object.keys(d.all_fields || {{}}))));
  const head = `<tr><th>Строка</th>${{cols.map(h=>`<th>${{esc(h||'')}}</th>`).join('')}}</tr>`;
  const body = rows.map(d => {{
    const tds = cols.map(h => `<td>${{esc(String((d.all_fields||{{}})[h] ?? ''))}}</td>`).join('');
    return `<tr><td>${{d.row_no}}</td>${{tds}}</tr>`;
  }}).join('');
  document.getElementById('sheet-table').innerHTML = `<table class="sheet-table"><thead>${{head}}</thead><tbody>${{body}}</tbody></table>`;
}}

/* ── Tree view ── */
function renderNode(nodeId, ch, edgesArr, visited){{
  visited = visited || new Set();
  if (visited.has(nodeId)) return '';
  visited = new Set(visited);
  visited.add(nodeId);
  const kids = ch[nodeId]||[];
  const edgeToThis = edgesArr.find(e=>e.to===nodeId);
  const dev = edgeToThis?.device||'';
  const consumer = edgeToThis?.consumer;
  const breaker  = edgeToThis?.breaker_a;
  const leakage  = edgeToThis?.leakage_ma;
  const isExt    = edgeToThis?.from==='РЩ Этажный';
  const safeDev = esc(dev || '');
  const safeConsumer = esc(consumer || '');
  const safeNodeId = esc(nodeId || '');
  const label = consumer&&consumer!=='-'
    ? `${{safeDev}} <span class="ncons">→ ${{safeConsumer}}</span>`
    : (safeDev || safeNodeId);
  const kidHtml = kids.length
    ? `<ul>${{kids.map(k=>renderNode(k.to, ch, edgesArr, visited)).join('')}}</ul>` : '';
  return `<li>
    <div class="tnode">
      <span class="tog">${{kids.length?'▾':' '}}</span>
      <span class="nicon">${{emoji(dev)}}</span>
      <span class="nlabel">${{label}}</span>
      <span class="nbadge">
        ${{breaker?`<span class="nb amp">${{breaker}}A</span>`:''}}
        ${{leakage?`<span class="nb rcd">${{leakage}}мА</span>`:''}}
        ${{isExt?'<span class="nb ext">внеш.</span>':''}}
      </span>
    </div>${{kidHtml}}</li>`;
}}

function rebuildTree(){{
  const ch = {{}};
  const allNodes = new Set();
  edges.forEach(e=>{{
    allNodes.add(e.from); allNodes.add(e.to);
    if(!ch[e.from]) ch[e.from]=[];
    ch[e.from].push(e);
  }});
  const hasParent = new Set(edges.map(e=>e.to));
  const roots = [...allNodes].filter(n=>!hasParent.has(n));
  document.getElementById('tree-view').innerHTML =
    `<ul>${{roots.map(r=>renderNode(r, ch, edges)).join('')}}</ul>`;
}}
rebuildTree();

document.getElementById('tree-view').addEventListener('click',e=>{{
  const node = e.target.closest('.tnode');
  if(!node) return;
  const li = node.parentElement;
  const ul = li.querySelector('ul');
  if(ul){{
    ul.style.display = ul.style.display==='none'?'':'none';
    node.querySelector('.tog').textContent = ul.style.display==='none'?'▸':'▾';
  }}
}});

renderTable();
document.getElementById('table-filter').addEventListener('input', e => renderTable(e.target.value));

/* ── Zoom controls ── */
function updateZoomText(){{
  const z = document.getElementById('zoom-value');
  if (z) z.textContent = `${{Math.round(zoomFactor * 100)}}%`;
}}
function computeFitZoom(){{
  const visibleBlocks = Array.from(document.querySelectorAll('.shield-block'))
    .filter(b => b.style.display !== 'none');
  if (!visibleBlocks.length) return 1;
  let required = 1;
  for (const block of visibleBlocks) {{
    const svg = block.querySelector('svg');
    if (!svg) continue;
    const viewBox = (svg.getAttribute('viewBox') || '').trim().split(/\\s+/);
    const svgW = viewBox.length === 4 ? parseFloat(viewBox[2]) : parseFloat(svg.getAttribute('width') || '0');
    if (!svgW || Number.isNaN(svgW)) continue;
    const rects = Array.from(svg.querySelectorAll('rect'));
    let inner = rects.find(r => (r.getAttribute('fill') || '').toLowerCase() === '#eef2f6');
    if (!inner) {{
      inner = rects
        .map(r => [r, parseFloat(r.getAttribute('width') || '0')])
        .filter(([, w]) => w > 0 && w < svgW)
        .sort((a, b) => b[1] - a[1])[0]?.[0] || null;
    }}
    if (!inner) continue;
    const innerW = parseFloat(inner.getAttribute('width') || '0');
    if (!innerW || Number.isNaN(innerW)) continue;
    required = Math.max(required, svgW / innerW);
  }}
  return Math.max(1, Math.min(3, required));
}}
function fitSvgViewBoxToInnerPanel(svg){{
  if (!svg) return;
  if (!svg.dataset.origViewBox) {{
    const vb = (svg.getAttribute('viewBox') || '').trim();
    if (vb) {{
      svg.dataset.origViewBox = vb;
    }} else {{
      const w = parseFloat(svg.getAttribute('width') || '0');
      const h = parseFloat(svg.getAttribute('height') || '0');
      if (w > 0 && h > 0) svg.dataset.origViewBox = `0 0 ${{w}} ${{h}}`;
    }}
  }}
  const rects = Array.from(svg.querySelectorAll('rect'));
  let inner = rects.find(r => (r.getAttribute('fill') || '').toLowerCase() === '#eef2f6');
  if (!inner && svg.dataset.origViewBox) {{
    const vb = svg.dataset.origViewBox.split(/\\s+/).map(Number);
    const vbW = vb.length === 4 ? vb[2] : 0;
    inner = rects
      .map(r => [r, parseFloat(r.getAttribute('width') || '0')])
      .filter(([, w]) => w > 0 && vbW > 0 && w < vbW)
      .sort((a, b) => b[1] - a[1])[0]?.[0] || null;
  }}
  if (!inner) return;
  const x = parseFloat(inner.getAttribute('x') || '0');
  const y = parseFloat(inner.getAttribute('y') || '0');
  const w = parseFloat(inner.getAttribute('width') || '0');
  const h = parseFloat(inner.getAttribute('height') || '0');
  if (!(w > 0 && h > 0)) return;
  const vb = (svg.dataset.origViewBox || '').split(/\\s+/).map(Number);
  const vbX = vb.length === 4 ? vb[0] : 0;
  const vbY = vb.length === 4 ? vb[1] : 0;
  const vbW = vb.length === 4 ? vb[2] : w;
  const vbH = vb.length === 4 ? vb[3] : h;
  const pad = 12;
  const nx = Math.max(vbX, x - pad);
  const ny = Math.max(vbY, y - pad);
  const nr = Math.min(vbX + vbW, x + w + pad);
  const nb = Math.min(vbY + vbH, y + h + pad);
  const nw = nr - nx;
  const nh = nb - ny;
  if (!(nw > 0 && nh > 0)) return;
  svg.setAttribute('viewBox', `${{nx}} ${{ny}} ${{nw}} ${{nh}}`);
}}
function applyZoom(){{
  const panel = document.getElementById('panel');
  if (!panel) return;
  const effectiveZoom = zoomFactor * fitZoom * ZOOM_BASE;
  panel.querySelectorAll('svg').forEach(svg => {{
    fitSvgViewBoxToInnerPanel(svg);
    svg.style.width = `${{effectiveZoom * 100}}%`;
    svg.style.height = 'auto';
    svg.style.maxWidth = 'none';
  }});
  const maxScrollLeft = Math.max(0, panel.scrollWidth - panel.clientWidth);
  panel.scrollLeft = maxScrollLeft / 2;
  updateZoomText();
}}
function setZoom(next){{
  const clamped = Math.max(ZOOM_MIN, Math.min(ZOOM_MAX, next));
  zoomFactor = Math.round(clamped * 100) / 100;
  applyZoom();
}}
document.getElementById('zoom-in')?.addEventListener('click', () => setZoom(zoomFactor + ZOOM_STEP));
document.getElementById('zoom-out')?.addEventListener('click', () => setZoom(zoomFactor - ZOOM_STEP));
applyZoom();

/* ── Download JPEG ── */
async function downloadCurrentPanelAsJpeg(){{
  const visibleBlock = Array.from(document.querySelectorAll('.shield-block'))
    .find(b => b.style.display !== 'none');
  const svg = visibleBlock?.querySelector('svg');
  if (!svg) return;

  const clone = svg.cloneNode(true);
  // Оставляем в экспорте только реально видимые элементы с учётом CSS
  // (например, состояния галочки "Пластрон").
  const originalNodes = [svg, ...svg.querySelectorAll('*')];
  const cloneNodes = [clone, ...clone.querySelectorAll('*')];
  for (let i = cloneNodes.length - 1; i >= 0; i--) {{
    const sourceNode = originalNodes[i];
    const cloneNode = cloneNodes[i];
    if (!sourceNode || !cloneNode) continue;
    const style = window.getComputedStyle(sourceNode);
    const hidden = style.display === 'none'
      || style.visibility === 'hidden'
      || parseFloat(style.opacity || '1') === 0;
    if (hidden && cloneNode.parentNode) {{
      cloneNode.parentNode.removeChild(cloneNode);
    }}
  }}
  const viewBox = (clone.getAttribute('viewBox') || '').trim().split(/\\s+/).map(Number);
  const width = viewBox.length === 4 ? Math.max(1, Math.round(viewBox[2])) : Math.max(1, Math.round(parseFloat(clone.getAttribute('width') || '0') || 0));
  const height = viewBox.length === 4 ? Math.max(1, Math.round(viewBox[3])) : Math.max(1, Math.round(parseFloat(clone.getAttribute('height') || '0') || 0));

  if (!clone.getAttribute('viewBox')) {{
    clone.setAttribute('viewBox', `0 0 ${{width}} ${{height}}`);
  }}
  clone.setAttribute('width', String(width));
  clone.setAttribute('height', String(height));

  const svgMarkup = new XMLSerializer().serializeToString(clone);
  const svgBlob = new Blob([svgMarkup], {{ type: 'image/svg+xml;charset=utf-8' }});
  const svgUrl = URL.createObjectURL(svgBlob);
  const image = new Image();

  try {{
    await new Promise((resolve, reject) => {{
      image.onload = resolve;
      image.onerror = reject;
      image.src = svgUrl;
    }});

    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('Canvas context unavailable');

    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, width, height);
    ctx.drawImage(image, 0, 0, width, height);

    const href = canvas.toDataURL('image/jpeg', 0.92);
    const shieldName = visibleBlock.getAttribute('data-shield') || 'shield';
    const fileName = `${{shieldName.replace(/\\s+/g, '_').toLowerCase()}}.jpeg`;
    const link = document.createElement('a');
    link.href = href;
    link.download = fileName;
    document.body.appendChild(link);
    link.click();
    link.remove();
  }} catch (err) {{
    console.error('JPEG export failed:', err);
  }} finally {{
    URL.revokeObjectURL(svgUrl);
  }}
}}
document.getElementById('download-jpeg')?.addEventListener('click', downloadCurrentPanelAsJpeg);

/* ── Toggle plastron ── */
const plastronToggle = document.getElementById('toggle-plastron');
function setPlastronVisibility(){{
  document.querySelector('.panel-wrap')?.classList.toggle('plastron-off', !plastronToggle.checked);
}}
plastronToggle.addEventListener('change', setPlastronVisibility);
setPlastronVisibility();

/* ── Shield filter dropdown ── */
const shieldFilter = document.getElementById('shield-filter');
function applyShieldFilter(){{
  const selected = (shieldFilter?.value || '').trim();
  document.querySelectorAll('.shield-block').forEach(block => {{
    const name = block.getAttribute('data-shield') || '';
    block.style.display = (!selected || name === selected) ? '' : 'none';
  }});
  fitZoom = computeFitZoom();
  applyZoom();
}}
shieldFilter?.addEventListener('change', applyShieldFilter);
applyShieldFilter();
</script>
</body>
</html>"""


def main():
    print("Читаю Excel…")
    wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True)
    available = wb.sheetnames
    wb.close()
    loaded = [(n, load_data(EXCEL_PATH, n)) for n in MAIN_SHEET_NAMES if n in available]
    if not loaded:
        loaded = [(available[0], load_data())]
    for sname, (devs, edgs, _) in loaded:
        print(f"  [{sname}] {len(devs)} устройств, {len(edgs)} связей")
    first_name, (devices, edges, headers) = loaded[0]
    extra_sheets = [{'label': n, 'data': d} for n, d in loaded[1:]]

    print("Загружаю SVG-компоненты EKF…")
    shapes_present = [f.stem for f in SVG_DIR.glob('*.svg')]
    print(f"  {len(shapes_present)} шейпов: {', '.join(sorted(shapes_present))}")

    print("Генерирую HTML…")
    html = build_html(devices, edges, headers, extra_sheets=extra_sheets or None)

    out = PROJECT_ROOT / 'panel.html'
    out.write_text(html, encoding='utf-8')
    size_kb = out.stat().st_size // 1024
    print(f"Сохранено: {out}  ({size_kb} КБ)")

    webbrowser.open(f"file://{out.resolve()}")
    print("Открываю в браузере…")


if __name__ == '__main__':
    main()
