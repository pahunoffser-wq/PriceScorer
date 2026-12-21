import openpyxl

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Цены"
ws.append(["Название", "Цена", "Статус"])

rows = [
    ("18 Pro Max 256 Desert (E-Sim) 🇺🇸", "132 000 ₽", ""),
    ("18 Pro Max 256 Desert (Sim+E-Sim) 🇰🇷", "139 500 ₽", ""),
    ("18 Pro 256 Natural (E-Sim) 🇺🇸", "118 500 ₽", ""),
    ("18 Pro 512 Black (Sim+E-Sim) 🇰🇷", "154 000 ₽", ""),
    ("17 Pro Max 256 Titanium (E-Sim) 🇺🇸", "114 000 ₽", ""),
    ("17 Pro 256 Blue (E-Sim) 🇺🇸", "101 500 ₽", ""),
    ("17 Pro 256 Blue (Sim+E-Sim) 🇰🇷", "108 900 ₽", ""),
    ("17 256 White (Sim+E-Sim) 🇦🇪", "81 500 ₽", ""),
    ("17 256 Black (E-Sim) 🇺🇸", "77 900 ₽", ""),
    ("16 Pro 256 Desert (Sim+E-Sim) 🇯🇵", "94 000 ₽", ""),
    ("16 Pro 128 Natural (E-Sim) 🇺🇸", "82 000 ₽", "Замена платы в СЦ"),
    ("16 128 Teal (Sim+E-Sim) 🇦🇪", "67 500 ₽", ""),
    ("15 Pro 256 Blue (Sim+E-Sim) 🇯🇵", "79 000 ₽", "Актив от 14.09.2025"),
    ("15 128 Black (Sim+E-Sim) 🇮🇳", "58 500 ₽", "Замена АКБ в СЦ"),
    ("MacBook Air 15 M5 16/512 Midnight 🇺🇸", "130 000 ₽", ""),
    ("MacBook Air 13 M5 16/512 Starlight 🇺🇸", "114 000 ₽", ""),
    ("MacBook Air 13 M4 16/256 Silver 🇺🇸", "92 000 ₽", ""),
    ("MacBook Neo 13 A18 Pro 8/512 Silver 🇺🇸", "79 500 ₽", ""),
    ("MacBook Neo 13 A18 Pro 8/256 Citrus 🇺🇸", "63 000 ₽", ""),
    ("iPad Air 11 M3 128 Wi-Fi Space Gray 🇺🇸", "56 000 ₽", ""),
    ("iPad 11 A16 128 Wi-Fi Silver 🇺🇸", "36 500 ₽", ""),
    ("Watch S11 46mm Jet Black 🇺🇸", "41 000 ₽", ""),
    ("Watch SE 3 44mm Midnight 🇺🇸", "26 500 ₽", ""),
    ("Samsung S26 Ultra 12/512 Titanium Black 🇦🇪", "109 000 ₽", ""),
]

for r in rows:
    ws.append(list(r))

wb.save("sample_prices.xlsx")
print("Generated sample_prices.xlsx:", len(rows), "rows")
