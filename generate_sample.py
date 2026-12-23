import openpyxl

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Цены"
ws.append(["Название", "Цена", "Статус"])

rows = [
    ("18 Pro Max 256 Burgundy (E-Sim) 🇺🇸", "132 000 ₽", ""),
    ("18 Pro Max 256 Glacier (Sim+E-Sim) 🇰🇷", "139 500 ₽", ""),
    ("18 Pro Max 512 Black (Sim+E-Sim) 🇰🇷", "158 000 ₽", ""),
    ("18 Pro 256 Silver (E-Sim) 🇺🇸", "118 500 ₽", ""),
    ("18 Pro 256 Burgundy (Sim+E-Sim) 🇰🇷", "125 900 ₽", ""),
    ("18 Pro 256 Glacier (E-Sim) 🇺🇸", "119 900 ₽", ""),
    ("17 Pro Max 256 Cosmic Orange (Sim+E-Sim) 🇯🇵", "114 000 ₽", ""),
    ("17 Pro 256 Deep Blue (E-Sim) 🇺🇸", "101 500 ₽", ""),
    ("17 Pro 256 Silver (E-Sim) 🇺🇸", "102 900 ₽", ""),
    ("17 Pro 256 Cosmic Orange (E-Sim) 🇺🇸", "85 000 ₽", "Замена платы в СЦ"),
    ("17 256 Sage (Sim+E-Sim) 🇦🇪", "81 500 ₽", ""),
    ("17 256 Mist Blue (E-Sim) 🇺🇸", "77 900 ₽", ""),
    ("17 256 Black (Sim+E-Sim) 🇦🇪", "80 900 ₽", ""),
    ("16 Pro 256 Desert Titanium (Sim+E-Sim) 🇯🇵", "92 500 ₽", ""),
    ("16 128 Teal (Sim+E-Sim) 🇮🇳", "59 500 ₽", "Замена АКБ в СЦ"),
    ("MacBook Air 15 M5 16/512 Midnight 🇺🇸", "130 000 ₽", ""),
    ("MacBook Air 13 M5 16/512 Starlight 🇺🇸", "114 000 ₽", ""),
    ("MacBook Air 13 M4 16/256 Silver 🇺🇸", "92 000 ₽", ""),
    ("MacBook Air 13 M4 8/256 Space Gray 🇺🇸", "78 500 ₽", ""),
    ("iPad Air 11 M3 128 Wi-Fi Space Gray 🇺🇸", "56 000 ₽", ""),
    ("iPad 11 A16 128 Wi-Fi Silver 🇺🇸", "36 500 ₽", ""),
    ("Watch S11 46mm Jet Black 🇺🇸", "41 000 ₽", ""),
    ("Watch SE 3 44mm Midnight 🇺🇸", "26 500 ₽", ""),
    ("Samsung S26 Ultra 12/512 Titanium Black 🇦🇪", "109 000 ₽", ""),
]

for r in rows:
    ws.append(list(r))

wb.save("sample_prices.xlsx")
print("Updated sample_prices.xlsx:", len(rows), "rows")
