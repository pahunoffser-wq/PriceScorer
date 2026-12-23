import openpyxl

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Цены"
ws.append(["Название", "Цена", "Статус"])

rows = [
    ("17 Pro Max 256 Desert Titanium (E-Sim) 🇺🇸", "124 000 ₽", ""),
    ("17 Pro Max 256 Desert Titanium (Sim+E-Sim) 🇰🇷", "131 500 ₽", ""),
    ("17 Pro Max 512 Black Titanium (Sim+E-Sim) 🇰🇷", "149 000 ₽", ""),
    ("17 Pro 256 Natural Titanium (E-Sim) 🇺🇸", "105 500 ₽", ""),
    ("17 Pro 256 Blue Titanium (Sim+E-Sim) 🇰🇷", "112 900 ₽", ""),
    ("17 Pro 128 White Titanium (E-Sim) 🇺🇸", "96 000 ₽", ""),
    ("17 256 White (Sim+E-Sim) 🇦🇪", "81 500 ₽", ""),
    ("17 256 Black (E-Sim) 🇺🇸", "77 900 ₽", ""),
    ("16 Pro Max 256 Desert Titanium (Sim+E-Sim) 🇯🇵", "104 000 ₽", ""),
    ("16 Pro 256 Natural Titanium (Sim+E-Sim) 🇯🇵", "92 500 ₽", ""),
    ("16 Pro 128 Black Titanium (E-Sim) 🇺🇸", "79 000 ₽", "Замена платы в СЦ"),
    ("16 128 Teal (Sim+E-Sim) 🇦🇪", "66 500 ₽", ""),
    ("15 Pro 256 Blue Titanium (Sim+E-Sim) 🇯🇵", "78 000 ₽", "Актив от 14.09.2025"),
    ("15 128 Black (Sim+E-Sim) 🇮🇳", "57 500 ₽", "Замена АКБ в СЦ"),
    ("MacBook Air 15 M4 16/512 Midnight 🇺🇸", "126 000 ₽", ""),
    ("MacBook Air 13 M4 16/512 Starlight 🇺🇸", "112 000 ₽", ""),
    ("MacBook Air 13 M4 16/256 Silver 🇺🇸", "93 000 ₽", ""),
    ("MacBook Air 13 M3 8/256 Space Gray 🇺🇸", "76 500 ₽", ""),
    ("iPad Air 11 M3 128 Wi-Fi Space Gray 🇺🇸", "55 000 ₽", ""),
    ("iPad 11 A16 128 Wi-Fi Silver 🇺🇸", "36 000 ₽", ""),
    ("Watch S11 46mm Jet Black 🇺🇸", "40 500 ₽", ""),
    ("Watch SE 3 44mm Midnight 🇺🇸", "26 000 ₽", ""),
    ("Samsung S25 Ultra 12/512 Titanium Black 🇦🇪", "106 000 ₽", ""),
]

for r in rows:
    ws.append(list(r))

wb.save("sample_prices.xlsx")
print("Updated sample_prices.xlsx:", len(rows), "rows")
