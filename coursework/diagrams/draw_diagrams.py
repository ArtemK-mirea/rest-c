from PIL import Image, ImageDraw, ImageFont
from pathlib import Path

OUT = Path(__file__).parent
FONT = ImageFont.truetype(r"C:\Windows\Fonts\times.ttf", 28)
SMALL = ImageFont.truetype(r"C:\Windows\Fonts\times.ttf", 22)


def box(d, x, y, w, h, text, rounded=False, dashed=False):
    if rounded:
        d.rounded_rectangle([x, y, x + w, y + h], radius=18, fill="white", outline="black", width=3)
    elif dashed:
        step = 16
        for xx in range(x, x + w, step * 2):
            d.line([xx, y, min(xx + step, x + w), y], fill="black", width=3)
            d.line([xx, y + h, min(xx + step, x + w), y + h], fill="black", width=3)
        for yy in range(y, y + h, step * 2):
            d.line([x, yy, x, min(yy + step, y + h)], fill="black", width=3)
            d.line([x + w, yy, x + w, min(yy + step, y + h)], fill="black", width=3)
    else:
        d.rectangle([x, y, x + w, y + h], fill="white", outline="black", width=3)
    bb = d.multiline_textbbox((0, 0), text, font=FONT, align="center", spacing=4)
    d.multiline_text((x + (w - (bb[2] - bb[0])) / 2, y + (h - (bb[3] - bb[1])) / 2 - 2),
                     text, font=FONT, fill="black", align="center", spacing=4)


def arrow(d, x1, y1, x2, y2, label=None):
    d.line([x1, y1, x2, y2], fill="black", width=3)
    if x1 == x2:
        d.polygon([(x2, y2), (x2 - 11, y2 - 18), (x2 + 11, y2 - 18)], fill="black")
    else:
        d.polygon([(x2, y2), (x2 - 18, y2 - 11), (x2 - 18, y2 + 11)], fill="black")
    if label:
        d.text((x1 + 16, (y1 + y2) / 2 - 14), label, font=SMALL, fill="black")


def fig_project():
    img = Image.new("RGB", (1800, 1100), "white")
    d = ImageDraw.Draw(img)
    d.text((600, 25), "Структура REST-проекта", font=FONT, fill="black")
    box(d, 520, 95, 760, 86, "Клиент: frontend/index.html, curl")
    box(d, 520, 245, 760, 86, "main.cpp + httplib::Server")
    box(d, 70, 420, 330, 100, "routes/auth.hpp\nавторизация, RBAC")
    box(d, 450, 420, 330, 100, "routes/public.hpp\nсчётчики, история")
    box(d, 830, 420, 330, 100, "modules/example\nstats.hpp")
    box(d, 1210, 420, 420, 100, "modules/individual\ntask.hpp")
    box(d, 1210, 650, 420, 90, "variant_mine.hpp\nмодуль варианта")
    box(d, 700, 650, 380, 90, "database.hpp\nSQLite + db_lock")
    box(d, 360, 650, 300, 90, "json.hpp")
    box(d, 70, 650, 250, 90, "crypto.hpp")
    box(d, 700, 850, 380, 80, "SQLite")
    arrow(d, 900, 181, 900, 245)
    arrow(d, 600, 331, 235, 420)
    arrow(d, 750, 331, 615, 420)
    arrow(d, 1000, 331, 995, 420)
    arrow(d, 1200, 331, 1420, 420)
    arrow(d, 1420, 520, 1420, 650)
    arrow(d, 890, 740, 890, 850)
    img.save(OUT / "fig1_project.png")


def fig_module():
    img = Image.new("RGB", (1500, 1150), "white")
    d = ImageDraw.Draw(img)
    d.text((420, 25), "Обработка запроса модулем", font=FONT, fill="black")
    box(d, 460, 100, 580, 90, "POST /works/calc-individual")
    box(d, 460, 245, 580, 90, "Auth::auth()")
    box(d, 460, 390, 580, 90, "TaskVariant::parse(body)")
    box(d, 460, 535, 580, 90, "TaskVariant::validate(in)")
    box(d, 460, 745, 580, 90, "TaskVariant::calculate(in)")
    box(d, 460, 905, 580, 90, "TaskVariant::to_json(out)")
    box(d, 1120, 535, 300, 90, "HTTP 400\n{\"error\": ...}")
    box(d, 460, 1055, 580, 70, "HTTP 200 + JSON")
    arrow(d, 750, 190, 750, 245)
    arrow(d, 750, 335, 750, 390)
    arrow(d, 750, 480, 750, 535)
    arrow(d, 750, 625, 750, 745, "нет ошибок")
    arrow(d, 1040, 580, 1120, 580, "ошибка")
    arrow(d, 750, 835, 750, 905)
    arrow(d, 750, 995, 750, 1055)
    img.save(OUT / "fig2_module.png")


def fig_calc():
    img = Image.new("RGB", (1500, 1150), "white")
    d = ImageDraw.Draw(img)
    d.text((520, 25), "Шаги функции calculate()", font=FONT, fill="black")
    steps = [
        "Суммы затрат за два периода",
        "Доли и динамика по статьям",
        "Сводка по пяти группам",
        "ABC-сортировка и накопленная доля",
        "Затраты на рубль и себестоимость",
        "Факторные влияния",
        "Output",
    ]
    y = 95
    for i, text in enumerate(steps):
        h = 76
        box(d, 420, y, 660, h, text)
        if i < len(steps) - 1:
            arrow(d, 750, y + h, 750, y + 120)
        y += 140
    img.save(OUT / "fig3_calc.png")


fig_project()
fig_module()
fig_calc()
print("done")
