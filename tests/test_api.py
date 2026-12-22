import json
import urllib.error
import urllib.request

BASE = "http://localhost:8080"


def request(path, data=None, token=None, method=None):
    headers = {"Content-Type": "application/json"}
    if token:
        headers["Authorization"] = "Bearer " + token
    body = json.dumps(data, ensure_ascii=False).encode("utf-8") if data is not None else None
    req = urllib.request.Request(
        BASE + path, data=body, headers=headers,
        method=method or ("POST" if data is not None else "GET"),
    )
    try:
        with urllib.request.urlopen(req) as resp:
            raw = resp.read().decode("utf-8")
            return resp.status, json.loads(raw) if raw else {}
    except urllib.error.HTTPError as exc:
        raw = exc.read().decode("utf-8")
        return exc.code, json.loads(raw) if raw else {}


def payload(items=None):
    if items is None:
        items = [
            ("M01", "Сырье и материалы", "material", 18500, 20300),
            ("M02", "Покупные комплектующие", "material", 12300, 13800),
            ("M03", "Топливо и энергия", "material", 4200, 5100),
            ("L01", "Заработная плата основного персонала", "labor", 15600, 17100),
            ("S01", "Страховые взносы основного персонала", "social", 4680, 5130),
            ("L02", "Заработная плата АУП", "labor", 7200, 7600),
            ("S02", "Страховые взносы АУП", "social", 2160, 2280),
            ("D01", "Амортизация оборудования", "depreciation", 5400, 5900),
            ("D02", "Амортизация зданий", "depreciation", 2100, 2100),
            ("O01", "Аренда производственных помещений", "other", 3600, 3600),
            ("O02", "Ремонт и обслуживание", "other", 2800, 3300),
            ("O03", "Транспортные расходы", "other", 1900, 2400),
            ("O04", "Прочие расходы", "other", 1700, 1900),
        ]
    return {
        "enterprise": "ООО «Северный машиностроительный завод»",
        "base_year": 2024,
        "current_year": 2025,
        "base_revenue": 105000,
        "current_revenue": 112000,
        "base_output": 12000,
        "current_output": 12600,
        "items": [
            {"code": c, "name": n, "group": g, "base": b, "current": cur}
            for c, n, g, b, cur in items
        ],
    }


def main():
    passed = 0
    checks = []

    def check(name, condition, detail=""):
        nonlocal passed
        if not condition:
            raise AssertionError(f"{name}: {detail}")
        passed += 1
        checks.append(name)

    status, health = request("/health")
    check("health", status == 200 and health.get("status") == "ok", health)

    status, login = request("/api/v1.1/auth/login", {"username": "user1", "password": "user1"})
    check("login", status == 200 and "token" in login, login)
    token = login["token"]

    status, result = request("/api/v1.1/works/calc-individual", payload(), token)
    check("success status", status == 200, result)
    check("base total", result.get("base_total") == 82140, result.get("base_total"))
    check("current total", result.get("current_total") == 90510, result.get("current_total"))
    check("growth", abs(result.get("growth_total_percent", 0) - 10.1899) < 1e-4)
    m01 = result["items"][0]
    check("M01 shares", abs(m01["share_base"] - 22.5225) < 1e-4 and abs(m01["share_current"] - 22.4285) < 1e-4)
    material = result["groups"][0]
    check("material group", material["base"] == 35000 and material["current"] == 39200)
    classes = [a["class"] for a in result["abc"]]
    check("ABC counts", (classes.count("A"), classes.count("B"), classes.count("C")) == (6, 4, 3), classes)
    cost = result["cost_per_revenue"]
    check("cost per revenue", abs(cost["base"] - 0.7823) < 1e-4 and abs(cost["current"] - 0.8081) < 1e-4)
    check("cost impacts", abs(cost["cost_impact"] - 0.0797) < 1e-4 and abs(cost["revenue_impact"] + 0.0539) < 1e-4)
    unit = result["unit_cost"]
    check("unit cost", abs(unit["base"] - 6.845) < 1e-4 and abs(unit["current"] - 7.1833) < 1e-4)
    check("unit impacts", unit["output_impact"] == 4107 and unit["unit_impact"] == 4263)

    status, body = request("/api/v1.1/works/calc-individual", {}, token)
    check("empty body", status == 400 and "enterprise" in body.get("error", ""), body)

    bad_group = payload([("A", "A", "bad", 10, 10)])
    status, body = request("/api/v1.1/works/calc-individual", bad_group, token)
    check("bad group", status == 400 and "unknown group" in body.get("error", ""), body)

    negative = payload([("A", "A", "other", -1, 10)])
    status, body = request("/api/v1.1/works/calc-individual", negative, token)
    check("negative", status == 400 and ">= 0" in body.get("error", ""), body)

    duplicate = payload([("A", "A", "other", 10, 10), ("A", "B", "other", 10, 10)])
    status, body = request("/api/v1.1/works/calc-individual", duplicate, token)
    check("duplicate", status == 400 and "duplicate" in body.get("error", ""), body)

    zero_revenue = payload([("A", "A", "other", 10, 10)])
    zero_revenue["base_revenue"] = 0
    status, body = request("/api/v1.1/works/calc-individual", zero_revenue, token)
    check("zero revenue", status == 400 and "revenue" in body.get("error", ""), body)

    zero_base = payload([("A", "A", "other", 0, 80), ("B", "B", "other", 100, 100)])
    status, body = request("/api/v1.1/works/calc-individual", zero_base, token)
    check("zero base growth", status == 200 and body["items"][0]["growth_percent"] is None, body)

    status, body = request("/api/v1.1/works/calc-individual", payload(), None)
    check("no token", status == 401, body)

    status, body = request("/api/v1.1/works/calc-individual", payload(), "bad-token")
    check("bad token", status == 401, body)

    status, history = request("/api/v1.1/works/history-individual?limit=5", token=token)
    check("history", status == 200 and isinstance(history, list) and len(history) >= 1, history)

    print(f"Пройдено проверок: {passed}")
    for name in checks:
        print("  OK", name)


if __name__ == "__main__":
    main()
