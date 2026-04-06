"""
Анализ Telegram-каналов: медицинская vs социальная модель инвалидности
Запуск: python tg_model_analysis.py
Зависимости: pip install requests beautifulsoup4
"""

import requests
from bs4 import BeautifulSoup
import re
import time
import csv
from datetime import datetime, timedelta

# ─────────────────────────────────────────────
# КАНАЛЫ
# ─────────────────────────────────────────────
CHANNELS = {
    "subbotinasofa":     {"name": "Софья Субботина",   "type": "врождённая"},
    "fotohrum":          {"name": "Олес Назаренко",     "type": "врождённая"},
    "simakhina_vika":    {"name": "Виктория Симакина",  "type": "врождённая"},
    "zlatavarlamovaa":   {"name": "Злата Варламова",    "type": "приобретённая"},
    "Adventure_Ruslaan": {"name": "Руслан Блохин",      "type": "приобретённая"},
    "denzel_antipov":    {"name": "Денис Антипов",      "type": "приобретённая"},
    "sorokaka_1edition": {"name": "Александр Сорокин",  "type": "приобретённая"},
    "alencchka":         {"name": "Алёна",              "type": "приобретённая"},
}

# ─────────────────────────────────────────────
# КЛЮЧЕВЫЕ СЛОВА: МЕДИЦИНСКАЯ МОДЕЛЬ
# ─────────────────────────────────────────────
WORDS_MEDICAL = [
    # Учреждения
    "госпиталь", "госпитале", "госпиталя", "госпитализация",
    "психиатрическая больница", "психиатрическая больнице",
    "психбольница", "психбольнице",
    "интернат", "интерната", "интернате", "интернатах",
    "дом-интернат", "дома-интерната",
    "спецшкола", "спецшколе", "спецшколы", "спецшколах",
    "специальная школа", "специальной школе",
    "государственный орган", "государственном органе",
    "государственный сектор", "государственного сектора",
    # Изоляция / ограничение
    "пространственная изоляция", "пространственной изоляции",
    "изоляция", "изоляции", "изолирован", "изолирована", "изолировали",
    "недееспособность", "недееспособности", "недееспособен", "недееспособна",
    "ограничена дееспособность", "ограниченная дееспособность",
    # Вмешательство
    "вмешательство", "вмешательства", "вмешательстве",
    "принудительное лечение", "принудительной госпитализации",
    "принудительная госпитализация",
    # Инаковость / стигма
    "инаковость", "инаковости",
    "отчуждение", "отчуждения", "отчуждённость",
    "стигматизация", "стигматизации", "стигматизируют", "стигматизирован",
    "стигма", "стигмы",
    "стыд", "стыда", "стыдно", "стыдиться",
    # Неспособность / зависимость
    "неспособность", "неспособности", "неспособен", "неспособна",
    "зависимость", "зависимости", "зависимый", "зависимая",
    "беспомощность", "беспомощности", "беспомощен", "беспомощна",
    "ограниченные возможности",
    "инвалид", "инвалидов", "инвалида", "инвалидности",
]

# ─────────────────────────────────────────────
# КЛЮЧЕВЫЕ СЛОВА: СОЦИАЛЬНАЯ МОДЕЛЬ
# ─────────────────────────────────────────────
WORDS_SOCIAL = [
    # Инклюзия
    "инклюзия", "инклюзии", "инклюзивный", "инклюзивная", "инклюзивное",
    "инклюзивность", "инклюзивного", "инклюзивная среда",
    "включение в общество", "включённость",
    # Идентичность
    "идентичность", "идентичности", "идентификация",
    "самоидентификация", "самоидентичность",
    "я как человек с инвалидностью", "человек с инвалидностью",
    "люди с инвалидностью",
    # Независимость
    "независимость", "независимости", "независимый", "независимая",
    "самостоятельность", "самостоятельности", "самостоятельно",
    "независимая жизнь", "самостоятельная жизнь",
    # Сексуальность
    "сексуальность", "сексуальности",
    "отношения", "партнёр", "любовь", "влюблён", "влюблена",
    "сексуальная жизнь",
    # Общественность / общество
    "общественность", "общественности",
    "общество", "обществу", "общества",
    "социум", "социума", "социальная среда",
    "сообщество", "сообщества", "сообществе",
    # Барьеры
    "барьер", "барьеры", "барьеров", "барьерная среда",
    "доступность", "доступной среды", "доступная среда",
    "недоступность", "безбарьерная среда",
    "пандус", "пандусов", "лифт", "лифты",
    "архитектурные барьеры", "физические барьеры",
    # Толерантность
    "толерантность", "толерантности", "толерантный",
    "принятие", "принять", "принимают",
    "уважение", "уважения", "уважают",
    "равноправие", "равноправия", "равные права",
    # Этика / права
    "этика", "этики", "этичный", "этическое",
    "права", "правах", "право", "права человека",
    "дискриминация", "дискриминации", "дискриминируют",
    "равенство", "равенства",
    "инклюзивное образование", "доступное образование",
]

# ─────────────────────────────────────────────
# ПАРСЕР
# ─────────────────────────────────────────────

_USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.4 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64; rv:125.0) Gecko/20100101 Firefox/125.0",
]

def fetch_posts(channel: str, max_posts: int = 400) -> list:
    posts = []
    url = f"https://t.me/s/{channel}"
    cutoff = datetime.now() - timedelta(days=730)

    before = None
    attempts = 0
    ua_index = 0

    while len(posts) < max_posts and attempts < 50:
        try:
            headers = {"User-Agent": _USER_AGENTS[ua_index % len(_USER_AGENTS)]}
            req_url = url if not before else f"{url}?before={before}"
            r = requests.get(req_url, headers=headers, timeout=15)
            if r.status_code != 200:
                print(f"  [!] HTTP {r.status_code}")
                break

            soup = BeautifulSoup(r.text, "html.parser")
            items = soup.find_all("div", class_="tgme_widget_message")

            if not items:
                if attempts == 0:
                    title = soup.find("title")
                    error_div = soup.find("div", class_="tgme_page_description")
                    print(f"  [!] Постов не найдено на первой странице.")
                    print(f"      Заголовок: {title.get_text(strip=True) if title else '—'}")
                    if error_div:
                        print(f"      Сообщение страницы: {error_div.get_text(strip=True)[:120]}")
                    ua_index += 1
                    if ua_index < len(_USER_AGENTS):
                        print(f"      Пробуем другой User-Agent ({ua_index+1}/{len(_USER_AGENTS)})...")
                        time.sleep(2)
                        continue
                break

            stop = False
            for item in reversed(items):
                time_tag = item.find("time")
                if not time_tag:
                    continue
                try:
                    dt = datetime.fromisoformat(time_tag.get("datetime", "")[:19])
                except Exception:
                    continue
                if dt < cutoff:
                    stop = True
                    continue

                text_div = item.find("div", class_="tgme_widget_message_text")
                text = text_div.get_text(separator=" ") if text_div else ""
                if not text.strip():
                    continue

                posts.append({"date": dt.isoformat(), "text": text})

            if stop:
                break

            first = items[0]
            link = first.find("a", class_="tgme_widget_message_date")
            if link:
                m = re.search(r"/(\d+)$", link.get("href", ""))
                if m:
                    new_before = int(m.group(1))
                    if new_before == before:
                        break
                    before = new_before
                else:
                    break
            else:
                break

            attempts += 1
            time.sleep(1.5)

        except Exception as e:
            print(f"  [!] Ошибка: {e}")
            break

    print(f"  Постов собрано: {len(posts)}")
    return posts

# ─────────────────────────────────────────────
# ПОИСК СЛОВ
# ─────────────────────────────────────────────

def find_words(all_text: str, wordlist: list) -> dict:
    t = all_text.lower()
    found = {}
    for w in wordlist:
        if " " in w:
            count = t.count(w)
        else:
            count = len(re.findall(r"\b" + re.escape(w) + r"\b", t))
        if count > 0:
            found[w] = count
    return found

def top_words(found: dict, n: int = 8) -> str:
    if not found:
        return "—"
    top = sorted(found.items(), key=lambda x: -x[1])[:n]
    return ", ".join(f"{w}({c})" for w, c in top)

# ─────────────────────────────────────────────
# АНАЛИЗ ОДНОГО КАНАЛА
# ─────────────────────────────────────────────

def analyze_channel(name: str, ch_type: str, posts: list) -> dict:
    all_text = " ".join(p["text"] for p in posts)
    wc = max(len(all_text.split()), 1)

    med = find_words(all_text, WORDS_MEDICAL)
    soc = find_words(all_text, WORDS_SOCIAL)

    med_total = sum(med.values())
    soc_total = sum(soc.values())

    # Индекс: > 0 → социальная модель, < 0 → медицинская модель
    score = (soc_total - med_total) / wc * 1000

    return {
        "name": name,
        "type": ch_type,
        "post_count": len(posts),
        "score": round(score, 3),
        "med_total": med_total,
        "soc_total": soc_total,
        "med": med,
        "soc": soc,
    }

# ─────────────────────────────────────────────
# ВЫВОД
# ─────────────────────────────────────────────

def print_result(r: dict):
    print(f"\n{'─'*70}")
    if r["score"] > 0:
        verdict = "▲ СОЦИАЛЬНАЯ модель"
    elif r["score"] < 0:
        verdict = "▼ МЕДИЦИНСКАЯ модель"
    else:
        verdict = "= НЕЙТРАЛЬНО"
    print(f"  {r['name'].upper()}  |  {r['type']}  |  постов: {r['post_count']}  |  индекс: {r['score']:+.3f}  |  {verdict}")
    print(f"{'─'*70}")
    print(f"  Медицинская модель ({r['med_total']} вхождений):")
    print(f"    {top_words(r['med'])}")
    print(f"  Социальная модель ({r['soc_total']} вхождений):")
    print(f"    {top_words(r['soc'])}")

# ─────────────────────────────────────────────
# СОХРАНЕНИЕ В CSV
# ─────────────────────────────────────────────

def save_csv(results: list, path: str = "results_model.csv"):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow([
            "Имя", "Тип", "Постов", "Индекс",
            "Медицинская (всего)", "Топ мед. слов",
            "Социальная (всего)", "Топ соц. слов",
            "Вердикт",
        ])
        for r in results:
            if r["score"] > 0:
                verdict = "социальная"
            elif r["score"] < 0:
                verdict = "медицинская"
            else:
                verdict = "нейтрально"
            writer.writerow([
                r["name"],
                r["type"],
                r["post_count"],
                f"{r['score']:+.3f}",
                r["med_total"],
                top_words(r["med"]),
                r["soc_total"],
                top_words(r["soc"]),
                verdict,
            ])
    print(f"\nСохранено: {path}")

# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────

def main():
    results = []

    for slug, meta in CHANNELS.items():
        print(f"\n▶ {meta['name']} (@{slug}) [{meta['type']}]")
        posts = fetch_posts(slug)
        if not posts:
            print("  Пропускаем — нет данных.")
            continue
        r = analyze_channel(meta["name"], meta["type"], posts)
        results.append(r)

    if not results:
        print("Нет данных.")
        return

    print("\n\n" + "="*70)
    print("  РЕЗУЛЬТАТЫ: МЕДИЦИНСКАЯ vs СОЦИАЛЬНАЯ МОДЕЛЬ ИНВАЛИДНОСТИ")
    print("="*70)

    for r in results:
        print_result(r)

    # Итог по группам
    born     = [r for r in results if r["type"] == "врождённая"]
    acquired = [r for r in results if r["type"] == "приобретённая"]

    avg_born = sum(r["score"] for r in born) / max(len(born), 1)
    avg_acq  = sum(r["score"] for r in acquired) / max(len(acquired), 1)

    print(f"\n\n{'='*70}")
    print("  ИТОГ ПО ГРУППАМ")
    print(f"{'='*70}")
    print(f"\n  Средний индекс врождённых:    {avg_born:+.3f}  "
          f"({'социальная' if avg_born > 0 else 'медицинская'} модель)")
    print(f"  Средний индекс приобретённых: {avg_acq:+.3f}  "
          f"({'социальная' if avg_acq > 0 else 'медицинская'} модель)")

    med_born     = sum(r["med_total"] for r in born)
    soc_born     = sum(r["soc_total"] for r in born)
    med_acquired = sum(r["med_total"] for r in acquired)
    soc_acquired = sum(r["soc_total"] for r in acquired)

    print(f"\n  Врождённая:    мед={med_born}  соц={soc_born}")
    print(f"  Приобретённая: мед={med_acquired}  соц={soc_acquired}")

    save_csv(results)


if __name__ == "__main__":
    main()
