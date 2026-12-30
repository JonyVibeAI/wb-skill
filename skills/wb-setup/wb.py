#!/usr/bin/env python3
"""wb.py: маленький инструмент скиллов wb-skill для продавцов Wildberries.

Работает только на стандартной библиотеке Python 3.9+. Ходит в официальный WB API
(feedbacks-api, content-api, discounts-prices-api, returns-api) с ключом продавца,
который лежит в ~/.config/wb-skill/ с правами 600 и никогда не печатается.

Ничего не отправляет покупателям без явной команды `send ... --approve`, которую скилл
вызывает только после «да» продавца на конкретную пачку ответов.

Запусти `python3 -I wb.py --help`, чтобы увидеть все команды.
"""

import argparse
import base64
import csv
import datetime as dt
import json
import os
import re
import shutil
import stat
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from collections import Counter, OrderedDict

HOME = os.path.expanduser("~")
CONF = os.path.join(HOME, ".config", "wb-skill")
RUNS = os.path.join(CONF, "runs")
DIGESTS = os.path.join(CONF, "digest")
SETTINGS = os.path.join(CONF, "settings.json")
FACTS = os.path.join(CONF, "facts.md")
SENT_LOG = os.path.join(CONF, "sent.jsonl")
PRICES = os.path.join(CONF, "prices.csv")
TOKEN_FILES = {"main": os.path.join(CONF, "token"), "read": os.path.join(CONF, "token_read")}

FEEDBACKS = "https://feedbacks-api.wildberries.ru"
CONTENT = "https://content-api.wildberries.ru"
PRICES_API = "https://discounts-prices-api.wildberries.ru"
RETURNS = "https://returns-api.wildberries.ru"

# Пауза между запросами к одной категории (по документации WB для персонального токена):
# Вопросы и отзывы: 3 запроса/с (333 мс); Контент: 100/мин; Цены и скидки: 10 за 6 с (600 мс);
# Возвраты покупателями: 20/мин (3 с).
PAUSE = {FEEDBACKS: 0.4, CONTENT: 0.7, PRICES_API: 0.7, RETURNS: 3.1}
_last_call = {}

CRON_MARK = "# wb-skill-digest"


# ---------------------------------------------------------------- файлы и настройки

def ensure_dirs():
    for d in (CONF, RUNS, DIGESTS):
        os.makedirs(d, exist_ok=True)
        try:
            os.chmod(d, 0o700)
        except OSError:
            pass


def load_json(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def save_json(path, data, private=False):
    ensure_dirs()
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    if private:
        os.chmod(tmp, 0o600)
    os.replace(tmp, path)


def settings():
    return load_json(SETTINGS, {})


def die(msg, code=1):
    print(msg, file=sys.stderr)
    sys.exit(code)


# ---------------------------------------------------------------- ключ

def _jwt_payload(token):
    parts = token.split(".")
    if len(parts) != 3:
        return None
    seg = parts[1] + "=" * (-len(parts[1]) % 4)
    try:
        return json.loads(base64.urlsafe_b64decode(seg.encode()).decode("utf-8"))
    except (ValueError, UnicodeDecodeError):
        return None


def _read_clipboard():
    cmds = []
    if sys.platform == "darwin":
        cmds = [["pbpaste"]]
    elif os.name == "nt":
        cmds = [["powershell", "-NoProfile", "-Command", "Get-Clipboard"]]
    else:
        cmds = [["wl-paste", "-n"], ["xclip", "-selection", "clipboard", "-o"], ["xsel", "-b", "-o"]]
    for c in cmds:
        if shutil.which(c[0]):
            try:
                return subprocess.run(c, capture_output=True, text=True, timeout=10).stdout
            except (OSError, subprocess.SubprocessError):
                continue
    die("Не смог прочитать буфер обмена. Сохрани ключ в Терминале: python3 -I wb.py key set")


def _clear_clipboard():
    try:
        if sys.platform == "darwin":
            subprocess.run(["pbcopy"], input="", text=True, timeout=10)
        elif os.name == "nt":
            subprocess.run(["powershell", "-NoProfile", "-Command", "Set-Clipboard -Value ' '"], timeout=10)
        elif shutil.which("wl-copy"):
            subprocess.run(["wl-copy", "--clear"], timeout=10)
        elif shutil.which("xclip"):
            subprocess.run(["xclip", "-selection", "clipboard"], input="", text=True, timeout=10)
    except (OSError, subprocess.SubprocessError):
        pass


def token(slot="main", required=True):
    path = TOKEN_FILES[slot]
    if not os.path.exists(path):
        if required:
            die("Ключа WB нет. Скажи Claude «настрой меня», он поможет его получить и сохранить.")
        return None
    mode = stat.S_IMODE(os.stat(path).st_mode)
    if mode & 0o077:
        os.chmod(path, 0o600)
    with open(path, encoding="utf-8") as f:
        return f.read().strip()


def token_for(host):
    """Отзывы и вопросы идут с основным ключом; остальное с ключом на чтение, если он есть."""
    if host == FEEDBACKS:
        return token("main")
    return token("read", required=False) or token("main")


def expiry_text(tok):
    p = _jwt_payload(tok) or {}
    exp = p.get("exp")
    if not exp:
        return "срок действия не виден, WB выдаёт ключи на 180 дней"
    d = dt.datetime.fromtimestamp(int(exp))
    left = (d - dt.datetime.now()).days
    return "действует до %s (осталось %d дн.)" % (d.strftime("%d.%m.%Y"), left)


def cmd_key(a):
    ensure_dirs()
    slot = a.slot
    path = TOKEN_FILES[slot]
    if a.action == "set":
        if a.from_clipboard:
            raw = _read_clipboard()
        elif a.stdin or not sys.stdin.isatty():
            raw = sys.stdin.read()
        else:
            import getpass
            raw = getpass.getpass("Вставь ключ WB (его не видно) и нажми Enter: ")
        tok = "".join((raw or "").split())
        if tok.lower().startswith("bearer"):
            tok = tok[6:]
        if len(tok) < 40 or _jwt_payload(tok) is None:
            die("Это не похоже на ключ WB API (должна быть длинная строка из трёх частей через точку). "
                "Скопируй ключ ещё раз кнопкой «Скопировать и закрыть» и повтори.")
        fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "w") as f:
            f.write(tok)
        os.chmod(path, 0o600)
        if a.from_clipboard:
            _clear_clipboard()
        print("Ключ сохранён в %s (права 600), %s." % (path.replace(HOME, "~"), expiry_text(tok)))
        if a.from_clipboard:
            print("Буфер обмена очищен.")
        return
    if a.action == "forget":
        for p in (TOKEN_FILES.values() if slot == "all" else [path]):
            if os.path.exists(p):
                os.remove(p)
                print("Удалён %s" % p.replace(HOME, "~"))
        print("Сам ключ в кабинете WB продолжит работать: удали его там в «Интеграции по API», если он больше не нужен.")
        return
    if a.action == "check":
        main = token("main")
        print("Основной ключ: %s" % expiry_text(main))
        res = OrderedDict()
        res["Вопросы и отзывы"] = probe(FEEDBACKS, "GET", "/api/v1/feedbacks/count-unanswered", tok=main)
        rd = token("read", required=False)
        if rd:
            print("Ключ на чтение: %s" % expiry_text(rd))
        t2 = rd or main
        res["Контент"] = probe(CONTENT, "POST", "/content/v2/get/cards/list",
                               body={"settings": {"cursor": {"limit": 1}, "filter": {"withPhoto": -1}}}, tok=t2)
        res["Цены и скидки"] = probe(PRICES_API, "GET", "/api/v2/list/goods/filter", query={"limit": 1, "offset": 0}, tok=t2)
        res["Возвраты покупателями"] = probe(RETURNS, "GET", "/api/v1/claims", query={"is_archive": "false", "limit": 1}, tok=t2)
        for k, v in res.items():
            print("  %-22s %s" % (k, v))
        print("Обязательна только первая строка. Остальные нужны для карточки, своих цен и возвратов.")


def probe(host, method, path, body=None, query=None, tok=None):
    try:
        api(host, method, path, body=body, query=query, tok=tok, retries=0)
        return "работает"
    except ApiError as e:
        if e.status in (401, 403):
            return "нет доступа (%s)" % e.status
        return "ошибка %s" % e.status


# ---------------------------------------------------------------- HTTP

class ApiError(Exception):
    def __init__(self, status, text):
        Exception.__init__(self, "HTTP %s: %s" % (status, text[:300]))
        self.status = status
        self.text = text


def api(host, method, path, body=None, query=None, tok=None, retries=3):
    tok = tok or token_for(host)
    url = host + path
    if query:
        url += "?" + urllib.parse.urlencode(query)
    data = json.dumps(body).encode("utf-8") if body is not None else None
    for attempt in range(retries + 1):
        wait = PAUSE.get(host, 0.5) - (time.time() - _last_call.get(host, 0))
        if wait > 0:
            time.sleep(wait)
        req = urllib.request.Request(url, data=data, method=method)
        req.add_header("Authorization", tok)
        req.add_header("Accept", "application/json")
        req.add_header("User-Agent", "wb-skill/1.0")
        if data is not None:
            req.add_header("Content-Type", "application/json")
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                _last_call[host] = time.time()
                raw = r.read().decode("utf-8", "replace")
                return json.loads(raw) if raw.strip() else {}
        except urllib.error.HTTPError as e:
            _last_call[host] = time.time()
            text = e.read().decode("utf-8", "replace")
            if e.code == 429 and attempt < retries:
                try:
                    pause = float(e.headers.get("X-Ratelimit-Retry") or 2)
                except ValueError:
                    pause = 2
                time.sleep(min(max(pause, 1), 60))
                continue
            raise ApiError(e.code, text)
        except urllib.error.URLError as e:
            if attempt < retries:
                time.sleep(2)
                continue
            raise ApiError(0, str(e.reason))


def explain(e):
    if e.status == 401:
        return "WB не принял ключ (401): он истёк или удалён. Создай новый и скажи Claude «обнови ключ»."
    if e.status == 403:
        return "У ключа нет нужной категории или права на запись (403). Проверь категории в «Интеграции по API»."
    if e.status == 429:
        return "WB просит подождать (429). Попробуй через минуту."
    return "Ошибка WB API: %s" % e


# ---------------------------------------------------------------- причины негатива

REASONS = OrderedDict([
    ("брак", ["брак", "дефект", "сломал", "слома", "не работа", "перестал", "порван", "порвал", "дыр", "трещин",
              "отклеи", "оторва", "разошл", "расползл", "шов ", "швы", "царап", "скол", "протек", "подтек", "течёт", "течет", "вмятин",
              "не включа", "не заряжа", "развалил", "лопнул", "треснул"]),
    ("размер", ["размер", "маломер", "большемер", "мала ", "мал,", "мал.", "велик", "тесн", "жмёт", "жмет",
                "не налез", "не подош", "короткий", "короткие", "длинный", "длинные", "узк", "широк", "сетк"]),
    ("доставка и упаковка", ["доставк", "курьер", "пвз", "пункт выдачи", "упаковк", "коробк", "помят", "смят",
                             "раздавл", "мятой", "мятая", "мятую", "вскрыт", "долго ехал", "долго шл", "задерж", "привезли", "пришло мят",
                             "пришёл мят", "пришел мят", "пакет порван"]),
    ("не как на фото или в описании", ["не соответств", "на фото", "на картинке", "не как на", "отличает",
                                       "цвет не", "другой цвет", "другого цвета", "описани", "заявлен", "не тот",
                                       "не та ", "не то ", "обман", "ожидал"]),
    ("качество и материал", ["качеств", "тонк", "дешёв", "дешев", "ткань", "материал", "пластик", "запах",
                             "воня", "пахнет", "катышк", "линя", "полинял", "облез", "кривой", "криво", "хлипк",
                             "одноразов", "китайск"]),
    ("комплектация и пересорт", ["не хватает", "нет в комплекте", "комплект", "пересорт", "прислали не",
                                 "положили не", "пустая", "пустой", "без инструкц", "не доложил"]),
    ("цена", ["дорог", "переплат", "не стоит сво", "цена не", "за такие деньги"]),
])


def review_text(r):
    parts = [r.get("text") or "", r.get("pros") or "", r.get("cons") or ""]
    return " ".join(p for p in parts if p).strip()


def stars_of(r):
    for k in ("productValuation", "stars", "rating"):
        if r.get(k) is not None:
            try:
                return int(r[k])
            except (TypeError, ValueError):
                pass
    return None


def classify(r):
    t = " " + review_text(r).lower().replace("ё", "е") + " "
    found = []
    for reason, keys in REASONS.items():
        for k in keys:
            if k.replace("ё", "е") in t:
                found.append(reason)
                break
    ms = (r.get("matchingSize") or "").lower()
    if ms in ("smaller", "bigger") and "размер" not in found:
        found.append("размер")
    if not found:
        found.append("без текста" if not review_text(r) else "другое")
    return found


def load_reviews(path):
    data = load_json(path, None)
    if data is None:
        die("Не прочитал %s" % path)
    if isinstance(data, dict):
        data = data.get("feedbacks") or data.get("items") or data.get("reviews") or \
            (data.get("data") or {}).get("feedbacks") or []
    return data


def cmd_reasons(a):
    files = a.file if isinstance(a.file, list) else [a.file]
    revs = []
    for path in files:
        revs.extend(load_reviews(path))
    if a.max_stars:
        revs = [r for r in revs if (stars_of(r) or 0) <= a.max_stars]
    total = len(revs)
    if not total:
        print("Нет отзывов для разбора (после фильтра по оценке).")
        return
    cnt = Counter()
    quotes = {}
    for r in revs:
        for reason in classify(r):
            cnt[reason] += 1
            t = review_text(r)
            if t and len(quotes.setdefault(reason, [])) < a.quotes:
                quotes[reason].append((stars_of(r), t[:160].replace("\n", " ")))
    print("Разобрано отзывов: %d%s" % (total, " (оценка %d и ниже)" % a.max_stars if a.max_stars else ""))
    print("Причины (один отзыв может попасть в две):")
    for reason, n in cnt.most_common():
        bar = "█" * max(1, round(20 * n / total))
        print("  %-32s %3d  %3d%%  %s" % (reason, n, round(100 * n / total), bar))
    print()
    for reason, n in cnt.most_common():
        if quotes.get(reason):
            print("[%s]" % reason)
            for s, q in quotes[reason]:
                print("  %s «%s»" % (("%d★" % s) if s else "", q))
    print("\nЭто черновая разметка по словам. Claude перечитывает «другое» и спорные отзывы сам.")


# ---------------------------------------------------------------- отзывы и вопросы

def _ts(days):
    return int(time.time() - days * 86400)


def fetch_feedbacks(answered, days=None, nm=None, take=500, limit=None):
    out, skip = [], 0
    while True:
        q = {"isAnswered": "true" if answered else "false", "take": take, "skip": skip, "order": "dateDesc"}
        if nm:
            q["nmId"] = nm
        if days:
            q["dateFrom"] = _ts(days)
            q["dateTo"] = int(time.time())
        r = api(FEEDBACKS, "GET", "/api/v1/feedbacks", query=q)
        chunk = ((r.get("data") or {}).get("feedbacks")) or []
        out.extend(chunk)
        if len(chunk) < take or (limit and len(out) >= limit) or skip + take >= 199990:
            break
        skip += take
    return out[:limit] if limit else out


def fetch_questions(answered, days=None, nm=None, take=500, limit=None):
    out, skip = [], 0
    while True:
        q = {"isAnswered": "true" if answered else "false", "take": take, "skip": skip, "order": "dateDesc"}
        if nm:
            q["nmId"] = nm
        if days:
            q["dateFrom"] = _ts(days)
            q["dateTo"] = int(time.time())
        r = api(FEEDBACKS, "GET", "/api/v1/questions", query=q)
        chunk = ((r.get("data") or {}).get("questions")) or []
        out.extend(chunk)
        if len(chunk) < take or (limit and len(out) >= limit) or skip + take >= 10000:
            break
        skip += take
    return out[:limit] if limit else out


def short_fb(f):
    p = f.get("productDetails") or {}
    return OrderedDict([
        ("id", f.get("id")),
        ("stars", f.get("productValuation")),
        ("date", (f.get("createdDate") or "")[:10]),
        ("nmId", p.get("nmId")),
        ("product", p.get("productName")),
        ("article", p.get("supplierArticle")),
        ("size", p.get("size")),
        ("color", f.get("color")),
        ("buyer", f.get("userName")),
        ("text", f.get("text") or ""),
        ("pros", f.get("pros") or ""),
        ("cons", f.get("cons") or ""),
        ("matchingSize", f.get("matchingSize") or ""),
        ("orderStatus", f.get("orderStatus") or ""),
        ("tags", f.get("bables") or []),
        ("photos", len(f.get("photoLinks") or [])),
        ("video", bool(f.get("video"))),
        ("canReturn", bool(f.get("isAbleReturnProductOrders"))),
        ("answer", (f.get("answer") or {}).get("text") if f.get("answer") else None),
        ("reasons", classify(f)),
    ])


def short_q(q):
    p = q.get("productDetails") or {}
    return OrderedDict([
        ("id", q.get("id")),
        ("date", (q.get("createdDate") or "")[:10]),
        ("nmId", p.get("nmId")),
        ("product", p.get("productName")),
        ("article", p.get("supplierArticle")),
        ("text", q.get("text") or ""),
        ("answer", (q.get("answer") or {}).get("text") if q.get("answer") else None),
    ])


def cmd_fetch(a):
    try:
        if a.what == "feedbacks":
            raw = fetch_feedbacks(a.answered, a.days, a.nm, limit=a.limit)
            items = [short_fb(f) for f in raw]
            if a.max_stars:
                items = [i for i in items if (i["stars"] or 0) <= a.max_stars]
        else:
            raw = fetch_questions(a.answered, a.days, a.nm, limit=a.limit)
            items = [short_q(q) for q in raw]
    except ApiError as e:
        die(explain(e))
    out = a.out or os.path.join(RUNS, "%s.json" % a.what)
    save_json(out, {"fetched": dt.datetime.now().isoformat(timespec="seconds"), "answered": a.answered,
                    "items": items}, private=True)
    label = "отзывов" if a.what == "feedbacks" else "вопросов"
    print("%s %s: %d → %s" % ("Отвеченных" if a.answered else "Без ответа", label, len(items), out.replace(HOME, "~")))
    for n, i in enumerate(items[: a.show], 1):
        if a.what == "feedbacks":
            body = " | ".join(x for x in (i["text"], ("+ " + i["pros"]) if i["pros"] else "",
                                          ("- " + i["cons"]) if i["cons"] else "") if x)
            print("%3d. %s★ %s [%s] %s%s" % (n, i["stars"], (i["product"] or "")[:40], ", ".join(i["reasons"]),
                                            body[:200].replace("\n", " ") or "(без текста)",
                                            "  📷%d" % i["photos"] if i["photos"] else ""))
        else:
            print("%3d. %s: %s" % (n, (i["product"] or "")[:40], i["text"][:200].replace("\n", " ")))
    if len(items) > a.show:
        print("... и ещё %d, все в файле." % (len(items) - a.show))


# ---------------------------------------------------------------- проверка ответов

BAD = [
    (r"https?://|www\.|\b[\w-]+\.(ru|com|рф|me|net|org)\b", "ссылка"),
    (r"(\+7|8)[\s(-]*\d{3}[\s)-]*\d{3}[\s-]*\d{2}[\s-]*\d{2}", "телефон"),
    (r"[\w.+-]+@[\w-]+\.[\w.]+", "email"),
    (r"(?i)telegram|телеграм|whats ?app|вотсап|ватсап|viber|вайбер|\bвк\b|вконтакте|instagram|инстаграм", "мессенджер или соцсеть"),
    (r"(?i)\bozon\b|озон|яндекс ?маркет|мегамаркет|авито|avito|aliexpress|алиэкспресс", "другая площадка"),
    (r"\[[^\]]*\]|\{\{|\}\}|<[^>]+>|XXX|ИМЯ|Имя покупателя", "заглушка в тексте"),
    (r"(?i)как (ии|нейросеть|языковая модель)|я не могу ответить", "текст робота"),
]
WARN = [
    (r"(?i)верн[её]м (вам )?деньги|компенсир|компенсаци|подар(ок|им)|промокод|скидк[уа] (вам|на следующ)", "обещание денег, скидки или подарка: точно можно?"),
    (r"(?i)гарантир|100 ?%", "громкое обещание"),
    (r"(?i)вы (сами )?(виноват|неправильно)|не умеете|читать надо", "обвинение покупателя"),
]


def check_text(text, kind="feedback"):
    errs, warns = [], []
    t = (text or "").strip()
    if len(t) < 2:
        errs.append("пустой ответ")
    if len(t) > 5000:
        errs.append("длиннее 5000 знаков (%d)" % len(t))
    for rx, why in BAD:
        if re.search(rx, t):
            errs.append(why)
    for rx, why in WARN:
        if re.search(rx, t):
            warns.append(why)
    never = settings().get("never") or ""
    for w in [x.strip().lower() for x in re.split(r"[;,\n]", never) if x.strip()]:
        if len(w) > 3 and w in t.lower():
            errs.append("есть запрещённое продавцом: «%s»" % w)
    if t and t.upper() == t and len(t) > 20:
        warns.append("всё заглавными")
    return errs, warns


def cmd_check(a):
    text = a.text if a.text is not None else sys.stdin.read()
    errs, warns = check_text(text)
    if errs:
        print("FAIL: " + "; ".join(errs))
    else:
        print("PASS" + ("  (обрати внимание: %s)" % "; ".join(warns) if warns else ""))
    print("Длина: %d знаков" % len(text.strip()))
    sys.exit(1 if errs else 0)


# ---------------------------------------------------------------- пачка ответов

def load_batch(path):
    b = load_json(path, None)
    if not b or not isinstance(b, dict) or not isinstance(b.get("items"), list):
        die("В %s нет пачки ответов (ожидаю {\"items\": [...]})" % path)
    for n, it in enumerate(b["items"], 1):
        it.setdefault("n", n)
    return b


def sent_ids():
    ids = set()
    try:
        with open(SENT_LOG, encoding="utf-8") as f:
            for line in f:
                try:
                    rec = json.loads(line)
                    if rec.get("ok"):
                        ids.add(rec.get("id"))
                except ValueError:
                    pass
    except OSError:
        pass
    return ids


def cmd_preview(a):
    b = load_batch(a.file)
    already = sent_ids()
    fails = 0
    for it in b["items"]:
        errs, warns = check_text(it.get("answer", ""))
        mark = "FAIL" if errs else "ok"
        if it.get("id") in already:
            mark = "уже отправлен"
        if errs:
            fails += 1
        head = "%s%s" % (("%s★ " % it["stars"]) if it.get("stars") else "", it.get("product") or "")
        print("─" * 72)
        print("%d. %s  [%s]%s" % (it["n"], head[:60], it.get("kind", "feedback"),
                                  ("  причина: " + it["reason"]) if it.get("reason") else ""))
        if it.get("customer_text"):
            print("   Покупатель: «%s»" % it["customer_text"][:300].replace("\n", " "))
        print("   Ответ: %s" % it.get("answer", ""))
        print("   Проверка: %s%s" % (mark, (" — " + "; ".join(errs)) if errs else
                                     ("  (внимание: %s)" % "; ".join(warns) if warns else "")))
    print("─" * 72)
    print("Всего %d, не прошли проверку %d. Ничего не отправлено." % (len(b["items"]), fails))


def parse_approve(spec, items):
    if spec.strip().lower() in ("all", "все"):
        return [it["n"] for it in items]
    nums = set()
    for part in spec.split(","):
        part = part.strip()
        if "-" in part:
            x, y = part.split("-", 1)
            nums.update(range(int(x), int(y) + 1))
        elif part:
            nums.add(int(part))
    return sorted(nums)


def cmd_send(a):
    b = load_batch(a.file)
    want = parse_approve(a.approve, b["items"])
    already = sent_ids()
    ensure_dirs()
    ok = bad = skipped = 0
    for it in b["items"]:
        if it["n"] not in want:
            continue
        if it.get("id") in already:
            print("%d. пропущен: уже отправлен раньше" % it["n"])
            skipped += 1
            continue
        errs, _ = check_text(it.get("answer", ""))
        if errs or not it.get("id"):
            print("%d. НЕ отправлен: %s" % (it["n"], "; ".join(errs) or "нет id"))
            bad += 1
            continue
        kind = it.get("kind", "feedback")
        rec = {"time": dt.datetime.now().isoformat(timespec="seconds"), "kind": kind, "id": it["id"],
               "nmId": it.get("nmId"), "answer": it["answer"]}
        try:
            if kind == "question":
                api(FEEDBACKS, "PATCH", "/api/v1/questions",
                    body={"id": it["id"], "answer": {"text": it["answer"]}, "state": "wbRu"})
                got = api(FEEDBACKS, "GET", "/api/v1/question", query={"id": it["id"]})
            else:
                api(FEEDBACKS, "POST", "/api/v1/feedbacks/answer", body={"id": it["id"], "text": it["answer"]})
                got = api(FEEDBACKS, "GET", "/api/v1/feedback", query={"id": it["id"]})
            ans = ((got.get("data") or {}).get("answer") or {})
            state = ans.get("state") or (got.get("data") or {}).get("state") or ""
            same = (ans.get("text") or "").strip() == it["answer"].strip()
            rec.update(ok=True, verified=same, state=state)
            print("%d. отправлен%s%s" % (it["n"], ", WB подтвердил текст" if same else ", WB пока не показывает текст",
                                         " (статус: %s)" % state if state else ""))
            ok += 1
        except ApiError as e:
            rec.update(ok=False, error=str(e)[:300])
            print("%d. ошибка: %s" % (it["n"], explain(e)))
            bad += 1
        with open(SENT_LOG, "a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
        os.chmod(SENT_LOG, 0o600)
    print("Отправлено %d, не отправлено %d, пропущено %d. Ответы проходят модерацию WB перед публикацией."
          % (ok, bad, skipped))


# ---------------------------------------------------------------- утренняя сводка

def build_digest(days=1):
    lines = []
    today = dt.date.today().strftime("%d.%m.%Y")
    try:
        fc = (api(FEEDBACKS, "GET", "/api/v1/feedbacks/count-unanswered").get("data") or {})
        qc = (api(FEEDBACKS, "GET", "/api/v1/questions/count-unanswered").get("data") or {})
        new_un = fetch_feedbacks(False, days=days, limit=2000)
        new_ans = fetch_feedbacks(True, days=days, limit=2000)
        qs = fetch_questions(False, days=days, limit=500)
    except ApiError as e:
        return "# Сводка WB на %s\n\nНе получилось: %s\n" % (today, explain(e)), None
    fbs = [short_fb(f) for f in new_un + new_ans]
    stars = Counter(f["stars"] for f in fbs)
    lines.append("# Сводка WB на %s" % today)
    lines.append("")
    lines.append("За %s: **%d новых отзывов**, **%d новых вопросов**." % (
        "сутки" if days == 1 else "%d дн." % days, len(fbs), len(qs)))
    lines.append("Ждут ответа сейчас: отзывов %s, вопросов %s." % (fc.get("countUnanswered", "?"),
                                                                 qc.get("countUnanswered", "?")))
    lines.append("")
    if fbs:
        lines.append("Оценки: " + ", ".join("%d★ — %d" % (s, stars[s]) for s in (5, 4, 3, 2, 1) if stars.get(s)))
        neg = [f for f in fbs if (f["stars"] or 5) <= 3]
        if neg:
            rc = Counter(r for f in neg for r in f["reasons"])
            lines.append("")
            lines.append("## Плохие отзывы (%d)" % len(neg))
            lines.append("Причины: " + ", ".join("%s — %d" % (k, v) for k, v in rc.most_common()))
            lines.append("")
            for f in neg[:15]:
                body = " ".join(x for x in (f["text"], f["cons"]) if x)[:220].replace("\n", " ")
                lines.append("- %s★ %s (арт. %s): [%s] «%s»%s" % (
                    f["stars"], (f["product"] or "")[:50], f["nmId"], ", ".join(f["reasons"]),
                    body or "без текста", "  фото: %d" % f["photos"] if f["photos"] else ""))
            by_nm = Counter((f["product"] or str(f["nmId"])) for f in neg)
            worst = [(k, v) for k, v in by_nm.most_common(3) if v > 1]
            if worst:
                lines.append("")
                lines.append("Больше всего плохих: " + ", ".join("%s — %d" % (k[:40], v) for k, v in worst))
    if qs:
        lines.append("")
        lines.append("## Вопросы без ответа (%d)" % len(qs))
        for q in qs[:10]:
            lines.append("- %s: «%s»" % (((q.get("productDetails") or {}).get("productName") or "")[:40],
                                       (q.get("text") or "")[:200].replace("\n", " ")))
    lines.append("")
    lines.append("Чтобы ответить: открой Claude → Code и напиши «ответь на отзывы» или «ответь на вопросы». "
                 "Ответы сначала покажут тебе.")
    summary = "Отзывов: %d (плохих %d), вопросов: %d" % (
        len(fbs), len([f for f in fbs if (f["stars"] or 5) <= 3]), len(qs))
    return "\n".join(lines) + "\n", summary


def notify(title, text):
    try:
        if sys.platform == "darwin":
            subprocess.run(["osascript", "-e", 'display notification "%s" with title "%s"' % (
                text.replace('"', "'"), title.replace('"', "'"))], timeout=10)
        elif shutil.which("notify-send"):
            subprocess.run(["notify-send", title, text], timeout=10)
    except (OSError, subprocess.SubprocessError):
        pass


def cmd_digest(a):
    ensure_dirs()
    text, summary = build_digest(a.days)
    path = os.path.join(DIGESTS, dt.date.today().isoformat() + ".md")
    with open(path, "w", encoding="utf-8") as f:
        f.write(text)
    os.chmod(path, 0o600)
    print(text)
    print("Сохранено: %s" % path.replace(HOME, "~"))
    if a.notify and summary:
        notify("WB: сводка за утро", summary)


def cmd_schedule(a):
    me = os.path.abspath(__file__)
    py = sys.executable or "python3"
    hh, mm = a.at.split(":")
    if os.name == "nt":
        cmd = ["schtasks", "/Create", "/SC", "DAILY", "/TN", "wb-skill-digest", "/TR",
               '"%s" -I "%s" digest --notify' % (py, me), "/ST", a.at, "/F"]
        print("Добавлю задачу в Планировщик Windows:\n  " + " ".join(cmd))
        if a.yes:
            subprocess.run(cmd)
            print("Готово: сводка каждый день в %s, файлы в %s" % (a.at, DIGESTS))
        return
    line = "%d %d * * * \"%s\" -I \"%s\" digest --notify >> \"%s\" 2>&1 %s" % (
        int(mm), int(hh), py, me, os.path.join(DIGESTS, "cron.log"), CRON_MARK)
    print("Добавлю в расписание (crontab) строку:\n  " + line)
    if not a.yes:
        print("Ничего не изменено. Чтобы добавить, запусти с --yes.")
        return
    cur = subprocess.run(["crontab", "-l"], capture_output=True, text=True).stdout
    keep = [l for l in cur.splitlines() if CRON_MARK not in l]
    keep.append(line)
    subprocess.run(["crontab", "-"], input="\n".join(keep) + "\n", text=True, check=True)
    ensure_dirs()
    print("Готово: сводка каждый день в %s, пока компьютер включён и не спит. Файлы: %s"
          % (a.at, DIGESTS.replace(HOME, "~")))


def cmd_unschedule(a):
    if os.name == "nt":
        subprocess.run(["schtasks", "/Delete", "/TN", "wb-skill-digest", "/F"])
        return
    cur = subprocess.run(["crontab", "-l"], capture_output=True, text=True).stdout
    keep = [l for l in cur.splitlines() if CRON_MARK not in l]
    subprocess.run(["crontab", "-"], input=("\n".join(keep) + "\n") if keep else "", text=True)
    print("Утренняя сводка выключена.")


# ---------------------------------------------------------------- карточка и слова

def cmd_card(a):
    try:
        r = api(CONTENT, "POST", "/content/v2/get/cards/list",
                body={"settings": {"cursor": {"limit": 10}, "filter": {"textSearch": str(a.nm), "withPhoto": -1}}})
    except ApiError as e:
        die(explain(e) + "\nКарточку можно взять и с витрины через Chrome.")
    cards = r.get("cards") or []
    card = next((c for c in cards if str(c.get("nmID")) == str(a.nm)), cards[0] if cards else None)
    if not card:
        die("Карточка %s не найдена среди твоих." % a.nm)
    out = OrderedDict([
        ("nm", card.get("nmID")), ("vendorCode", card.get("vendorCode")), ("subject", card.get("subjectName")),
        ("brand", card.get("brand")), ("title", card.get("title") or ""), ("description", card.get("description") or ""),
        ("characteristics", "; ".join("%s: %s" % (c.get("name"), ", ".join(map(str, c.get("value")))
                                                  if isinstance(c.get("value"), list) else c.get("value"))
                                      for c in card.get("characteristics") or [])),
    ])
    path = os.path.join(RUNS, "card-%s.json" % out["nm"])
    save_json(path, out, private=True)
    print("Название (%d зн.): %s" % (len(out["title"]), out["title"]))
    print("Описание: %d зн." % len(out["description"]))
    print("Характеристик: %d" % len(card.get("characteristics") or []))
    print("Сохранено: %s" % path.replace(HOME, "~"))


STOP = set("""и в во на с со к ко по для от до из у о об а но или не ни что как это то же ли бы да при без над под
про за так также еще уже все всё весь вся его ее её их они она он мы вы ты я вам вас нас наш ваш ваша ваше
свой своя свое свои который которая которое которые этот эта эти тот та те очень более менее можно нужно
будет быть есть был была были шт см мм мл кг г л x х""".split())


def words(text):
    return [w for w in re.findall(r"[a-zа-яё0-9]+", (text or "").lower().replace("ё", "е"))
            if len(w) > 2 and w not in STOP and not w.isdigit()]


END = re.compile(r"(ами|ями|ого|его|ому|ему|ой|ей|ая|яя|ое|ее|ые|ие|ый|ий|ов|ев|ам|ям|ах|ях|ом|ем|ую|юю|а|я|ы|и|у|ю|е|о)$")


def stem(w):
    if len(w) > 4 and not w.isascii():
        w = END.sub("", w)
    return w[:6]


def cmd_words(a):
    top = load_json(a.top, None)
    if not isinstance(top, list) or not top:
        die("В %s ожидаю список карточек [{\"title\":..., \"description\":..., \"characteristics\":...}]" % a.top)
    mine = load_json(a.mine, {}) if a.mine else {}
    n = len(top)

    def table(field):
        df, forms = Counter(), {}
        for c in top:
            seen = set()
            for w in words(c.get(field, "") if field != "all" else " ".join(
                    str(c.get(k, "")) for k in ("title", "description", "characteristics"))):
                s = stem(w)
                forms.setdefault(s, Counter())[w] += 1
                seen.add(s)
            df.update(seen)
        return df, forms

    mine_all = set(stem(w) for w in words(" ".join(str(mine.get(k, "")) for k in ("title", "description", "characteristics"))))
    mine_title = set(stem(w) for w in words(mine.get("title", "")))
    for field, label in (("title", "в названиях"), ("all", "в названии, описании и характеристиках")):
        df, forms = table(field)
        print("Слова %s топ-%d (в скольких карточках):" % (label, n))
        rows = [(s, k) for s, k in df.most_common() if k >= max(2, a.min)]
        for s, k in rows[: a.limit]:
            w = forms[s].most_common(1)[0][0]
            flag = ""
            if mine:
                have = s in (mine_title if field == "title" else mine_all)
                flag = "" if have else "   ← нет у тебя"
            print("  %-24s %2d/%d%s" % (w, k, n, flag))
        print()
    tl = [len(c.get("title", "")) for c in top if c.get("title")]
    if tl:
        print("Длина названий в топе: от %d до %d, в среднем %d знаков." % (min(tl), max(tl), sum(tl) // len(tl)))
    if mine:
        print("Твоё название: %d знаков, описание: %d знаков." % (len(mine.get("title", "")),
                                                               len(mine.get("description", ""))))


TITLE_BAD = set("/-+@№%&$!=(){};")


def cmd_check_title(a):
    t = a.title.strip()
    errs = []
    if len(t) > 60:
        errs.append("длиннее 60 знаков (%d), WB не примет" % len(t))
    sym = sorted(set(ch for ch in t if ch in TITLE_BAD))
    if sym:
        errs.append("символы, которые WB просит не ставить в название: %s" % " ".join(sym))
    if re.search("[\U0001F300-\U0001FAFF\u2600-\u27BF]", t):
        errs.append("эмодзи")
    ws = [stem(w) for w in words(t)]
    rep = [w for w, k in Counter(ws).items() if k > 1]
    if rep:
        errs.append("повтор слов: %s" % ", ".join(rep))
    print(("FAIL: " + "; ".join(errs)) if errs else "PASS")
    print("Длина: %d из 60" % len(t))
    sys.exit(1 if errs else 0)


# ---------------------------------------------------------------- цены

def cmd_price(a):
    ensure_dirs()
    if a.action == "add":
        new = not os.path.exists(PRICES)
        with open(PRICES, "a", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            if new:
                w.writerow(["date", "nm", "name", "price", "mine"])
            w.writerow([dt.datetime.now().strftime("%Y-%m-%d %H:%M"), a.nm, a.name or "", a.price, int(a.mine)])
        print("Записал: %s %s ₽%s" % (a.nm, a.price, " (твой)" if a.mine else ""))
        return
    if a.action == "mine":
        try:
            r = api(PRICES_API, "GET", "/api/v2/list/goods/filter", query={"limit": 10, "offset": 0, "filterNmID": a.nm})
        except ApiError as e:
            die(explain(e) + "\nСвою цену можно взять и с витрины через Chrome.")
        goods = ((r.get("data") or {}).get("listGoods")) or []
        if not goods:
            die("Товар %s не найден." % a.nm)
        g = goods[0]
        for s in g.get("sizes") or []:
            print("Цена до скидки %s ₽, твоя скидка %s%%, цена со скидкой %s ₽ (размер %s)" % (
                s.get("price"), g.get("discount"), s.get("discountedPrice"), s.get("techSizeName") or "-"))
        print("Это цена со скидкой продавца. На витрине покупатель может видеть ниже: WB добавляет свою скидку.")
        return
    # report
    rows = []
    try:
        with open(PRICES, encoding="utf-8") as f:
            rows = list(csv.DictReader(f))
    except OSError:
        die("Цен ещё нет. Сначала Claude соберёт их с витрины.")
    by = OrderedDict()
    for r in rows:
        by.setdefault(r["nm"], []).append(r)
    mine_now, comp_now = [], []
    print("%-12s %-30s %10s %10s %8s" % ("артикул", "товар", "было", "сейчас", "изм."))
    for nm, rs in by.items():
        last = rs[-1]
        prev = rs[-2] if len(rs) > 1 else None
        cur = float(last["price"])
        ch = ""
        if prev:
            p = float(prev["price"])
            if p:
                ch = "%+.0f%%" % (100 * (cur - p) / p)
        print("%-12s %-30s %10s %10s %8s%s" % (nm, (last["name"] or "")[:30], prev["price"] if prev else "-",
                                               last["price"], ch, "  ← твой" if last["mine"] == "1" else ""))
        (mine_now if last["mine"] == "1" else comp_now).append(cur)
    if comp_now:
        s = sorted(comp_now)
        med = s[len(s) // 2] if len(s) % 2 else (s[len(s) // 2 - 1] + s[len(s) // 2]) / 2
        print("\nКонкуренты сейчас: от %.0f до %.0f ₽, медиана %.0f ₽." % (s[0], s[-1], med))
        for m in mine_now:
            cheaper = len([x for x in s if x < m])
            print("Твоя цена %.0f ₽: дешевле тебя %d из %d, разница с медианой %+.0f%%." % (
                m, cheaper, len(s), 100 * (m - med) / med if med else 0))


# ---------------------------------------------------------------- возвраты

def cmd_claims(a):
    out = []
    try:
        for arch in (["false", "true"] if a.archive else ["false"]):
            off = 0
            while True:
                r = api(RETURNS, "GET", "/api/v1/claims", query={"is_archive": arch, "limit": 200, "offset": off})
                chunk = r.get("claims") or []
                out.extend(chunk)
                if len(chunk) < 200:
                    break
                off += 200
    except ApiError as e:
        die(explain(e) + "\nДля заявок на возврат нужна категория «Возвраты покупателями».")
    items = [OrderedDict([("id", c.get("id")), ("date", (c.get("dt") or "")[:10]), ("nmId", c.get("nm_id")),
                          ("product", c.get("imt_name")), ("text", c.get("user_comment") or ""),
                          ("status", {0: "на рассмотрении", 1: "отказ", 2: "одобрено"}.get(c.get("status"), c.get("status"))),
                          ("price", c.get("price")), ("photos", len(c.get("photos") or [])),
                          ("reasons", classify({"text": c.get("user_comment") or ""}))]) for c in out]
    path = os.path.join(RUNS, "claims.json")
    save_json(path, {"fetched": dt.datetime.now().isoformat(timespec="seconds"), "items": items}, private=True)
    print("Заявок на возврат за 14 дней: %d → %s" % (len(items), path.replace(HOME, "~")))
    for i in items[:30]:
        print("- %s %s [%s] %s: «%s»" % (i["date"], (i["product"] or "")[:40], ", ".join(i["reasons"]), i["status"],
                                         i["text"][:160].replace("\n", " ")))
    print("Инструмент только читает заявки. Решения по ним принимаешь ты в кабинете WB.")


# ---------------------------------------------------------------- статус и демо

def cmd_status(a):
    s = settings()
    print("Папка: %s" % CONF.replace(HOME, "~"))
    for slot, label in (("main", "Основной ключ (Вопросы и отзывы)"), ("read", "Ключ на чтение (по желанию)")):
        p = TOKEN_FILES[slot]
        if os.path.exists(p):
            mode = oct(stat.S_IMODE(os.stat(p).st_mode))[2:]
            print("%s: есть, права %s, %s" % (label, mode, expiry_text(token(slot))))
        else:
            print("%s: нет" % label)
    for k, label in (("shop", "Магазин"), ("tone", "Обращение"), ("signature", "Подпись"),
                     ("never", "Никогда не писать"), ("digest_at", "Утренняя сводка")):
        print("%s: %s" % (label, s.get(k) or "не задано"))
    print("Факты о товарах: %s" % ("есть (%d зн.)" % os.path.getsize(FACTS) if os.path.exists(FACTS) else "нет"))
    if os.name != "nt" and shutil.which("crontab"):
        cur = subprocess.run(["crontab", "-l"], capture_output=True, text=True).stdout
        print("Сводка в расписании: %s" % ("да" if CRON_MARK in cur else "нет"))
    d = sorted(os.listdir(DIGESTS)) if os.path.isdir(DIGESTS) else []
    d = [x for x in d if x.endswith(".md")]
    print("Последняя сводка: %s" % (d[-1][:-3] if d else "ещё не было"))
    print("Отправлено ответов: %d" % len(sent_ids()))


def cmd_set(a):
    s = settings()
    s[a.key] = a.value
    save_json(SETTINGS, s, private=True)
    print("Сохранил: %s = %s" % (a.key, a.value))


def cmd_fact(a):
    ensure_dirs()
    with open(FACTS, "a", encoding="utf-8") as f:
        f.write("- %s\n" % a.text.strip())
    os.chmod(FACTS, 0o600)
    print("Записал факт. Все факты: %s" % FACTS.replace(HOME, "~"))


DEMO = [
    {"stars": 1, "text": "Пришла с браком, шов разошёлся после первой стирки"},
    {"stars": 2, "text": "Маломерит на размер, заказывайте больше", "matchingSize": "smaller"},
    {"stars": 1, "text": "Коробка помята, курьер явно бросал"},
    {"stars": 3, "text": "Цвет не как на фото, темнее"},
    {"stars": 2, "text": "Ткань тонкая, через месяц катышки"},
    {"stars": 1, "text": "Размер не подошёл, тесно в плечах"},
    {"stars": 2, "text": "Не хватает одной детали в комплекте"},
    {"stars": 1, "text": ""},
]


def cmd_demo(a):
    path = os.path.join(RUNS, "demo.json")
    save_json(path, DEMO)
    a.file, a.max_stars, a.quotes = path, 0, 1
    cmd_reasons(a)


# ---------------------------------------------------------------- CLI

def main():
    p = argparse.ArgumentParser(prog="wb.py", description="Инструмент скиллов wb-skill для продавцов Wildberries.")
    sub = p.add_subparsers(dest="cmd")

    sub.add_parser("status", help="что настроено").set_defaults(fn=cmd_status)
    sub.add_parser("demo", help="проверка, что инструмент работает (без ключа)").set_defaults(fn=cmd_demo)

    k = sub.add_parser("key", help="ключ WB API: set | check | forget")
    k.add_argument("action", choices=["set", "check", "forget"])
    k.add_argument("--slot", choices=["main", "read", "all"], default="main",
                   help="main: Вопросы и отзывы (чтение и запись); read: Контент, Цены, Возвраты (только чтение)")
    k.add_argument("--from-clipboard", action="store_true", help="взять ключ из буфера обмена и очистить его")
    k.add_argument("--stdin", action="store_true", help="прочитать ключ из stdin")
    k.set_defaults(fn=cmd_key)

    s = sub.add_parser("set", help="сохранить настройку: shop, tone, signature, never, digest_at")
    s.add_argument("key", choices=["shop", "tone", "signature", "never", "digest_at", "category"])
    s.add_argument("value")
    s.set_defaults(fn=cmd_set)

    fa = sub.add_parser("fact", help="записать факт о товаре, на который можно опираться в ответах")
    fa.add_argument("text")
    fa.set_defaults(fn=cmd_fact)

    f = sub.add_parser("fetch", help="скачать отзывы или вопросы")
    f.add_argument("what", choices=["feedbacks", "questions"])
    f.add_argument("--answered", action="store_true", help="отвеченные (по умолчанию без ответа)")
    f.add_argument("--days", type=int, help="только за последние N дней")
    f.add_argument("--nm", type=int, help="только этот артикул WB")
    f.add_argument("--max-stars", type=int, help="только с оценкой не выше")
    f.add_argument("--limit", type=int, default=1000)
    f.add_argument("--show", type=int, default=30)
    f.add_argument("--out")
    f.set_defaults(fn=cmd_fetch)

    r = sub.add_parser("reasons", help="разложить отзывы по причинам")
    r.add_argument("file", nargs="+", help="один или несколько файлов с отзывами")
    r.add_argument("--max-stars", type=int, default=0)
    r.add_argument("--quotes", type=int, default=3)
    r.set_defaults(fn=cmd_reasons)

    c = sub.add_parser("check", help="проверить текст ответа (из аргумента или stdin)")
    c.add_argument("text", nargs="?")
    c.set_defaults(fn=cmd_check)

    pv = sub.add_parser("preview", help="показать пачку ответов на подтверждение")
    pv.add_argument("file")
    pv.set_defaults(fn=cmd_preview)

    se = sub.add_parser("send", help="отправить одобренные ответы из пачки")
    se.add_argument("file")
    se.add_argument("--approve", required=True, help="номера через запятую, диапазон 1-5 или all")
    se.set_defaults(fn=cmd_send)

    d = sub.add_parser("digest", help="утренняя сводка новых отзывов и вопросов")
    d.add_argument("--days", type=int, default=1)
    d.add_argument("--notify", action="store_true")
    d.set_defaults(fn=cmd_digest)

    sc = sub.add_parser("schedule", help="сводка каждое утро (crontab / Планировщик Windows)")
    sc.add_argument("--at", default="09:00")
    sc.add_argument("--yes", action="store_true")
    sc.set_defaults(fn=cmd_schedule)
    sub.add_parser("unschedule", help="выключить утреннюю сводку").set_defaults(fn=cmd_unschedule)

    cd = sub.add_parser("card", help="своя карточка через Content API")
    cd.add_argument("nm", type=int)
    cd.set_defaults(fn=cmd_card)

    w = sub.add_parser("words", help="какими словами описан топ категории")
    w.add_argument("top")
    w.add_argument("--mine")
    w.add_argument("--min", type=int, default=3)
    w.add_argument("--limit", type=int, default=40)
    w.set_defaults(fn=cmd_words)

    ct = sub.add_parser("check-title", help="проверить название по правилам WB")
    ct.add_argument("title")
    ct.set_defaults(fn=cmd_check_title)

    pr = sub.add_parser("price", help="цены: add | report | mine")
    pr.add_argument("action", choices=["add", "report", "mine"])
    pr.add_argument("nm", nargs="?")
    pr.add_argument("price", nargs="?")
    pr.add_argument("--name")
    pr.add_argument("--mine", action="store_true")
    pr.set_defaults(fn=cmd_price)

    cl = sub.add_parser("claims", help="заявки покупателей на возврат за 14 дней (только чтение)")
    cl.add_argument("--archive", action="store_true")
    cl.set_defaults(fn=cmd_claims)

    a = p.parse_args()
    if not getattr(a, "fn", None):
        p.print_help()
        return
    if a.cmd == "price" and a.action == "add" and (not a.nm or not a.price):
        die("Нужно: price add <артикул> <цена> [--name ...] [--mine]")
    if a.cmd == "price" and a.action == "mine" and not a.nm:
        die("Нужно: price mine <артикул>")
    a.fn(a)


if __name__ == "__main__":
    main()
