# Inbox Radar - AI
#
# Secilen mailleri bir yapay zekaya (Claude, ChatGPT, Copilot, Gemini...) vermek icin metin hazirlar.
#  - Gereksiz kisimlari temizler: imzalar, gizli linkler, uyari bantlari, uzun Kime/CC listeleri, bosluklar
#  - Onizleme penceresi: metni gor, duzenle, istersen sadece bir kismini sec, sonra kopyala
#  - Program internete kendisi veri gondermez: metin panoya gider, istersen secilen AI tarayicida/uygulamada acilir
#  - Masaustu uygulamasina gonder: onay sonrasi ChatGPT/Claude uygulamasina ekler + metin yapistirilir, Enter'a basilir;
#    AI'in cevabi 'Kopyala' ile panoya alininca Inbox Radar yakalar ve 'AI gecmisi'ne kaydeder
#
# Ayarlar ve sablonlar: "Inbox Radar - Ayarlar.json" (yoksa ilk acilista olusur, elle degistirilebilir)
#   arayuz: Türkçe / English   sablonlar: Turkce istekler   templates: English istekler

import os, re, sys, json, tkinter as tk
from tkinter import ttk, messagebox

BASE = os.path.dirname(os.path.abspath(__file__))
# exe olarak calisiyorsa veriler kullanicinin kendi klasorunde durur: %LOCALAPPDATA%\Inbox Radar
FROZEN = getattr(sys, "frozen", False)
DATA = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "Inbox Radar") if FROZEN else BASE
os.makedirs(DATA, exist_ok=True)
SETTINGS = os.path.join(DATA, "Inbox Radar - Ayarlar.json")

DEFAULT_TEMPLATES = {
    "Kısa özet": "Aşağıdaki e-posta yazışmasını özetle: konu, taraflar, ana noktalar ve şu anki durum. "
                 "Kısa madde işaretleri kullan.",
    "Açık aksiyonlar": "Bu yazışmadaki aksiyonları çıkar: kim kimden ne istiyor, son tarih, durum (açık/kapandı). "
                       "Tablo olarak ver; benden beklenenleri en üste koy.",
    "Kararlar ve tarihler": "Bu yazışmadaki kararları, taahhütleri ve tarihleri kronolojik sırayla listele; "
                            "her birinin kimden geldiğini yaz.",
    "Cevap taslağı": "En son maile benim adıma bir cevap taslağı yaz. Mailin dilinde, profesyonel ve kısa olsun. "
                     "Ne yazacağımı bilmediğin yerleri [ ... ] ile işaretle.",
}
DEFAULT_TEMPLATES_EN = {
    "Short summary": "Summarize the e-mail correspondence below: subject, parties, key points and current status. "
                     "Use short bullet points.",
    "Open actions": "List the actions in this correspondence: who asks whom for what, due date, status (open/closed). "
                    "Give a table; put what is expected from me at the top.",
    "Decisions and dates": "List the decisions, commitments and dates in this correspondence in chronological order; "
                           "say who each one came from.",
    "Reply draft": "Write a reply draft to the latest e-mail on my behalf, in the language of the e-mail, professional and short. "
                   "Mark the parts you cannot know with [ ... ].",
}
NO_TEMPLATE = "Şablonsuz (sadece mail metni)"
UI_LANGS = ["Türkçe", "English"]
LANGS = {"Türkçe": "Cevabını Türkçe ver.", "English": "Answer in English.", "Deutsch": "Antworte auf Deutsch."}
LEVEL_KEYS = ["Sade", "Normal", "Tam"]
NONE_TARGET = "Hiçbiri (sadece kopyala)"
TARGETS = {
    NONE_TARGET: [],
    "Claude": ["claude://claude.ai/new", "https://claude.ai/new"],
    "ChatGPT": ["https://chatgpt.com/"],
    "Copilot": ["https://m365.cloud.microsoft/chat"],
    "Gemini": ["https://gemini.google.com/app"],
}


def os_lang():
    """Ilk acilista dil: Windows Turkce ise Turkce, degilse English."""
    try:
        import ctypes
        return "Türkçe" if (ctypes.windll.kernel32.GetUserDefaultUILanguage() & 0x3FF) == 0x1F else "English"
    except Exception:
        return "English"


def load_settings():
    lang = os_lang()
    s = {"arayuz": lang, "ac": NONE_TARGET, "seviye": "Normal", "dil": lang,
         "sablonlar": DEFAULT_TEMPLATES, "templates": DEFAULT_TEMPLATES_EN}
    try:
        with open(SETTINGS, encoding="utf-8") as f:
            s.update(json.load(f))
    except FileNotFoundError:
        save_settings(s)
    except Exception:
        pass
    if not s.get("sablonlar"):
        s["sablonlar"] = DEFAULT_TEMPLATES
    if not s.get("templates"):
        s["templates"] = DEFAULT_TEMPLATES_EN
    return s

def save_settings(s):
    try:
        with open(SETTINGS, "w", encoding="utf-8") as f:
            json.dump(s, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

# ---------------------------------------------------------------- arayuz dili (Turkce / English)
UI_LANG = load_settings().get("arayuz", "English")
if UI_LANG not in UI_LANGS:
    UI_LANG = "Türkçe"

def L(tr, en):
    return en if UI_LANG == "English" else tr

def set_ui_lang(lang):
    global UI_LANG
    UI_LANG = lang
    s = load_settings(); s["arayuz"] = lang; save_settings(s)

def SCOPES():
    return {"only": L("Sadece bu mail (altındaki alıntılar hariç)", "This mail only (quoted history removed)"),
            "chain": L("Bu mail + içindeki tüm yazışma (ek yok)", "This mail + all history inside it (no attachments)"),
            "thread": L("Tüm konu: aynı konudaki her mail ayrı", "Whole thread: each mail of the subject"),
            "sel": L("Listede seçili mailler", "Mails selected in the list")}

def hint(parent, text):
    """Kucuk "?" isareti: aciklama ekranda yer kaplamaz, uzerine gelince ya da tiklayinca gorunur."""
    q = tk.Label(parent, text="?", font=("Segoe UI", 9, "bold"), fg="#1F4E78", bg="#DCE6F1", width=2, cursor="question_arrow")
    q.tip = None
    def hide(e=None):
        if q.tip is not None:
            q.tip.destroy(); q.tip = None
    def show(e=None):
        if q.tip is not None:
            return
        w = q.tip = tk.Toplevel(q); w.withdraw(); w.overrideredirect(True); w.attributes("-topmost", True)
        tk.Label(w, text=text, justify="left", wraplength=460, font=("Segoe UI", 10), bg="#FFFFE8", fg="#222",
                 relief="solid", borderwidth=1, padx=10, pady=8).pack()
        w.update_idletasks()
        x, y = q.winfo_rootx(), q.winfo_rooty() + q.winfo_height() + 4
        right = q.winfo_vrootx() + q.winfo_vrootwidth()
        if x + w.winfo_reqwidth() > right:
            x = right - w.winfo_reqwidth() - 4
        if y + w.winfo_reqheight() > q.winfo_screenheight() - 40:      # altta yer yoksa ustte ac
            y = q.winfo_rooty() - w.winfo_reqheight() - 4
        w.geometry(f"+{x}+{y}"); w.deiconify()
    q.bind("<Enter>", show); q.bind("<Leave>", hide); q.bind("<Button-1>", show); q.bind("<Destroy>", hide)
    return q


def LEVELS():
    return {"Sade": L("Sade", "Lean"), "Normal": L("Normal", "Normal"), "Tam": L("Tam (temizlik yok)", "Full (no cleanup)")}

def TARGET_LABEL(k):
    return L(k, "None (copy only)") if k == NONE_TARGET else k

def NO_TEMPLATE_LABEL():
    return L(NO_TEMPLATE, "No template (mail text only)")

def templates_of(s):
    return s["templates"] if UI_LANG == "English" else s["sablonlar"]


# Masaustu AI uygulamalari: bilgisayarda kurulu olanlar Baslat menusunden bulunur (hicbir kimlik sabit degil).
# Listede olmayan bir uygulama "➕ Başka uygulama" ile eklenebilir (Ayarlar.json -> "uygulamalar").
AI_APP_RX = re.compile(r"chatgpt|claude|copilot|gemini|perplexity|mistral|le chat|deepseek|grok", re.I)

def find_apps(settings=None):
    """{gorunen ad: acma yolu}. Baslat menusunde adi AI_APP_RX'e uyanlar + kullanicinin ekledikleri."""
    apps = {}
    try:
        import win32com.client
        for it in win32com.client.Dispatch("Shell.Application").NameSpace("shell:AppsFolder").Items():
            if AI_APP_RX.search(it.Name or ""):
                apps[it.Name] = "shell:AppsFolder\\" + it.Path
    except Exception:
        pass
    apps.update((settings or {}).get("uygulamalar", {}))
    return apps

# Yeni sohbet: uygulamanin kendi yolu varsa once yeni sohbet acilir, yoksa acik olan sohbete yapistirilir.
# Ayarlar.json -> "yeni_sohbet": {"Uygulama adi": "url:..."  ya da  "keys:ctrl+shift+o"  ya da  ""(kapali)}
NEW_CHAT_RULES = [(re.compile(r"claude", re.I), "url:claude://claude.ai/new"),
                  (re.compile(r"chatgpt", re.I), "keys:ctrl+shift+o")]
VK = {"ctrl": 0x11, "shift": 0x10, "alt": 0x12, "enter": 0x0D}

def _protocol_ok(url):
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, url.split(":", 1)[0])); return True
    except OSError:
        return False

def new_chat_rule(name, settings=None):
    """('url', adres) / ('keys', (vk, ...)) / None"""
    rule = (settings or {}).get("yeni_sohbet", {}).get(name)
    if rule is None:
        rule = next((r for rx, r in NEW_CHAT_RULES if rx.search(name or "")), "")
    kind, _, val = (rule or "").partition(":")
    if kind == "url" and val and _protocol_ok(val):
        return ("url", val)
    if kind == "keys" and val:
        return ("keys", tuple(VK.get(k.strip().lower(), ord(k.strip().upper()[:1])) for k in val.split("+")))
    return None

def own_procs():
    return {"python", "pythonw", "inbox radar", "explorer", "searchhost", "startmenuexperiencehost", "shellexperiencehost"}

def fg_proc():
    """One gelen pencerenin program adi (kucuk harf, .exe'siz)."""
    import ctypes
    u, k = ctypes.windll.user32, ctypes.windll.kernel32
    pid = ctypes.c_ulong()
    u.GetWindowThreadProcessId(u.GetForegroundWindow(), ctypes.byref(pid))
    h = k.OpenProcess(0x1000, False, pid.value)
    if not h:
        return ""
    try:
        buf, n = ctypes.create_unicode_buffer(520), ctypes.c_ulong(520)
        k.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(n))
        return os.path.splitext(os.path.basename(buf.value))[0].lower()
    finally:
        k.CloseHandle(h)

def _keys(*vks):
    """Tus kombinasyonu: (0x11, 0x56) = Ctrl+V. Once kullanicinin bastigi Ctrl/Shift/Alt birakilsin."""
    import ctypes, time
    u = ctypes.windll.user32
    for _ in range(40):
        if not any(u.GetAsyncKeyState(v) & 0x8000 for v in (0x10, 0x11, 0x12, 0x5B)):
            break
        time.sleep(0.05)
    for v in vks:
        u.keybd_event(v, 0, 0, 0)
    for v in reversed(vks):
        u.keybd_event(v, 0, 2, 0)

def text_to_clipboard(text):
    import win32clipboard
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32clipboard.CF_UNICODETEXT, text)
    finally:
        win32clipboard.CloseClipboard()

def clipboard_seq():
    import ctypes
    return ctypes.windll.user32.GetClipboardSequenceNumber()

def clipboard_text():
    import win32clipboard
    try:
        win32clipboard.OpenClipboard()
    except Exception:
        return None
    try:
        if win32clipboard.IsClipboardFormatAvailable(win32clipboard.CF_UNICODETEXT):
            return win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
        return None
    finally:
        win32clipboard.CloseClipboard()

def send_to_app(name, launch, text, files, status=lambda m: None, press_enter=True, new_chat=None):
    """Uygulamayi acar/one getirir, ekleri ve metni yapistirir, Enter'a basar.
    Acilinca one gelen programi hatirlar; her adimdan once onde hala o mu bakar, degilse durur. Donus: (tamam_mi, mesaj)."""
    import time
    before = fg_proc()
    status(L(f"{name} açılıyor…", f"Opening {name}…"))
    try:
        os.startfile(new_chat[1] if new_chat and new_chat[0] == "url" else launch)   # url: uygulama yeni sohbetle acilir
    except Exception:
        return False, L(f"{name} açılamadı (kurulu mu?)", f"Could not open {name} (is it installed?)")
    target, end = "", time.time() + 20
    while time.time() < end:
        time.sleep(0.3)
        cur = fg_proc()
        if cur and cur not in own_procs() and cur != before:     # yeni one gelen program = uygulama
            target = cur; break
    if not target:
        return False, L(f"{name} öne gelmedi, hiçbir şey yapıştırılmadı", f"{name} did not come to the front, nothing was pasted")
    def front():
        return fg_proc() == target
    time.sleep(2.5)                                   # sohbet kutusu hazir olsun
    if new_chat and new_chat[0] == "keys":
        if not front():
            return False, L("Başka pencereye geçildi, durdu", "Another window took focus, stopped")
        status(L("Yeni sohbet açılıyor…", "Opening a new chat…"))
        _keys(*new_chat[1]); time.sleep(2)
    if files:
        if not front():
            return False, L("Başka pencereye geçildi, durdu", "Another window took focus, stopped")
        status(L(f"📎 {len(files)} ek yapıştırılıyor…", f"📎 Pasting {len(files)} attachment(s)…"))
        files_to_clipboard(files); time.sleep(0.2)
        _keys(0x11, 0x56)
        mb = sum(os.path.getsize(f) for f in files) / 1e6
        time.sleep(min(45, 3 + 1.5 * len(files) + 0.8 * mb))   # yuklensin
    if not front():
        return False, L("Başka pencereye geçildi, metin yapıştırılmadı", "Another window took focus, text not pasted")
    status(L("📝 Metin yapıştırılıyor…", "📝 Pasting text…"))
    text_to_clipboard(text); time.sleep(0.2)
    _keys(0x11, 0x56); time.sleep(1.2)
    if press_enter:
        if not front():
            return False, L("Başka pencereye geçildi, Enter'a basılmadı", "Another window took focus, Enter not pressed")
        _keys(0x0D)
    return True, L(f"{name}'a gönderildi", f"Sent to {name}")


def open_target(name):
    for t in TARGETS.get(name, []):
        try:
            os.startfile(t); return True
        except Exception:
            continue
    return False


# ---------------------------------------------------------------- alinti gecmisi
QUOTE_START = re.compile(
    r"^\s*(-{2,}\s*(original message|ursprüngliche nachricht|mensaje original|orijinal ileti)\s*-{2,}"
    r"|_{10,}\s*$"
    r"|(from|von|de|kimden)\s*:.*\n\s*(sent|gesendet|enviado|gönderildi|date|datum|fecha|tarih)\s*:)",
    re.I | re.M)

def trim_quote(body, note=True):
    """Mailin altindaki alinti gecmisini (From:/Sent: ...) keser."""
    body = body or ""
    m = QUOTE_START.search(body)
    if m and len(body[:m.start()].strip()) > 10:   # sadece iletilen mail ise (ustte metin yok) kirpma
        body = body[:m.start()].rstrip() + ("\n[... alıntılanan önceki mailler kırpıldı]" if note else "")
    return body


# ---------------------------------------------------------------- temizlik
CLOSING = re.compile(r"^\s*(saygılarımla|saygilarimla|kind regards|best regards|regards|br,|many thanks|thanks and regards|"
                     r"thanks & regards|mit freundlichen grüßen|mit freundlichen gruessen|viele grüße|beste grüße|"
                     r"un saludo|saludos|atentamente|iyi çalışmalar|selamlar|cheers)\b", re.I)
QHEAD = re.compile(r"^\s*(-{2,}.*-{2,}|_{10,}|(from|von|de|kimden)\s*:)", re.I)
BANNERS = [
    re.compile(r"^\s*(caution|dikkat|achtung|precaución|external email|harici e-?posta)\s*:.*?(?=\n\s*\n|\Z)", re.I | re.M | re.S),
    re.compile(r"^.*(this e-?mail (was|has been) originated from outside|bu elektronik posta dış|external email\s*-|"
               r"bildiğiniz bir kaynaktan geldiğinden|when replying, do not delete the content).*$", re.I | re.M),
    re.compile(r"^.*(auto-classified|handle with care|level \d\s*-\s*\w+ internal).*$", re.I | re.M),
]
# gizlilik / KVKK / cevre metinleri (TR, EN, DE, ES): bu kelimeleri iceren uzun satir ve paragraflar atilir
DISCLAIMER = re.compile(r"(confidential|confidencial|privileged|intended (only )?for the (use of the )?(named )?(addressee|recipient)|"
                        r"vertraulich|gizlilik|this message and any attachments|protección de datos|personal data protection|"
                        r"data protection|datos personales|recibido (el|este) mensaje por error|received this (e-?mail|message) in error|"
                        r"opiniones de su emisor|antes de imprimir|do not print this|unless it is necessary|"
                        r"conservation of our environment|medio ambiente|please consider the environment|ortamı düşünün|"
                        r"kişisel verilerin|bu e-?posta ve ekleri|irtibat bilgileri)", re.I)
CONTACT = re.compile(r"^\s*((m|t|e|f|p|tel|mob|mobile|phone|fax|telefon|cep)\s*[.:]\s*[\s+(\d]|www\.|https?://|"
                     r"<https?://|\S+@\S+\.\w+\s*$|.*\b(linkedin|instagram|youtube|twitter|x\.com|facebook)\b)", re.I)
PHONE_LINE = re.compile(r"(<tel:|\+\d[\d\s().-]{7,}).*$|^.*\|.*\|.*$|^.*zoom\.us/j/.*$|^\s*_{5,}\s*$|^\s*-{5,}\s*$|^\s*#{4,}.*$", re.M)
LIST_HEAD = re.compile(r"^\s*(to|cc|an|para|kime|bilgi)\s*:\s*$", re.I)
FIELD_ONLY = re.compile(r"^\s*([A-Za-zÇĞİÖŞÜçğıöşü][\w .()/-]{1,30}):\s*$")
SUBJ_LINE = re.compile(r"^\s*(subject|betreff|asunto|konu)\s*:\s*(.*)$", re.I)
SUBJ_PFX = re.compile(r"^\s*((re|fw|fwd|aw|wg|rv|r|tr|ynt|ilt)\s*:\s*)+", re.I)


def _addr_to_domain(value):
    """'Ad Soyad <ad@firma.com>' -> 'Ad Soyad (firma.com)': firma bilgisi kalir, adres gider."""
    return re.sub(r"\s*<[^<>@\s]+@([^<>\s]+?)\s*>", lambda m: f" ({m.group(1).lower()})", value)


def _collapse_lists(lines, keep):
    """Dokuman yonetim sistemlerinden gelen, 'To:' satirindan sonra alt alta yazilmis isim listeleri
    -> ilk birkac isim + (+N kisi)."""
    out, i = [], 0
    while i < len(lines):
        if LIST_HEAD.match(lines[i]):
            j, names = i + 1, []
            while j < len(lines) and not lines[j].strip():
                j += 1
            while j < len(lines) and lines[j].strip() and not FIELD_ONLY.match(lines[j]) and len(lines[j]) < 90:
                names.append(lines[j].strip()); j += 1
            if len(names) > 1:
                k = keep(lines[i])
                extra = f"; (+{len(names) - k} kişi)" if len(names) > k else ""
                if k:
                    out.append(lines[i].strip() + " " + "; ".join(names[:k]) + extra)
                i = j
                continue
        out.append(lines[i]); i += 1
    return out


def _join_fields(lines):
    """'Status:' + bos satir + 'Outstanding' -> 'Status: Outstanding'"""
    out, i = [], 0
    while i < len(lines):
        m = FIELD_ONLY.match(lines[i])
        if m:
            j = i + 1
            while j < len(lines) and not lines[j].strip():
                j += 1
            if j < len(lines) and lines[j].strip() and not FIELD_ONLY.match(lines[j]) and len(lines[j]) < 150:
                out.append(f"{lines[i].strip()} {lines[j].strip()}"); i = j + 1
                continue
        out.append(lines[i]); i += 1
    return out


def _strip_signatures(text):
    lines, out, i = text.split("\n"), [], 0
    while i < len(lines):
        ln = lines[i]
        out.append(ln)
        if CLOSING.match(ln) and len(ln.strip()) < 60:
            # kapanistan sonra: isim satirini birak, gerisini (unvan, sirket, adres, telefon...) bir sonraki alintiya kadar at
            j, kept_name, dropped = i + 1, False, 0
            while j < len(lines) and not QHEAD.match(lines[j]) and dropped < 30:
                s = lines[j].strip()
                if s and not kept_name and len(s) < 60 and not CONTACT.match(s):
                    out.append(lines[j]); kept_name = True
                else:
                    dropped += 1
                j += 1
            if j < len(lines) and not QHEAD.match(lines[j]) and dropped >= 30:
                out += lines[i + 1:j]          # imza degilmis gibi duruyor, dokunma
            i = j
            continue
        i += 1
    return "\n".join(out)

def _short_list(value, keep):
    parts = [p.strip() for p in re.split(r";", value) if p.strip()]
    if len(parts) <= keep:
        return "; ".join(parts)
    return "; ".join(parts[:keep]) + f"; (+{len(parts) - keep} kişi)"

def _names_only(value):
    return re.sub(r"\s*<[^<>@]+@[^<>]+>", "", value).replace("'", "").strip()

def clean(text, level="Normal"):
    if level == "Tam" or not text:
        return (text or "").strip()
    sade = level == "Sade"
    t = text.replace("\r\n", "\n").replace("\u00a0", " ").replace("\u200b", "").replace("\ufeff", "")
    for rx in BANNERS:
        t = rx.sub("", t)
    t = re.sub(r"<(mailto:|https?://|tel:)[^>]*>", "", t)            # "metin <link>" -> "metin"
    t = re.sub(r"https?://\S{50,}", "[link]", t)                     # uzun / safelink adresleri
    t = re.sub(r"\[cid:[^\]]*\]|\bimage\d+\.(png|jpe?g|gif)(@[\w.]+)?", "", t, flags=re.I)
    t = re.sub(r"\s+[A-Z]{4,8}REF<[^>]*>", "", t)                  # sistem takip kodlari (konu sonundaki XXXREF<...>)
    # gizlilik / cevre metinleri: paragraf ya da tek satir
    paras = re.split(r"\n\s*\n", t)
    t = "\n\n".join(p for p in paras if not (DISCLAIMER.search(p) and len(p) > 150 and not QHEAD.match(p)))
    t = "\n".join(l for l in t.split("\n") if not (len(l) > 60 and DISCLAIMER.search(l) and not QHEAD.match(l)))
    t = _strip_signatures(t)
    t = PHONE_LINE.sub("", t)                                       # telefon/adres/zoom satirlari, ayirici cizgiler
    lines = t.split("\n")
    keep_to, keep_cc = (3, 0) if sade else (5, 3)
    lines = _collapse_lists(lines, lambda h: keep_cc if h.strip().lower().rstrip(":") in ("cc", "bilgi") else keep_to)
    lines = _join_fields(lines)
    t = "\n".join(lines)
    # alinti basliklari: Kime/CC kisalir, adresler firma adina iner
    def head(m):
        key, val = m.group(1), m.group(2)
        is_cc = key.strip().lower().rstrip(":") in ("cc", "bilgi")
        if sade and is_cc:
            return ""
        if re.search(r"\(\+\d+ kişi\)$", val):      # alt alta listeden zaten kisaltildi
            return m.group(0)
        return f"{key}{_short_list(_names_only(val), keep_cc if is_cc else keep_to)}"
    t = re.sub(r"(?im)^(\s*(?:to|cc|an|para|kime|bilgi)\s*:\s*)(.+)$", head, t)
    t = re.sub(r"(?im)^(\s*(?:from|von|de|kimden)\s*:\s*)(.+)$",
               lambda m: m.group(1) + (_names_only(m.group(2)) if sade else _addr_to_domain(m.group(2))), t)
    # ayni konu satiri her alintida tekrar ediyor: konu degismedikce yazma
    out, last = [], None
    for l in t.split("\n"):
        m = SUBJ_LINE.match(l)
        if m:
            k = SUBJ_PFX.sub("", m.group(2)).strip().lower()
            if k == last:
                continue
            last = k
        out.append(l)
    t = "\n".join(out)
    if sade:
        t = "\n".join(l for l in t.split("\n") if not CONTACT.match(l.strip()) or QHEAD.match(l))
    # ayni uzun paragraf ikinci kez geciyorsa (iletilen/tekrar alintilanan) bir kez yeter
    seen, out = set(), []
    for p in re.split(r"\n\s*\n", t):
        key = re.sub(r"\W+", "", p).lower()
        if len(key) > 120 and key in seen:
            continue
        seen.add(key); out.append(p)
    t = "\n\n".join(out)
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"(?m)^ +| +$", "", t)
    t = re.sub(r"(?im)\n(?=(from|von|de|kimden)\s*:.*\n\s*(sent|gesendet|enviado|gönderildi|date|datum|fecha|tarih)\s*:)", "\n\n", t)
    t = re.sub(r"\n{3,}", "\n\n", t)
    return t.strip()


# ---------------------------------------------------------------- ekler
SKIP_ATT = re.compile(r"^image\d+\.(png|jpe?g|gif)$|\.(png|jpe?g|gif|bmp|ics|vcf|p7s|emz|wmz)$", re.I)
MAX_ATT_CHARS = 40000
ROWS = {"Sade": 50, "Normal": 200, "Tam": 3000}

def attachment_texts(entry_id, store_id, level="Normal"):
    """Ek iceriklerini Outlook'tan SADECE OKUR, metne cevirir. Gecici dosyalar hemen silinir."""
    import tempfile, shutil, win32com.client
    out = []
    app = win32com.client.GetActiveObject("Outlook.Application")
    it = app.GetNamespace("MAPI").GetItemFromID(entry_id, store_id)
    tmp = tempfile.mkdtemp(prefix="oma-")
    try:
        for i in range(1, it.Attachments.Count + 1):
            a = it.Attachments.Item(i)
            name = a.FileName or f"ek{i}"
            if SKIP_ATT.search(name):
                continue
            ext = os.path.splitext(name)[1].lower()
            path = os.path.join(tmp, f"{i}{ext}")
            try:
                a.SaveAsFile(path)
                text = extract_text(path, ext, ROWS.get(level, 200))
            except Exception as e:
                text = f"[okunamadı: {str(e)[:80]}]"
            if text and len(text) > MAX_ATT_CHARS:
                text = text[:MAX_ATT_CHARS] + "\n[... ek çok uzun, kesildi]"
            out.append((name, text or "[metin içermiyor ya da bu tür okunamıyor]"))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return out

ATT_DIR_PREFIX = "inboxradar-ek-"

def clean_old_att_dirs(max_age=3600):
    """Daha once panoya kopyalanan eklerin gecici klasorlerini siler (1 saatten eskiler)."""
    import tempfile, shutil, time
    root = tempfile.gettempdir()
    for n in os.listdir(root):
        p = os.path.join(root, n)
        if n.startswith(ATT_DIR_PREFIX) and os.path.isdir(p) and time.time() - os.path.getmtime(p) > max_age:
            shutil.rmtree(p, ignore_errors=True)

def save_attachments(rows):
    """Eklerin KOPYASINI gecici klasore kaydeder (Outlook'taki mail degismez). Donus: (klasor, dosyalar, hatalar)."""
    import tempfile, win32com.client
    clean_old_att_dirs()
    app = win32com.client.GetActiveObject("Outlook.Application")
    ns = app.GetNamespace("MAPI")
    tmp = tempfile.mkdtemp(prefix=ATT_DIR_PREFIX)
    files, errors, used = [], [], set()
    for r in rows:
        try:
            it = ns.GetItemFromID(r[8], r[9])
            n_att = it.Attachments.Count
        except Exception as e:
            errors.append(f"{r[1]}: {str(e)[:60]}"); continue
        for i in range(1, n_att + 1):
            try:
                a = it.Attachments.Item(i)
                name = re.sub(r'[\\/:*?"<>|]', "_", a.FileName or f"ek{i}").strip() or f"ek{i}"
                if SKIP_ATT.search(name):
                    continue
                base, ext = os.path.splitext(name); k = 2
                while name.lower() in used:
                    name = f"{base} ({k}){ext}"; k += 1
                used.add(name.lower())
                path = os.path.join(tmp, name)
                a.SaveAsFile(path)
                files.append(path)
            except Exception as e:
                errors.append(f"{r[1]} ek {i}: {str(e)[:60]}")
    return tmp, files, errors

def files_to_clipboard(paths):
    """Dosyalari panoya Explorer'daki 'Kopyala' gibi koyar (CF_HDROP): AI sohbetinde Ctrl+V ile eklenir."""
    import struct, win32clipboard
    data = struct.pack("Iiiii", 20, 0, 0, 0, 1) + ("\0".join(paths) + "\0\0").encode("utf-16-le")
    effect = win32clipboard.RegisterClipboardFormat("Preferred DropEffect")
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32clipboard.CF_HDROP, data)
        win32clipboard.SetClipboardData(effect, struct.pack("I", 1))
    finally:
        win32clipboard.CloseClipboard()

def extract_text(path, ext, max_rows=200):
    if ext in (".txt", ".csv", ".md", ".log", ".xml", ".json"):
        return open(path, encoding="utf-8", errors="replace").read()
    if ext == ".docx":
        import docx
        d = docx.Document(path)
        parts = [p.text for p in d.paragraphs if p.text.strip()]
        for t in d.tables:
            for r in t.rows:
                parts.append(" | ".join(c.text.strip() for c in r.cells))
        return "\n".join(parts)
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        parts = []
        for ws in wb.worksheets:
            rows = [r for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)]
            parts.append(f"## Sayfa: {ws.title} ({len(rows)} satır)")
            for r in rows[:max_rows]:
                while r and r[-1] is None:
                    r = r[:-1]
                parts.append(" | ".join("" if v is None else str(v) for v in r))
            if len(rows) > max_rows:
                parts.append(f"[... {len(rows) - max_rows} satır daha var, kısaltıldı]")
        return "\n".join(parts)
    if ext == ".pptx":
        import pptx
        parts = []
        for n, s in enumerate(pptx.Presentation(path).slides, 1):
            parts.append(f"## Slayt {n}")
            parts += [sh.text_frame.text for sh in s.shapes if sh.has_text_frame]
        return "\n".join(parts)
    if ext == ".pdf":
        import pypdf
        r = pypdf.PdfReader(path)
        parts = []
        for n, pg in enumerate(r.pages, 1):
            parts.append(f"## Sayfa {n}\n" + (pg.extract_text() or ""))
            if sum(len(x) for x in parts) > MAX_ATT_CHARS:
                break
        t = "\n".join(parts)
        return t if len(re.sub(r"## Sayfa \d+|\s", "", t)) > 20 else "[PDF taranmış görüntü, metin yok]"
    if ext in (".doc", ".rtf"):
        import win32com.client
        w = win32com.client.DispatchEx("Word.Application")
        w.Visible = False; w.DisplayAlerts = 0
        try:
            d = w.Documents.Open(path, ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False)
            t = d.Content.Text; d.Close(False)
            return t.replace("\r", "\n")
        finally:
            w.Quit()
    return None


# ---------------------------------------------------------------- metni kur
def build(rows, scope, template, templates, lang, level, with_att, att_cache=None):
    """rows: (id, received, sender, to_, cc, subject, attachments, body, entry_id, store_id), eskiden yeniye.
    Donus: (metin, uyarilar)"""
    notes = []
    lines = []
    if template in templates:
        lines += [f"{templates.get(template, '')} {LANGS.get(lang, '')}".strip()]
    intro = {"only": L("Aşağıda tek bir e-postanın kendi metni var (önceki alıntılar çıkarıldı).",
                       "Below is the text of a single e-mail (earlier quoted messages removed)."),
             "chain": L("Aşağıdaki e-posta bir yazışmanın son halidir; altındaki alıntılarda önceki yazışmalar var. "
                        "Yazışmanın tamamını baştan sona dikkate al.",
                        "The e-mail below is the latest of a thread; the quotes under it hold the earlier messages. "
                        "Consider the whole thread from start to end."),
             "thread": L(f"Aynı konudaki {len(rows)} e-posta, eskiden yeniye. Önceki alıntılar her mailde kırpıldı.",
                         f"{len(rows)} e-mails on the same subject, oldest first. Quoted history trimmed in each."),
             "sel": L(f"Seçilen {len(rows)} e-posta, eskiden yeniye.", f"{len(rows)} selected e-mails, oldest first.")}[scope]
    if template in templates or len(rows) > 1:
        lines += [intro, ""]
    short = level != "Tam"
    for n, r in enumerate(rows, 1):
        last = n == len(rows)
        body = r[7] or ""
        if scope == "only" or (scope in ("thread", "sel") and not last):
            body = trim_quote(body, note=scope != "only")
        body = clean(body, level)
        snd = r[2] if not short else (re.sub(r"\s*<.*>$", "", r[2] or "") or r[2])
        to = _short_list(r[3] or "", 6 if level == "Normal" else 3) if short else (r[3] or "")
        cc = "" if level == "Sade" else (_short_list(r[4] or "", 4) if short else (r[4] or ""))
        atts = ", ".join(a for a in (r[6] or "").split(", ") if a and not SKIP_ATT.search(a))
        if len(rows) > 1:
            lines.append(f"===== MAIL {n}/{len(rows)} =====")
        lines += [f"{L('Tarih', 'Date')}: {r[1]}", f"{L('Kimden', 'From')}: {snd}", f"{L('Kime', 'To')}: {to}"] + \
                 ([f"CC: {cc}"] if cc else []) + [f"{L('Konu', 'Subject')}: {r[5]}"] + \
                 ([f"{L('Ekler', 'Attachments')}: {atts}"] if atts else []) + ["", body, ""]
        if with_att and atts and scope != "chain":
            key = (r[8], level)
            try:
                if att_cache is not None and key in att_cache:
                    items = att_cache[key]
                else:
                    items = attachment_texts(r[8], r[9], level)
                    if att_cache is not None:
                        att_cache[key] = items
                for name, text in items:
                    lines += [f"----- {L('EK', 'ATTACHMENT')}: {name} -----", clean(text, level) if level == "Sade" else text.strip(), ""]
            except Exception as e:
                notes.append(L(f"{r[1]} tarihli mailin ekleri okunamadı (Outlook açık mı?)",
                               f"attachments of the {r[1]} mail could not be read (is Outlook running?)"))
                lines += [L("[Ekler okunamadı: ", "[Attachments not read: ") + str(e)[:60] + "]", ""]
    return "\n".join(lines).strip() + "\n", notes


def tokens(text):
    return max(1, len(text) // 4)


# ---------------------------------------------------------------- onizleme penceresi
class Preview(tk.Toplevel):
    """Metni gosterir; tamami ya da secili kismi panoya kopyalanir, istenirse AI acilir."""

    def __init__(self, master, rows_for, scope, on_done=None):
        super().__init__(master)
        self.rows_for, self.on_done = rows_for, on_done
        self.settings = load_settings()
        self.templates = templates_of(self.settings)
        self.att_cache = {}
        self.title(L("AI'a gönder - önizleme", "Send to AI - preview"))
        self.geometry("1150x760")
        self.transient(master)
        self.scopes, self.levels = SCOPES(), LEVELS()

        top = ttk.Frame(self, padding=(10, 10, 10, 4)); top.pack(fill="x")
        self.scope = tk.StringVar(value=self.scopes[scope])
        self.tmpl = tk.StringVar(value=list(self.templates)[0])
        self.level = tk.StringVar(value=self.levels.get(self.settings.get("seviye", "Normal"), self.levels["Normal"]))
        self.lang = tk.StringVar(value=self.settings.get("dil", "Türkçe"))
        self.with_att = tk.BooleanVar(value=False)
        def combo(label, var, values, width):
            ttk.Label(top, text=label).pack(side="left")
            cb = ttk.Combobox(top, textvariable=var, values=values, state="readonly", width=width)
            cb.pack(side="left", padx=(4, 12)); cb.bind("<<ComboboxSelected>>", lambda e: self.rebuild())
        combo(L("Kapsam:", "Scope:"), self.scope, list(self.scopes.values()), 40)
        combo(L("İstek:", "Request:"), self.tmpl, list(self.templates) + [NO_TEMPLATE_LABEL()], 26)
        combo(L("Temizlik:", "Cleanup:"), self.level, list(self.levels.values()), 16)
        combo(L("Cevap dili:", "Answer in:"), self.lang, list(LANGS), 9)
        self.att_cb = ttk.Checkbutton(top, text=L("Ek içerikleri", "Attachment text"), variable=self.with_att,
                                      command=self.rebuild)
        self.att_cb.pack(side="left")

        info = ttk.Frame(self, padding=(10, 0, 10, 4)); info.pack(fill="x")
        self.stats = ttk.Label(info, text="", font=("Segoe UI", 10, "bold"))
        self.stats.pack(side="left")
        hint(info, L("Metni düzenleyebilirsin.\nSadece bir kısmını göndermek için fareyle seç → “Seçili kısmı kopyala”.",
                     "You can edit the text.\nTo send only part of it, select it with the mouse → “Copy selection”.")).pack(side="left", padx=8)

        tf = ttk.Frame(self, padding=(10, 0, 10, 0)); tf.pack(fill="both", expand=True)
        self.txt = tk.Text(tf, wrap="word", font=("Consolas", 10), undo=True, padx=8, pady=6)
        sb = ttk.Scrollbar(tf, orient="vertical", command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb.set)
        self.txt.pack(side="left", fill="both", expand=True); sb.pack(side="right", fill="y")
        self.txt.bind("<<Modified>>", self.on_edit)

        bot = ttk.Frame(self, padding=10); bot.pack(fill="x")
        ttk.Label(bot, text=L("Kopyaladıktan sonra aç:", "After copying, open:")).pack(side="left")
        self.target_labels = {TARGET_LABEL(k): k for k in TARGETS}
        self.target = tk.StringVar(value=TARGET_LABEL(self.settings.get("ac", NONE_TARGET)))
        ttk.Combobox(bot, textvariable=self.target, values=list(self.target_labels), state="readonly",
                     width=24).pack(side="left", padx=6)
        ttk.Button(bot, text=L("Vazgeç", "Cancel"), command=self.destroy).pack(side="right")
        ttk.Button(bot, text=L("Seçili kısmı kopyala", "Copy selection"), command=lambda: self.copy(True)).pack(side="right", padx=6)
        ttk.Button(bot, text=L("Tamamını kopyala", "Copy all"), command=lambda: self.copy(False)).pack(side="right")
        self.att_btn = ttk.Button(bot, text=L("📎 Ekleri kopyala (dosya)", "📎 Copy attachments (files)"), command=self.copy_files)
        self.att_btn.pack(side="right", padx=(0, 12))
        app_bar = ttk.Frame(self, padding=(10, 0, 10, 10)); app_bar.pack(fill="x", before=bot)
        ttk.Label(app_bar, text=L("Masaüstü uygulamasına gönder:", "Send to desktop app:"), font=("Segoe UI", 10, "bold")).pack(side="left")
        self.apps = find_apps(self.settings)
        last_app = self.settings.get("uygulama", "")
        self.app_v = tk.StringVar(value=last_app if last_app in self.apps else next(iter(self.apps), ""))
        self.app_cb = ttk.Combobox(app_bar, textvariable=self.app_v, values=list(self.apps), state="readonly", width=22)
        self.app_cb.pack(side="left", padx=6)
        ttk.Button(app_bar, text=L("➕ Başka uygulama…", "➕ Other app…"), command=self.add_app).pack(side="left")
        self.send_files = tk.BooleanVar(value=True)
        ttk.Checkbutton(app_bar, text=L("📎 ekleri dosya olarak ekle", "📎 attach the files"), variable=self.send_files).pack(side="left", padx=6)
        ttk.Button(app_bar, text=L("🚀 Gönder…", "🚀 Send…"), command=self.send_app).pack(side="left", padx=6)
        self.on_send = None
        self.bind("<Escape>", lambda e: self.destroy())
        self.rebuild()
        self.focus_force()

    def scope_key(self):
        return next(k for k, v in self.scopes.items() if v == self.scope.get())

    def level_key(self):
        return next((k for k, v in self.levels.items() if v == self.level.get()), "Normal")

    def rebuild(self):
        sk = self.scope_key()
        self.att_cb.state(["disabled"] if sk == "chain" else ["!disabled"])
        rows = self.rows_for(sk)
        if not rows:
            self.set_text(L("Mail bulunamadı.", "No mail found.")); return
        self.config(cursor="watch"); self.update_idletasks()
        try:
            text, notes = build(rows, sk, self.tmpl.get(), self.templates, self.lang.get(),
                                self.level_key(), self.with_att.get() and sk != "chain", self.att_cache)
            raw, _ = build(rows, sk, self.tmpl.get(), self.templates, self.lang.get(), "Tam", False)
        finally:
            self.config(cursor="")
        self.raw_tokens, self.notes, self.n_mails = tokens(raw), notes, len(rows)
        self.set_text(text)

    def set_text(self, text):
        self.txt.delete("1.0", "end"); self.txt.insert("1.0", text)
        self.txt.edit_modified(False); self.txt.edit_reset()
        self.update_stats()

    def on_edit(self, e=None):
        if self.txt.edit_modified():
            self.update_stats(); self.txt.edit_modified(False)

    def update_stats(self):
        t = tokens(self.txt.get("1.0", "end"))
        raw = getattr(self, "raw_tokens", t)
        pct = max(0, 100 - 100 * t // raw)
        saved = L(f" · temizlik ~%{pct} azalttı (ham ~{raw:,})", f" · cleanup saved ~{pct}% (raw ~{raw:,})") if raw > t else ""
        warn = L("  ⚠ çok uzun, AI'a sığmayabilir", "  ⚠ very long, may not fit the AI") if t > 150000 else ""
        notes = ("  · " + "; ".join(self.notes)) if getattr(self, "notes", None) else ""
        self.stats.config(text=f"{getattr(self, 'n_mails', 0)} mail · ~{t:,} token{saved}{warn}{notes}".replace(",", "."))

    def copy_files(self):
        """Eklerin kendisini dosya olarak panoya koyar; pencere acik kalir, sonra metin de kopyalanabilir."""
        sk = self.scope_key()
        rows = self.rows_for(sk) or []
        if sk == "chain":
            rows = rows[-1:]
        rows = [r for r in rows if any(a and not SKIP_ATT.search(a) for a in (r[6] or "").split(", "))]
        if not rows:
            self.stats.config(text=L("Bu kapsamda gönderilecek ek yok (imza resimleri atlanır)",
                                     "No attachments in this scope (signature images are skipped)")); return
        self.config(cursor="watch"); self.update_idletasks()
        try:
            _, files, errors = save_attachments(rows)
            if files:
                files_to_clipboard(files)
        except Exception as e:
            self.stats.config(text=L("Ekler alınamadı (Outlook açık mı?): ", "Could not get attachments (is Outlook running?): ") + str(e)[:60]); return
        finally:
            self.config(cursor="")
        if not files:
            self.stats.config(text=L("Ekler alınamadı: ", "Could not get attachments: ") + "; ".join(errors)[:120]); return
        msg = L(f"📎 {len(files)} ek panoya kopyalandı → AI sohbetinde Ctrl+V. Sonra “Tamamını kopyala” ile metni de gönder.",
                f"📎 {len(files)} attachment(s) copied → Ctrl+V in the AI chat. Then send the text with “Copy all”.")
        if errors:
            msg += L(f"  ({len(errors)} ek alınamadı)", f"  ({len(errors)} could not be read)")
        self.stats.config(text=msg)

    def add_app(self):
        """Listede olmayan uygulama: kullanici acar, one getirir; one gelen programin yolu kaydedilir."""
        if not messagebox.askokcancel(L("Başka uygulama", "Other app"), L(
                "Tamam'a bastıktan sonra 5 saniye içinde kullanmak istediğin AI uygulamasına tıkla (öne getir).\n"
                "Önde olan program listeye eklenir.",
                "After OK, click the AI app you want within 5 seconds (bring it to the front).\n"
                "The program in front will be added to the list."), parent=self):
            return
        self.after(5000, self._grab_app)

    def _grab_app(self):
        import ctypes
        u, k = ctypes.windll.user32, ctypes.windll.kernel32
        pid = ctypes.c_ulong(); u.GetWindowThreadProcessId(u.GetForegroundWindow(), ctypes.byref(pid))
        h = k.OpenProcess(0x1000, False, pid.value); path = ""
        if h:
            buf, n = ctypes.create_unicode_buffer(520), ctypes.c_ulong(520)
            k.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(n)); k.CloseHandle(h); path = buf.value
        name = os.path.splitext(os.path.basename(path))[0]
        if not path or name.lower() in own_procs():
            messagebox.showinfo("Inbox Radar", L("Önde bir uygulama bulunamadı, tekrar dene.", "No app found in front, try again."), parent=self); return
        self.settings.setdefault("uygulamalar", {})[name] = path
        save_settings(self.settings)
        self.apps = find_apps(self.settings)
        self.app_cb.config(values=list(self.apps)); self.app_v.set(name)
        self.lift(); self.focus_force()

    def send_app(self):
        """Onay sorar; evet ise uygulamaya yapistirip Enter'a basar (ana pencere arka planda yapar ve kaydeder)."""
        app = self.app_v.get()
        if app not in self.apps:
            messagebox.showinfo("Inbox Radar", L("Önce bir uygulama seç (ya da ➕ ile ekle).", "Choose an app first (or add one with ➕)."), parent=self); return
        sk = self.scope_key()
        text = self.txt.get("1.0", "end").strip() + "\n"
        rows = self.rows_for(sk) or []
        if not rows:
            return
        att_rows = rows[-1:] if sk == "chain" else rows
        att_rows = [r for r in att_rows if any(a and not SKIP_ATT.search(a) for a in (r[6] or "").split(", "))]
        names = [a for r in att_rows for a in (r[6] or "").split(", ") if a and not SKIP_ATT.search(a)] if self.send_files.get() else []
        head = "\n".join(l for l in text.splitlines() if l.strip())[:300]
        nc = new_chat_rule(app, self.settings)
        msg = ((L(f"“{app}” uygulamasında YENİ bir sohbet açılıp oraya yapıştırılacak ve GÖNDERİLECEK:\n\n", f"A NEW chat will be opened in “{app}”, pasted and SENT:\n\n") if nc else
                L(f"“{app}” uygulamasında AÇIK OLAN SOHBETE yapıştırılıp GÖNDERİLECEK (bu uygulamada yeni sohbet açmayı bilmiyorum):\n\n",
                  f"This will be pasted into the OPEN CHAT of “{app}” and SENT (no known way to open a new chat in this app):\n\n"))
               + (L(f"📎 {len(names)} ek: ", f"📎 {len(names)} attachment(s): ") + ", ".join(names)[:300] + "\n" if names else L("📎 ek yok\n", "📎 no attachments\n"))
               + L(f"📝 metin: {self.n_mails} mail, ~{tokens(text):,} token\n\n", f"📝 text: {self.n_mails} mail(s), ~{tokens(text):,} tokens\n\n").replace(",", ".")
               + L("İlk satırlar:\n", "First lines:\n") + head
               + L("\n\nSon kez: emin misin? Gönderirken klavyeye/fareye dokunma.",
                   "\n\nLast check: are you sure? Don't touch keyboard/mouse while it sends."))
        if not messagebox.askyesno(L("Emin misin?", "Are you sure?"), msg, parent=self, icon="warning"):
            return
        files = []
        if names:
            self.config(cursor="watch"); self.update_idletasks()
            try:
                _, files, errors = save_attachments(att_rows)
            except Exception as e:
                self.config(cursor="")
                messagebox.showinfo("Inbox Radar", L("Ekler alınamadı (Outlook açık mı?): ", "Could not get attachments (is Outlook running?): ") + str(e)[:80], parent=self)
                return
            self.config(cursor="")
        self.settings.update(uygulama=app, seviye=self.level_key(), dil=self.lang.get())
        save_settings(self.settings)
        info = {"app": app, "launch": self.apps[app], "new_chat": nc, "text": text, "files": files, "rows": rows, "scope": sk,
                "request": self.tmpl.get() if self.tmpl.get() in self.templates else ""}
        self.destroy()
        if self.on_send:
            self.on_send(info)
        else:
            send_to_app(app, self.apps[app], text, files, new_chat=nc)

    def copy(self, selected_only):
        if selected_only:
            try:
                text = self.txt.get("sel.first", "sel.last")
            except tk.TclError:
                self.stats.config(text=L("Önce metinde göndermek istediğin kısmı fareyle seç",
                                         "First select the part you want to send with the mouse")); return
            first = self.txt.get("1.0", "1.end")      # istek satiri secime dahil degilse basa ekle
            if self.tmpl.get() in self.templates and first and first not in text:
                text = first + "\n\n" + text
        else:
            text = self.txt.get("1.0", "end")
        self.clipboard_clear(); self.clipboard_append(text.strip() + "\n"); self.update()
        tgt = self.target_labels.get(self.target.get(), NONE_TARGET)
        self.settings.update(ac=tgt, seviye=self.level_key(), dil=self.lang.get())
        save_settings(self.settings)
        opened = open_target(tgt)
        msg = L(f"Panoya kopyalandı (~{tokens(text):,} token)", f"Copied to clipboard (~{tokens(text):,} tokens)").replace(",", ".")
        if TARGETS.get(tgt):
            msg += (L(f". {tgt} açıldı: Ctrl+V → Enter", f". {tgt} opened: Ctrl+V → Enter") if opened
                    else L(f". {tgt} açılamadı, kendin aç: Ctrl+V", f". Could not open {tgt}, open it yourself: Ctrl+V"))
        if self.on_done:
            self.on_done(msg)
        self.destroy()
