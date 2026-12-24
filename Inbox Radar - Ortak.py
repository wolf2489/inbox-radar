# Inbox Radar - Ortak
#
# Dinleyici ve Arama Penceresi'nin ortak kullandigi veritabani kodu.
# Tek dosya: Cikti\Inbox Radar - Mailler.db (SQLite + FTS5 tam metin arama)

import os, re, sys, sqlite3
from html.parser import HTMLParser

BASE = os.path.dirname(os.path.abspath(__file__))
# exe olarak calisiyorsa veriler kullanicinin kendi klasorunde durur: %LOCALAPPDATA%\Inbox Radar
FROZEN = getattr(sys, "frozen", False)
DATA = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "Inbox Radar") if FROZEN else BASE
VERSION = "1.0.11"        # yeni surum yayinlarken artir (Bilgi penceresinde gorunur)
AUTHOR = "Taha Musal"
COPYRIGHT = "© 2026 Taha Musal. All rights reserved."
RELEASES = "https://github.com/wolf2489/inbox-radar/releases"
LATEST_API = "https://api.github.com/repos/wolf2489/inbox-radar/releases/latest"
DB_PATH = os.path.join(DATA, "Cikti", "Inbox Radar - Mailler.db")

SCHEMA = """
create table if not exists mails (
    id          integer primary key,
    k           text unique,
    entry_id    text,
    store_id    text,
    store       text,
    folder      text,
    received    text,
    sender      text,
    to_         text,
    cc          text,
    subject     text,
    attachments text,
    body        text
);
create index if not exists ix_mails_received on mails(received);
create table if not exists meta (k text primary key, v text);
create table if not exists actions (
    id      integer primary key,
    k       text unique,          -- mailin anahtari (mails.k)
    added   text,
    due     text default '',
    note    text default '',
    source  text default 'elle',  -- elle / outlook (bayrakli)
    done    integer default 0     -- 1: bitti, listede gorunmez (Outlook'tan tekrar alinmaz)
);
create table if not exists notes (k text primary key, text text default '', updated text);   -- maile yazdigim notlar
create table if not exists tags (k text, tag text, primary key (k, tag));                    -- kendi etiketlerim
create table if not exists saved (name text primary key, data text);                         -- kayitli aramalar
create table if not exists dismissed (k text primary key, at text);
create table if not exists snoozed (k text primary key, until text, at text);               -- ertelediklerim (until gunu geri gelir)
create table if not exists onem_off (k text primary key, at text);                           -- "bana ozel degil" (tek mail)
create table if not exists sender_off (addr text primary key, name text, at text);
create table if not exists ai_log (                 -- AI'a gonderdiklerim ve gelen cevaplar (silene kadar durur)
    id integer primary key, at text, k text, ids text, subject text, app text, request text, scope text,
    sent text, files text, status text, answer text default '', answer_at text default '');           -- "bu gonderen bana ozel degil"                          -- "cevap gerekmiyor"
"""
# sonradan eklenen sutunlar (eski veritabanlarina ALTER ile eklenir)
EXTRA_COLUMNS = {"to_smtp": "text default ''", "cc_smtp": "text default ''", "onem": "text",
                 "kok": "text", "ben": "integer", "ask": "integer", "unread": "integer default 0"}
# onem: ★ / @ / bos (null = hesaplanmadi) · kok: RE/FW'siz konu · ben: ben gonderdim · ask: soru/istek iceriyor   # onem: ★ / @ / bos (null = hesaplanmadi)

# ---------------------------------------------------------------- "ben" ve onem isareti
SENT_FOLDERS = re.compile(r"\\(gönderilmiş öğeler|sent items|gesendete elemente|elementos enviados|éléments envoyés)$", re.I)
AUTO_SENDER = re.compile(r"no-?reply|do-?not-?reply|donotreply|noreply|auto-?reply|notification|mailer-daemon|"
                         r"postmaster|bounce|newsletter|alert|system|admin@|info@|bildirim", re.I)
# kisi degil kurum/sistem gibi duran gonderen adlari
ORG_SENDER = re.compile(r"\b(corporate|communications?|services?|team|department|support|quarantine|newsletter|news|"
                        r"helpdesk|help desk|hr|it|info|admin|system|mailbox|inbox|mailer|dcc|document control|notifications?|"
                        r"kurumsal|iletişim|iletisim|duyuru|insan kaynaklar[ıi]|bilgi işlem|destek|ekibi|birimi|"
                        r"group|office|center|centre|portal|survey|calendar|reminder|digest|administrator|microsoft outlook|"
                        r"sharepoint|teams|onedrive|edms)\b", re.I)
# otomatik cevaplar (izin, ofis disi): cevap beklenmez
AUTO_SUBJECT = re.compile(r"^\s*(automatic reply|auto(matic)?[- ]?reply|automatische antwort|abwesenheit|out of office|"
                          r"otomatik (yanıt|yanit|cevap)|respuesta automática|réponse automatique|risposta automatica)", re.I)


def org_name(name):
    """Gonderen adi kisi degil de ortak kutu/sistem gibi mi? Firma ya da dile bagli degil:
    tek kelimelik ad (inbox123, Notifications, Administrator), adda 3+ rakam (docum20113), ad yerine adres,
    ya da kurum/sistem kelimeleri."""
    n = (name or "").strip().strip('"').strip("'")
    return (not n or " " not in n or "@" in n or bool(re.search(r"\d{3,}", n)) or bool(ORG_SENDER.search(n)))


MAX_RCPT = 4          # Kime + CC toplam bu kadar ya da daha az kisiyse "bana ozel" sayilir


def _meta(db, k):
    r = db.execute("select v from meta where k=?", (k,)).fetchone()
    return r[0] if r else ""


def _me_saved(db):
    import json
    try:
        d = json.loads(_meta(db, "me"))
        return d if isinstance(d["names"], list) and "addrs" in d and "first" in d else {}
    except Exception:
        return {}


def me_ready(db):
    """Kullanici kesin tanindi mi? Bos kayit (veritabani bosken acilmis) ya da ilk tarama surerken
    hesaplanan kayit kesin degildir: mailler geldikce yeniden bakilir."""
    d = _me_saved(db)
    return bool(d.get("names")) and d.get("final", True)


def me_identity(db, refresh=False):
    """Kullaniciyi Gonderilmis Ogeler'den tanir (kod icinde isim yok): (isimler, adresler, ilk_adlar).
    Klasorun yolunu dinleyici Outlook'tan sorar (meta 'sent_folders'), yani dile bagli degil."""
    import json
    old = _me_saved(db)
    if not refresh and me_ready(db):
        return old["names"], old["addrs"], old["first"]
    try:
        sent = [str(p) for p in json.loads(_meta(db, "sent_folders") or "[]")]
    except Exception:
        sent = []
    rows = db.execute("select sender, count(*) c from mails where folder like '%Gönderilmiş Öğeler' or folder like '%Sent Items' "
                      "or folder like '%Gesendete Elemente' or folder like '%Elementos enviados' "
                      f"or folder in ({','.join('?' * len(sent))}) "
                      "group by sender order by c desc limit 20", sent).fetchall()
    total = sum(c for _, c in rows) or 1
    names, addrs = [], []
    for snd, c in rows:
        if c < total * 0.02:          # baskasi adina gonderilen tek tuk mailler sayilmaz
            continue
        nm = re.sub(r"\s*<.*>$", "", snd or "").strip()
        nm = re.sub(r"\s*\(.*\)$", "", nm).strip()
        if nm and nm.lower() not in [n.lower() for n in names]:
            names.append(nm)
        a = smtp_of(snd)
        if a and a.lower() not in addrs:
            addrs.append(a.lower())
    first = sorted({n.split()[0] for n in names if n.split() and len(n.split()[0]) >= 3})
    new = {"names": names, "addrs": addrs, "first": first, "final": bool(names and _meta(db, "full_done"))}
    if new != old:
        try:
            db.execute("insert or replace into meta values ('me', ?)", (json.dumps(new, ensure_ascii=False),))
            db.commit()
        except Exception:
            pass
    return names, addrs, first


_QUOTE = re.compile(r"^\s*(from|von|de|kimden)\s*:", re.I | re.M)

def make_onem(names, addrs, first):
    """SQL'de kullanilacak onem fonksiyonu: '★' bana ozel (az kisili, Kime'de ben), '@' adim geciyor."""
    me = [norm(x) for x in names + addrs if x]
    first_rx = re.compile(r"\b(" + "|".join(re.escape(norm(f)) for f in first) + r")\b") if first else None

    def onem(to_, cc, sender, head):
        snd = norm(sender)
        name = re.sub(r"\s*<.*>$", "", sender or "")
        if not me or any(m in snd for m in me) or AUTO_SENDER.search(snd) or org_name(name):
            return ""
        t = norm(to_)
        rcpt = len([p for p in (to_ or "").split(";") if p.strip()]) + len([p for p in (cc or "").split(";") if p.strip()])
        star = any(m in t for m in me) and rcpt <= MAX_RCPT
        at = False
        if first_rx and head:
            h = head; m = _QUOTE.search(h)
            if m:
                h = h[:m.start()]           # sadece mailin kendi metni, alintilar degil
            at = bool(first_rx.search(norm(h)))
        return ("★" if star else "") + ("@" if at else "")
    return onem


SUBJ_PREFIX = re.compile(r"^\s*((re|fw|fwd|aw|wg|rv|r|tr|sv|vs|ynt|ilt|ileti|yanit|antw|res|enc)\s*(\[\d+\])?\s*:\s*)+", re.I)

def konu_kok(s):
    """RE:/FW:/YNT: gibi onekleri atar: ayni yazisma zincirini bulmak icin."""
    return re.sub(r"\s+", " ", SUBJ_PREFIX.sub("", s or "")).strip().lower()


# cevap bekleniyor mu? (mailin KENDI metninde soru / istek var mi; "bilginize" gibi ise hayir)
FYI = re.compile(r"bilgilerinize|bilginize|bilgi için|bilgi icin|bilgi amaçlı|bilgi amacli|\bfyi\b|for your (information|info|reference)|"
                 r"please be informed|please note|kindly note|zur (info|kenntnis)|para su (información|conocimiento)|"
                 r"para (vuestro|su) conocimiento|no action (is )?required|aksiyon gerekmiyor", re.I)
REQUEST = re.compile(r"lütfen|lutfen|rica (ederim|ediyorum|ederiz)|\w+(m[ıiuü]s[ıiuü]n[ıiuü]z|m[ıiuü]s[ıiuü]n)\b|"
                     r"\b(could|can|would|will) you\b|please|kindly|let (me|us) know|advise|confirm|teyit|onay[ıi]n[ıi]z|onay(lar)?\s*m[ıi]s[ıi]n|"
                     r"dönüş|donus|geri bildirim|feedback|bitte|können sie|koennen sie|por favor|podr[ií]a|asap|acil|urgent|"
                     r"bekliyorum|bekliyoruz|beklemekteyiz|waiting for|need your|awaiting|your (input|approval|comments)", re.I)
NOT_REQUEST = re.compile(r"please (find|see) (attached|enclosed|below)|ekte(ki)?\s|attached please find", re.I)

# her maile otomatik eklenen yazilar (guvenlik uyarisi, gizlilik notu, "yazdirmayin"): icindeki "lutfen/please" istek degildir
_B_DO = ("click", "open", "tıkla", "açma", "klick", "öffne", "clic", "abrir", "abra")
_B_WHAT = ("link", "attach", "eklenti", "ekleri", "enlace", "anhang", "anhänge", "adjunt")
_B_WHO = ("sender", "source", "safe", "trust", "kaynak", "gönderen", "güven", "absender", "sicher", "remitente", "segur")
_B_PRINT = ("print", "yazdır", "imprim", "druck")
_B_GREEN = ("environment", "necessary", "çevre", "ambiente", "umwelt")
_B_SECRET = ("confidential", "gizli", "vertraulich", "confidencial", "in error", "por error", "yanlışlıkla", "irrtümlich", "disclaimer")

_B_OUT = ("outside the organi", "outside of the organi", "outside your organi", "dış bir kaynak", "external email", "external sender", "externe e-mail")

def is_boiler(line):
    if len(line) < 40:
        return False
    l = line.lower()
    has = lambda words: any(w in l for w in words)
    return (len(l) < 200 and has(_B_OUT)) or (has(_B_WHAT) and has(_B_WHO) and has(_B_DO)) or (has(_B_PRINT) and has(_B_GREEN)) or (len(l) >= 100 and has(_B_SECRET))


def strip_boiler(text):
    return "\n".join(l for l in (text or "").splitlines() if not is_boiler(l))


def own_text(body):
    """Mailin kendi metni: alttaki eski mailler ve otomatik uyari/gizlilik yazilari haric."""
    return strip_boiler(split_thread(body or "")[0][1]).strip()


GREET = re.compile(r"^\W*(hi|hello|hey|dear|good (morning|afternoon|day)|merhaba(lar)?|selam(lar)?|sayin|sevgili|günaydin|iyi (günler|akşamlar)|"
                   r"hallo|liebe[rs]?|sehr geehrte[rs]?|guten (tag|morgen)|moin|hola|buenos d[ií]as|buenas( tardes)?|estimad[oa]s?)\b")

def addresses_me(own, first):
    """Mail bana mi sesleniyor? 'Hello Ali', 'Ali Bey,', '@Ali ... rica ederim' -> evet; adimin sadece gecmesi -> hayir."""
    if not first:
        return False
    nm = "(" + "|".join(re.escape(norm(f)) for f in first) + r")\b"
    lines = [re.sub(r"\s*<(mailto:|https?:)[^>]*>", "", l).strip() for l in (own or "").splitlines()]
    lines = [l for l in lines if l]
    for i, l in enumerate(lines):
        n = norm(l)
        if i < 5 and GREET.search(n) and re.search(r"\b" + nm, n[:120]):
            return True
        if i < 3 and len(n) <= 60 and re.search(r"\b" + nm + r"[^,:]{0,25}[,:]?\W*$", n) and re.search(r"[,:;!]$|\b(merhaba|merhabalar|selam|selamlar|günaydin)\b", n):
            return True
        if re.match(r"\W*" + nm + r"(\s+(bey|hanim|abi|hocam))?(\s+(merhaba|merhabalar|selam|selamlar))?\s*[,:]\s*\S", n):
            return True
        if re.search("@'?" + nm, n) and asks(l):
            return True
    return False


def asks(text):
    """1: cevap/aksiyon istiyor gibi, 0: bilgi amacli."""
    t = strip_boiler(text)
    m = _QUOTE.search(t)
    if m:
        t = t[:m.start()]
    t = re.sub(r"https?://\S+", "", t)
    if "?" in t:
        return 1
    if FYI.search(t):
        return 0
    return 1 if REQUEST.search(NOT_REQUEST.sub("", t)) else 0


ONEM_RULES = "8"      # kurallar degisince artir: hepsi yeniden hesaplanir

def fill_onem(db, batch=500, stop=None):
    """Hesaplanmamis (null) maillerin onem isaretini doldurur. Kimlik/kural degistiyse butun maillere yeniden bakar,
    ama sadece sonucu degisenleri yazar (mail metinleri ayni satirda: hepsini yazmak 1,5 GB demek). Donus: yazilan sayisi."""
    import json, time
    me = me_identity(db)
    ver = ONEM_RULES + "|" + json.dumps(me, ensure_ascii=False)
    r = db.execute("select v from meta where k='onem_v'").fetchone()
    full = not r or r[0] != ver
    f = make_onem(*me)
    mine = [norm(x) for x in me[0] + me[1] if x]
    def is_me(sender):
        s = norm(sender)
        return 1 if mine and any(m in s for m in mine) else 0
    def values(r, off_k, off_s):
        own = own_text(r[4])
        on = "" if r[6] in off_k or (off_s and sender_key(r[3]) in off_s) else f(r[1], r[2], r[3], own[:1500])
        ask = 0 if AUTO_SUBJECT.search(r[5] or "") else asks(own)
        if ask and on == "@" and not addresses_me(own, me[2]):
            ask = 2                     # istek var ama bana degil: adim sadece geciyor
        return on, konu_kok(r[5]), is_me(r[3]), ask, r[0]
    n = last = 0
    while not (stop and stop()):
        rows = db.execute("select id, to_, cc, sender, substr(body, 1, 3000), subject, k, onem, kok, ben, ask from mails where "
                          + ("id > ?" if full else "onem is null and id > ?") + " order by id limit ?", (last, batch)).fetchall()
        if not rows:
            if full:
                db.execute("insert or replace into meta values ('onem_v', ?)", (ver,)); db.commit()
            break
        last = rows[-1][0]
        off_k = {r[0] for r in db.execute("select k from onem_off")}      # kullanicinin "bana ozel degil" dedikleri
        off_s = {r[0] for r in db.execute("select addr from sender_off")}
        new = [v for v, r in ((values(r, off_k, off_s), r) for r in rows) if v[:4] != tuple(r[7:11])]
        if new:
            db.executemany("update mails set onem=?, kok=?, ben=?, ask=? where id=?", new); db.commit()
        n += len(new)
        time.sleep(0.005)                   # pencere bu sirada tiklamalara cevap verebilsin
    return n


def sender_key(sender):
    """Gondereni tanimak icin anahtar: adres varsa adres, yoksa ad (kucuk harf)."""
    m = re.search(r"<([^<>]+)>\s*$", sender or "")
    return (m.group(1) if m else re.sub(r"\s*<.*>$", "", sender or "")).strip().lower()


# ---- alttaki (alintilanan) mailler: baslik bloklarini tanir, sadece gosterim icin
_LBL = {"from": "from kimden gönderen de von da", 
        "date": "sent date gönderilme gönderilenler tarih enviado|enviado el|enviada|enviada em|enviados|enviat el|fecha|data|gesendet|datum|envoyé|inviato",
        "to": "to kime para an à a per", "cc": "cc bilgi kk", "subj": "subject konu asunto assunto betreff objet oggetto tema",
        "etc": "importance önem importancia wichtigkeit attachments ekler when where cuándo ubicación"}
_LBL = {w: k for k, v in _LBL.items() for w in v.replace("|", " | ").split(" ") if w and w != "|"}
_LBL.update({"enviado el": "date", "enviada em": "date", "enviat el": "date"})
_HDR = re.compile(r"^[ \t>*]*([^\W\d_]{1,14}(?: [^\W\d_]{2,3})?)[ \t]*\*?:\*?[ \t]*(.*)$")

def _label(line):
    m = _HDR.match(line)
    return (_LBL.get(m.group(1).replace("İ", "i").lower()), m.group(1), m.group(2).strip()) if m else (None, "", "")

def split_thread(body):
    """Govdeyi alt maillere ayirir: [(None, metin), (baslik, metin), ...]. baslik = [(tur, etiket, deger), ...].
    Emin olunmayan yer baslik sayilmaz, metinde oldugu gibi kalir (Kimden + tarih + Kime/CC sart)."""
    lines, out, start, head, i = (body or "").splitlines(), [], 0, None, 0
    while i < len(lines):
        if _label(lines[i])[0] != "from":
            i += 1; continue
        fields, j, end = [list(_label(lines[i]))], i + 1, i + 1
        table = not fields[0][2]                         # tablo bicimi: etiket ve deger ayri satirlarda, arada bos satir
        while j < len(lines) and j < i + 60:
            s = lines[j].strip()
            if not s:
                if not table:
                    break
                j += 1; continue
            k, lab, val = _label(lines[j])
            if k and k != "from" and k not in [f[0] for f in fields if f[0] != "etc"]:
                if fields[-1][0] in ("subj", "etc") and k != "etc":
                    break
                fields.append([k, lab, val])
            elif not fields[-1][2] or fields[-1][0] in ("to", "cc"):
                fields[-1][2] = (fields[-1][2] + " " + s).strip()      # alt satira tasan liste
            else:
                break
            j += 1; end = j
        kinds = [f[0] for f in fields]
        if "date" in kinds and ("to" in kinds or "cc" in kinds) and "subj" in kinds and fields[0][2]:
            out.append((head, "\n".join(lines[start:i])))
            head, start, i = [tuple(f) for f in fields], end, end
        else:
            i += 1
    out.append((head, "\n".join(lines[start:])))
    return out


_BLANK = re.compile(r"[\s\u200b-\u200f\u2060\ufeff]*")

def tidy_blank(text):
    """Sadece gosterim icin: art arda bos satirlari teke indirir, bastaki ve sondakileri atar. Yazilara dokunmaz."""
    out = []
    for l in (text or "").splitlines():
        if not _BLANK.fullmatch(l):
            out.append(l)
        elif out and out[-1]:
            out.append("")
    return "\n".join(out[:-1] if out and not out[-1] else out)


def cut_banner(text):
    """Sadece gosterim icin: mailin EN BASINDAKI "dis kaynakli mail, linklere tiklamayin" uyarisini ayirir.
    Donus: (kalan metin, uyari var miydi). Metnin ortasindaki satirlara dokunmaz."""
    lines, i, found = (text or "").splitlines(), 0, False
    while i < len(lines):
        l = lines[i].lower()
        has = lambda words: any(w in l for w in words)
        start = lambda words, n=100: any(w in l[:n] for w in words)     # uyari satirin basinda olmali: once yazi varsa o satir kalir
        if _BLANK.fullmatch(l):
            i += 1; continue
        if len(l) < 300 and (
                (start(_B_OUT) and has(("mail", "posta"))) or
                (start(_B_WHAT, 160) and has(_B_WHO) and start(_B_DO, 160) and has((" not ", "unless", "emin değil", "nicht", "caution", " no ")))):
            found = True; i += 1; continue
        break
    return ("\n".join(lines[i:]), True) if found else (text, False)


_PS = re.compile(r"^\W*(p\.?\s?s\b|not\s*:|note\s*:|nb\s*:|ek\s*:|önemli|important)", re.I)
_LEGAL = re.compile(r"confidential|privileged|gizli|vertraulich|confidencial|data protection|protección de datos|kvkk|gdpr|disclaimer|"
                    r"intended (solely|only|recipient)|registered office|geschäftsführer|handelsregister|unsubscribe", re.I)

def _sentence(l):
    """Imza bilgisi degil de yazilmis bir cumle mi? (4+ kelime ve noktayla bitiyor ya da kelimelerin cogu kucuk harfle basliyor)"""
    if re.search(r"https?:|www\.|@", l):
        return False
    w = re.findall(r"[^\W\d_][^\s]*", l)
    low = sum(x[0].islower() for x in w)
    return len(w) >= 4 and low >= 2 and (bool(re.search(r"[.!:…]\W*$", l)) or (len(w) >= 5 and low >= 0.6 * len(w)))


def fold_tail(text, closing, quote):
    """Sadece gosterim icin: 'Saygilarimla / Ad Soyad' sonrasindaki imza bilgileri ile sondaki gizlilik yazilarini ayirir.
    Donus: (gorunecek metin, katlanacak metin). Emin degilse katlamaz: soru, not, selamlama ya da eski mail varsa hepsi gorunur."""
    lines = (text or "").splitlines()
    full = lambda l: not _BLANK.fullmatch(l)
    legal = lambda l: is_boiler(l) or bool(re.match(r"\W*classification\s*:", l, re.I))
    cut = None
    first = next((i for i, l in enumerate(lines) if full(l)), 0)      # ilk satirdaki "Selamlar," kapanis degil selamlama
    at = [i for i, l in enumerate(lines) if i > first and len(l) <= 60 and closing.search(l)]
    if at:
        j = next((i for i in range(at[-1] + 1, len(lines)) if full(lines[i])), None)
        if j is not None and len(lines[j]) <= 80:
            law = next((i for i, l in enumerate(lines[j + 1:], j + 1) if is_boiler(l) or _LEGAL.search(l)), len(lines))
            rest = [l for i, l in enumerate(lines[j + 1:], j + 1) if full(l) and not legal(l) and (i < law or quote.search(l) or l.lstrip().startswith(">"))]
            bad = lambda l: (_sentence(l) or l.lstrip().startswith(">") or "?" in re.sub(r"https?://\S+", "", l) or quote.search(l) or _PS.search(l) or GREET.search(norm(l))
                             or (len(l) > 200 and not _LEGAL.search(l)))
            if len(rest) <= 25 and not any(bad(l) for l in rest):
                cut = j + 1
    if cut is None:                          # imza belirsiz: sadece en sondaki gizlilik yazilari
        cut = len(lines)
        for i in range(len(lines) - 1, -1, -1):
            if full(lines[i]):
                if not legal(lines[i]):
                    break
                cut = i
    hidden = lines[cut:]
    if not any(full(l) for l in lines[:cut]) or sum(map(full, hidden)) < 1:
        return text, ""
    return "\n".join(lines[:cut]).rstrip(), "\n".join(hidden).strip("\n")


# ---------------------------------------------------------------- mail icindeki tablolar (sadece gosterim)
class _Tables(HTMLParser):
    """HTML'deki tablolari okur: her tablo = [[hucre, ...], ...]. Icinde baska tablo olan (sayfa duzeni icin) tablolar alinmaz."""
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.out, self.st, self.mute = [], [], 0

    def handle_starttag(self, tag, attrs):
        if tag in ("style", "script", "title"):
            self.mute += 1
        elif tag == "table":
            if self.st:
                self.st[-1]["nested"] = True
            t = {"rows": [], "cell": None, "nested": False}
            self.out.append(t); self.st.append(t)
        elif self.st:
            t = self.st[-1]
            if tag == "tr":
                t["cell"] = None; t["rows"].append([])
            elif tag in ("td", "th"):
                a = dict(attrs)
                n = lambda k: max(1, min(60, int(a[k]))) if (a.get(k) or "").isdigit() else 1
                if not t["rows"]:
                    t["rows"].append([])
                t["cell"] = [[], n("colspan"), n("rowspan")]; t["rows"][-1].append(t["cell"])
            elif tag in ("br", "p", "div", "li") and t["cell"]:
                t["cell"][0].append("\n")

    def handle_endtag(self, tag):
        if tag in ("style", "script", "title"):
            self.mute = max(0, self.mute - 1)
        elif self.st and tag == "table":
            self.st.pop()
        elif self.st and tag in ("td", "th", "tr"):
            self.st[-1]["cell"] = None

    def handle_data(self, data):
        if self.st and self.st[-1]["cell"] and not self.mute:
            self.st[-1]["cell"][0].append(re.sub(r"\s+", " ", data))


def html_tables(html):
    """[(duz sirali hucre yazilari, izgara), ...]. En az 2 satir x 2 sutun dolu olanlar; birlesik hucreler yerine oturtulur."""
    p = _Tables()
    try:
        p.feed(html or ""); p.close()
    except Exception:
        return []
    res = []
    for t in p.out:
        if t["nested"]:
            continue
        grid, flat = {}, []
        for y, row in enumerate(t["rows"]):
            x = 0
            for parts, cs, rs in row:
                while (y, x) in grid:
                    x += 1
                txt = "\n".join(s for s in (re.sub(r"[\s\u200b-\u200f\u2060\ufeff]+", " ", l).strip() for l in "".join(parts).split("\n")) if s)
                flat.append(txt)
                for dy in range(rs):
                    for dx in range(cs):
                        grid[y + dy, x + dx] = txt if not dy and not dx else ""
                x += cs
        ys = [y for y in range(len(t["rows"])) if any(v for (a, _), v in grid.items() if a == y)]
        xs = sorted({x for (y, x), v in grid.items() if v})
        rows = [[grid.get((y, x), "") for x in xs] for y in ys]
        if sum(sum(map(bool, r)) >= 2 for r in rows) >= 2 and max(map(len, flat)) <= 600:
            res.append((flat, rows))
    return res


_SKIP = re.compile(r"\s*<(?:https?:|mailto:|tel:|file:|cid:|[^<>\s]+@)[^<>]*>|\[cid:[^\]]*\]|[\s\u200b-\u200f\u2060\ufeff]+")

def _pack(text):
    """Bosluksuz metin + her harfin asil yeri (karsilastirma icin)."""
    out, at, i = [], [], 0
    while i < len(text):
        m = _SKIP.match(text, i)
        if m:
            i = m.end(); continue
        out.append(text[i]); at.append(i); i += 1
    return "".join(out), at


def place_tables(text, tables):
    """Metni parcalara ayirir: [yazi, izgara, yazi, ...]. Tablo ancak hucreleri metinde birebir ve ayni sirada bulunursa yerlesir;
    bulunmazsa metin oldugu gibi kalir."""
    if not tables:
        return [text]
    s, at = _pack(text)
    found = []
    for flat, rows in tables:
        key, pos = _pack("\n".join(flat))[0], 0
        while len(key) >= 6:
            i = s.find(key, pos)
            if i < 0:
                break
            a, b = at[i], at[i + len(key) - 1] + 1
            a = text.rfind("\n", 0, a) + 1 if not text[text.rfind("\n", 0, a) + 1:a].strip() else -1
            e = text.find("\n", b); e = len(text) if e < 0 else e
            if a >= 0 and not _SKIP.sub("", text[b:e]) and not any(a < y and x < e for x, y, _ in found):
                links = [u for u in dict.fromkeys(re.findall(r"<(https?:[^<>\s]*)>", text[a:e])) if u not in text[a:e].replace(f"<{u}>", "")]
                found.append((a, e, (rows, links))); break
            pos = i + 1
    out, p = [], 0
    for a, e, g in sorted(found, key=lambda f: f[0]):
        out += [text[p:a].strip("\n") if p else text[p:a].rstrip("\n"), g]; p = e
    out.append(text[p:].lstrip("\n") if found else text)
    return [x for x in out if x] or [text]


_NUMC = re.compile(r"[-+(]?[€$£%]?\s*\d[\d.,\s]*\)?\s*(%|€|\$|£)?|-|–")

def draw_table(rows, width):
    """Izgarayi esit aralikli yaziyla cizer (sutunlar hizali, sayilar saga dayali, sigmayan hucre alt satira iner)."""
    import textwrap
    n = len(rows[0])
    w = [max(max((len(l) for l in r[x].split("\n")), default=0) for r in rows) for x in range(n)]
    low = [min(36, max((len(q) for r in rows for q in r[x].split()), default=1)) for x in range(n)]    # belge numarasi bolunmesin
    while sum(w) + 3 * (n - 1) > width:                       # en genis sutundan kis; yine sigmazsa yana kayar
        i = max(range(n), key=lambda x: w[x] if w[x] > low[x] else 0)
        if w[i] <= low[i]:
            break
        w[i] -= 1
    right = [sum(bool(_NUMC.fullmatch(r[x])) for r in rows if r[x]) * 2 > sum(bool(r[x]) for r in rows) for x in range(n)]
    out, tall = [], []
    for r in rows:
        cells = [[p for l in c.split("\n") for p in (textwrap.wrap(l, w[x], break_on_hyphens=False) or [""])] for x, c in enumerate(r)]
        h = max(map(len, cells)); tall.append(h > 1)
        out.append([" │ ".join((c[i] if i < len(c) else "").rjust(w[x]) if right[x] else (c[i] if i < len(c) else "").ljust(w[x]) for x, c in enumerate(cells)).rstrip() for i in range(h)])
    rule = "─┼─".join("─" * k for k in w)
    title = not any(_NUMC.fullmatch(c) for c in rows[0]) and not (n == 2 and rows[0][0].endswith(":"))      # ilk satir baslik mi?
    lines = []
    for i, block in enumerate(out):
        lines += block
        if i < len(out) - 1 and ((i == 0 and title) or any(tall[1:])):
            lines.append(rule)
    return "\n".join(lines)


# ---------------------------------------------------------------- numarali yazismalar (transmittal, letter, belge numarasi)
NUM = re.compile(r"(?<![A-Za-z0-9-])(?=[A-Za-z0-9-]*[A-Za-z])[A-Za-z0-9]{2,}(?:-[A-Za-z0-9]{1,8}){1,6}-\d{3,}(?![A-Za-z0-9])")
_LINK = re.compile(r"<[^<>\s]*(?:@|:)[^<>]*>|https?://\S+")
_FWD = re.compile(r"\b(bilgilerinize( sunar(im|iz))?|bilginize|bilgi icin|fyi|for your (kind )?(information|info|reference)|zur (info|kenntnis)|"
                  r"dear (all|colleagues|team)|hi( all)?|hello( all)?|merhaba(lar)?|selam(lar)?|arkadaslar|herkese)\b")
_REPLY = re.compile(r"^\s*(re|aw|ynt|yanit|antw|sv)\s*(\[\d+\])?\s*:", re.I)

def num_of(subject):
    m = NUM.search(subject or "")
    return m[0].upper() if m else ""


def num_kind(num):
    """ABC-TRANSMIT-000123 -> ABC-TRANSMIT; 1234-AB-CD-00045 -> 1234-AB-CD"""
    return num.rsplit("-", 1)[0]


def core_text(subject, body, closing):
    """Mailin asil icerigi (duz yazi). Bastaki bos ya da sadece 'Bilgilerinize' yazan iletme katmanlari atlanir;
    cevaplarda (RE:) sadece bos katman atlanir: kisa bir cevap da cevaptir."""
    reply = bool(_REPLY.search(subject or ""))
    ps = split_thread(body or "")
    for i, (_, p) in enumerate(ps):
        keep = []
        for l in cut_banner(p)[0].splitlines():
            if closing.search(l) and len(l) <= 60 and keep:
                break
            if not is_boiler(l) and not re.search(r"classifi(ed|cation)", l, re.I):
                keep.append(l)
        raw = _LINK.sub(" ", "\n".join(keep)); t = norm(raw)
        w = re.findall(r"\w+", t)
        left = w if reply else re.findall(r"\w+", _FWD.sub(" ", t.replace("ş", "s").replace("ç", "c")))
        if left or i == len(ps) - 1:
            return raw
    return ""


def mail_core(subject, body, closing):
    return tuple(re.findall(r"\w+", norm(core_text(subject, body, closing)))[:250])


def snippet(subject, body, closing, n=160):
    """Listede gosterilecek ilk cumle: selamlama satiri atlanir."""
    ls = [l.strip() for l in core_text(subject, body, closing).splitlines() if l.strip()]
    if len(ls) > 1 and len(ls[0]) < 40 and GREET.search(norm(ls[0])):
        ls = ls[1:]
    return re.sub(r"\s+", " ", " ".join(ls))[:n]


def is_quiet(sender):
    """Sistem ya da ortak kutu mi (Aconex, dokuman kontrol, no-reply)? 'Sessiz' acikken bunlar gizlenir."""
    return 1 if AUTO_SENDER.search(sender or "") or org_name(re.sub(r"\s*<.*>$", "", sender or "")) else 0


def same_core(a, b):
    """Ayni metin mi? Kucuk bicim farklari sorun degil; sayi iceren tek bir fark bile varsa ayri mail sayilir."""
    if a == b:
        return bool(a)
    if len(a) < 8 or len(b) < 8:
        return False
    n = min(len(a), len(b))
    if max(len(a), len(b)) - n > 0.05 * n + 2:
        return False
    from collections import Counter
    x, y = Counter(a[:n - n // 20]), Counter(b[:n - n // 20])
    diff = list(((x - y) + (y - x)).elements())
    return len(diff) <= 0.05 * n and not any(c.isdigit() for w in diff for c in w)


def files_of(attachments):
    """Ek adlari; imza resimleri haric."""
    out = [m[1].strip() for m in re.finditer(r"(.+?\.[A-Za-z0-9]{2,5})(?:, |$)", attachments or "")]
    return [f for f in out if not re.search(r"\.(png|jpe?g|gif|bmp|emz|wmz)$|^~wrd|^image\d*\.", f, re.I)]


def group_copies(mails, closing, cache=None, stop=None):
    """mails: (id, k, received, sender, subject, attachments, body) listesi. Donus: gruplar; her grupta sadece AYNI mailin kopyalari var.
    Ayni sayilmasi icin: ayni numara + ayni metin (ya da hic bir sey eklemeden iletilmis hali) + ekler celismiyor.
    Otomatik bildirimler (Aconex gibi) ayni numara ve ayni baslikla gelen maile baglanir."""
    cache = {} if cache is None else cache
    title = lambda s: re.sub(r"\W+", "", norm((s or "")[NUM.search(s).end():])) if NUM.search(s or "") else re.sub(r"\W+", "", norm(konu_kok(s)))
    by = {}
    for m in sorted(mails, key=lambda m: (m[2] or "", m[0])):
        by.setdefault(num_of(m[4]) or "konu:" + konu_kok(m[4]), []).append(m)
    out = []
    import time
    for n, ms in enumerate(by.values()):
        if stop and stop():
            return out
        if n % 10 == 0:
            time.sleep(0.001)                # arka planda calisirken pencereye yol ver
        groups, notes = [], []
        for m in ms:
            if len(ms) > 1 and AUTO_SENDER.search(m[3] or ""):
                notes.append(m); continue
            files = {f.lower() for f in files_of(m[5])}
            if len(ms) > 1 and m[0] not in cache:
                cache[m[0]] = mail_core(m[4], m[6], closing)
            core = cache.get(m[0], ())
            for g in groups:
                if same_core(core, g["core"]) and (not files or not g["files"] or files <= g["files"] or g["files"] <= files):
                    g["mails"].append(m); g["files"] |= files; break
            else:
                groups.append({"core": core, "files": files, "mails": [m]})
        for m in notes:
            t = title(m[4])
            g = next((g for g in groups if not _REPLY.search(g["mails"][0][4] or "") and title(g["mails"][0][4]) == t), None)
            if g is None:
                g = {"core": ("bildirim", t), "files": set(), "mails": []}; groups.append(g)
            g["mails"].append(m)
        for g in groups:
            g["mails"].sort(key=lambda m: m[2] or "")
        out += groups
    return out


# ---------------------------------------------------------------- yazismalar: hangi yazi hangisine cevap
LV = "1"                 # okuma kurallari degisirse artir: yazilar yeniden okunur
_KINDS = {"L": "letter", "LETTER": "letter", "LTR": "letter", "TQ": "tq", "RFI": "rfi", "MOM": "mom", "NCR": "ncr",
          "TRANSMIT": "transmit", "TRANSMITTAL": "transmit", "TRM": "transmit", "GC": "gc", "E": "email", "TE": "te"}
_RANK = ["letter", "tq", "rfi", "ncr", "mom", "transmit", "gc", "email", "te"]
_PARTY = re.compile(r"^(?:[A-Z0-9]*\d[A-Z0-9]*-)?([A-Z]{2,8})-((?:[A-Z]{2,8}-)+)([A-Z]{1,3})-\d+$")     # 1234-AB-CD-L-0001: AB -> CD
_CHAN = re.compile(r"^([A-Z]{2,12})-([A-Z]{2,12})-\d+$")                                                   # AB-LETTER-000001
_PRE = re.compile(r"^\s*(?:(?:re|fw|fwd|rv|aw|wg|ynt|ilt|antw|sv)\s*:\s*|\[[^\]]*\]\s*|resending\s*:?\s*)+", re.I)
_NO = re.compile(r"(?:mail|letter|communication|transmittal)\s*(?:no|number|nr)\b\.?\s*:?\s*(?=[A-Z0-9])", re.I)
_REFNO = re.compile(r"(?:reference number|(?:your|y/)\s*ref(?:erence)?\b\.?(?:\s*(?:no|number|nr)\b\.?)?)\s*:?\s*$", re.I)
_ANSW = re.compile(r"(?:in (?:reply|response|answer|reaction) to|\b(?:reply|response|answer|responding|replying) to|respond(?:s|ing)? to|cevaben|antwort auf)[^.;]{0,90}$", re.I)
_REFS = re.compile(r"(?:with reference to|in reference to|reference (?:is|was) (?:\w+ )?made(?: to)?|referring to|refer to|further to|following (?:our|your|the)|bezug auf|istinaden)[^.;]{0,140}$", re.I)
_DUE = re.compile(r"(?:respond|reply|response required) by:?\s+(?:[A-Za-z]+,?\s+)?(?:(\d{1,2})\s+([A-Za-z]{3,9})|([A-Za-z]{3,9})\s+(\d{1,2})),?\s+(20\d\d)", re.I)
_MON = {m: i for i, m in enumerate("jan feb mar apr may jun jul aug sep oct nov dec".split(), 1)}


def let_kind(n):
    """Yazi turu ('' = mektup/transmittal gibi bir yazi numarasi degil)."""
    c = n.rsplit("-", 2)[-2]
    if c in ("L", "E", "TE"):                 # tek harfli kodlar cizim numaralarinda da var: taraflar sart
        return _KINDS[c] if _PARTY.match(n) else ""
    return _KINDS.get(c, "")


def let_sides(n):
    """(yazan, alici); bilinmiyorsa bos."""
    m = _PARTY.match(n)
    if m:
        return m[1], m[2].strip("-").replace("-", ", ")
    m = _CHAN.match(n)
    return (m[1], "") if m and m[2] in _KINDS else ("", "")


def let_key(n):
    """Ayni numaranin iki yazilisi (basta proje kodu olmadan, sifir sayisi farkli) ayni anahtara duser."""
    m = _PARTY.match(n); a, s = n.rsplit("-", 1)
    return (n[m.start(1):m.end(3)] if m else a) + "-" + str(int(s))


def let_parse(subject, sender, body):
    """Bir maildeki yazi: {o: kendi numaralari, r: [[numara, bag]], t: baslik, d: son cevap gunu}. Yazi degilse None.
    bag: re = konuda/kutuda acikca cevap, an = metinde 'in reply to', rf = metinde 'with reference to', fw = iletme, rs = yeniden gonderim."""
    s = subject or ""; p = _PRE.match(s); t = s[p.end():] if p else s
    ms = [m for m in NUM.finditer(t.upper()) if let_kind(m[0])]
    if not ms:
        return None
    if ms[0].start() > 3 and not (AUTO_SENDER.search(sender or "") and re.search(r"\s[-–]\s*$", t[:ms[0].start()])):
        return None
    own, end, i = [ms[0][0]], ms[0].end(), 1
    while i < len(ms) and re.fullmatch(r"[\s:;,\-–]*", t[end:ms[i].start()]):
        a, b = let_sides(own[0])[0], let_sides(ms[i][0])[0]
        if a and b and a != b:
            break                                      # iki ayri tarafin numarasi: kendi numarasi degil
        own.append(ms[i][0]); end = ms[i].end(); i += 1
    refs, title, prev, side = {}, t[end:].strip(" :-–"), end, let_sides(own[0])[0]
    for m in ms[i:]:
        g, n = t[prev:m.start()], m[0]; prev = m.end()
        if n in own:
            continue
        same = side and let_sides(n)[0] == side
        refs.setdefault(n, "re" if re.search(r"\b(?:re|aw|ynt)\s*:", g, re.I) else "rs" if same and re.search(r"resend|re-?issu", g, re.I)
                        else "fw" if re.search(r"\bfwd?\s*:", g, re.I) else "re" if re.search(r"\b(?:re?pl?a?y|replies|response|responding|answer|reminder|comments? (?:to|on)|cevab\w*)\b", g, re.I) else "rf")
    b = body or ""; up = b.upper(); keys = {let_key(n) for n in own}; seg = (0, min(len(b), 30000))
    marks = [(m.start(), let_key(x[0]) in keys) for m in _NO.finditer(b) for x in [NUM.match(up, m.end())] if x and let_kind(x[0])]
    j = next((j for j, x in enumerate(marks) if x[1]), None)       # yazinin kendi bolumu; altindaki eski yazilar karismasin
    if j is not None:
        seg = (marks[j][0], next((x[0] for x in marks[j + 1:] if not x[1]), min(len(b), marks[j][0] + 30000)))
    elif marks:
        seg = (0, marks[0][0])
    for m in NUM.finditer(up, *seg):
        n = m[0]
        if not let_kind(n) or let_key(n) in keys or n in refs:
            continue
        w = re.sub(r"\s+", " ", b[max(seg[0], m.start() - 200):m.start()])
        c = "re" if _REFNO.search(w) else "an" if _ANSW.search(w) else "rf" if _REFS.search(w) else ""
        if c:
            refs[n] = c
    m = _DUE.search(b, *seg); due = ""
    if m:
        try:
            due = f"{int(m[5]):04d}-{_MON[(m[2] or m[3])[:3].lower()]:02d}-{int(m[1] or m[4]):02d}"
        except KeyError:
            pass
    return {"o": own, "r": [[a, c] for a, c in refs.items()], "t": title, "d": due}


def let_read(db, progress=None, stop=None):
    """Henuz okunmamis mailleri okuyup sonucu saklar (sadece kendi veritabanimiza). Ilk sefer uzun, sonra aninda."""
    import json, time
    db.execute("create table if not exists letters (k text primary key, v text, j text)")
    done = {k for k, in db.execute("select k from letters where v=?", (LV,))}
    todo = [(i, k) for i, k, s in db.execute("select id, k, subject from mails indexed by ix_mails_liste order by received desc") if k not in done and num_of(s)]
    for a in range(0, len(todo), 100):
        if stop and stop():
            return False
        part, out = todo[a:a + 100], []
        for n, (k, s, f, b) in enumerate(db.execute(f"select k, subject, sender, substr(body, 1, 120000) from mails where id in ({','.join('?' * len(part))})", [i for i, _ in part]).fetchall()):
            x = let_parse(s, f, b); out.append((k, LV, json.dumps(x, ensure_ascii=False) if x else ""))
            if n % 10 == 0:
                time.sleep(0.001)                # pencereye yol ver
        with db:
            db.executemany("insert or replace into letters values (?,?,?)", out)
        if progress:
            progress(min(len(todo), a + 100), len(todo))
    return True


def let_build(rows):
    """rows: (k, received, sender, j) eskiden yeniye. Donus: {anahtar: yazi}; her yazinin 'up' alaninda ust yazisi ve bagi var."""
    import json
    par = {}
    def root(x):
        while par.setdefault(x, x) != x:
            par[x] = par[par[x]]; x = par[x]
        return x
    data, side = [], {}
    def join(a, b):
        a, b = root(a), root(b)
        if a != b and not (side.get(a) and side.get(b) and side[a] != side[b]):
            par[b] = a; side[a] = side.get(a) or side.get(b, "")
    for k, rec, snd, j in rows:
        x = json.loads(j)
        for n in x["o"] + [n for n, _ in x["r"]]:
            side.setdefault(root(let_key(n)), let_sides(n)[0])
        data.append((k, rec or "", snd or "", x))
    for k, rec, snd, x in data:
        o = let_key(x["o"][0])
        for n in x["o"][1:] + [n for n, c in x["r"] if c == "rs"]:
            join(o, let_key(n))
    it = {}
    for k, rec, snd, x in data:
        r = root(let_key(x["o"][0]))
        e = it.setdefault(r, {"id": r, "nums": [], "date": rec, "title": "", "due": "", "refs": {}, "mails": [], "up": None, "how": "", "kids": []})
        e["nums"] += [n for n in x["o"] if n not in e["nums"]]
        e["mails"].append((k, rec, snd)); e["title"] = e["title"] or x["t"]; e["due"] = e["due"] or x["d"]
        for n, c in x["r"]:
            q = root(let_key(n))
            if q != r and ["re", "an", "rf", "fw", "rs"].index(c) < ["re", "an", "rf", "fw", "rs", ""].index(e["refs"].get(q, ("", ""))[0]):
                e["refs"][q] = (c, n)
    for e in it.values():
        ks = {let_kind(n) for n in e["nums"]}; e["kind"] = next(k for k in _RANK if k in ks)
        sd = sorted((let_sides(n) for n in e["nums"]), key=lambda s: (not s[0], not s[1])); e["from"], e["to"] = sd[0]
    for e in it.values():
        best = None
        for q, (c, n) in e["refs"].items():
            u = it.get(q)
            if not u or (c != "re" and u["date"][:10] > e["date"][:10]):
                continue
            other = not (e["from"] and u["from"]) or e["from"] != u["from"]
            how = ("reply" if other else "next") if c in ("re", "an") else "ref"
            v = ({"reply": 2, "next": 1, "ref": 0}[how], c == "re", u["date"])
            if best is None or v > best[0]:
                best = (v, q, how)
        if best:
            q = best[1]; seen = {e["id"]}                # dongu olmasin
            while q and q not in seen:
                seen.add(q); q = it[q]["up"]
            if not q:
                e["up"], e["how"] = best[1], best[2]; it[best[1]]["kids"].append(e["id"])
    for e in it.values():
        e["kids"].sort(key=lambda q: it[q]["date"])
        e["answered"] = any(it[q]["how"] == "reply" for q in e["kids"])
    return it


# ---------------------------------------------------------------- yeni surum var mi? (sadece surum numarasini okur, veri gondermez)
def newer(tag, mine=VERSION):
    n = lambda s: tuple(int(x) for x in re.findall(r"\d+", s or "")[:3])
    return bool(n(tag)) and n(tag) > n(mine)


def latest_version():
    """Windows'un kendi baglantisini kullanir: sirket vekil sunucusu ve sertifika denetimi Windows ayarlariyla ayni olur.
    Nesne CoUninitialize'dan ONCE birakilmali (hata olsa da); yoksa ayni pencerede ikinci sorgu calismiyor."""
    import json, time, pythoncom, win32com.client
    pythoncom.CoInitialize()
    h, tag, err = None, "", ""
    try:
        h = win32com.client.Dispatch("MSXML2.XMLHTTP.6.0")
        h.open("GET", LATEST_API + f"?t={int(time.time())}", False)       # ?t: Windows onbellegindeki eski cevap gelmesin
        h.setRequestHeader("Accept", "application/vnd.github+json")
        h.send()
        if h.status == 200:
            tag = str(json.loads(h.responseText).get("tag_name") or "")
    except Exception as e:
        err = str(e)
    h = None
    pythoncom.CoUninitialize()
    if err:
        raise OSError(err)
    return tag


# ---------------------------------------------------------------- yedek: sadece kullanicinin kendi yazdiklari (mailler degil)
BACKUP_NAME = "Inbox Radar - Yedek "
BACKUP_TABLES = ("notes", "tags", "actions", "saved", "dismissed", "snoozed", "onem_off", "sender_off", "ai_log")

def backup(folder, keep=30):
    """Yedegi yazar, son `keep` tanesini tutar. Donus: dosya yolu; yedeklenecek bir sey yoksa ''."""
    import json, datetime as dt
    db = connect(readonly=True)
    try:
        out = {}
        for t in BACKUP_TABLES:
            cols = [r[1] for r in db.execute(f"pragma table_info({t})") if not (r[1] == "id")]
            rows = [dict(zip(cols, r)) for r in db.execute(f"select {', '.join(cols)} from {t}")]
            if t == "ai_log":                # gonderilen mail metni yedege girmez; mail numaralari kalici anahtara cevrilir
                for r in rows:
                    ids = [int(x) for x in re.findall(r"\d+", r["ids"] or "")]
                    r["ids"] = [x[0] for x in db.execute(f"select k from mails where id in ({','.join('?' * len(ids))})", ids)] if ids else []
                    r["sent"] = ""
            out[t] = rows
    finally:
        db.close()
    if not any(out.values()):
        return ""
    os.makedirs(folder, exist_ok=True)
    now = dt.datetime.now()
    path = os.path.join(folder, f"{BACKUP_NAME}{now:%Y-%m-%d %H%M}.json")
    with open(path + ".tmp", "w", encoding="utf-8") as f:
        json.dump({"surum": 1, "tarih": f"{now:%Y-%m-%d %H:%M}", "tablolar": out}, f, ensure_ascii=False, indent=1)
    os.replace(path + ".tmp", path)          # yarim dosya kalmasin
    mine = sorted(f for f in os.listdir(folder) if re.fullmatch(re.escape(BACKUP_NAME) + r"\d{4}-\d\d-\d\d \d{4}\.json", f))
    for f in mine[:-keep]:
        try:
            os.remove(os.path.join(folder, f))
        except OSError:
            pass
    return path


def restore(db, path):
    """Yedekte olup burada olmayanlari ekler; buradakileri silmez ve degistirmez. Donus: eklenen kayit sayisi."""
    import json
    with open(path, encoding="utf-8") as f:
        data = json.load(f)["tablolar"]
    n = 0
    try:
        for t in BACKUP_TABLES:
            have = {r[1] for r in db.execute(f"pragma table_info({t})")} - {"id"}
            for r in data.get(t, []):
                r = {c: v for c, v in r.items() if c in have}
                if t == "ai_log":
                    if db.execute("select 1 from ai_log where at is ? and k is ? and app is ?", (r.get("at"), r.get("k"), r.get("app"))).fetchone():
                        continue
                    ks = r.get("ids") or []
                    r["ids"] = ",".join(str(x[0]) for x in db.execute(f"select id from mails where k in ({','.join('?' * len(ks))})", ks)) if ks else ""
                if t == "notes":
                    db.execute("delete from notes where k=? and text=''", (r.get("k"),))
                n += db.execute(f"insert or ignore into {t} ({', '.join(r)}) values ({', '.join('?' * len(r))})", list(r.values())).rowcount
        db.commit()
    except Exception:
        db.rollback(); raise
    return n


def smtp_of(sender):
    m = re.search(r"<([^<>]+@[^<>]+)>\s*$", sender or "")
    return m.group(1) if m else ""

# Kelime icinde (parca) arama icin trigram indeksi: "plan" -> "planlama"
FTS_VERSION = "2-trigram"
FTS_SCHEMA = """
create virtual table if not exists mails_fts using fts5(
    subject, sender, recipients, attachments, body,
    content='', tokenize='trigram remove_diacritics 1'
);
"""

_TR = str.maketrans({"İ": "i", "I": "i", "ı": "i"})

def norm(s):
    """Turkce harf farklarini kaldirir: Iı/İi -> i. (ş,ğ,ü,ö,ç'yi FTS kendisi sadelestirir.)"""
    return (s or "").translate(_TR).lower()


def connect(readonly=False):
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    if readonly:
        db = sqlite3.connect(f"file:{DB_PATH}?mode=ro", uri=True, check_same_thread=False)
    else:
        db = sqlite3.connect(DB_PATH)
        db.execute("pragma journal_mode=wal")
        db.executescript(SCHEMA)
        ensure_columns(db)
        db.commit()
        db.execute("pragma busy_timeout=5000")
        ensure_fts(db)
    db.execute("pragma busy_timeout=5000")
    return db


def ensure_columns(db):
    have = {r[1] for r in db.execute("pragma table_info(mails)")}
    for col, decl in EXTRA_COLUMNS.items():
        if col not in have:
            db.execute(f"alter table mails add column {col} {decl}")
    db.execute("create index if not exists ix_mails_kok on mails(kok, received)")
    db.execute("create index if not exists ix_mails_unread on mails(received) where unread = 1")
    db.execute("create index if not exists ix_mails_sender on mails(sender, store)")          # gonderen/posta kutusu sayimlari
    # liste/Kisiler/Gruplar: mail metnini diskten okumadan sadece indeksten gelsin
    db.execute("create index if not exists ix_mails_liste on mails(received, ben, sender, subject, kok, k, store, folder, unread, onem)")
    db.execute("create index if not exists ix_mails_ben on mails(received, to_) where ben = 1")
    db.execute("create index if not exists ix_mails_yeni on mails(id) where onem is null")    # isareti hesaplanacaklar


def _fts_row(m):
    rec = " ".join(m.get(k) or "" for k in ("to_", "cc", "to_smtp", "cc_smtp"))
    return (norm(m["subject"]), norm(m["sender"]), norm(rec), norm(m["attachments"]), norm(m["body"]))


def ensure_fts(db):
    """Arama indeksi eski surumse yeniden kurar (mailler tablodan okunur, Outlook'a gerek yok)."""
    r = db.execute("select v from meta where k='fts_version'").fetchone()
    if r and r[0] == FTS_VERSION:
        return
    db.execute("drop table if exists mails_fts")
    db.executescript(FTS_SCHEMA)
    cur = db.execute("select id, subject, sender, to_, cc, attachments, body, to_smtp, cc_smtp from mails")
    keys = ("id", "subject", "sender", "to_", "cc", "attachments", "body", "to_smtp", "cc_smtp")
    while True:
        batch = cur.fetchmany(1000)
        if not batch:
            break
        db.executemany("insert into mails_fts (rowid, subject, sender, recipients, attachments, body) values (?,?,?,?,?,?)",
                       [(row[0],) + _fts_row(dict(zip(keys, row))) for row in batch])
    db.execute("insert or replace into meta values ('fts_version', ?)", (FTS_VERSION,))
    db.commit()


def _clean(v):
    """Bozuk (tek basina kalmis surrogate) karakterleri '?' yapar."""
    return v.encode("utf-8", "replace").decode("utf-8") if isinstance(v, str) else v


def insert_mail(db, m):
    m = {k: _clean(v) for k, v in m.items()}
    m.setdefault("to_smtp", ""); m.setdefault("cc_smtp", ""); m.setdefault("unread", 0)
    cur = db.execute(
        "insert or ignore into mails (k, entry_id, store_id, store, folder, received, sender, to_, cc, to_smtp, cc_smtp, subject, attachments, body, unread)"
        " values (:k, :entry_id, :store_id, :store, :folder, :received, :sender, :to_, :cc, :to_smtp, :cc_smtp, :subject, :attachments, :body, :unread)", m)
    if cur.rowcount:
        db.execute(
            "insert into mails_fts (rowid, subject, sender, recipients, attachments, body) values (?,?,?,?,?,?)",
            (cur.lastrowid,) + _fts_row(m))
        return True
    return False


def update_recipients(db, mail_id, to_smtp, cc_smtp):
    """Eski maile alici adreslerini ekler; arama indeksini de (eski satiri silip) gunceller."""
    keys = ("subject", "sender", "to_", "cc", "attachments", "body", "to_smtp", "cc_smtp")
    r = db.execute(f"select {', '.join(keys)} from mails where id=?", (mail_id,)).fetchone()
    if not r:
        return
    old = dict(zip(keys, r))
    new = dict(old, to_smtp=_clean(to_smtp), cc_smtp=_clean(cc_smtp))
    db.execute("insert into mails_fts (mails_fts, rowid, subject, sender, recipients, attachments, body)"
               " values ('delete',?,?,?,?,?,?)", (mail_id,) + _fts_row(old))
    db.execute("update mails set to_smtp=?, cc_smtp=? where id=?", (new["to_smtp"], new["cc_smtp"], mail_id))
    db.execute("insert into mails_fts (rowid, subject, sender, recipients, attachments, body) values (?,?,?,?,?,?)",
               (mail_id,) + _fts_row(new))


# Arama dili:  bosluk = VE,  virgul = VEYA,  -kelime = haric,  "tirnak" = aynen (icindeki virgul de aranir)
#              alan:kelime -> sadece o alanda (kimden, konu, kime, ek, metin / from, subject, to, attachment, body)
TOKEN = re.compile(r'-?(?:[^\s,":]+:)?"[^"]*"?|,|[^\s,"]+')
WORD = TOKEN          # (vurgulama icin eski ad)
FIELDS = {"kimden": "sender", "from": "sender", "konu": "subject", "subject": "subject",
          "kime": "recipients", "to": "recipients", "ek": "attachments", "ekler": "attachments",
          "attachment": "attachments", "metin": "body", "icerik": "body", "içerik": "body", "body": "body"}
OPS_AND, OPS_OR, OPS_NOT = set(), set(), set()   # yaziyla baglac yok artik (eski kod uyumu icin bos)
MIN_LEN = 3   # trigram indeksi en az 3 harf ister
_DIGIT_COMMA = re.compile(r"(?<=\d),(?=\d)")


def split_terms(text):
    """Metni terimlere boler: [(grup_no, negatif_mi, alan, kelime)]. Virgul yeni grup (VEYA) baslatir."""
    s = _DIGIT_COMMA.sub("\x00", norm(text))          # 1,5 gibi sayilardaki virgul ayirici degil
    out, g = [], 0
    for tok in TOKEN.findall(s):
        if tok == ",":
            g += 1; continue
        tok = tok.replace("\x00", ",")
        neg = tok.startswith("-") and len(tok) > 1
        if neg:
            tok = tok[1:]
        col = None
        fm = re.match(r'([^\s:"]+):(.*)$', tok)
        if fm and fm.group(1) in FIELDS:
            col, tok = FIELDS[fm.group(1)], fm.group(2)
        w = tok.strip('"').strip() if tok.startswith('"') else tok.strip(".;:!?")
        if w:
            out.append((g, neg, col, w))
    return out


def to_fts_query(text, default_op="AND", field=None):
    """Kullanicinin yazdigini FTS sorgusuna cevirir. Donus: (sorgu, cok_kisa_kelimeler)

    rapor fatura               -> ikisi de gecmeli (bosluk = VE)
    rapor, report              -> biri gecse yeter (virgul = VEYA)
    rapor fatura, report       -> (rapor VE fatura) VEYA report
    -kelime                    -> bu gecmesin
    "Rev 47, Rev 48"           -> tirnak icindeki aynen aranir (virgul dahil)
    kimden:isim konu:plan      -> sadece o alanda ara
    field: filtre kutulari icin varsayilan alan (or. 'sender')
    Her kelime kelimenin ICINDE de aranir: plan -> planlama"""
    groups, neg, short = {}, [], []
    for g, is_neg, col, w in split_terms(text):
        if len(w.replace(" ", "")) < MIN_LEN:
            short.append(w); continue
        col = col or field
        t = '"' + w.replace('"', "") + '"'
        t = f"{col} : {t}" if col else t
        (neg if is_neg else groups.setdefault(g, [])).append(t)
    parts = [" AND ".join(v) if len(v) == 1 else "(" + " AND ".join(v) + ")" for v in groups.values() if v]
    if not parts:
        return None, short
    q = parts[0] if len(parts) == 1 else "(" + " OR ".join(parts) + ")"
    if neg:
        q = "(" + q + ") NOT (" + " OR ".join(neg) + ")"
    return q, short
