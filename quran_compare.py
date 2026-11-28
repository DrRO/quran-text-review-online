#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
quran_compare.py — مقارنة نصوص قرآنية (pptx / docx / xlsx / txt) بالنص المرجعي (Tanzil Uthmani).

الاستخدام:
    python quran_compare.py الدورة_الأولى.pptx الدورة_الثانية.pptx --ref quran-uthmani.txt -o تقرير.xlsx

ما يفعله:
  1) يستخرج مربعات النص من كل ملف ويحدد موضع كل مربع في المصحف.
  2) يرصد: فروق الحروف، فروق التشكيل، فروق المسافات، الآيات الناقصة، المربعات المكررة،
     عدم اتساق أرقام الآيات، والتداخل أو الفجوات بين الملفات.
  3) يكتب تقريرًا في ملف Excel.

المتطلبات:  pip install python-pptx openpyxl        (وللـ docx: pip install python-docx)
"""
import argparse
import bisect
import collections
import difflib
import re
import statistics
import sys
from pathlib import Path

DISCLAIMER_TITLE = "تنبيه منهجي بشأن نتائج الفحص"
DISCLAIMER = ("هذه الأداة وسيلة مساعدة لمقارنة النصوص واكتشاف الاختلافات المحتملة بين الملفات والمرجع المستخدم. "
              "لا تُعد نتائج الفحص اعتمادًا نهائيًا للنص القرآني، ويجب مراجعة الاختلافات والتحقق منها بشريًا "
              "وفق المرجع المعتمد.")

# ───────────────────────── أسماء السور ─────────────────────────
SURA = {}
_names = ("الفاتحة|البقرة|آل عمران|النساء|المائدة|الأنعام|الأعراف|الأنفال|التوبة|يونس|هود|يوسف|الرعد|إبراهيم|الحجر|"
          "النحل|الإسراء|الكهف|مريم|طه|الأنبياء|الحج|المؤمنون|النور|الفرقان|الشعراء|النمل|القصص|العنكبوت|الروم|لقمان|"
          "السجدة|الأحزاب|سبأ|فاطر|يس|الصافات|ص|الزمر|غافر|فصلت|الشورى|الزخرف|الدخان|الجاثية|الأحقاف|محمد|الفتح|"
          "الحجرات|ق|الذاريات|الطور|النجم|القمر|الرحمن|الواقعة|الحديد|المجادلة|الحشر|الممتحنة|الصف|الجمعة|المنافقون|"
          "التغابن|الطلاق|التحريم|الملك|القلم|الحاقة|المعارج|نوح|الجن|المزمل|المدثر|القيامة|الإنسان|المرسلات|النبأ|"
          "النازعات|عبس|التكوير|الانفطار|المطففين|الانشقاق|البروج|الطارق|الأعلى|الغاشية|الفجر|البلد|الشمس|الليل|"
          "الضحى|الشرح|التين|العلق|القدر|البينة|الزلزلة|العاديات|القارعة|التكاثر|العصر|الهمزة|الفيل|قريش|الماعون|"
          "الكوثر|الكافرون|النصر|المسد|الإخلاص|الفلق|الناس").split("|")
for _i, _n in enumerate(_names, 1):
    SURA[_i] = _n
assert len(SURA) == 114


# ───────────────────────── تطبيع النص ─────────────────────────
def skel(s):
    """الهيكل الحرفي: بلا تشكيل أو علامات وقف، مع توحيد الألف والياء والهمزات والتاء المربوطة."""
    out = []
    for ch in s:
        o = ord(ch)
        if ch == " ":
            out.append(" ")
            continue
        if o in (0x200C, 0x200D, 0x200B, 0x200E, 0x200F, 0xFEFF):
            continue
        if 0x610 <= o <= 0x61A or 0x64B <= o <= 0x65F or o == 0x670 or 0x6D6 <= o <= 0x6ED or o == 0x640 \
                or 0x8D3 <= o <= 0x8FF:
            continue
        if ch in "ٱأإآ":
            out.append("ا")
        elif ch in "ىئي":
            out.append("ي")
        elif ch == "ؤ":
            out.append("و")
        elif ch == "ء":
            continue
        elif ch == "ة":
            out.append("ه")
        elif "\u0621" <= ch <= "\u064A":
            out.append(ch)
        else:
            out.append(" ")
    return re.sub(r"\s+", " ", "".join(out)).strip()


# توحيد اصطلاحات الخط بين الخطوط المختلفة (KFGQPC / تنزيل ...) قبل مقارنة التشكيل
_MAP = {0x6E1: 0x652, 0x6DF: 0x652, 0x657: 0x64B, 0x65E: 0x64C, 0x656: 0x64D,
        0x8F0: 0x64B, 0x8F1: 0x64C, 0x8F2: 0x64D}
_VOW2TAN = {0x64E: 0x64B, 0x64F: 0x64C, 0x650: 0x64D}
_MARKS = {0x651, 0x64B, 0x64C, 0x64D, 0x64E, 0x64F, 0x650, 0x652, 0x670, 0x653, 0x6E2, 0x6ED, 0x657, 0x656,
          0x65E, 0x6E1, 0x6DF, 0x654, 0x655, 0x8F0, 0x8F1, 0x8F2}
_ORDER = {0x651: 0, 0x64B: 1, 0x64C: 1, 0x64D: 1, 0x64E: 1, 0x64F: 1, 0x650: 1, 0x652: 2, 0x670: 3, 0x653: 4}


def nv(w):
    """الكلمة بتشكيلها بعد توحيد الاصطلاحات (السكون، التنوين المفتوح، الإقلاب، التطويل، الهمزة على نبرة...)."""
    cl = []
    for ch in w:
        o = ord(ch)
        if o in (0x640, 0x200D):                      # التطويل وواصل الحروف يُعاملان بالمثل
            cl.append([0x640, []])
            continue
        if o in (0x200C, 0x200B, 0xA0, 0x6DE) or 0x6D6 <= o <= 0x6DC or o == 0x6E0 or 0x6E3 <= o <= 0x6EC:
            continue
        if o in _MARKS:
            if cl:
                cl[-1][1].append(o)
            continue
        cl.append([o, []])
    merged = []
    for b, m in cl:                                    # الألف الخنجرية/المدّة على التطويل تنتقل للحرف السابق
        if b == 0x640 and merged:
            merged[-1][1].extend(x for x in m if x in (0x670, 0x653))
            continue
        merged.append([b, m])
    out = []
    for b, m in merged:
        if b == 0x640:
            continue
        iq = (0x6E2 in m) or (0x6ED in m)
        if b == 0x64A and (0x654 in m or 0x655 in m):  # ـيِٕ  →  ئ
            b = 0x626
        elif b == 0x648 and (0x654 in m or 0x655 in m):  # ـوِٕ  →  ؤ
            b = 0x624
        elif b == 0x627 and 0x654 in m:
            b = 0x623
        elif b == 0x627 and 0x655 in m:
            b = 0x625
        m = [x for x in m if x not in (0x654, 0x655, 0x6E2, 0x6ED)]
        if b == 0x623 and 0x653 in m:                  # أٓ  →  ا
            b = 0x627
            m = [x for x in m if x != 0x653]
        m = [_MAP.get(x, x) for x in m]
        if iq:
            m = [_VOW2TAN.get(x, x) for x in m]
        if b == 0x649:
            b = 0x64A
        if b in (0x627, 0x671, 0x64A) and m and set(m) <= {0x652}:
            m = []
        m = sorted(set(m), key=lambda x: _ORDER.get(x, 9))
        out.append(chr(b) + "".join(map(chr, m)))
    return "".join(out)


_MARK_NAMES = {0x64E: "فتحة", 0x64F: "ضمة", 0x650: "كسرة", 0x651: "شدة", 0x652: "سكون", 0x64B: "تنوين فتح",
               0x64C: "تنوين ضم", 0x64D: "تنوين كسر", 0x670: "ألف خنجرية", 0x653: "مدّة"}


def _nm(c):
    return _MARK_NAMES.get(ord(c), c)


def describe(a, b):
    """وصف الفرق بين كلمة المصدر (a) والمرجع (b) بعد التطبيع."""
    parts = []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        x = " + ".join(_nm(c) for c in a[i1:i2])
        y = " + ".join(_nm(c) for c in b[j1:j2])
        if op == "replace":
            parts.append(f"«{x}» بدل «{y}»")
        elif op == "delete":
            parts.append(f"زائد في المصدر: {x}")
        elif op == "insert":
            parts.append(f"ناقص في المصدر: {y}")
    return "؛ ".join(parts)


_VISUAL = set("ءأإؤئ\u0653")


def classify_diacritic(a, b):
    """فروق الهمزة/المدّة غالبًا اصطلاح خط ⇒ تدقيق بصري؛ وغيرها خطأ في التشكيل."""
    sa = "".join(c for c in a if c not in _VISUAL)
    sb = "".join(c for c in b if c not in _VISUAL)
    return "تدقيق بصري" if sa == sb else "خطأ في التشكيل"


# ───────────────────────── المرجع ─────────────────────────
class Ref:
    def __init__(self, path):
        verses = []
        with open(path, encoding="utf-8") as f:
            for line in f:
                m = re.match(r"^(\d+)\|(\d+)\|(.+)$", line.strip())
                if m:
                    verses.append((int(m[1]), int(m[2]), m[3]))
        if len(verses) < 6000:
            sys.exit(f"الملف المرجعي لا يبدو ملف تنزيل كاملًا (وُجدت {len(verses)} آية فقط): {path}")
        bis = None
        for s, a, t in verses:
            if (s, a) == (1, 1):
                bis = [skel(w) for w in t.split()]
        self.words = []
        for s, a, t in verses:
            rw = t.split()
            if a == 1 and s not in (1, 9) and bis and [skel(w) for w in rw[:len(bis)]] == bis:
                rw = rw[len(bis):]                     # تنزيل يضيف البسملة في أول كل سورة
            for w in rw:
                k = skel(w)
                if k:
                    self.words.append((s, a, k, w))
        self.W = [w[2] for w in self.words]
        self.N = len(self.W)
        self.first, self.last = {}, {}
        for i, w in enumerate(self.words):
            self.last[(w[0], w[1])] = i
            self.first.setdefault((w[0], w[1]), i)
        self.idx = collections.defaultdict(list)
        for i, w in enumerate(self.W):
            self.idx[w].append(i)
        self.tri = collections.defaultdict(list)
        for i in range(self.N - 2):
            self.tri[tuple(self.W[i:i + 3])].append(i)
        self.bis = bis

    def lab(self, p):
        w = self.words[max(0, min(p, self.N - 1))]
        return w[0], w[1]

    def name(self, p):
        s, a = self.lab(p)
        return f"{SURA[s]} {a}"


# ───────────────────────── الاستخراج ─────────────────────────
NUM = re.compile(r"[0-9٠-٩۰-۹]+")
_D = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def make_box(file, unit, shape, raw, page=""):
    txt = re.sub(r"[\x0b\n\r\t\xa0]", " ", raw)
    nums = [int(x.translate(_D)) for x in NUM.findall(txt)]
    text = NUM.sub(" ", txt)
    text = re.sub(r"[﴿﴾۝]", " ", text)
    return dict(file=file, unit=unit, shape=shape, raw=txt, nums=nums, text=text, sk=skel(text).split(), page=page)


def extract_pptx(path, args):
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE as T

    def walk(shapes):
        for sh in shapes:
            if sh.shape_type == T.GROUP:
                yield from walk(sh.shapes)
            else:
                yield sh

    allowed = {T.TEXT_BOX, T.PLACEHOLDER} | ({T.AUTO_SHAPE} if args.include_autoshapes else set())
    prs = Presentation(str(path))
    boxes = []
    for si, slide in enumerate(prs.slides, 1):
        page, items = "", []
        for sh in walk(slide.shapes):
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            raw = sh.text_frame.text
            if sh.name == "PgNo":
                continue
            if raw.strip().startswith("الجزء"):
                page = re.sub(r"\s+", " ", raw.replace("\x0b", " ")).strip()
                continue
            if sh.shape_type not in allowed:
                continue
            items.append((sh.name, raw))
        for name, raw in items:
            boxes.append(make_box(path.name, f"شريحة {si}", name, raw, page))
        for b in boxes:
            if b["unit"] == f"شريحة {si}":
                b["slide_no"] = si
    return boxes


def extract_docx(path, args):
    import docx
    d = docx.Document(str(path))
    return [make_box(path.name, f"فقرة {i}", "", p.text) for i, p in enumerate(d.paragraphs, 1) if p.text.strip()]


def extract_txt(path, args):
    boxes = []
    ref_pat = re.compile(r"^(\d+)\|(\d+)\|(.+)$")
    for i, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        m = ref_pat.match(line)
        if m:                                            # صيغة تنزيل: سورة|آية|نص
            b = make_box(path.name, f"{m[1]}:{m[2]}", "", m[3])
            b["nums"] = [int(m[2])]
            boxes.append(b)
        else:
            boxes.append(make_box(path.name, f"سطر {i}", "", line))
    return boxes


def extract_xlsx(path, args):
    from openpyxl import load_workbook
    wb = load_workbook(str(path), read_only=True, data_only=True)
    out = []
    for ws in wb:
        rows = list(ws.iter_rows(values_only=True))
        if len(rows) < 2:
            continue
        head = [str(c).strip() if c is not None else "" for c in rows[0]]
        col = None
        if args.column:
            col = head.index(args.column) if args.column in head else (
                ord(args.column.upper()) - 65 if len(args.column) == 1 else None)
        else:
            for cand in ("النص المستخرج", "النص", "text", "Text"):
                if cand in head:
                    col = head.index(cand)
                    break
            if col is None and len(rows) >= 20:
                lens = [sum(len(str(r[c])) for r in rows[1:] if c < len(r) and r[c] is not None)
                        for c in range(len(head))]
                col = max(range(len(lens)), key=lambda c: lens[c])
        if col is None:
            continue
        cls = head.index("التصنيف الأولي") if "التصنيف الأولي" in head else None
        shape = head.index("اسم الشكل") if "اسم الشكل" in head else None
        slide = head.index("الشريحة") if "الشريحة" in head else None
        for ri, r in enumerate(rows[1:], 2):
            if col >= len(r) or r[col] is None or not str(r[col]).strip():
                continue
            if cls is not None and not str(r[cls] or "").startswith("نص مستقل"):
                continue
            unit = f"شريحة {r[slide]}" if slide is not None and r[slide] is not None else f"صف {ri}"
            out.append(make_box(f"{path.name}:{ws.title}", unit, str(r[shape]) if shape is not None else "",
                                str(r[col])))
            if slide is not None and r[slide] is not None:
                out[-1]["slide_no"] = int(r[slide])
    return out


def extract(path, args):
    ext = path.suffix.lower()
    fn = {".pptx": extract_pptx, ".docx": extract_docx, ".txt": extract_txt, ".md": extract_txt,
          ".xlsx": extract_xlsx, ".xlsm": extract_xlsx}.get(ext)
    if not fn:
        sys.exit(f"صيغة غير مدعومة: {path.name}")
    return fn(path, args)


# ───────────────────────── تحديد الموضع ─────────────────────────
def fuzzy_span(ref, sk):
    votes = collections.Counter()
    for i in range(len(sk) - 2):
        for p in ref.tri.get(tuple(sk[i:i + 3]), []):
            votes[p - i] += 1
    if not votes:
        return None
    st0 = votes.most_common(1)[0][0]
    st, en = max(0, st0 - 4), min(ref.N, st0 + len(sk) + 4)
    rr = ref.W[st:en]
    cov = []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, sk, rr, autojunk=False).get_opcodes():
        if op == "equal":
            cov.append((j1, j2))
        elif op == "replace":
            sj, ok = "".join(sk[i1:i2]), False
            for a in range(j1, j2):
                for b in range(a + 1, j2 + 1):
                    if "".join(rr[a:b]) == sj:
                        cov.append((a, b))
                        ok = True
                        break
                if ok:
                    break
            if not ok:
                cov.append((j1, min(j2, j1 + max(i2 - i1, 1))))
    if not cov:
        return None
    return st + min(c[0] for c in cov), st + max(c[1] for c in cov) - 1


def locate(ref, R):
    W, N = ref.W, ref.N
    cnt = [0] * N
    for r in R:
        r["span"], r["how"] = None, ""
        if not r["sk"]:
            continue
        n = len(r["sk"])
        ex = [p for p in ref.idx.get(r["sk"][0], []) if p + n <= N and W[p:p + n] == r["sk"]]
        r["exact"] = bool(ex)
        if ex:
            r["cands"] = [(p, p + n - 1) for p in ex]
        else:
            fs = fuzzy_span(ref, r["sk"])
            r["cands"] = [fs] if fs else []
        if len(r["cands"]) == 1:
            r["span"], r["how"] = r["cands"][0], "فريد"
            for p in range(r["span"][0], r["span"][1] + 1):
                cnt[p] += 1
    anch = collections.defaultdict(list)
    for r in R:
        if r["span"]:
            anch[r["unit"]].append(r["span"][0])
    # ترتيب الوحدات حسب أول ظهور
    order = {}
    for r in R:
        order.setdefault(r["unit"], len(order))
    ordered = sorted(anch, key=lambda u: order[u])
    keys = [order[u] for u in ordered]
    med = {order[u]: statistics.median(anch[u]) for u in ordered}

    def expected(u):
        o = order[u]
        if o in med:
            return med[o]
        if not keys:
            return 0
        k = bisect.bisect(keys, o)
        if k == 0:
            return med[keys[0]]
        if k == len(keys):
            return med[keys[-1]]
        return (med[keys[k - 1]] + med[keys[k]]) / 2

    amb = sorted([r for r in R if r["sk"] and not r["span"] and r["cands"]], key=lambda r: len(r["cands"]))
    for r in amb:
        e = expected(r["unit"])
        pool = r["cands"]
        if r["nums"]:                                  # رقم الآية في النهاية يحسم الالتباس
            f = [c for c in pool if ref.last[ref.lab(c[1])] == c[1] and ref.lab(c[1])[1] == r["nums"][-1]]
            pool = f or pool
        near = [c for c in pool if abs(c[0] - e) < 1500] or pool
        best = min(near, key=lambda c: (sum(1 for p in range(c[0], c[1] + 1) if cnt[p] > 0), abs(c[0] - e)))
        r["span"], r["how"] = best, "مرجّح بالسياق"
        for p in range(best[0], best[1] + 1):
            cnt[p] += 1
    for r in R:                                        # مربع قصير آخره رقم آية ولم يُعثر عليه
        if r["sk"] and not r["span"] and r["nums"]:
            n, target, e, best = r["nums"][-1], "".join(r["sk"]), expected(r["unit"]), None
            for (su, ay), lp in ref.last.items():
                if ay != n:
                    continue
                for k in range(1, min(8, lp - ref.first[(su, ay)] + 1) + 1):
                    if "".join(W[lp - k + 1:lp + 1]) == target:
                        c = (lp - k + 1, lp)
                        if best is None or abs(c[0] - e) < abs(best[0] - e):
                            best = c
            if best:
                r["span"], r["how"] = best, "بالرقم"
                for p in range(best[0], best[1] + 1):
                    cnt[p] += 1
    return cnt


# ───────────────────────── التحليل ─────────────────────────
def group_runs(L):
    g, cur = [], []
    for i in L:
        if cur and i == cur[-1] + 1:
            cur.append(i)
        else:
            if cur:
                g.append(cur)
            cur = [i]
    if cur:
        g.append(cur)
    return g


def analyze(ref, name, R, skip_marks=False):
    words, last = ref.words, ref.last
    cnt = locate(ref, R)
    out = dict(name=name, boxes=len(R), let=[], dia=[], spc=[], tot=0, nb=0, nok=0, inner=[], unl=[],
               missing=[], dups=[], lo=None, hi=None)
    for r in R:
        if not r["span"]:
            out["unl"].append(r)
            continue
        rw = [w for w in r["text"].replace("\xa0", " ").split() if skel(w)]
        sk = [skel(w) for w in rw]
        a, b = r["span"]
        rf = words[a:b + 1]
        rsk = [x[2] for x in rf]
        for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, sk, rsk, autojunk=False).get_opcodes():
            if op == "equal":
                for q in range(i2 - i1):
                    out["tot"] += 1
                    x, y = rw[i1 + q], rf[j1 + q]
                    if not skip_marks and nv(x) != nv(y[3]):
                        na, nb_ = nv(x), nv(y[3])
                        out["dia"].append((r, y[0], y[1], x, y[3], classify_diacritic(na, nb_), describe(na, nb_)))
            elif op == "replace":
                sjn, sub = "".join(sk[i1:i2]), None
                for aa in range(j1, j2):
                    for bb in range(aa + 1, j2 + 1):
                        if "".join(rsk[aa:bb]) == sjn:
                            sub = (aa, bb)
                            break
                    if sub:
                        break
                if sub:
                    aa, bb = sub
                    left = rsk[j1:aa] + rsk[bb:j2]
                    if left:
                        out["let"].append((r, rf[aa][0], rf[aa][1], "كلمة ناقصة في المصدر", "",
                                           " ".join(x[3] for x in rf[j1:aa] + rf[bb:j2])))
                    out["tot"] += bb - aa
                    st = rf[aa]
                    same = nv("".join(rw[i1:i2])) == nv("".join(x[3] for x in rf[aa:bb]))
                    out["spc"].append((r, st[0], st[1], rw[i1:i2], [x[3] for x in rf[aa:bb]], same))
                else:
                    out["let"].append((r, rf[j1][0], rf[j1][1], "كلمة مختلفة", " ".join(rw[i1:i2]),
                                       " ".join(x[3] for x in rf[j1:j2])))
            elif op == "delete":
                p = rf[min(j1, len(rf) - 1)]
                out["let"].append((r, p[0], p[1], "كلمة زائدة في المصدر", " ".join(rw[i1:i2]), ""))
            elif op == "insert":
                out["let"].append((r, rf[j1][0], rf[j1][1], "كلمة ناقصة في المصدر", "",
                                   " ".join(x[3] for x in rf[j1:j2])))
        if r["nums"]:                                  # اتساق أرقام الآيات (بما فيها الأرقام الداخلية)
            out["nb"] += 1
            ok = True
            refcum, c = [], 0
            for x in rf:
                c += len(x[2].replace(" ", ""))
                refcum.append(c)
            cum = 0
            for t in re.split(r"(\s+)", r["raw"]):
                ts = t.strip()
                if ts and NUM.fullmatch(ts):
                    n = int(ts.translate(_D))
                    qs = [i for i, v in enumerate(refcum) if abs(v - cum) <= 2]
                    if qs:
                        q = min(qs, key=lambda i: abs(refcum[i] - cum))
                        w = rf[q]
                        if not (last[(w[0], w[1])] == a + q and w[1] == n):
                            ok = False
                            out["inner"].append((r, n, f"{SURA[w[0]]} {w[1]}"))
                    else:
                        ok = False
                        out["inner"].append((r, n, "غير محدد"))
                else:
                    cum += len(skel(t).replace(" ", ""))
            out["nok"] += ok
    sp = [r["span"] for r in R if r["span"]]
    if not sp:
        return out
    lo, hi = min(a for a, b in sp), max(b for a, b in sp)
    out["lo"], out["hi"] = lo, hi
    owners = collections.defaultdict(list)
    for r in R:
        if r["span"]:
            for p in range(r["span"][0], r["span"][1] + 1):
                owners[p].append(r)
    for c in group_runs([i for i in range(lo, hi + 1) if cnt[i] == 0]):
        out["missing"].append(c)
    for c in group_runs([i for i in range(lo, hi + 1) if cnt[i] > 1]):
        bx = sorted({(r["unit"], r["shape"], tuple(r["nums"])) for p in c for r in owners[p]})
        out["dups"].append((c, bx))
    out["cnt"] = cnt
    return out


def posmap(ref, R):
    """موضع الكلمة في المرجع ← الكلمة كما كُتبت في المصدر (لمقارنة ملفين متداخلين)."""
    m = {}
    for r in R:
        if not r["span"]:
            continue
        a, b = r["span"]
        rw = [w for w in r["text"].split() if skel(w)]
        sk = [skel(w) for w in rw]
        for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, sk, ref.W[a:b + 1], autojunk=False).get_opcodes():
            if op == "equal":
                for q in range(i2 - i1):
                    m.setdefault(a + j1 + q, rw[i1 + q])
            elif op == "replace":
                m.setdefault(a + j1, "".join(rw[i1:i2]))
    return m



def build_notes(ref, results, pms):
    """ملاحظات التقرير: الفجوات والتداخلات بين الملفات + ملاحظات منهجية."""
    notes = []
    ranked = sorted([o for o in results if o["lo"] is not None], key=lambda o: o["lo"])
    for x, y in zip(ranked, ranked[1:]):
        if y["lo"] > x["hi"] + 1:
            notes.append(f"فجوة بين «{x['name']}» و«{y['name']}»: من {ref.name(x['hi'] + 1)} إلى {ref.name(y['lo'] - 1)} "
                         f"({y['lo'] - x['hi'] - 1} كلمة غير مغطاة).")
    for i in range(len(ranked)):
        for j in range(i + 1, len(ranked)):
            x, y = ranked[i], ranked[j]
            a, b = max(x["lo"], y["lo"]), min(x["hi"], y["hi"])
            if a <= b:
                mx, my = pms[x["name"]], pms[y["name"]]
                common = [p for p in range(a, b + 1) if p in mx and p in my]
                diff = [p for p in common if nv(mx[p]) != nv(my[p])]
                notes.append(f"تداخل بين «{x['name']}» و«{y['name']}»: {ref.name(a)} ← {ref.name(b)} "
                             f"({len(common):,} كلمة مشتركة)، "
                             + ("والنص متطابق بينهما." if not diff else
                                f"وتختلف {len(diff)} كلمة بين الملفين (أولها عند {ref.name(diff[0])})."))
    if not notes:
        notes.append("لا تداخل ولا فجوات بين الملفات.")
    notes += ["", "ملاحظات منهجية:",
              "• الفرق «تدقيق بصري» يخص الهمزة والمدّة وقد يكون اصطلاح خط؛ و«خطأ في التشكيل» فرق حقيقي في الحركات.",
              "• جرى توحيد اصطلاحات الخط (السكون، التنوين المفتوح، الإقلاب، التطويل، الهمزة على نبرة الياء/الواو).",
              "• المقارنة على النص المستخرج لا على الشكل البصري. وشكل النص في الشريحة لا يُفحص.",
              "• المربعات القصيرة المتكررة تُحدَّد مواضعها بالسياق ورقم الآية."]
    return notes

# ───────────────────────── التقرير ─────────────────────────
def write_report(ref, results, pms, out_path, args):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    F = lambda **k: Font(name="Arial", size=k.pop("size", 11), **k)
    QF = Font(name="Traditional Arabic", size=15)
    hf = PatternFill("solid", fgColor="1F3864")
    th = Side(style="thin", color="BFBFBF")
    bd = Border(left=th, right=th, top=th, bottom=th)
    RED, YEL = PatternFill("solid", fgColor="F8CBAD"), PatternFill("solid", fgColor="FFE699")

    wb = Workbook()
    ws = wb.active

    def style_sheet(ws, heads, rows, widths, qcols=(), flag=None):
        ws.sheet_view.rightToLeft = True
        ws.append(heads)
        for c in ws[1]:
            c.font, c.fill, c.border = F(bold=True, color="FFFFFF"), hf, bd
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r in rows:
            ws.append(r)
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(vertical="center", wrap_text=True, horizontal="right")
                c.border, c.font = bd, (QF if c.column in qcols else F())
            if flag:
                v = str(row[flag - 1].value or "")
                row[flag - 1].fill = RED if v.startswith("خطأ") or v in ("نقص", "تكرار", "كلمة زائدة في المصدر",
                                                                      "كلمة مختلفة", "كلمة ناقصة في المصدر") else YEL
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        ws.row_dimensions[1].height = 30

    def where(r):
        return [r["file"], r["unit"], r["shape"], r["page"]]

    H = ["الملف", "الموضع", "اسم الشكل", "الصفحة"]
    # ملخص
    ws.title = "ملخص"
    rows = []
    for o in results:
        rng = f"{ref.name(o['lo'])} ← {ref.name(o['hi'])}" if o["lo"] is not None else "—"
        miss = sum(len(c) for c in o["missing"])
        dup = sum(len(c) for c, _ in o["dups"])
        errs = sum(1 for d in o["dia"] if d[5] == "خطأ في التشكيل")
        vis = len(o["dia"]) - errs
        rows.append([o["name"], o["boxes"], f"{o['tot']:,}", rng, len(o["let"]), errs, vis, len(o["spc"]),
                     f"{miss} كلمة في {len(o['missing'])} موضع", f"{dup} كلمة في {len(o['dups'])} موضع",
                     f"{o['nok']}/{o['nb']}", len(o["unl"])])
    style_sheet(ws, ["الملف", "عدد المربعات", "الكلمات المقارنة", "التغطية", "فروق الحروف", "أخطاء التشكيل",
                     "تدقيق بصري", "فروق المسافات", "نقص", "تكرار", "الترقيم المتسق", "غير محدد الموضع"],
                rows, [34, 12, 14, 42, 12, 12, 12, 12, 22, 22, 14, 14])
    r0 = ws.max_row + 2
    notes = [DISCLAIMER_TITLE + ": " + DISCLAIMER, ""] + build_notes(ref, results, pms)
    for i, t in enumerate(notes):
        c = ws.cell(row=r0 + i, column=1, value=t)
        c.font, c.alignment = F(bold=t.startswith("ملاحظات")), Alignment(horizontal="right", wrap_text=False)

    let_rows, dia_rows, spc_rows, md_rows, unl_rows, num_rows = [], [], [], [], [], []
    for o in results:
        for r, s, a, kind, sw, rw in o["let"]:
            let_rows.append(where(r) + [SURA[s], a, kind, sw, rw])
        for r, s, a, sw, rw, kind, desc in o["dia"]:
            dia_rows.append(where(r) + [SURA[s], a, sw, rw, desc, kind])
        for r, s, a, st, rt, same in o["spc"]:
            spc_rows.append(where(r) + [SURA[s], a, " | ".join(st), " | ".join(rt),
                                        "التصاق كلمتين" if len(st) < len(rt) else "انفصال كلمة واحدة",
                                        "نعم" if same else "لا"])
        for c in o["missing"]:
            s, a = ref.lab(c[0])
            e = ref.lab(c[-1])
            full = [k for k in {ref.lab(p) for p in c} if ref.last[k] - ref.first[k] + 1 ==
                    sum(1 for p in c if ref.lab(p) == k)]
            md_rows.append([o["name"], "", "", "", SURA[s], a, "نقص",
                            f"{ref.name(c[0])} ← {ref.name(c[-1])} ({len(c)} كلمة)"
                            + (f"؛ آيات كاملة غير موجودة: {len(full)}" if full else ""),
                            " ".join(ref.words[p][3] for p in c[:12]) + (" …" if len(c) > 12 else "")])
        for c, bx in o["dups"]:
            s, a = ref.lab(c[0])
            md_rows.append([o["name"], "", "", "", SURA[s], a, "تكرار",
                            f"{ref.name(c[0])} ← {ref.name(c[-1])} ({len(c)} كلمة) في: " +
                            "؛ ".join(f"{u} / {sh}" for u, sh, _ in bx[:4]),
                            " ".join(ref.words[p][3] for p in c[:12]) + (" …" if len(c) > 12 else "")])
        for r in o["unl"]:
            unl_rows.append(where(r) + [r["raw"][:150]])
        for r, n, got in o["inner"]:
            num_rows.append(where(r) + [n, got])
    sheets = [("فروق الحروف", H + ["السورة", "الآية", "النوع", "في المصدر", "في المرجع"], let_rows,
               [30, 14, 18, 20, 12, 8, 22, 28, 28], (8, 9), 7),
              ("فروق التشكيل", H + ["السورة", "الآية", "في المصدر", "في المرجع", "وصف الفرق", "التصنيف"], dia_rows,
               [30, 14, 18, 20, 12, 8, 20, 20, 50, 16], (7, 8), 10),
              ("فروق المسافات", H + ["السورة", "الآية", "في المصدر", "في المرجع", "النوع", "التشكيل متطابق؟"],
               spc_rows, [30, 14, 18, 20, 12, 8, 26, 26, 20, 14], (7, 8), None),
              ("نقص وتكرار", ["الملف", "", "", "", "السورة", "الآية", "النوع", "التفاصيل", "الكلمات"], md_rows,
               [30, 4, 4, 4, 12, 8, 10, 70, 50], (9,), 7),
              ("غير محدد الموضع", H + ["النص"], unl_rows, [30, 14, 18, 20, 80], (5,), None),
              ("ترقيم الآيات", H + ["الرقم المكتوب", "نهاية الآية في المرجع"], num_rows, [30, 14, 18, 20, 14, 24],
               (), None)]
    for title, heads, rws, widths, qc, flag in sheets:
        if rws:
            style_sheet(wb.create_sheet(title), heads, rws, widths, qc, flag)
    wb.save(out_path)


# ───────────────────────── التشغيل ─────────────────────────
def find_ref(path=None):
    cands = [path] if path else [Path(__file__).with_name("quran-uthmani.txt"), Path("quran-uthmani.txt")]
    return next((Path(c) for c in cands if c and Path(c).exists()), None)


def run_comparison(files, ref_path, output=None, include_autoshapes=False, skip_diacritics=False, column=None,
                   log=print):
    """يشغّل المقارنة ويعيد (ref, results, pms)، ويكتب تقرير Excel إن حُدد output."""
    args = argparse.Namespace(include_autoshapes=include_autoshapes, column=column)
    ref = Ref(ref_path)
    log(f"المرجع: {Path(ref_path).name} — {ref.N:,} كلمة")
    results, pms = [], {}
    for f in files:
        p = Path(f)
        log(f"استخراج النص من {p.name} …")
        groups = collections.OrderedDict()
        for b in extract(p, args):
            groups.setdefault(b["file"], []).append(b)
        for name, R in groups.items():
            log(f"مقارنة {name} ({len(R)} مربعًا) …")
            o = analyze(ref, name, R, skip_diacritics)
            results.append(o)
            pms[name] = posmap(ref, R)
    if output:
        log("كتابة التقرير …")
        write_report(ref, results, pms, output, args)
    return ref, results, pms


def summarize(ref, results, pms, limit=300):
    """ملخص قابل للتحويل إلى JSON لعرضه في الواجهة."""
    def loc(r):
        return {"file": r["file"], "unit": r["unit"], "shape": r["shape"], "page": r["page"]}
    files = []
    for o in results:
        errs = [d for d in o["dia"] if d[5] == "خطأ في التشكيل"]
        files.append(dict(
            name=o["name"], boxes=o["boxes"], words=o["tot"],
            range=(f"{ref.name(o['lo'])} ← {ref.name(o['hi'])}" if o["lo"] is not None else "—"),
            counts=dict(letters=len(o["let"]), marks=len(errs), visual=len(o["dia"]) - len(errs),
                        spacing=len(o["spc"]), missing=len(o["missing"]), dups=len(o["dups"]),
                        unlocated=len(o["unl"]), numbers_ok=o["nok"], numbers_total=o["nb"]),
            letters=[dict(loc(r), sura=SURA[s], ayah=a, kind=k, src=x, ref=y) for r, s, a, k, x, y in o["let"][:limit]],
            marks=[dict(loc(r), sura=SURA[s], ayah=a, src=x, ref=y, desc=dsc, kind=k)
                   for r, s, a, x, y, k, dsc in o["dia"][:limit]],
            spacing=[dict(loc(r), sura=SURA[s], ayah=a, src=" | ".join(st), ref=" | ".join(rt),
                          kind="التصاق كلمتين" if len(st) < len(rt) else "انفصال كلمة واحدة")
                     for r, s, a, st, rt, same in o["spc"][:limit]],
            missing=[dict(where=f"{ref.name(c[0])} ← {ref.name(c[-1])}", words=len(c),
                          text=" ".join(ref.words[p][3] for p in c[:12])) for c in o["missing"][:limit]],
            dups=[dict(where=f"{ref.name(c[0])} ← {ref.name(c[-1])}", words=len(c),
                       boxes="؛ ".join(f"{u} / {sh}" for u, sh, _ in bx[:4])) for c, bx in o["dups"][:limit]],
            unlocated=[dict(loc(r), text=r["raw"][:120]) for r in o["unl"][:limit]],
            numbers=[dict(loc(r), written=n, found=g) for r, n, g in o["inner"][:limit]]))
    return dict(files=files, notes=build_notes(ref, results, pms),
                disclaimer=dict(title=DISCLAIMER_TITLE, text=DISCLAIMER))


def main():
    ap = argparse.ArgumentParser(description="مقارنة ملفات قرآنية بنص تنزيل العثماني")
    ap.add_argument("files", nargs="+", help="ملفات pptx / docx / xlsx / txt")
    ap.add_argument("--ref", default=None, help="مسار quran-uthmani.txt (الافتراضي: بجوار السكريبت أو المجلد الحالي)")
    ap.add_argument("-o", "--output", default="تقرير_مقارنة_المصحف.xlsx")
    ap.add_argument("--column", help="اسم أو حرف عمود النص في ملفات xlsx (الافتراضي: كشف تلقائي)")
    ap.add_argument("--include-autoshapes", action="store_true",
                    help="تضمين الأشكال الجاهزة (AutoShape) كمربعات آيات؛ الافتراضي يستبعدها لأنها عناوين جانبية")
    ap.add_argument("--skip-diacritics", action="store_true", help="مقارنة الحروف والمسافات فقط دون التشكيل")
    a = ap.parse_args()
    refp = find_ref(a.ref)
    if not refp:
        sys.exit("لم أجد ملف المرجع quran-uthmani.txt؛ حدده بالخيار --ref (حمّله من tanzil.net).")
    ref, results, pms = run_comparison(a.files, refp, a.output, a.include_autoshapes, a.skip_diacritics, a.column)
    for o in results:
        errs = sum(1 for d in o["dia"] if d[5] == "خطأ في التشكيل")
        rng = f"{ref.name(o['lo'])} ← {ref.name(o['hi'])}" if o["lo"] is not None else "—"
        print(f"\n■ {o['name']}: {o['boxes']} مربعًا | {rng}\n"
              f"   حروف: {len(o['let'])} | تشكيل: {errs} (+{len(o['dia']) - errs} تدقيق بصري) | "
              f"مسافات: {len(o['spc'])} | نقص: {len(o['missing'])} | تكرار: {len(o['dups'])} | "
              f"ترقيم: {o['nok']}/{o['nb']} | غير محدد: {len(o['unl'])}")
    print(f"\nتم حفظ التقرير: {a.output}")
    print(f"\n{DISCLAIMER_TITLE}: {DISCLAIMER}")


if __name__ == "__main__":
    main()
