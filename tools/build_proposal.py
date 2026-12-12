# -*- coding: utf-8 -*-
"""Fill the IGTC research-proposal form for the SATE earthquake-inspection system.

The product is positioned at TRL 4. The six-month job is optimization with the
employer's data. Fees follow instruction 1404: Si = B * n1..n6, overhead 20%,
balasari 15% of (personnel + overhead).
"""

from __future__ import annotations

import shutil
import sys
from copy import deepcopy
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parents[1]
PROPOSAL_DIR = Path(
    r"C:\Users\asus\Documents\companies\petro pala toos\proposals\1405"
    r"\شرکت انتقال گاز ایران"
    r"\سامانه ارزیابی خودکار و بلادرنگ- 8 میلیارد تومان"
)
RAW_NAME = "پروپوزال خام.docx"
OUT_NAME = "پروپوزال-نهایی-سامانه-ارزیابی-خودکار-و-بلادرنگ.docx"

HOURS = 176
TITLE_FA = (
    "سامانه ارزیابی خودکار و بلادرنگ اولویت‌بندی بازرسی خطوط لوله انتقال گاز "
    "پس از زمین‌لرزه‌های بزرگ در فلات ایران"
)
TITLE_EN = (
    "Automated and real-time assessment system for prioritization for gas "
    "transmission pipeline inspection following major earthquakes in the Iranian plateau"
)
SUMMARY = (
    "سامانه ارزیابی خودکار و بلادرنگ اولویت‌بندی بازرسی خطوط لوله پس از زمین‌لرزه، "
    "با بلوغ فناوری TRL 4 موجود است. موضوع این قرارداد بهینه‌سازی همان محصول با داده‌های "
    "شبکه خطوط، تأسیسات و رویه بازرسی شرکت انتقال گاز ایران است. دامنه کار کالیبراسیون "
    "شدت و آسیب، اولویت بازرسی، اطلاع‌رسانی و انطباق وب و اپلیکیشن را در بر می‌گیرد. "
    "مدت اجرا شش ماه و خروجی، سامانه بهینه‌شده به همراه آموزش و مستندات است."
)

# Table 1 of instruction 1404. Columns: 0-4, 5-7, 8-11, 12-15, 16-20, 21-25, 26-30, 31+.
RATES = {
    "phd": [940309, 1059979, 1179660, 1316433, 1470299, 1658361, 1812226, 1983196],
    "msc": [638318, 737607, 836907, 950380, 1078048, 1234073, 1361741, 1503582],
}

COMPANY_ADDRESS = "تهران، خیابان حافظ، خیابان رودسر، پلاک ۸، کدپستی ۱۵۹۳۶۵۵۳۷۴، تلفن و نمابر ۰۲۱۸۸۹۱۸۵۳۰"


def money(value) -> int:
    return int(Decimal(value).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def rial(value) -> str:
    return f"{int(value):,}"


def fmt_coef(value: Decimal) -> str:
    text = format(value, "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return text


def bracket_index(years: int) -> int:
    edges = [4, 7, 11, 15, 20, 25, 30]
    for index, edge in enumerate(edges):
        if years <= edge:
            return index
    return 7


def coef_product(coefs) -> Decimal:
    value = Decimal("1")
    for _, factor in coefs:
        value *= factor
    return value


def coef_label(coefs) -> str:
    if not coefs:
        return "1"
    nums = "×".join(fmt_coef(factor) for _, factor in coefs)
    return f"{nums}={fmt_coef(coef_product(coefs))}"


PEOPLE = [
    {
        "name": "نصرت علی اشرفی پیامن",
        "role": "مجری",
        "degree": "دکتری مهندسی نرم‌افزار (کامپیوتر)",
        "rank": "استادیار",
        "fee_row": "phd",
        "years": 12,
        "nid": "4539776525",
        "mobile": "09122545780",
        "email": "ashrafi@khu.ac.ir",
        "employment": "پروژه‌محور",
        "address": "تهران، خیابان حافظ، خیابان رودسر، مرکز رشد و نوآوری خوارزمی",
        "bio": (
            "استادیار دانشگاه خوارزمی و مجری پروژه. مقالات بین‌المللی در هوش مصنوعی، "
            "داده‌کاوی و خلاصه‌سازی گراف دارد و در معماری نرم‌افزار و پایگاه داده با "
            "بانک سامان و بانک ملت همکاری کرده است. سابقه تدریس در دانشگاه خوارزمی از سال ۱۳۸۱. "
            "در این قرارداد مسئول انطباق معماری محصول موجود (TRL 4) و تحویل سامانه بهینه‌شده است."
        ),
        "coefs": [("n2", Decimal("1.15")), ("n6", Decimal("1.15"))],
        "coef_why": "n2 تخصص ویژه به‌دلیل مقالات بین‌المللی؛ n6 مجری پروژه. n1=n3=n4=n5=1",
        "months": [1, 2, 3, 4, 5, 6],
        "edu": [
            ("کارشناسی", "مهندسی نرم‌افزار", "دانشگاه خوارزمی", "ایران", "—"),
            ("کارشناسی ارشد", "علوم کامپیوتر", "دانشگاه صنعتی شریف", "ایران", "—"),
            ("دکتری", "مهندسی کامپیوتر", "دانشگاه علم و صنعت ایران", "ایران", "—"),
        ],
        "research": [
            ("GS4: خلاصه‌سازی جریان گراف بر اساس ساختار و معنا", "Journal of Supercomputing", "نویسنده", "2020"),
            ("روش خلاصه‌سازی جریان گراف بر اساس ساختار و مفهوم", "Open Engineering", "نویسنده", "2019"),
            ("GSSC: خلاصه‌سازی گراف بر اساس ساختار و مفهوم", "IJICTR", "نویسنده", "2017"),
        ],
        "industrial": [
            ("مشاوره و آموزش جاوا به پرسنل", "بانک سامان", "مشاور", "1395"),
            ("تحقیق و توسعه داده‌کاوی و ذخیره‌سازی داده", "مرکز برنامه‌ریزی و تحقیقات بانک ملت", "محقق", "1383 تا 1386"),
            ("تحلیل و کتابفروشی الکترونیک", "دانشگاه خوارزمی", "طراح", "1387 تا 1388"),
            ("تحقیق و توسعه سیستم‌های پرداخت الکترونیک", "دانشگاه صنعتی شریف", "محقق", "1379 تا 1380"),
        ],
    },
    {
        "name": "محمد پارسا سهرابی",
        "role": "همکار اصلی",
        "degree": "دکتری مدیریت کسب‌وکار (کارشناسی و ارشد مهندسی نفت)",
        "rank": "دکتری",
        "fee_row": "phd",
        "years": 12,
        "nid": "1749458586",
        "mobile": "09123344295",
        "email": "oil.ms.sohrabi@gmail.com",
        "employment": "تمام‌وقت",
        "address": "تهران، سعادت‌آباد، پارک نژاد شمالی، کوچه آسمان ۱۲ شرقی، مجتمع سروستان، بلوک آ",
        "bio": (
            "دکتری مدیریت کسب‌وکار و مهندسی نفت. مخترع ۱۲ طرح در کنترل هوشمند میادین، "
            "دوقلوی دیجیتال و پایش وضعیت تأسیسات نفت و گاز. همکار اصلی و سرپرست سرفصل "
            "داده شبکه، رویه بازرسی و انطباق بهره‌برداری محصول با داده کارفرما."
        ),
        "coefs": [("n2", Decimal("1.15")), ("n3", Decimal("1.05")), ("n4", Decimal("1.05"))],
        "coef_why": "n2 ثبت اختراع‌های مرتبط؛ n3 سابقه عملیاتی نفت و گاز در بازه ۵ تا ۱۵ سال؛ n4 سرپرستی سرفصل با بیش از سه نفر",
        "months": [1, 2, 3, 4, 5, 6],
        "edu": [
            ("کارشناسی", "مهندسی نفت — بهره‌برداری", "دانشکده نفت امیدیه", "ایران", "1388"),
            ("کارشناسی ارشد", "مهندسی نفت — حفاری", "دانشگاه آزاد علوم و تحقیقات تهران", "ایران", "1392"),
            ("دکتری", "مدیریت کسب‌وکار", "دانشگاه تهران", "ایران", "1396"),
        ],
        "research": [
            ("داشبورد هوشمند پیش‌بینی و پیشگیری از آسیب سازند در حفاری", "اظهارنامه ثبت اختراع", "مخترع", "1404"),
            ("پایش وضعیت و تشخیص آنومالی در دوقلوی دیجیتال کمپرسور گاز", "اظهارنامه ثبت اختراع", "مخترع", "1404"),
            ("کنترل بهینه‌ساز حلقه‌بسته با یادگیری تقویتی در دوقلوی دیجیتال کمپرسور", "اظهارنامه ثبت اختراع", "مخترع", "1404"),
            ("معماری انتقال داده صنعتی با حاکمیت داده در دوقلوی دیجیتال کمپرسور", "اظهارنامه ثبت اختراع", "مخترع", "1404"),
            ("اعتبارسنجی داده‌های جریانی حفاری در کنترل آسیب سازند", "اظهارنامه ثبت اختراع", "مخترع", "1404"),
            ("موتور استنتاج علی برای تشخیص ریشه آسیب سازند", "اظهارنامه ثبت اختراع", "مخترع", "1404"),
            ("تشخیص ناهنجاری چندلایه در پهنای باند محدود میادین نفت و گاز", "اظهارنامه ثبت اختراع", "مخترع", "1404"),
            ("اعتبارسنجی فرمان با شبیه‌سازی در همزاد دیجیتال میادین", "اظهارنامه ثبت اختراع", "مخترع", "1404"),
            ("مدیریت اتصال هوشمند چندگانه در کنترل میادین نفت و گاز", "اظهارنامه ثبت اختراع", "مخترع", "1404"),
            ("پیش‌بینی عمر باقیمانده تجهیزات با LSTM در پایش میادین", "اظهارنامه ثبت اختراع", "مخترع", "1404"),
            ("نرم‌افزار امنیت سایبری شبکه‌های کنترل صنعتی میادین", "اظهارنامه ثبت اختراع", "مخترع", "1404"),
            ("دوقلوی دیجیتال هیبریدی توربین گاز صنعتی", "اظهارنامه ثبت اختراع", "مخترع", "1404"),
        ],
        "industrial": [],
    },
    {
        "name": "الهام کوکبی دانا",
        "role": "همکار اصلی",
        "degree": "کارشناسی ارشد هوش مصنوعی",
        "rank": "کارشناس ارشد",
        "fee_row": "msc",
        "years": 12,
        "nid": "—",
        "mobile": "09125596579",
        "email": "eli.dana@gmail.com",
        "employment": "پروژه‌محور",
        "address": COMPANY_ADDRESS,
        "bio": (
            "کارشناسی ارشد هوش مصنوعی. طراحی الگوریتم و مدل‌های پیش‌بینی روی داده صنعتی. "
            "در این قرارداد مدل‌های برآورد شدت، آسیب و اولویت را با داده کارفرما تنظیم می‌کند. "
            "کد ملی در فایل معرفی تیم با کد ملی آقای سهرابی تکرار شده بود و اینجا خالی مانده است."
        ),
        "coefs": [],
        "coef_why": "مدرک احراز ضریب n2 یا سابقه عملیاتی نفت و گاز در معرفی تیم نیامده است؛ همه ضرایب ۱",
        "months": [1, 2, 3, 4, 5],
        "edu": [
            ("کارشناسی", "مهندسی کامپیوتر", "دانشگاه همدان", "ایران", "1388"),
            ("کارشناسی ارشد", "هوش مصنوعی", "دانشگاه آزاد علوم و تحقیقات تهران", "ایران", "1392"),
            ("دکتری", "—", "—", "—", "—"),
        ],
        "research": [],
        "industrial": [],
    },
    {
        "name": "منصوره قربانی",
        "role": "همکار اصلی",
        "degree": "دکتری هوش مصنوعی (برنامه‌نویسی)",
        "rank": "دکتری",
        "fee_row": "phd",
        "years": 2,
        "nid": "0010876122",
        "mobile": "09335344295",
        "email": "manghorbani63@gmail.com",
        "employment": "پروژه‌محور",
        "address": COMPANY_ADDRESS,
        "bio": (
            "دکتری برنامه‌نویسی و هوش مصنوعی. پیاده‌سازی الگوریتم و توسعه بک‌اند سامانه موجود "
            "برای انطباق با مدل داده و فرآیند شرکت انتقال گاز ایران."
        ),
        "coefs": [],
        "coef_why": "سابقه کمتر از ۵ سال و مدرک ضریب ویژه در معرفی تیم نیست؛ همه ضرایب ۱",
        "months": [2, 3, 4, 5, 6],
        "edu": [
            ("کارشناسی", "مهندسی کامپیوتر", "دانشگاه همدان", "ایران", "1388"),
            ("کارشناسی ارشد", "هوش مصنوعی", "دانشگاه آزاد علوم و تحقیقات تهران", "ایران", "1392"),
            ("دکتری", "برنامه‌نویسی", "تهران", "ایران", "1400"),
        ],
        "research": [],
        "industrial": [],
    },
    {
        "name": "بهاره کردی",
        "role": "همکار اصلی",
        "degree": "دکتری مکانیک سیالات",
        "rank": "دکتری",
        "fee_row": "phd",
        "years": 3,
        "nid": "0022433541",
        "mobile": "—",
        "email": "bkordi2025@gmail.com",
        "employment": "پروژه‌محور",
        "address": COMPANY_ADDRESS,
        "bio": (
            "دکتری مکانیک سیالات، با کارشناسی کامپیوتر و ارشد هوش مصنوعی. مدل‌سازی رفتار خط و "
            "تجهیزات در شرایط اضطراری و بهینه‌سازی مدل آسیب با داده کارفرما. شماره همراه در "
            "فایل معرفی نامعتبر بود و خالی مانده است."
        ),
        "coefs": [],
        "coef_why": "سابقه کمتر از ۵ سال و مدرک ضریب ویژه در معرفی تیم نیست؛ همه ضرایب ۱",
        "months": [2, 3, 4, 5],
        "edu": [
            ("کارشناسی", "مهندسی کامپیوتر", "دانشگاه آزاد تهران", "ایران", "1384"),
            ("کارشناسی ارشد", "هوش مصنوعی", "دانشگاه علم و صنعت ایران", "ایران", "1396"),
            ("دکتری", "مکانیک سیالات", "دانشگاه شهید بهشتی", "ایران", "1402"),
        ],
        "research": [],
        "industrial": [],
    },
    {
        "name": "الهام بیده",
        "role": "همکار اصلی",
        "degree": "کارشناسی ارشد مهندسی گاز",
        "rank": "کارشناس ارشد",
        "fee_row": "msc",
        "years": 5,
        "nid": "8452341112",
        "mobile": "09113305998",
        "email": "elibideh1404@gmail.com",
        "employment": "پروژه‌محور",
        "address": COMPANY_ADDRESS,
        "bio": (
            "کارشناسی مهندسی صنایع و کارشناسی ارشد مهندسی گاز. تحلیل فرآیند انتقال، داده شبکه "
            "و رویه بازرسی، و انطباق خروجی اولویت‌بندی با کار مناطق عملیاتی."
        ),
        "coefs": [("n3", Decimal("1.05"))],
        "coef_why": "n3 سابقه عملیاتی مرتبط در بازه ۵ تا ۱۵ سال. سایر ضرایب ۱",
        "months": [1, 2, 3, 4, 5],
        "edu": [
            ("کارشناسی", "مهندسی صنایع", "دانشگاه آزاد علوم و تحقیقات تهران", "ایران", "1386"),
            ("کارشناسی ارشد", "مهندسی گاز", "دانشگاه آزاد علوم و تحقیقات تهران", "ایران", "1396"),
            ("دکتری", "—", "—", "—", "—"),
        ],
        "research": [],
        "industrial": [],
    },
    {
        "name": "رستم قاسم خانی",
        "role": "همکار اصلی",
        "degree": "کارشناسی ارشد برنامه‌نویسی",
        "rank": "کارشناس ارشد",
        "fee_row": "msc",
        "years": 2,
        "nid": "0012123214",
        "mobile": "09908784325",
        "email": "rostamkhan2020@gmail.com",
        "employment": "پروژه‌محور",
        "address": COMPANY_ADDRESS,
        "bio": (
            "کارشناسی ارشد برنامه‌نویسی و توسعه‌دهنده رابط کاربری و اپلیکیشن. انطباق وب، نقشه "
            "و اپلیکیشن محصول موجود با کاربران مناطق و مسیر اطلاع‌رسانی کارفرما."
        ),
        "coefs": [],
        "coef_why": "سابقه کمتر از ۵ سال و مدرک ضریب ویژه در معرفی تیم نیست؛ همه ضرایب ۱",
        "months": [3, 4, 5, 6],
        "edu": [
            ("کارشناسی", "مهندسی کامپیوتر", "دانشگاه فردوسی مشهد", "ایران", "1388"),
            ("کارشناسی ارشد", "برنامه‌نویسی", "دانشگاه آزاد", "ایران", "1392"),
            ("دکتری", "—", "—", "—", "—"),
        ],
        "research": [],
        "industrial": [],
    },
]


def compute_finance():
    rows = []
    for person in PEOPLE:
        base = RATES[person["fee_row"]][bracket_index(person["years"])]
        coef = coef_product(person["coefs"])
        si = money(Decimal(base) * coef)
        month_count = len(person["months"])
        monthly = [si * HOURS if (index + 1) in person["months"] else 0 for index in range(6)]
        total = si * HOURS * month_count
        if sum(monthly) != total:
            raise RuntimeError(f"monthly mismatch for {person['name']}")
        rows.append(
            {
                "person": person,
                "base": base,
                "coef": coef,
                "si": si,
                "months": month_count,
                "hours": HOURS * month_count,
                "monthly": monthly,
                "total": total,
            }
        )
    personnel = sum(item["total"] for item in rows)
    by_month = [sum(item["monthly"][index] for item in rows) for index in range(6)]
    if sum(by_month) != personnel:
        raise RuntimeError("personnel month sum mismatch")
    overhead = money(Decimal(personnel) * Decimal("0.20"))
    overhead_m = [money(Decimal(value) * Decimal("0.20")) for value in by_month]
    overhead_m[-1] += overhead - sum(overhead_m)
    loaded = [by_month[index] + overhead_m[index] for index in range(6)]
    balasari = money(Decimal(sum(loaded)) * Decimal("0.15"))
    balasari_m = [money(Decimal(value) * Decimal("0.15")) for value in loaded]
    balasari_m[-1] += balasari - sum(balasari_m)
    equipment_m = [30_000_000] * 6
    equipment_m[4] += 300_000_000
    equipment = sum(equipment_m)
    grand_m = [
        by_month[index] + overhead_m[index] + balasari_m[index] + equipment_m[index]
        for index in range(6)
    ]
    grand = personnel + overhead + balasari + equipment
    if any(value < 0 for value in overhead_m + balasari_m):
        raise RuntimeError("negative monthly overhead")
    if sum(grand_m) != grand:
        raise RuntimeError(f"grand mismatch {sum(grand_m)} != {grand}")
    if equipment != 480_000_000:
        raise RuntimeError("equipment changed without updating the cost table")
    return {
        "rows": rows,
        "personnel": personnel,
        "by_month": by_month,
        "overhead": overhead,
        "overhead_m": overhead_m,
        "balasari": balasari,
        "balasari_m": balasari_m,
        "equipment": equipment,
        "equipment_m": equipment_m,
        "grand_m": grand_m,
        "grand": grand,
    }


# code, title, duration, weight, months
WBS = [
    ("1", "انطباق محصول موجود (TRL 4) با نیاز کارفرما", 1, 20, [1]),
    ("1-1", "تحلیل شکاف محصول نسبت به درخواست", 1, 10, [1]),
    ("1-1-1", "مستند قابلیت‌های محصول و شکاف داده", 1, 5, [1]),
    ("1-1-2", "شاخص‌های پذیرش بهینه‌سازی", 1, 5, [1]),
    ("1-2", "مدل داده شبکه و پروتکل دریافت از کارفرما", 1, 10, [1]),
    ("1-2-1", "مدل مکانی خط، تأسیسات و شیرها", 1, 5, [1]),
    ("1-2-2", "اقلام داده موردنیاز از کارفرما", 1, 5, [1]),
    ("2", "یکپارچه‌سازی داده‌های کارفرما", 2, 15, [1, 2]),
    ("2-1", "داده‌های خطوط لوله و تأسیسات", 2, 8, [1, 2]),
    ("2-1-1", "کنترل کیفیت مختصات و مشخصات خط", 2, 4, [1, 2]),
    ("2-1-2", "لایه تأسیسات وابسته", 1, 4, [2]),
    ("2-2", "اتصال خوراک لرزه‌نگاری", 1, 7, [2]),
    ("2-2-1", "دریافت موقعیت، بزرگی، عمق و زمان", 1, 4, [2]),
    ("2-2-2", "نگاشت رویداد بر کریدور خطوط", 1, 3, [2]),
    ("3", "بهینه‌سازی مدل‌ها با داده کارفرما", 3, 20, [2, 3, 4]),
    ("3-1", "برآورد شدت لرزش در مسیر خط", 2, 6, [2, 3]),
    ("3-1-1", "تنظیم مدل با داده منطقه", 2, 3, [2, 3]),
    ("3-1-2", "برآورد شدت روی شبکه انتقال", 1, 3, [3]),
    ("3-2", "برآورد آسیب و اولویت بازرسی", 2, 8, [3, 4]),
    ("3-2-1", "مدل آسیب خط و تأسیسات", 2, 4, [3, 4]),
    ("3-2-2", "رتبه‌بندی بازرسی پس از زلزله", 1, 4, [4]),
    ("3-3", "هشدار و گزارش عملیاتی", 2, 6, [3, 4]),
    ("3-3-1", "آستانه اطلاع‌رسانی مناطق", 2, 3, [3, 4]),
    ("3-3-2", "قالب نقشه و گزارش عملیاتی", 1, 3, [4]),
    ("4", "انطباق وب، اپلیکیشن و پیگیری", 3, 25, [3, 4, 5]),
    ("4-1", "سامانه وب و پایگاه پیگیری", 3, 13, [3, 4, 5]),
    ("4-1-1", "نمایش مکانی اثر زلزله", 3, 7, [3, 4, 5]),
    ("4-1-2", "ثبت هشدار، رویداد و وضعیت اقدام", 2, 6, [4, 5]),
    ("4-2", "اپلیکیشن و پیامک", 2, 12, [4, 5]),
    ("4-2-1", "انطباق اپ با فرآیند منطقه", 2, 6, [4, 5]),
    ("4-2-2", "اطلاع‌رسانی خودکار پیامکی", 1, 6, [5]),
    ("5", "اعتبارسنجی، آموزش و تحویل", 2, 20, [5, 6]),
    ("5-1", "آزمون با داده و سناریوی کارفرما", 2, 10, [5, 6]),
    ("5-1-1", "آزمون پذیرش روی سناریوی زلزله", 2, 6, [5, 6]),
    ("5-1-2", "اصلاح نهایی بر اساس بازخورد", 1, 4, [6]),
    ("5-2", "مستندات، آموزش و تحویل نهایی", 1, 10, [6]),
    ("5-2-1", "راهنمای بهره‌برداری و آموزش کاربران", 1, 5, [6]),
    ("5-2-2", "گزارش نهایی و تحویل سامانه بهینه‌شده", 1, 5, [6]),
]

MILESTONES = [
    ("1", "انطباق محصول TRL 4 و پروتکل داده", "فعالیت‌های کد ۱", "20", "پایان ماه ۱"),
    ("2", "داده یکپارچه و مدل‌های بهینه‌شده", "فعالیت‌های کد ۲ و ۳", "35", "پایان ماه ۴"),
    ("3", "وب، اپلیکیشن و اطلاع‌رسانی منطبق‌شده", "فعالیت‌های کد ۴", "25", "پایان ماه ۵"),
    ("4", "اعتبارسنجی، آموزش و تحویل نهایی", "فعالیت‌های کد ۵؛ گزارش نهایی کل پروژه", "20", "پایان ماه ۶"),
]


def assert_wbs():
    rows = [
        {"code": code, "duration": duration, "weight": weight, "months": months}
        for code, _title, duration, weight, months in WBS
    ]
    level1 = [row for row in rows if "-" not in row["code"]]
    if sum(row["weight"] for row in level1) != 100:
        raise RuntimeError("level-1 weights must sum to 100")
    by_code = {row["code"]: row for row in rows}
    for row in rows:
        children = [
            other
            for other in rows
            if other["code"].startswith(row["code"] + "-")
            and other["code"].count("-") == row["code"].count("-") + 1
        ]
        if not children:
            continue
        if sum(child["weight"] for child in children) != row["weight"]:
            raise RuntimeError(f"weight mismatch at {row['code']}")
        union = sorted({month for child in children for month in child["months"]})
        if union != sorted(row["months"]):
            raise RuntimeError(f"month mismatch at {row['code']}: {union} vs {row['months']}")
        span = max(row["months"]) - min(row["months"]) + 1
        if span != row["duration"]:
            raise RuntimeError(f"duration mismatch at {row['code']}")
    if sum(int(item[3]) for item in MILESTONES) != 100:
        raise RuntimeError("milestones must sum to 100")
    if int(MILESTONES[-1][3]) < 20:
        raise RuntimeError("last milestone must be at least 20 percent")
    if len(SUMMARY.split()) > 100:
        raise RuntimeError(f"summary has {len(SUMMARY.split())} words")
    _ = by_code


def paragraph_text(element) -> str:
    if element.tag != qn("w:p"):
        return ""
    return "".join(node.text or "" for node in element.findall(".//" + qn("w:t")))


def norm(text: str) -> str:
    return (text or "").translate(str.maketrans({"ي": "ی", "ى": "ی", "ك": "ک", "ة": "ه", "أ": "ا", "إ": "ا", "آ": "ا"}))


def make_run(text, bold=False, size=12, color=None, rtl=True, font="B Nazanin"):
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:ascii"), font)
    fonts.set(qn("w:hAnsi"), font)
    fonts.set(qn("w:cs"), font)
    rpr.append(fonts)
    if bold:
        rpr.append(OxmlElement("w:b"))
        rpr.append(OxmlElement("w:bCs"))
    size_value = str(int(size * 2))
    for tag in ("sz", "szCs"):
        node = OxmlElement(f"w:{tag}")
        node.set(qn("w:val"), size_value)
        rpr.append(node)
    if color:
        color_node = OxmlElement("w:color")
        color_node.set(qn("w:val"), color)
        rpr.append(color_node)
    if rtl:
        rpr.append(OxmlElement("w:rtl"))
    run.append(rpr)
    text_node = OxmlElement("w:t")
    text_node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    text_node.text = "" if text is None else str(text)
    run.append(text_node)
    return run


def set_paragraph_runs(element, runs, align="both", size_default=12):
    for child in list(element):
        if child.tag != qn("w:pPr"):
            element.remove(child)
    ppr = element.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        element.insert(0, ppr)
    if ppr.find(qn("w:bidi")) is None:
        ppr.append(OxmlElement("w:bidi"))
    for tag in ("jc", "spacing"):
        for old in ppr.findall(qn(f"w:{tag}")):
            ppr.remove(old)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), align)
    ppr.append(jc)
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "40")
    spacing.set(qn("w:after"), "60")
    spacing.set(qn("w:line"), "276")
    spacing.set(qn("w:lineRule"), "auto")
    ppr.append(spacing)
    for item in runs:
        if len(item) == 2:
            text, bold = item
            element.append(make_run(text, bold=bold, size=size_default))
        else:
            text, bold, size = item
            element.append(make_run(text, bold=bold, size=size))


def make_paragraph(text, bold=False, size=12, align="both"):
    element = OxmlElement("w:p")
    set_paragraph_runs(element, [(text, bold, size)], align=align)
    return element


def remove_following_empties(element):
    nxt = element.getnext()
    while nxt is not None and nxt.tag == qn("w:p") and not paragraph_text(nxt).strip():
        if nxt.find(".//" + qn("w:sectPr")) is not None:
            break
        victim = nxt
        nxt = nxt.getnext()
        victim.getparent().remove(victim)


def find_paragraph(body, snippet, occurrence=1):
    needle = norm(snippet)
    seen = 0
    for child in body.iterchildren():
        if child.tag == qn("w:p") and needle in norm(paragraph_text(child)):
            seen += 1
            if seen == occurrence:
                return child
    raise KeyError(snippet)


def shade_cell(cell, fill):
    tcpr = cell._tc.get_or_add_tcPr()
    for old in tcpr.findall(qn("w:shd")):
        tcpr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcpr.append(shd)


def set_cell(cell, text, bold=False, size=9, align="center", fill=None, color=None):
    tc = cell._tc
    paragraphs = tc.findall(qn("w:p"))
    for extra in paragraphs[1:]:
        tc.remove(extra)
    paragraph = paragraphs[0]
    set_paragraph_runs(paragraph, [( "" if text is None else str(text), bold, size)], align=align)
    tcpr = tc.get_or_add_tcPr()
    for old in tcpr.findall(qn("w:vAlign")):
        tcpr.remove(old)
    valign = OxmlElement("w:vAlign")
    valign.set(qn("w:val"), "center")
    tcpr.append(valign)
    if fill:
        shade_cell(cell, fill)


def set_cell_width(cell, twips):
    tcpr = cell._tc.get_or_add_tcPr()
    for old in tcpr.findall(qn("w:tcW")):
        tcpr.remove(old)
    width = OxmlElement("w:tcW")
    width.set(qn("w:w"), str(twips))
    width.set(qn("w:type"), "dxa")
    tcpr.append(width)


def set_table_widths(table, widths):
    grid = table._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        cols = grid.findall(qn("w:gridCol"))
        if len(cols) == len(widths):
            for col, width in zip(cols, widths):
                col.set(qn("w:w"), str(width))
    for row in table.rows:
        cells = row.cells
        if len(cells) < len(widths):
            continue
        seen = set()
        for index, width in enumerate(widths):
            marker = id(cells[index]._tc)
            if marker in seen:
                continue
            seen.add(marker)
            set_cell_width(cells[index], width)


def unique_cells(row):
    cells = []
    seen = set()
    for cell in row.cells:
        marker = id(cell._tc)
        if marker in seen:
            continue
        seen.add(marker)
        cells.append(cell)
    return cells


def add_cloned_row(table):
    rows = table._tbl.findall(qn("w:tr"))
    clone = deepcopy(rows[-1])
    for text_node in clone.findall(".//" + qn("w:t")):
        text_node.text = ""
    table._tbl.append(clone)
    return table.rows[-1]


def ensure_row_count(table, count, prototype_index=1):
    existing = table._tbl.findall(qn("w:tr"))
    prototype = deepcopy(existing[min(prototype_index, len(existing) - 1)])
    proto_n = len(prototype.findall(qn("w:tc")))
    for row in list(table._tbl.findall(qn("w:tr")))[1:]:
        if len(row.findall(qn("w:tc"))) != proto_n:
            table._tbl.remove(row)
    for text_node in prototype.findall(".//" + qn("w:t")):
        text_node.text = ""
    while len(table._tbl.findall(qn("w:tr"))) < count:
        table._tbl.append(deepcopy(prototype))
    while len(table._tbl.findall(qn("w:tr"))) > count:
        table._tbl.remove(table._tbl.findall(qn("w:tr"))[-1])


def find_table(doc, snippet):
    needle = norm(snippet)
    for table in doc.tables:
        blob = norm(" ".join(cell.text for row in table.rows[:2] for cell in unique_cells(row)))
        if needle in blob:
            return table
    raise KeyError(snippet)


def apply_borders(table):
    tblpr = table._tbl.tblPr
    for old in tblpr.findall(qn("w:tblBorders")):
        tblpr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:val"), "single")
        node.set(qn("w:sz"), "4")
        node.set(qn("w:space"), "0")
        node.set(qn("w:color"), "8EA9C1")
        borders.append(node)
    tblpr.append(borders)
    if tblpr.find(qn("w:bidiVisual")) is None:
        tblpr.append(OxmlElement("w:bidiVisual"))
    width = tblpr.find(qn("w:tblW"))
    if width is None:
        width = OxmlElement("w:tblW")
        tblpr.append(width)
    width.set(qn("w:type"), "pct")
    width.set(qn("w:w"), "5000")


def make_table(doc, header, data, widths=None, font=9):
    table = doc.add_table(rows=1 + len(data), cols=len(header))
    apply_borders(table)
    for index, title in enumerate(header):
        set_cell(table.rows[0].cells[index], title, bold=True, size=font, fill="1F4E79", color="FFFFFF")
    for r_index, row_data in enumerate(data, start=1):
        fill = "F7F9FC" if r_index % 2 == 0 else "FFFFFF"
        for c_index, value in enumerate(row_data):
            set_cell(table.rows[r_index].cells[c_index], value, size=font, fill=fill, align="center" if c_index else "right")
    if widths:
        set_table_widths(table, widths)
    return table


def fill_front_matter(body, finance):
    set_paragraph_runs(
        find_paragraph(body, "عنوان پروژه به فارسي"),
        [("عنوان پروژه به فارسی: ", True), (TITLE_FA, False)],
    )
    english = find_paragraph(body, "عنوان پروژه به انگليسي")
    set_paragraph_runs(
        english,
        [("عنوان پروژه به انگلیسی: ", True, 12), (TITLE_EN, False, 12)],
    )
    # English run without RTL so the title stays readable.
    english_runs = english.findall(qn("w:r"))
    if len(english_runs) >= 2:
        rtl = english_runs[1].find(qn("w:rPr")).find(qn("w:rtl"))
        if rtl is not None:
            rtl.getparent().remove(rtl)
        fonts = english_runs[1].find(qn("w:rPr")).find(qn("w:rFonts"))
        fonts.set(qn("w:ascii"), "Times New Roman")
        fonts.set(qn("w:hAnsi"), "Times New Roman")
    set_paragraph_runs(
        find_paragraph(body, "نوع پروژه"),
        [("نوع پروژه:    بنیادی ☐      کاربردی ☑      توسعه‌ای ☑      راهبردی ☑", True)],
    )
    for child in body.iterchildren():
        if child.tag == qn("w:p") and "هوشمند" in paragraph_text(child) and "فرآیند" in paragraph_text(child):
            set_paragraph_runs(
                child,
                [(
                    "فرآیند گاز ☐     ذخیره‌سازی ☐     انرژی ☐     خوردگی ☐     "
                    "مدیریت اجرایی ☐     خانه گاز ☐     ساخت بار اول ☐     هوشمندسازی ☑",
                    True,
                )],
            )
            break
    set_paragraph_runs(
        find_paragraph(body, "واحد پژوهشي"),
        [("واحد پژوهشی: ", True), ("شرکت دانش‌بنیان پترو پالاتوس", False)],
    )
    set_paragraph_runs(
        find_paragraph(body, "نشانی واحد پژوهشي") if paragraph_exists(body, "نشانی واحد پژوهشي") else find_paragraph(body, "واحد پژوهشي", 2),
        [("نشانی واحد پژوهشی: ", True), ("تهران، خیابان حافظ، خیابان رودسر، پلاک ۸", False)],
    )
    set_paragraph_runs(
        find_paragraph(body, "کدپستی"),
        [("کدپستی: ۱۵۹۳۶۵۵۳۷۴", True), ("          تلفن: ۰۲۱۸۸۹۱۸۵۳۰", False), ("          نمابر: ۰۲۱۸۸۹۱۸۵۳۰", False)],
    )
    set_paragraph_runs(
        find_paragraph(body, "تامين اجتماعي") if paragraph_exists(body, "تامين اجتماعي") else find_paragraph(body, "تأمین اجتماعی"),
        [("شعبه تأمین اجتماعی: —", True), ("          کد کارگاهی: —", False)],
    )
    set_paragraph_runs(
        find_paragraph(body, "اقتصادي"),
        [("کد اقتصادی: ", True), ("411475361891", False)],
    )
    set_paragraph_runs(
        find_paragraph(body, "شناسه ملي"),
        [("شناسه ملی: ", True), ("10320833145", False), ("          کد ثبت: ", True), ("431829", False)],
    )
    set_paragraph_runs(
        find_paragraph(body, "دانش بنیان"),
        [("دانش‌بنیان می‌باشد:    بلی ☑          خیر ☐", True)],
    )
    set_paragraph_runs(
        find_paragraph(body, "نام و نام خانوادگي", 1),
        [
            ("نام و نام خانوادگی: ", True),
            ("فریده شفیعی", False),
            ("          کد ملی: ", True),
            ("1754027725", False),
            ("          تاریخ تولد: —", True),
        ],
    )
    set_paragraph_runs(
        find_paragraph(body, "مرتبه علمي", 1),
        [("مرتبه علمی: —", True), ("          مدرک تحصیلی: ", True), ("لیسانس", False)],
    )
    set_paragraph_runs(
        find_paragraph(body, "نام و نام خانوادگي", 2),
        [
            ("نام و نام خانوادگی: ", True),
            ("نصرت علی اشرفی پیامن", False),
            ("          کد ملی: ", True),
            ("4539776525", False),
            ("          تاریخ تولد: —", True),
        ],
    )
    set_paragraph_runs(
        find_paragraph(body, "مرتبه علمي", 2),
        [
            ("مرتبه علمی: ", True),
            ("استادیار", False),
            ("          مدرک تحصیلی: ", True),
            ("دکتری مهندسی نرم‌افزار (کامپیوتر)", False),
            ("          تلفن همراه: ", True),
            ("09122545780", False),
        ],
    )
    set_paragraph_runs(
        find_paragraph(body, "ريال"),
        [("ریال: ", True), (rial(finance["grand"]), False)],
    )
    set_paragraph_runs(find_paragraph(body, "ارزي"), [("ارزی: ", True), ("0", False)])
    set_paragraph_runs(
        find_paragraph(body, "زمان اجراي پروژه"),
        [("زمان اجرای پروژه (ماه): ", True), ("6", False)],
    )


def paragraph_exists(body, snippet) -> bool:
    try:
        find_paragraph(body, snippet)
        return True
    except KeyError:
        return False


def fill_narratives(doc):
    body = doc.element.body
    sections = [
        (
            "خلاصه پروژه",
            [SUMMARY],
        ),
        (
            "کلیدواژگان",
            ["ارزیابی بلادرنگ — اولویت‌بندی بازرسی — خط لوله انتقال گاز — زمین‌لرزه — TRL 4 — بهینه‌سازی با داده کارفرما — فلات ایران"],
        ),
        (
            "بیان مساله",
            [
                "شبکه خطوط لوله انتقال گاز ایران از مناطق با لرزه‌خیزی بالا می‌گذرد. پس از زمین‌لرزه بزرگ، بازدید هم‌زمان همه خطوط کند و پرهزینه است و تصمیم عملیاتی را عقب می‌اندازد. درخواست کارفرما دریافت مشخصات زمین‌لرزه، برآورد شدت در محدوده شبکه، ارزیابی اثر بر خطوط و تأسیسات، اولویت‌بندی بازرسی، و اطلاع‌رسانی به مدیران مناطق است.",
                "سامانه ارزیابی خودکار و بلادرنگ این کارکردها با بلوغ فناوری TRL 4 موجود است و اجزای آن در محیط آزمایشگاهی اعتبارسنجی شده‌اند. موضوع این قرارداد بهینه‌سازی و کالیبراسیون همان محصول با هندسه شبکه، داده تأسیسات و رویه بازرسی شرکت انتقال گاز ایران است.",
            ],
        ),
        (
            "اهداف پروژه",
            [
                "هدف اصلی: آماده کردن محصول موجود (TRL 4) برای استفاده شرکت انتقال گاز ایران، از مسیر بهینه‌سازی با داده‌های همان شرکت.",
                "اهداف مشخص: (۱) کالیبراسیون برآورد شدت لرزش در محدوده شبکه؛ (۲) شناسایی و اولویت‌بندی خطوط و تأسیسات در معرض خطر؛ (۳) برآورد آسیب احتمالی؛ (۴) انطباق نرم‌افزار، وب و اپلیکیشن موجود؛ (۵) اطلاع‌رسانی پیامکی و درون‌برنامه‌ای به مسئولان مناطق؛ (۶) دریافت خودکار موقعیت، بزرگی، عمق و زمان رویداد از خوراک لرزه‌نگاری معتبر؛ (۷) تنظیم مدل شدت در مسیر خط؛ (۸) ثبت، بازیابی و پایش هشدار، نتیجه ارزیابی و وضعیت پیگیری اقدام.",
            ],
        ),
        (
            "خلاصه مراحل",
            [
                "ماه ۱: انطباق محصول TRL 4 با درخواست و تثبیت پروتکل داده کارفرما. ماه‌های ۱ و ۲: یکپارچه‌سازی داده خطوط، تأسیسات و خوراک لرزه‌ای. ماه‌های ۲ تا ۴: بهینه‌سازی مدل شدت، آسیب و اولویت بازرسی با همان داده‌ها. ماه‌های ۳ تا ۵: انطباق وب، اپلیکیشن، نقشه و اطلاع‌رسانی. ماه‌های ۵ و ۶: آزمون سناریو، اصلاح نهایی، آموزش و تحویل.",
            ],
        ),
        (
            "فرضيه",
            [
                "فرضیه ۱: کالیبراسیون محصول موجود با داده واقعی شبکه انتقال، خروجی قابل استفاده برای اولویت بازرسی پس از زلزله را در افق شش ماه به دست می‌دهد.",
                "فرضیه ۲: اولویت‌بندی بر پایه شدت برآوردشده در مسیر خط، نسبت به بازدید یکسان همه خطوط، اعزام نیرو و تجهیزات را به قطعات در معرض اثر متمرکز می‌کند.",
            ],
        ),
        (
            "دلايل اجراي پروژه",
            [
                "کارفرما شرکت انتقال گاز ایران است و شبکه تحت بهره‌برداری این شرکت زیرساخت حیاتی گاز کشور است. عبور خطوط از مناطق مستعد زمین‌لرزه، آسیب احتمالی به خط و تأسیسات، و پیامد ایمنی، اقتصادی و عملیاتی واکنش دیر یا غیرهدفمند، دلیل اجرای پروژه در این شرکت است. چون محصول با TRL 4 موجود است، قرارداد به داده و رویه خود کارفرما محدود می‌شود.",
            ],
        ),
        (
            "خروجيها و نتايج",
            [
                "سامانه بهینه‌شده شامل مدل‌های کالیبره‌شده شدت و آسیب؛ پایگاه داده مکانی شبکه؛ نقشه و گزارش عملیاتی اثر زلزله؛ موتور اولویت‌بندی بازرسی؛ وب و اپلیکیشن؛ اطلاع‌رسانی پیامکی؛ سابقه هشدار و پیگیری اقدام؛ مستندات فنی و بهره‌برداری و آموزش کاربران."
            ],
        ),
        (
            "روشهای ارزیابی",
            [
                "خروجی هر مقطع با سناریوی زمین‌لرزه و داده تحویلی کارفرما سنجیده می‌شود. معیار قبولی، مشاهده‌پذیری کارکردهای درخواست در آزمون پذیرش است، همراه با تأیید نماینده کارفرما و تحویل مستندات."
            ],
        ),
        (
            "ذینفعان پروژه",
            ["برنامه مدیریت بر تحویل داده، تأیید سناریو، و بازخورد مناطق در ماه‌های ۵ و ۶ تکیه دارد."],
        ),
        (
            "استفاده‌کنندگان",
            [
                "مدیران و مسئولان مناطق عملیاتی شرکت انتقال گاز ایران، بازرسی فنی، ستاد عملیات و مدیریت بحران، و واحدهای HSE و پژوهش و فناوری کارفرما."
            ],
        ),
        (
            "آثار فني",
            [
                "اثر فنی: کوتاه شدن زمان تشخیص قطعات در معرض اثر و تمرکز بازرسی. اثر اقتصادی: کاهش اعزام غیرهدفمند نیرو و تجهیزات و کاهش پیامد توقف یا آسیب دیده‌نشده. اثر اجتماعی: تداوم خدمت گاز و کاهش مواجهه جوامع و کارکنان با عواقب واکنش دیرهنگام."
            ],
        ),
        (
            "اثرات محیط",
            [
                "اجرای پروژه نرم‌افزاری است و پسماند یا ماده خطرناک تولید نمی‌کند. اثر ایمنی مثبت است، چون بازدید را به نقاط محتمل آسیب می‌برد. از نظر پدافند غیرعامل، محصول بهینه‌شده به تداوم کارکرد شریان حیاتی انتقال گاز پس از زمین‌لرزه کمک می‌کند و حریم داده شبکه در اختیار کارفرما می‌ماند."
            ],
        ),
        (
            "جنبه جديد بودن",
            [
                "محصول با بلوغ فناوری ۴ موجود است. تازگی قرارداد در بهینه‌سازی پارامترها، آستانه‌های هشدار، مدل آسیب و قواعد اولویت بازرسی صرفاً با داده و رویه شرکت انتقال گاز ایران است، به‌طوری‌که خروجی مستقیماً به تصمیم بازرسی پس از زلزله وصل شود."
            ],
        ),
        (
            "سابقه اجراي",
            [
                "محصول موضوع قرارداد با TRL 4 موجود است و این پیشنهاد ادامه همان محصول است. تیم معرفی‌شده در سامانه‌های پایش، دوقلوی دیجیتال و تشخیص ناهنجاری تأسیسات نفت و گاز ۱۲ اظهارنامه ثبت اختراع در سال ۱۴۰۴ دارد. مراجع روش‌شناختی عمومی شامل نقشه شدت لحظه‌ای زمین‌لرزه (ShakeMap) و راهنماهای آسیب‌پذیری لرزه‌ای خطوط لوله از جمله رویکرد American Lifelines Alliance است. ارتباط این پروژه با آن سوابق، استفاده از منطق برآورد شدت و آسیب است؛ سامانه تحویلی همان محصول موجود پس از بهینه‌سازی با داده کارفرما خواهد بود."
            ],
        ),
        (
            "منابع اطلاعات",
            [
                "داده شبکه خطوط، تأسیسات، شیرها و رویه بازرسی که کارفرما تحویل می‌دهد؛ خوراک رویداد لرزه‌ای شامل موقعیت، بزرگی، عمق و زمان از مرجع مورد تأیید کارفرما؛ استانداردها و دستورالعمل‌های فنی که کارفرما معرفی می‌کند. دامنه قرارداد بهینه‌سازی محصول موجود با همین داده‌ها است."
            ],
        ),
        (
            "روش اجرا و تجزيه",
            [
                "روش اجرا انطباق محصول موجود است. شکاف داده در ماه اول بسته می‌شود، داده کارفرما کنترل کیفیت و بارگذاری می‌شود، و ضرایب مدل شدت و آسیب و قواعد اولویت فقط با همان داده تنظیم می‌شوند. نرم‌افزار به صورت ادواری و قابل آزمون تحویل می‌شود. تحلیل خروجی ترکیبی از شدت برآوردشده، آسیب‌پذیری خط و تأسیسات، و اولویت بازرسی است."
            ],
        ),
        (
            "ریسک",
            ["ریسک‌های اصلی به داده کارفرما، کیفیت مختصات، خوراک لرزه‌ای و انتظار دامنه کار برمی‌گردند."],
        ),
    ]
    tables_after = {
        "روشهای ارزیابی": (
            ["شاخص ارزیابی", "معیار قابل قبول"],
            [
                ["پوشش کارکردهای درخواست", "هر هشت کارکرد در سناریوی آزمون قابل مشاهده باشد"],
                ["دریافت مشخصات زلزله", "ثبت موقعیت، بزرگی، عمق و زمان برای رویداد آزمون"],
                ["اولویت بازرسی", "فهرست اولویت‌دار خطوط داخل محدوده اثر"],
                ["اطلاع‌رسانی", "ارسال خروجی آزمون به نقش‌های معرفی‌شده کارفرما"],
                ["پذیرش کاربر", "تأیید سناریو توسط نماینده کارفرما"],
                ["مستندات و آموزش", "تحویل راهنما و برگزاری جلسه آموزش"],
            ],
        ),
        "ذینفعان پروژه": (
            ["ذینفع", "نقش", "برنامه مدیریت"],
            [
                ["عملیات و مدیریت بحران شرکت انتقال گاز", "بهره‌بردار تصمیم", "گزارش رویداد و اولویت بازرسی"],
                ["مناطق عملیاتی", "دریافت هشدار و اقدام", "تعیین نقش‌های پیامک و اپ در ماه ۱"],
                ["بازرسی فنی", "بازرسی اولویت‌دار", "بازخورد نتیجه بازدید برای اصلاح ماه ۶"],
                ["پژوهش و فناوری کارفرما", "ناظر قرارداد", "تحویل مقاطع و تأیید مایلستون"],
                ["HSE و پدافند غیرعامل", "ایمنی و تداوم خدمت", "بازبینی پیامد ایمنی سناریوها"],
            ],
        ),
        "ریسک": (
            ["ریسک", "اثر", "برنامه مدیریت"],
            [
                ["تأخیر در تحویل داده شبکه", "بالا", "تثبیت پروتکل داده در ماه ۱ و ادامه کار با داده نمونه تا رسیدن داده کامل"],
                ["ناهمگنی مختصات و مشخصات خطوط", "بالا", "کنترل کیفیت در فعالیت ۲-۱ و تحویل فهرست مغایرت به کارفرما"],
                ["تغییر خوراک مرجع لرزه‌نگاری", "متوسط", "اتصال لایه‌ای تا تعویض منبع مدل بهینه‌شده را عوض نکند"],
                ["دسترسی محدود منطقه به اپلیکیشن", "متوسط", "وب و پیامک در کنار اپلیکیشن"],
                ["تفسیر قرارداد به‌عنوان ساخت از صفر", "متوسط", "صورت‌جلسه ماه ۱: محصول TRL 4 موجود است و فقط با داده کارفرما بهینه می‌شود"],
            ],
        ),
    }
    for snippet, paragraphs in sections:
        heading = find_paragraph(body, snippet)
        remove_following_empties(heading)
        cursor = heading
        for text in paragraphs:
            paragraph = make_paragraph(text, size=12, align="both")
            cursor.addnext(paragraph)
            cursor = paragraph
        if snippet in tables_after:
            header, data = tables_after[snippet]
            table = make_table(doc, header, data, font=10)
            cursor.addnext(table._tbl)


def clone_person_blocks(body):
    children = list(body.iterchildren())
    start = end = None
    for index, child in enumerate(children):
        text = paragraph_text(child)
        if start is None and "نام و نام خانوادگي" in text and "بعنوان" in text:
            start = index
        if start is not None and "امضا مجري و همكاران" in text:
            end = index
            break
    if start is None or end is None:
        raise RuntimeError("person block not found")
    block = children[start : end + 1]
    anchor = children[end + 1]
    for _ in range(6):
        for element in block:
            anchor.addprevious(deepcopy(element))


def block_paragraph(elements, snippet):
    needle = norm(snippet)
    for element in elements:
        if element.tag == qn("w:p") and needle in norm(paragraph_text(element)):
            return element
    raise KeyError(snippet)


def block_tables(elements):
    return [element for element in elements if element.tag == qn("w:tbl")]


def table_from_element(doc, element):
    for table in doc.tables:
        if table._tbl is element:
            return table
    raise KeyError("table element")


def fill_people(doc):
    body = doc.element.body
    clone_person_blocks(body)
    children = list(body.iterchildren())
    starts = [
        index
        for index, child in enumerate(children)
        if child.tag == qn("w:p") and "نام و نام خانوادگي" in paragraph_text(child) and "بعنوان" in paragraph_text(child)
    ]
    if len(starts) != 7:
        raise RuntimeError(f"expected 7 person blocks, found {len(starts)}")
    for person, start, end in zip(PEOPLE, starts, starts[1:] + [None]):
        elements = children[start:end]
        trimmed = []
        for element in elements:
            text = paragraph_text(element)
            if "اين بخش" in text and "همكاران" in text:
                break
            trimmed.append(element)
        role_executor = "☑" if person["role"] == "مجری" else "☐"
        role_partner = "☑" if person["role"] != "مجری" else "☐"
        set_paragraph_runs(
            block_paragraph(trimmed, "بعنوان"),
            [(
                f"نام و نام خانوادگی: {person['name']}          به‌عنوان: مجری {role_executor}      همکار اصلی {role_partner}",
                True,
            )],
        )
        set_paragraph_runs(block_paragraph(trimmed, "مدرك تحصيلي"), [("مدرک تحصیلی: ", True), (person["degree"], False)])
        set_paragraph_runs(block_paragraph(trimmed, "كدملي"), [("کد ملی: ", True), (person["nid"], False)])
        set_paragraph_runs(block_paragraph(trimmed, "سابقه سنوات"), [("سابقه سنوات کاری: ", True), (f"{person['years']} سال", False)])
        set_paragraph_runs(block_paragraph(trimmed, "نوع استخدام"), [("نوع استخدام: ", True), (person["employment"], False)])
        set_paragraph_runs(block_paragraph(trimmed, "نشاني"), [("نشانی، کدپستی، تلفن و نمابر محل کار: ", True), (person["address"], False)])
        set_paragraph_runs(block_paragraph(trimmed, "تلفن همراه"), [("تلفن همراه: ", True), (person["mobile"], False)])
        set_paragraph_runs(block_paragraph(trimmed, "ايميل"), [("ایمیل: ", True), (person["email"], False)])
        set_paragraph_runs(
            block_paragraph(trimmed, "خلاصه سوابق"),
            [("خلاصه سوابق علمی، تخصصی و تحقیقاتی: ", True), (person["bio"], False)],
        )
        set_paragraph_runs(
            block_paragraph(trimmed, "اينجانب"),
            [(
                f"اینجانب {person['name']} بدین‌وسیله مراتب فوق را تایید می‌کنم و به‌عنوان {person['role']} در پروژه حاضر فعالیت خواهم داشت. محل امضا:",
                False,
            )],
        )
        tables = [table_from_element(doc, element) for element in block_tables(trimmed)]
        if len(tables) < 3:
            raise RuntimeError(f"person tables missing for {person['name']}")
        edu, research, industrial = tables[0], tables[1], tables[2]
        for row_index, record in enumerate(person["edu"], start=1):
            values = [str(row_index), *record]
            for col, value in enumerate(values):
                set_cell(edu.rows[row_index].cells[col], value, size=9, align="center")
        records = person["research"] or [("—", "—", "—", "—")]
        ensure_row_count(research, 1 + len(records))
        for col, header in enumerate(["ردیف", "عنوان فعالیت", "کارفرما", "نقش", "سال اجرا"]):
            set_cell(research.rows[0].cells[col], header, bold=True, size=9, fill="1F4E79", color="FFFFFF")
        for row_index, record in enumerate(records, start=1):
            values = [str(row_index), *record]
            for col, value in enumerate(values):
                set_cell(research.rows[row_index].cells[col], value, size=8, align="right" if col == 1 else "center")
        records = person["industrial"] or [("—", "—", "—", "—")]
        ensure_row_count(industrial, 1 + len(records))
        for col, header in enumerate(["ردیف", "عنوان فعالیت", "کارفرما", "نقش", "سال اجرا"]):
            set_cell(industrial.rows[0].cells[col], header, bold=True, size=9, fill="1F4E79", color="FFFFFF")
        for row_index, record in enumerate(records, start=1):
            values = [str(row_index), *record]
            for col, value in enumerate(values):
                set_cell(industrial.rows[row_index].cells[col], value, size=8, align="right" if col == 1 else "center")


def fill_check_tables(doc):
    scale = find_table(doc, "آزمايشگاهي")
    cells = unique_cells(scale.rows[1])
    if len(cells) == 1:
        set_cell(cells[0], "سایر ☑ — بهینه‌سازی سامانه نرم‌افزاری موجود (بلوغ فناوری TRL 4) با داده‌های کارفرما", size=9, align="right")
    else:
        set_cell(cells[0], "سایر ☑", bold=True, size=10)
        set_cell(cells[1], "بهینه‌سازی سامانه نرم‌افزاری موجود (TRL 4) با داده‌های کارفرما", size=9, align="right")
    domain = find_table(doc, "پالایش")
    for cell in unique_cells(domain.rows[0]):
        if "انتقال" in cell.text:
            set_cell(cell, "انتقال ☑", bold=True, size=11)
    outputs = find_table(doc, "توسعه")
    labels = [
        ["توسعه/اصلاح فرآیند ☐", "تولید مواد ☐", "ساخت/بهبود تجهیز ☐", "ساخت ابزار ☐"],
        ["توسعه نرم‌افزار ☑", "بسته تصمیم‌ساز ☑", "دستورالعمل/روش کار ☐", "مطالعات بازار ☐"],
    ]
    for r_index, row_labels in enumerate(labels):
        cells = unique_cells(outputs.rows[r_index])
        for cell, label in zip(cells, row_labels):
            set_cell(cell, label, bold=("☑" in label), size=9)


def fill_gantt(doc):
    table = find_table(doc, "کد فعالیت")
    header_count = 2
    existing = table._tbl.findall(qn("w:tr"))
    prototype = deepcopy(existing[header_count])
    for text_node in prototype.findall(".//" + qn("w:t")):
        text_node.text = ""
    for row in existing[header_count:]:
        table._tbl.remove(row)
    level_fill = {1: "E7EEF7", 2: "F7F9FC", 3: "FFFFFF"}
    bar_fill = {1: "1F4E79", 2: "2E75B6", 3: "9DC3E6"}
    for code, title, duration, weight, months in WBS:
        table._tbl.append(deepcopy(prototype))
        row = table.rows[-1]
        cells = row.cells
        if len(cells) < 28:
            raise RuntimeError(f"gantt row has {len(cells)} cells")
        level = code.count("-") + 1
        values = [code, title, str(duration), str(weight)]
        for index, value in enumerate(values):
            set_cell(
                cells[index],
                value,
                bold=(level == 1),
                size=8 if index == 1 else 8,
                align="right" if index == 1 else "center",
                fill=level_fill[level],
            )
        for month in range(1, 25):
            cell = cells[3 + month]
            if month in months:
                set_cell(cell, "", size=6, fill=bar_fill[level])
            else:
                set_cell(cell, "", size=6)
    widths = [700, 4600, 700, 700] + [300] * 24
    set_table_widths(table, widths)
    for index in range(4, 10):
        set_cell(table.rows[1].cells[index], str(index - 3), bold=True, size=8, fill="D6E3F0")
    for index in range(10, 28):
        set_cell(table.rows[1].cells[index], str(index - 3), size=7, fill="F2F2F2")


def fill_milestones(doc):
    table = find_table(doc, "مایل")
    ensure_row_count(table, 1 + len(MILESTONES), prototype_index=1)
    headers = ["شماره گزارش", "عنوان مایلستون", "کد فعالیت‌ها و دستاورد", "سهم از کل (درصد)", "زمان ارائه"]
    for index, header in enumerate(headers):
        set_cell(table.rows[0].cells[index], header, bold=True, size=9, fill="1F4E79", color="FFFFFF")
    for r_index, record in enumerate(MILESTONES, start=1):
        for c_index, value in enumerate(record):
            set_cell(table.rows[r_index].cells[c_index], value, size=8, align="right" if c_index in (1, 2) else "center")


def fill_personnel(doc, finance):
    table = find_table(doc, "هزينه كل")
    ensure_row_count(table, 2 + len(finance["rows"]), prototype_index=1)
    headers = [
        "هزینه کل (ریال)",
        "کل ساعات",
        "ماه‌های درگیر",
        "نفرساعت در ماه",
        "نرخ نهایی ساعت (ریال)",
        "ضریب‌ها (n)",
        "نرخ پایه ساعت (ریال)",
        "سنوات",
        "مدرک تحصیلی",
        "مرتبه",
        "کد ملی",
        "نام و نام خانوادگی",
        "ردیف",
    ]
    # Table is not bidi; XML column 0 is هزینه کل and column 12 is ردیف.
    for index, header in enumerate(headers):
        set_cell(table.rows[0].cells[index], header, bold=True, size=7, fill="1F4E79", color="FFFFFF")
    for offset, item in enumerate(finance["rows"], start=1):
        person = item["person"]
        values = [
            rial(item["total"]),
            str(item["hours"]),
            str(item["months"]),
            str(HOURS),
            rial(item["si"]),
            coef_label(person["coefs"]),
            rial(item["base"]),
            str(person["years"]),
            person["degree"],
            person["rank"],
            person["nid"],
            person["name"],
            str(offset),
        ]
        for index, value in enumerate(values):
            set_cell(table.rows[offset].cells[index], value, size=7, align="center")
    total_values = [rial(finance["personnel"]), "", "", "", "", "", "", "", "", "", "", "جمع حق‌الزحمه", ""]
    last = 1 + len(finance["rows"])
    for index, value in enumerate(total_values):
        set_cell(table.rows[last].cells[index], value, bold=True, size=7, fill="E7EEF7")
    widths = [1400, 900, 800, 900, 1300, 1500, 1300, 700, 1700, 900, 1200, 1800, 500]
    set_table_widths(table, widths)


def fill_financial_gantt(doc, finance):
    body = doc.element.body
    anchor = find_paragraph(body, "19-2")
    note = make_paragraph(
        "محاسبه طبق دستورالعمل حق‌الزحمه پژوهشی سال ۱۴۰۴ است. نرخ نهایی ساعت Si = B × n1 × n2 × n3 × n4 × n5 × n6. "
        "B از جدول شماره یک و سنوات معرفی‌شده هر فرد گرفته شده است. n1 برای همه ۱ است. "
        "ساعات ماهانه ۱۷۶ ساعت موظف است. هزینه هر فرد = Si × ۱۷۶ × تعداد ماه درگیر. "
        "سربار ۲۰ درصد حق‌الزحمه و بالاسری ۱۵ درصد (حق‌الزحمه + سربار) است. تجهیزات مشمول این دو قلم نیستند. "
        + " ".join(f"{item['person']['name']}: {item['person']['coef_why']}." for item in finance["rows"]),
        size=10,
    )
    title = make_paragraph("گانت مالی شش‌ماهه — توزیع ماهانه حق‌الزحمه، سربار، بالاسری و تجهیزات (ریال)", bold=True, size=13)
    header = ["ردیف", "شرح", "نرخ ماه فعال", "ماه ۱", "ماه ۲", "ماه ۳", "ماه ۴", "ماه ۵", "ماه ۶", "جمع"]
    data = []
    for index, item in enumerate(finance["rows"], start=1):
        active = item["si"] * HOURS
        data.append(
            [str(index), item["person"]["name"], rial(active)]
            + [rial(value) if value else "—" for value in item["monthly"]]
            + [rial(item["total"])]
        )
    data.append(["", "جمع حق‌الزحمه", ""] + [rial(value) for value in finance["by_month"]] + [rial(finance["personnel"])])
    data.append(["", "سربار ۲۰٪", ""] + [rial(value) for value in finance["overhead_m"]] + [rial(finance["overhead"])])
    data.append(["", "بالاسری ۱۵٪", ""] + [rial(value) for value in finance["balasari_m"]] + [rial(finance["balasari"])])
    data.append(["", "تجهیزات", ""] + [rial(value) for value in finance["equipment_m"]] + [rial(finance["equipment"])])
    data.append(["", "جمع کل ماه", ""] + [rial(value) for value in finance["grand_m"]] + [rial(finance["grand"])])
    table = make_table(doc, header, data, font=8)
    for cell in table.rows[-1].cells:
        shade_cell(cell, "1F4E79")
        for run in cell.paragraphs[0]._p.findall(qn("w:r")):
            rpr = run.find(qn("w:rPr"))
            if rpr is not None and rpr.find(qn("w:b")) is None:
                rpr.append(OxmlElement("w:b"))
            color = rpr.find(qn("w:color")) if rpr is not None else None
            if color is None and rpr is not None:
                color = OxmlElement("w:color")
                rpr.append(color)
            if color is not None:
                color.set(qn("w:val"), "FFFFFF")
    footnote = make_paragraph(
        "میزبانی و پردازش سامانه به شش قسط مساوی ماهانه و دو تبلت آزمون میدانی در ماه پنجم نشسته‌اند. "
        "جمع ستون آخر با جدول جمع کل هزینه‌ها یکی است. آخرین مایلستون ۲۰ درصد است.",
        size=10,
    )
    for node in (note, title, table._tbl, footnote):
        anchor.addprevious(node)


def fill_equipment_and_totals(doc, finance):
    equipment = find_table(doc, "قيمت كل")
    items = [
        ["0", rial(180_000_000), "0", rial(180_000_000), "1", "", "☑", "", "☑", "میزبانی و پردازش ابری سامانه برای شش ماه", "1"],
        ["0", rial(300_000_000), "0", rial(150_000_000), "2", "", "☑", "☑", "", "تبلت مقاوم آزمون میدانی اولویت‌بندی بازرسی", "2"],
        ["", "", "", "", "", "", "", "", "", "", ""],
    ]
    # rows: 0 group header, 1 unit header, 2-4 items, 5 total
    for row_index, values in enumerate(items, start=2):
        cells = unique_cells(equipment.rows[row_index])
        if len(cells) != len(values):
            # Fall back to visual cells when the row is not merged.
            cells = list(equipment.rows[row_index].cells)
        for cell, value in zip(cells, values):
            if value:
                set_cell(cell, value, size=8)
    total_cells = unique_cells(equipment.rows[5])
    # Prefer the rial total cell when the row is not one single merge.
    if len(total_cells) >= 2:
        set_cell(total_cells[1], rial(finance["equipment"]), bold=True, size=8, fill="E7EEF7")
    lab = find_table(doc, "نام آزمايش") if table_exists(doc, "نام آزمايش") else find_table(doc, "آزمايش")
    set_cell(lab.rows[1].cells[0], "1", size=8)
    set_cell(lab.rows[1].cells[1], "—", size=8)
    set_cell(lab.rows[1].cells[2], "—", size=8)
    set_cell(lab.rows[1].cells[3], "پروژه نرم‌افزاری است و آزمایش فیزیکی ندارد.", size=8, align="right")
    set_cell(lab.rows[1].cells[4], "—", size=8)
    set_cell(lab.rows[1].cells[5], "0", size=8)
    set_cell(lab.rows[1].cells[6], "0", size=8)
    body = doc.element.body
    set_paragraph_runs(
        find_paragraph(body, "موسسات ديگر") if paragraph_exists(body, "موسسات ديگر") else find_paragraph(body, "همكاري با"),
        [("آیا برای پیشبرد پروژه نیاز به همکاری با مؤسسات دیگر است (به‌جز مجری و کارفرما)؟    بلی ☐      خیر ☑", True)],
    )
    set_paragraph_runs(
        find_paragraph(body, "نام موسسه") if paragraph_exists(body, "نام موسسه") else find_paragraph(body, "نام مو"),
        [("نام مؤسسه: —", True), ("          نوع همکاری: —", False), ("          هزینه (ریال): 0", False)],
    )
    totals = find_table(doc, "پرسنلي")
    amounts = [
        finance["personnel"],
        finance["equipment"],
        0,
        0,
        finance["overhead"],
        finance["balasari"],
    ]
    for index, amount in enumerate(amounts, start=1):
        set_cell(totals.rows[index].cells[0], rial(amount), bold=True, size=10)
    set_cell(totals.rows[7].cells[0], rial(finance["grand"]), bold=True, size=11, fill="1F4E79", color="FFFFFF")
    for cell in unique_cells(totals.rows[7])[1:]:
        shade_cell(cell, "1F4E79")
        for run in cell.paragraphs[0]._p.findall(qn("w:r")):
            rpr = run.find(qn("w:rPr"))
            color = rpr.find(qn("w:color")) if rpr is not None else None
            if color is None and rpr is not None:
                color = OxmlElement("w:color")
                rpr.append(color)
            if color is not None:
                color.set(qn("w:val"), "FFFFFF")


def table_exists(doc, snippet) -> bool:
    try:
        find_table(doc, snippet)
        return True
    except KeyError:
        return False


def fill_closing(doc, finance):
    body = doc.element.body
    notes = find_paragraph(body, "مـلاحــظات") if paragraph_exists(body, "مـلاحــظات") else find_paragraph(body, "ملاحظات")
    extra = [
        f"جمع کل پروژه {rial(finance['grand'])} ریال است و داخل سقف حدود ۸۰ میلیارد ریال درخواست کارفرما قرار دارد. دلیل فاصله تا سقف، موجود بودن محصول با بلوغ فناوری TRL 4 و محدود بودن قرارداد به بهینه‌سازی با داده کارفرما در شش ماه است.",
        "ضرایب فقط جایی اعمال شده که سوابق معرفی‌شده شرط بند ۶ دستورالعمل ۱۴۰۴ را پوشش می‌دهد. برای خانم الهام کوکبی دانا کد ملی فایل معرفی با کد ملی آقای سهرابی تکراری بود و خالی مانده است. شماره همراه خانم بهاره کردی در همان فایل نامعتبر بود و خالی مانده است. هر دو مورد پیش از امضای نهایی تکمیل می‌شود.",
        "رایانه و چاپگر دفتر مجری از محل این قرارداد خریداری نمی‌شود. اقلام تجهیزاتی فقط میزبانی پردازش سامانه و تبلت آزمون میدانی است.",
    ]
    cursor = notes
    for text in extra:
        paragraph = make_paragraph(text, size=11)
        cursor.addnext(paragraph)
        cursor = paragraph
    date_paragraph = find_paragraph(body, "تاريخ")
    set_paragraph_runs(
        date_paragraph,
        [("تاریخ: ۱۴۰۵/۰۹/۲۱", True), ("                    امضای مجری: نصرت علی اشرفی پیامن", True)],
    )


def verify(path: Path, finance):
    doc = Document(str(path))
    chunks = [paragraph.text for paragraph in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in unique_cells(row):
                chunks.append(cell.text)
    text = "\n".join(chunks)
    required = [
        "TRL 4",
        "پترو پالاتوس",
        "نصرت علی اشرفی پیامن",
        "محمد پارسا سهرابی",
        "الهام کوکبی دانا",
        "منصوره قربانی",
        "بهاره کردی",
        "الهام بیده",
        "رستم قاسم خانی",
        rial(finance["grand"]),
        rial(finance["personnel"]),
        "گانت مالی شش‌ماهه",
        "پایان ماه ۶",
    ]
    missing = [item for item in required if item not in text]
    if missing:
        raise RuntimeError("verification missing: " + " | ".join(missing))
    if "زمان اجرای پروژه (ماه): 6" not in text and "زمان اجرای پروژه (ماه): " not in text:
        raise RuntimeError("duration line missing")
    print("verified", path.name, "chars", len(text))


def main():
    assert_wbs()
    finance = compute_finance()
    raw = next(path for path in PROPOSAL_DIR.iterdir() if path.name == RAW_NAME)
    doc = Document(str(raw))
    doc.core_properties.title = "پروپوزال سامانه ارزیابی خودکار و بلادرنگ"
    doc.core_properties.subject = "شرکت انتقال گاز ایران — بهینه‌سازی محصول TRL 4 — شش ماه"
    doc.core_properties.author = "شرکت دانش‌بنیان پترو پالاتوس"
    doc.core_properties.category = "پژوهش کاربردی"
    print("front")
    fill_front_matter(doc.element.body, finance)
    print("checks")
    fill_check_tables(doc)
    print("narrative")
    fill_narratives(doc)
    print("people")
    fill_people(doc)
    print("gantt")
    fill_gantt(doc)
    print("milestones")
    fill_milestones(doc)
    print("personnel")
    fill_personnel(doc, finance)
    print("financial gantt")
    fill_financial_gantt(doc, finance)
    print("totals")
    fill_equipment_and_totals(doc, finance)
    print("closing")
    fill_closing(doc, finance)
    repo_out = ROOT / OUT_NAME
    folder_out = PROPOSAL_DIR / OUT_NAME
    doc.save(str(repo_out))
    shutil.copyfile(repo_out, folder_out)
    verify(repo_out, finance)
    verify(folder_out, finance)
    print("--- FINANCE RIAL ---")
    for item in finance["rows"]:
        person = item["person"]
        print(
            person["name"],
            "B", rial(item["base"]),
            "coef", fmt_coef(item["coef"]),
            "Si", rial(item["si"]),
            "months", item["months"],
            "total", rial(item["total"]),
        )
    print("personnel", rial(finance["personnel"]))
    print("overhead", rial(finance["overhead"]))
    print("balasari", rial(finance["balasari"]))
    print("equipment", rial(finance["equipment"]))
    print("GRAND", rial(finance["grand"]))
    print("monthly", [rial(value) for value in finance["grand_m"]])
    print("summary words", len(SUMMARY.split()))
    print("saved", repo_out)
    print("saved", folder_out)


if __name__ == "__main__":
    main()
