"""مولّد تلقائياً — مكتبة pylightxl لـ APL.

مكتبة pylightxl للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية pylightxl، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

PYLIGHTXL_FUNCS = {
    "بيليغتكسل_بيليغتكسل_داتاباس": "pylightxl.pylightxl.Database",
    "بيليغتكسل_بيليغتكسل_داتاباس_أضف_نر": "pylightxl.pylightxl.Database.add_nr",
    "بيليغتكسل_بيليغتكسل_داتاباس_أضف_وس": "pylightxl.pylightxl.Database.add_ws",
    "بيليغتكسل_بيليغتكسل_داتاباس_احذف_نر": "pylightxl.pylightxl.Database.remove_nr",
    "بيليغتكسل_بيليغتكسل_داتاباس_احذف_وس": "pylightxl.pylightxl.Database.remove_ws",
    "بيليغتكسل_بيليغتكسل_داتاباس_رينام_وس": "pylightxl.pylightxl.Database.rename_ws",
    "بيليغتكسل_بيليغتكسل_داتاباس_ضبط_يمبتيسيل": "pylightxl.pylightxl.Database.set_emptycell",
    "بيليغتكسل_بيليغتكسل_داتاباس_نر": "pylightxl.pylightxl.Database.nr",
    "بيليغتكسل_بيليغتكسل_داتاباس_وس": "pylightxl.pylightxl.Database.ws",
    "بيليغتكسل_بيليغتكسل_ريدكسف": "pylightxl.pylightxl.readcsv",
    "بيليغتكسل_بيليغتكسل_ريدكسل": "pylightxl.pylightxl.readxl",
    "بيليغتكسل_بيليغتكسل_ريدكسل_تشيك_يكسيلفيل": "pylightxl.pylightxl.readxl_check_excelfile",
    "بيليغتكسل_بيليغتكسل_ريدكسل_جلب_ستيليس": "pylightxl.pylightxl.readxl_get_styles",
    "بيليغتكسل_بيليغتكسل_ريدكسل_جلب_شاريد_سترينجس": "pylightxl.pylightxl.readxl_get_sharedStrings",
    "بيليغتكسل_بيليغتكسل_ريدكسل_جلب_وركبوك": "pylightxl.pylightxl.readxl_get_workbook",
    "بيليغتكسل_بيليغتكسل_ريدكسل_جلب_وركبوكسملريلس": "pylightxl.pylightxl.readxl_get_workbookxmlrels",
    "بيليغتكسل_بيليغتكسل_ريدكسل_سكراب": "pylightxl.pylightxl.readxl_scrape",
    "بيليغتكسل_بيليغتكسل_وتيليتي_ادريس_2_فهرس": "pylightxl.pylightxl.utility_address2index",
    "بيليغتكسل_بيليغتكسل_وتيليتي_فهرس_2_ادريس": "pylightxl.pylightxl.utility_index2address",
    "بيليغتكسل_بيليغتكسل_وتيليتي_كسمل_ناميسباك": "pylightxl.pylightxl.utility_xml_namespace",
    "بيليغتكسل_بيليغتكسل_وتيليتي_كولومنليتير_2_نوم": "pylightxl.pylightxl.utility_columnletter2num",
    "بيليغتكسل_بيليغتكسل_وتيليتي_نوم_2_كولومنليتيرس": "pylightxl.pylightxl.utility_num2columnletters",
    "بيليغتكسل_بيليغتكسل_وركشيت": "pylightxl.pylightxl.Worksheet",
    "بيليغتكسل_بيليغتكسل_وركشيت_ادريس": "pylightxl.pylightxl.Worksheet.address",
    "بيليغتكسل_بيليغتكسل_وركشيت_حدّث_ادريس": "pylightxl.pylightxl.Worksheet.update_address",
    "بيليغتكسل_بيليغتكسل_وركشيت_حدّث_فهرس": "pylightxl.pylightxl.Worksheet.update_index",
    "بيليغتكسل_بيليغتكسل_وركشيت_رو": "pylightxl.pylightxl.Worksheet.row",
    "بيليغتكسل_بيليغتكسل_وركشيت_سد": "pylightxl.pylightxl.Worksheet.ssd",
    "بيليغتكسل_بيليغتكسل_وركشيت_ضبط_يمبتيسيل": "pylightxl.pylightxl.Worksheet.set_emptycell",
    "بيليغتكسل_بيليغتكسل_وركشيت_فهرس": "pylightxl.pylightxl.Worksheet.index",
    "بيليغتكسل_بيليغتكسل_وركشيت_كول": "pylightxl.pylightxl.Worksheet.col",
    "بيليغتكسل_بيليغتكسل_وركشيت_كيرو": "pylightxl.pylightxl.Worksheet.keyrow",
    "بيليغتكسل_بيليغتكسل_وركشيت_كيكول": "pylightxl.pylightxl.Worksheet.keycol",
    "بيليغتكسل_بيليغتكسل_وركشيت_مدى": "pylightxl.pylightxl.Worksheet.range",
    "بيليغتكسل_بيليغتكسل_وريتيكسف": "pylightxl.pylightxl.writecsv",
    "بيليغتكسل_بيليغتكسل_وريتيكسل": "pylightxl.pylightxl.writexl",
    "بيليغتكسل_بيليغتكسل_وريتيكسل_الت_اب_نص": "pylightxl.pylightxl.writexl_alt_app_text",
    "بيليغتكسل_بيليغتكسل_وريتيكسل_الت_جيتشيتريف": "pylightxl.pylightxl.writexl_alt_getsheetref",
    "بيليغتكسل_بيليغتكسل_وريتيكسل_الت_وريتير": "pylightxl.pylightxl.writexl_alt_writer",
    "بيليغتكسل_بيليغتكسل_وريتيكسل_جديد_اب_نص": "pylightxl.pylightxl.writexl_new_app_text",
    "بيليغتكسل_بيليغتكسل_وريتيكسل_جديد_ريلس_نص": "pylightxl.pylightxl.writexl_new_rels_text",
    "بيليغتكسل_بيليغتكسل_وريتيكسل_جديد_شاريد_سترينجس_نص": "pylightxl.pylightxl.writexl_new_sharedStrings_text",
    "بيليغتكسل_بيليغتكسل_وريتيكسل_جديد_كور_نص": "pylightxl.pylightxl.writexl_new_core_text",
    "بيليغتكسل_بيليغتكسل_وريتيكسل_جديد_كونتينت_أنواع_نص": "pylightxl.pylightxl.writexl_new_content_types_text",
    "بيليغتكسل_بيليغتكسل_وريتيكسل_جديد_وركبوك_نص": "pylightxl.pylightxl.writexl_new_workbook_text",
    "بيليغتكسل_بيليغتكسل_وريتيكسل_جديد_وركبوكريلس_نص": "pylightxl.pylightxl.writexl_new_workbookrels_text",
    "بيليغتكسل_بيليغتكسل_وريتيكسل_جديد_وركشيت_نص": "pylightxl.pylightxl.writexl_new_worksheet_text",
    "بيليغتكسل_بيليغتكسل_وريتيكسل_جديد_وريتير": "pylightxl.pylightxl.writexl_new_writer",
}

PYLIGHTXL_CONSTS = {
    "بيليغتكسل_بيليغتكسل_PYVER": "pylightxl.pylightxl.PYVER",
}

IMPORT_MODULES = ['pylightxl', 'pylightxl.pylightxl']
IMPORT_CHECK = r"(?<![\w.])(?:pylightxl)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

PYLIGHTXL_HELP = [
    "# pylightxl - مكتبة pylightxl للغة APL",
]

_PYLIGHTXL_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _pylightxl_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in PYLIGHTXL_CONSTS:
        return PYLIGHTXL_CONSTS[word]
    if word in PYLIGHTXL_FUNCS:
        return PYLIGHTXL_FUNCS[word] + (open_paren or "")
    return match.group(0)


def PYLIGHTXL_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _PYLIGHTXL_TOKEN.sub(_pylightxl_replace, text)
