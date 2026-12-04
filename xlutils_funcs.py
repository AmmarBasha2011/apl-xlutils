"""مولّد تلقائياً — مكتبة xlutils لـ APL.

مكتبة xlutils للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية xlutils، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

XLUTILS_FUNCS = {
    "كسلوتيلس_انسخ_انسخ": "xlutils.copy.copy",
    "كسلوتيلس_ديسبلي_سيل_ديسبلي": "xlutils.display.cell_display",
    "كسلوتيلس_ديسبلي_كوتيد_شيت_اسم": "xlutils.display.quoted_sheet_name",
    "كسلوتيلس_ساف_ساف": "xlutils.save.save",
    "كسلوتيلس_ستيليس_ستيليس": "xlutils.styles.Styles",
    "كسلوتيلس_ستيليس_ناميد_ستيل": "xlutils.styles.NamedStyle",
    "كسلوتيلس_صفّي_XLRD_ريدير": "xlutils.filter.XLRDReader",
    "كسلوتيلس_صفّي_XLRD_ريدير_جلب_وركبوكس": "xlutils.filter.XLRDReader.get_workbooks",
    "كسلوتيلس_صفّي_XLWT_وريتير": "xlutils.filter.XLWTWriter",
    "كسلوتيلس_صفّي_XLWT_وريتير_أغلق": "xlutils.filter.XLWTWriter.close",
    "كسلوتيلس_صفّي_أساس_ريدير": "xlutils.filter.BaseReader",
    "كسلوتيلس_صفّي_أساس_ريدير_جلب_فيليباثس": "xlutils.filter.BaseReader.get_filepaths",
    "كسلوتيلس_صفّي_أساس_ريدير_جلب_وركبوكس": "xlutils.filter.BaseReader.get_workbooks",
    "كسلوتيلس_صفّي_أساس_صفّي": "xlutils.filter.BaseFilter",
    "كسلوتيلس_صفّي_أساس_صفّي_شيت": "xlutils.filter.BaseFilter.sheet",
    "كسلوتيلس_صفّي_أساس_صفّي_ضبط_ردشيت": "xlutils.filter.BaseFilter.set_rdsheet",
    "كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك": "xlutils.filter.BaseFilterInterface",
    "كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_بدء": "xlutils.filter.BaseFilterInterface.start",
    "كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_رو": "xlutils.filter.BaseFilterInterface.row",
    "كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_سيل": "xlutils.filter.BaseFilterInterface.cell",
    "كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_شيت": "xlutils.filter.BaseFilterInterface.sheet",
    "كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_ضبط_ردشيت": "xlutils.filter.BaseFilterInterface.set_rdsheet",
    "كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_فينيش": "xlutils.filter.BaseFilterInterface.finish",
    "كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_وركبوك": "xlutils.filter.BaseFilterInterface.workbook",
    "كسلوتيلس_صفّي_أساس_وريتير": "xlutils.filter.BaseWriter",
    "كسلوتيلس_صفّي_أساس_وريتير_أغلق": "xlutils.filter.BaseWriter.close",
    "كسلوتيلس_صفّي_أساس_وريتير_بدء": "xlutils.filter.BaseWriter.start",
    "كسلوتيلس_صفّي_أساس_وريتير_جلب_تدفق": "xlutils.filter.BaseWriter.get_stream",
    "كسلوتيلس_صفّي_أساس_وريتير_رو": "xlutils.filter.BaseWriter.row",
    "كسلوتيلس_صفّي_أساس_وريتير_سيل": "xlutils.filter.BaseWriter.cell",
    "كسلوتيلس_صفّي_أساس_وريتير_شيت": "xlutils.filter.BaseWriter.sheet",
    "كسلوتيلس_صفّي_أساس_وريتير_ضبط_ردشيت": "xlutils.filter.BaseWriter.set_rdsheet",
    "كسلوتيلس_صفّي_أساس_وريتير_فينيش": "xlutils.filter.BaseWriter.finish",
    "كسلوتيلس_صفّي_أساس_وريتير_وركبوك": "xlutils.filter.BaseWriter.workbook",
    "كسلوتيلس_صفّي_بروسيس": "xlutils.filter.process",
    "كسلوتيلس_صفّي_تدفق_وريتير": "xlutils.filter.StreamWriter",
    "كسلوتيلس_صفّي_تدفق_وريتير_جلب_تدفق": "xlutils.filter.StreamWriter.get_stream",
    "كسلوتيلس_صفّي_جلوب_ريدير": "xlutils.filter.GlobReader",
    "كسلوتيلس_صفّي_جلوب_ريدير_جلب_فيليباثس": "xlutils.filter.GlobReader.get_filepaths",
    "كسلوتيلس_صفّي_خطأ_صفّي": "xlutils.filter.ErrorFilter",
    "كسلوتيلس_صفّي_خطأ_صفّي_بدء": "xlutils.filter.ErrorFilter.start",
    "كسلوتيلس_صفّي_خطأ_صفّي_جلب_تدفق": "xlutils.filter.ErrorFilter.get_stream",
    "كسلوتيلس_صفّي_خطأ_صفّي_جلب_وركبوكس": "xlutils.filter.ErrorFilter.get_workbooks",
    "كسلوتيلس_صفّي_خطأ_صفّي_سيل": "xlutils.filter.ErrorFilter.cell",
    "كسلوتيلس_صفّي_خطأ_صفّي_شيت": "xlutils.filter.ErrorFilter.sheet",
    "كسلوتيلس_صفّي_خطأ_صفّي_فينيش": "xlutils.filter.ErrorFilter.finish",
    "كسلوتيلس_صفّي_ديريكتوري_وريتير": "xlutils.filter.DirectoryWriter",
    "كسلوتيلس_صفّي_ديريكتوري_وريتير_جلب_تدفق": "xlutils.filter.DirectoryWriter.get_stream",
    "كسلوتيلس_صفّي_كولومن_تريمير": "xlutils.filter.ColumnTrimmer",
    "كسلوتيلس_صفّي_كولومن_تريمير_أضف_مدى": "xlutils.filter.ColumnTrimmer.add_range",
    "كسلوتيلس_صفّي_كولومن_تريمير_بدء": "xlutils.filter.ColumnTrimmer.start",
    "كسلوتيلس_صفّي_كولومن_تريمير_سيل": "xlutils.filter.ColumnTrimmer.cell",
    "كسلوتيلس_صفّي_كولومن_تريمير_شيت": "xlutils.filter.ColumnTrimmer.sheet",
    "كسلوتيلس_صفّي_كولومن_تريمير_ضبط_ردشيت": "xlutils.filter.ColumnTrimmer.set_rdsheet",
    "كسلوتيلس_صفّي_كولومن_تريمير_فلوش": "xlutils.filter.ColumnTrimmer.flush",
    "كسلوتيلس_صفّي_كولومن_تريمير_فينيش": "xlutils.filter.ColumnTrimmer.finish",
    "كسلوتيلس_صفّي_كولومن_تريمير_وركبوك": "xlutils.filter.ColumnTrimmer.workbook",
    "كسلوتيلس_صفّي_مدى": "xlutils.filter.Range",
    "كسلوتيلس_صفّي_ميثود_صفّي": "xlutils.filter.MethodFilter",
    "كسلوتيلس_صفّي_ميثود_صفّي_كالير": "xlutils.filter.MethodFilter.caller",
    "كسلوتيلس_صفّي_ميثود_صفّي_ميثود": "xlutils.filter.MethodFilter.method",
    "كسلوتيلس_صفّي_ميموري_لوجير": "xlutils.filter.MemoryLogger",
    "كسلوتيلس_صفّي_ميموري_لوجير_ميثود": "xlutils.filter.MemoryLogger.method",
    "كسلوتيلس_صفّي_يتشو": "xlutils.filter.Echo",
    "كسلوتيلس_صفّي_يتشو_ميثود": "xlutils.filter.Echo.method",
    "كسلوتيلس_عرض_تشيك_شيت": "xlutils.view.CheckSheet",
    "كسلوتيلس_عرض_تشيك_شيت_كومبار": "xlutils.view.CheckSheet.compare",
    "كسلوتيلس_عرض_تشيكير_عرض": "xlutils.view.CheckerView",
    "كسلوتيلس_عرض_رو": "xlutils.view.Row",
    "كسلوتيلس_عرض_شيت_عرض": "xlutils.view.SheetView",
    "كسلوتيلس_عرض_عرض": "xlutils.view.View",
    "كسلوتيلس_عرض_فهرس": "xlutils.view.Index",
    "كسلوتيلس_عرض_كول": "xlutils.view.Col",
    "كسلوتيلس_مارجينس_تشيك_ملف": "xlutils.margins.check_file",
    "كسلوتيلس_مارجينس_رقم_من_جود_روس": "xlutils.margins.number_of_good_rows",
    "كسلوتيلس_مارجينس_رقم_من_جود_كولس": "xlutils.margins.number_of_good_cols",
    "كسلوتيلس_مارجينس_ساف_ينكود": "xlutils.margins.safe_encode",
    "كسلوتيلس_مارجينس_سيلس_كل_جونك": "xlutils.margins.cells_all_junk",
    "كسلوتيلس_مارجينس_مين": "xlutils.margins.main",
    "كسلوتيلس_مارجينس_يسبونك": "xlutils.margins.ispunc",
}

XLUTILS_CONSTS = {
    "كسلوتيلس_عرض_XL_CELL_DATE": "xlutils.view.XL_CELL_DATE",
    "كسلوتيلس_كومبات_PY3": "xlutils.compat.PY3",
    "كسلوتيلس_مارجينس_XL_CELL_BLANK": "xlutils.margins.XL_CELL_BLANK",
    "كسلوتيلس_مارجينس_XL_CELL_EMPTY": "xlutils.margins.XL_CELL_EMPTY",
    "كسلوتيلس_مارجينس_XL_CELL_TEXT": "xlutils.margins.XL_CELL_TEXT",
    "كسلوتيلس_مارجينس_XL_CELL_رقم": "xlutils.margins.XL_CELL_NUMBER",
}

IMPORT_MODULES = ['xlutils', 'xlutils.compat', 'xlutils.copy', 'xlutils.display', 'xlutils.filter', 'xlutils.margins', 'xlutils.save', 'xlutils.styles', 'xlutils.view']
IMPORT_CHECK = r"(?<![\w.])(?:xlutils)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

XLUTILS_HELP = [
    "# xlutils - مكتبة xlutils للغة APL",
]

_XLUTILS_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _xlutils_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in XLUTILS_CONSTS:
        return XLUTILS_CONSTS[word]
    if word in XLUTILS_FUNCS:
        return XLUTILS_FUNCS[word] + (open_paren or "")
    return match.group(0)


def XLUTILS_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _XLUTILS_TOKEN.sub(_xlutils_replace, text)
