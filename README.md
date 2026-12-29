Last updated: 2026-12-04

# مكتبة xlutils للغة APL

مكتبة xlutils للغة APL. كلمات عربية للغة APL تلف حزمة Python الحقيقية `xlutils`.

## التثبيت

```
عمار مكتبة تحميل xlutils
```

أو من داخل مشروعك:

```apl
استورد xlutils
```

## الاستخدام

المكتبة بتلف حزمة Python اسمها `xlutils`، فلازم تكون متسطبة:

```
pip install xlutils
```

## الكلمات اللي بتضيفها

**86 عنصراً عربياً** (الدوال: 80، الثوابت: 6).

| الكلمة | تقابل في Python | النوع |
|---|---|---|
| `كسلوتيلس_انسخ_انسخ` | `xlutils.copy.copy` | دالة |
| `كسلوتيلس_ديسبلي_سيل_ديسبلي` | `xlutils.display.cell_display` | دالة |
| `كسلوتيلس_ديسبلي_كوتيد_شيت_اسم` | `xlutils.display.quoted_sheet_name` | دالة |
| `كسلوتيلس_ساف_ساف` | `xlutils.save.save` | دالة |
| `كسلوتيلس_ستيليس_ستيليس` | `xlutils.styles.Styles` | دالة |
| `كسلوتيلس_ستيليس_ناميد_ستيل` | `xlutils.styles.NamedStyle` | دالة |
| `كسلوتيلس_صفّي_XLRD_ريدير` | `xlutils.filter.XLRDReader` | دالة |
| `كسلوتيلس_صفّي_XLRD_ريدير_جلب_وركبوكس` | `xlutils.filter.XLRDReader.get_workbooks` | دالة |
| `كسلوتيلس_صفّي_XLWT_وريتير` | `xlutils.filter.XLWTWriter` | دالة |
| `كسلوتيلس_صفّي_XLWT_وريتير_أغلق` | `xlutils.filter.XLWTWriter.close` | دالة |
| `كسلوتيلس_صفّي_أساس_ريدير` | `xlutils.filter.BaseReader` | دالة |
| `كسلوتيلس_صفّي_أساس_ريدير_جلب_فيليباثس` | `xlutils.filter.BaseReader.get_filepaths` | دالة |
| `كسلوتيلس_صفّي_أساس_ريدير_جلب_وركبوكس` | `xlutils.filter.BaseReader.get_workbooks` | دالة |
| `كسلوتيلس_صفّي_أساس_صفّي` | `xlutils.filter.BaseFilter` | دالة |
| `كسلوتيلس_صفّي_أساس_صفّي_شيت` | `xlutils.filter.BaseFilter.sheet` | دالة |
| `كسلوتيلس_صفّي_أساس_صفّي_ضبط_ردشيت` | `xlutils.filter.BaseFilter.set_rdsheet` | دالة |
| `كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك` | `xlutils.filter.BaseFilterInterface` | دالة |
| `كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_بدء` | `xlutils.filter.BaseFilterInterface.start` | دالة |
| `كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_رو` | `xlutils.filter.BaseFilterInterface.row` | دالة |
| `كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_سيل` | `xlutils.filter.BaseFilterInterface.cell` | دالة |
| `كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_شيت` | `xlutils.filter.BaseFilterInterface.sheet` | دالة |
| `كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_ضبط_ردشيت` | `xlutils.filter.BaseFilterInterface.set_rdsheet` | دالة |
| `كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_فينيش` | `xlutils.filter.BaseFilterInterface.finish` | دالة |
| `كسلوتيلس_صفّي_أساس_صفّي_ينتيرفاك_وركبوك` | `xlutils.filter.BaseFilterInterface.workbook` | دالة |
| `كسلوتيلس_صفّي_أساس_وريتير` | `xlutils.filter.BaseWriter` | دالة |
| `كسلوتيلس_صفّي_أساس_وريتير_أغلق` | `xlutils.filter.BaseWriter.close` | دالة |
| `كسلوتيلس_صفّي_أساس_وريتير_بدء` | `xlutils.filter.BaseWriter.start` | دالة |
| `كسلوتيلس_صفّي_أساس_وريتير_جلب_تدفق` | `xlutils.filter.BaseWriter.get_stream` | دالة |
| `كسلوتيلس_صفّي_أساس_وريتير_رو` | `xlutils.filter.BaseWriter.row` | دالة |
| `كسلوتيلس_صفّي_أساس_وريتير_سيل` | `xlutils.filter.BaseWriter.cell` | دالة |
| `كسلوتيلس_صفّي_أساس_وريتير_شيت` | `xlutils.filter.BaseWriter.sheet` | دالة |
| `كسلوتيلس_صفّي_أساس_وريتير_ضبط_ردشيت` | `xlutils.filter.BaseWriter.set_rdsheet` | دالة |
| `كسلوتيلس_صفّي_أساس_وريتير_فينيش` | `xlutils.filter.BaseWriter.finish` | دالة |
| `كسلوتيلس_صفّي_أساس_وريتير_وركبوك` | `xlutils.filter.BaseWriter.workbook` | دالة |
| `كسلوتيلس_صفّي_بروسيس` | `xlutils.filter.process` | دالة |
| `كسلوتيلس_صفّي_تدفق_وريتير` | `xlutils.filter.StreamWriter` | دالة |
| `كسلوتيلس_صفّي_تدفق_وريتير_جلب_تدفق` | `xlutils.filter.StreamWriter.get_stream` | دالة |
| `كسلوتيلس_صفّي_جلوب_ريدير` | `xlutils.filter.GlobReader` | دالة |
| `كسلوتيلس_صفّي_جلوب_ريدير_جلب_فيليباثس` | `xlutils.filter.GlobReader.get_filepaths` | دالة |
| `كسلوتيلس_صفّي_خطأ_صفّي` | `xlutils.filter.ErrorFilter` | دالة |
| `كسلوتيلس_صفّي_خطأ_صفّي_بدء` | `xlutils.filter.ErrorFilter.start` | دالة |
| `كسلوتيلس_صفّي_خطأ_صفّي_جلب_تدفق` | `xlutils.filter.ErrorFilter.get_stream` | دالة |
| `كسلوتيلس_صفّي_خطأ_صفّي_جلب_وركبوكس` | `xlutils.filter.ErrorFilter.get_workbooks` | دالة |
| `كسلوتيلس_صفّي_خطأ_صفّي_سيل` | `xlutils.filter.ErrorFilter.cell` | دالة |
| `كسلوتيلس_صفّي_خطأ_صفّي_شيت` | `xlutils.filter.ErrorFilter.sheet` | دالة |
| `كسلوتيلس_صفّي_خطأ_صفّي_فينيش` | `xlutils.filter.ErrorFilter.finish` | دالة |
| `كسلوتيلس_صفّي_ديريكتوري_وريتير` | `xlutils.filter.DirectoryWriter` | دالة |
| `كسلوتيلس_صفّي_ديريكتوري_وريتير_جلب_تدفق` | `xlutils.filter.DirectoryWriter.get_stream` | دالة |
| `كسلوتيلس_صفّي_كولومن_تريمير` | `xlutils.filter.ColumnTrimmer` | دالة |
| `كسلوتيلس_صفّي_كولومن_تريمير_أضف_مدى` | `xlutils.filter.ColumnTrimmer.add_range` | دالة |
| `كسلوتيلس_صفّي_كولومن_تريمير_بدء` | `xlutils.filter.ColumnTrimmer.start` | دالة |
| `كسلوتيلس_صفّي_كولومن_تريمير_سيل` | `xlutils.filter.ColumnTrimmer.cell` | دالة |
| `كسلوتيلس_صفّي_كولومن_تريمير_شيت` | `xlutils.filter.ColumnTrimmer.sheet` | دالة |
| `كسلوتيلس_صفّي_كولومن_تريمير_ضبط_ردشيت` | `xlutils.filter.ColumnTrimmer.set_rdsheet` | دالة |
| `كسلوتيلس_صفّي_كولومن_تريمير_فلوش` | `xlutils.filter.ColumnTrimmer.flush` | دالة |
| `كسلوتيلس_صفّي_كولومن_تريمير_فينيش` | `xlutils.filter.ColumnTrimmer.finish` | دالة |
| `كسلوتيلس_صفّي_كولومن_تريمير_وركبوك` | `xlutils.filter.ColumnTrimmer.workbook` | دالة |
| `كسلوتيلس_صفّي_مدى` | `xlutils.filter.Range` | دالة |
| `كسلوتيلس_صفّي_ميثود_صفّي` | `xlutils.filter.MethodFilter` | دالة |
| `كسلوتيلس_صفّي_ميثود_صفّي_كالير` | `xlutils.filter.MethodFilter.caller` | دالة |
| `كسلوتيلس_صفّي_ميثود_صفّي_ميثود` | `xlutils.filter.MethodFilter.method` | دالة |
| `كسلوتيلس_صفّي_ميموري_لوجير` | `xlutils.filter.MemoryLogger` | دالة |
| `كسلوتيلس_صفّي_ميموري_لوجير_ميثود` | `xlutils.filter.MemoryLogger.method` | دالة |
| `كسلوتيلس_صفّي_يتشو` | `xlutils.filter.Echo` | دالة |
| `كسلوتيلس_صفّي_يتشو_ميثود` | `xlutils.filter.Echo.method` | دالة |
| `كسلوتيلس_عرض_تشيك_شيت` | `xlutils.view.CheckSheet` | دالة |
| `كسلوتيلس_عرض_تشيك_شيت_كومبار` | `xlutils.view.CheckSheet.compare` | دالة |
| `كسلوتيلس_عرض_تشيكير_عرض` | `xlutils.view.CheckerView` | دالة |
| `كسلوتيلس_عرض_رو` | `xlutils.view.Row` | دالة |
| `كسلوتيلس_عرض_شيت_عرض` | `xlutils.view.SheetView` | دالة |
| `كسلوتيلس_عرض_عرض` | `xlutils.view.View` | دالة |
| `كسلوتيلس_عرض_فهرس` | `xlutils.view.Index` | دالة |
| `كسلوتيلس_عرض_كول` | `xlutils.view.Col` | دالة |
| `كسلوتيلس_مارجينس_تشيك_ملف` | `xlutils.margins.check_file` | دالة |
| `كسلوتيلس_مارجينس_رقم_من_جود_روس` | `xlutils.margins.number_of_good_rows` | دالة |
| `كسلوتيلس_مارجينس_رقم_من_جود_كولس` | `xlutils.margins.number_of_good_cols` | دالة |
| `كسلوتيلس_مارجينس_ساف_ينكود` | `xlutils.margins.safe_encode` | دالة |
| `كسلوتيلس_مارجينس_سيلس_كل_جونك` | `xlutils.margins.cells_all_junk` | دالة |
| `كسلوتيلس_مارجينس_مين` | `xlutils.margins.main` | دالة |
| `كسلوتيلس_مارجينس_يسبونك` | `xlutils.margins.ispunc` | دالة |
| `كسلوتيلس_عرض_XL_CELL_DATE` | `xlutils.view.XL_CELL_DATE` | ثابت |
| `كسلوتيلس_كومبات_PY3` | `xlutils.compat.PY3` | ثابت |
| `كسلوتيلس_مارجينس_XL_CELL_BLANK` | `xlutils.margins.XL_CELL_BLANK` | ثابت |
| `كسلوتيلس_مارجينس_XL_CELL_EMPTY` | `xlutils.margins.XL_CELL_EMPTY` | ثابت |
| `كسلوتيلس_مارجينس_XL_CELL_TEXT` | `xlutils.margins.XL_CELL_TEXT` | ثابت |
| `كسلوتيلس_مارجينس_XL_CELL_رقم` | `xlutils.margins.XL_CELL_NUMBER` | ثابت |
