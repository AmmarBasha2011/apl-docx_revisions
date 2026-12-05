# مكتبة docx_revisions للغة APL

مكتبة docx_revisions للغة APL. كلمات عربية للغة APL تلف حزمة Python الحقيقية `docx_revisions`.

## التثبيت

```
عمار مكتبة تحميل docx_revisions
```

أو من داخل مشروعك:

```apl
استورد docx_revisions
```

## الاستخدام

المكتبة بتلف حزمة Python اسمها `docx_revisions`، فلازم تكون متسطبة:

```
pip install docx-revisions
```

## الكلمات اللي بتضيفها

**48 عنصراً عربياً** (الدوال: 45، الثوابت: 3).

| الكلمة | تقابل في Python | النوع |
|---|---|---|
| `دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف` | `docx_revisions.paragraph.RevisionParagraph` | دالة |
| `دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف_أضف_تراكيد_ديليتيون` | `docx_revisions.paragraph.RevisionParagraph.add_tracked_deletion` | دالة |
| `دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف_أضف_تراكيد_ينسيرتيون` | `docx_revisions.paragraph.RevisionParagraph.add_tracked_insertion` | دالة |
| `دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف_تكرار_ينير_كونتينت` | `docx_revisions.paragraph.RevisionParagraph.iter_inner_content` | دالة |
| `دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف_ريبلاك_تراكيد` | `docx_revisions.paragraph.RevisionParagraph.replace_tracked` | دالة |
| `دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف_ريبلاك_تراكيد_عند` | `docx_revisions.paragraph.RevisionParagraph.replace_tracked_at` | دالة |
| `دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف_فروم_باراجراف` | `docx_revisions.paragraph.RevisionParagraph.from_paragraph` | دالة |
| `دوكس_ريفيسيونس_دوكومينت_ريفيسيون_دوكومينت` | `docx_revisions.document.RevisionDocument` | دالة |
| `دوكس_ريفيسيونس_دوكومينت_ريفيسيون_دوكومينت_اكسيبت_كل` | `docx_revisions.document.RevisionDocument.accept_all` | دالة |
| `دوكس_ريفيسيونس_دوكومينت_ريفيسيون_دوكومينت_جد_اند_ريبلاك_تراكيد` | `docx_revisions.document.RevisionDocument.find_and_replace_tracked` | دالة |
| `دوكس_ريفيسيونس_دوكومينت_ريفيسيون_دوكومينت_ريجيكت_كل` | `docx_revisions.document.RevisionDocument.reject_all` | دالة |
| `دوكس_ريفيسيونس_دوكومينت_ريفيسيون_دوكومينت_ساف` | `docx_revisions.document.RevisionDocument.save` | دالة |
| `دوكس_ريفيسيونس_ريفيسيون_تراكيد_تشانج` | `docx_revisions.revision.TrackedChange` | دالة |
| `دوكس_ريفيسيونس_ريفيسيون_تراكيد_تشانج_اكسيبت` | `docx_revisions.revision.TrackedChange.accept` | دالة |
| `دوكس_ريفيسيونس_ريفيسيون_تراكيد_تشانج_تكرار_رونس` | `docx_revisions.revision.TrackedChange.iter_runs` | دالة |
| `دوكس_ريفيسيونس_ريفيسيون_تراكيد_تشانج_تكرار_ينير_كونتينت` | `docx_revisions.revision.TrackedChange.iter_inner_content` | دالة |
| `دوكس_ريفيسيونس_ريفيسيون_تراكيد_تشانج_ريجيكت` | `docx_revisions.revision.TrackedChange.reject` | دالة |
| `دوكس_ريفيسيونس_ريفيسيون_تراكيد_ديليتيون` | `docx_revisions.revision.TrackedDeletion` | دالة |
| `دوكس_ريفيسيونس_ريفيسيون_تراكيد_ديليتيون_اكسيبت` | `docx_revisions.revision.TrackedDeletion.accept` | دالة |
| `دوكس_ريفيسيونس_ريفيسيون_تراكيد_ديليتيون_ريجيكت` | `docx_revisions.revision.TrackedDeletion.reject` | دالة |
| `دوكس_ريفيسيونس_ريفيسيون_تراكيد_ينسيرتيون` | `docx_revisions.revision.TrackedInsertion` | دالة |
| `دوكس_ريفيسيونس_ريفيسيون_تراكيد_ينسيرتيون_اكسيبت` | `docx_revisions.revision.TrackedInsertion.accept` | دالة |
| `دوكس_ريفيسيونس_ريفيسيون_تراكيد_ينسيرتيون_ريجيكت` | `docx_revisions.revision.TrackedInsertion.reject` | دالة |
| `دوكس_ريفيسيونس_شغّل_ريفيسيون_شغّل` | `docx_revisions.run.RevisionRun` | دالة |
| `دوكس_ريفيسيونس_شغّل_ريفيسيون_شغّل_احذف_تراكيد` | `docx_revisions.run.RevisionRun.delete_tracked` | دالة |
| `دوكس_ريفيسيونس_شغّل_ريفيسيون_شغّل_ريبلاك_تراكيد_عند` | `docx_revisions.run.RevisionRun.replace_tracked_at` | دالة |
| `دوكس_ريفيسيونس_شغّل_ريفيسيون_شغّل_فروم_شغّل` | `docx_revisions.run.RevisionRun.from_run` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_P_بر_تشانج` | `docx_revisions.oxml.CT_PPrChange` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_P_بر_تشانج_جلب_ور_أضف_ب_بر` | `docx_revisions.oxml.CT_PPrChange.get_or_add_pPr` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_R_بر_تشانج` | `docx_revisions.oxml.CT_RPrChange` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_R_بر_تشانج_جلب_ور_أضف_ر_بر` | `docx_revisions.oxml.CT_RPrChange.get_or_add_rPr` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_تبل_بر_تشانج` | `docx_revisions.oxml.CT_TblPrChange` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_تبل_بر_تشانج_جلب_ور_أضف_تبل_بر` | `docx_revisions.oxml.CT_TblPrChange.get_or_add_tblPr` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_تر_بر_تشانج` | `docx_revisions.oxml.CT_TrPrChange` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_تر_بر_تشانج_جلب_ور_أضف_تر_بر` | `docx_revisions.oxml.CT_TrPrChange.get_or_add_trPr` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_تراك_تشانج` | `docx_revisions.oxml.CT_TrackChange` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_تك_بر_تشانج` | `docx_revisions.oxml.CT_TcPrChange` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_تك_بر_تشانج_جلب_ور_أضف_تك_بر` | `docx_revisions.oxml.CT_TcPrChange.get_or_add_tcPr` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_سيكت_بر_تشانج` | `docx_revisions.oxml.CT_SectPrChange` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_سيكت_بر_تشانج_جلب_ور_أضف_سيكت_بر` | `docx_revisions.oxml.CT_SectPrChange.get_or_add_sectPr` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_شغّل_تراك_تشانج` | `docx_revisions.oxml.CT_RunTrackChange` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_شغّل_تراك_تشانج_أضف_ب` | `docx_revisions.oxml.CT_RunTrackChange.add_p` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_شغّل_تراك_تشانج_أضف_تبل` | `docx_revisions.oxml.CT_RunTrackChange.add_tbl` | دالة |
| `دوكس_ريفيسيونس_وكسمل_CT_شغّل_تراك_تشانج_أضف_ر` | `docx_revisions.oxml.CT_RunTrackChange.add_r` | دالة |
| `دوكس_ريفيسيونس_وكسمل_ريجيستير_ريفيسيون_يليمينتس` | `docx_revisions.oxml.register_revision_elements` | دالة |
| `دوكس_ريفيسيونس_باراجراف_TYPE_تشيكينج` | `docx_revisions.paragraph.TYPE_CHECKING` | ثابت |
| `دوكس_ريفيسيونس_ريفيسيون_TYPE_تشيكينج` | `docx_revisions.revision.TYPE_CHECKING` | ثابت |
| `دوكس_ريفيسيونس_وكسمل_TYPE_تشيكينج` | `docx_revisions.oxml.TYPE_CHECKING` | ثابت |
