"""مولّد تلقائياً — مكتبة docx_revisions لـ APL.

مكتبة docx_revisions للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية docx_revisions، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

DOCX_REVISIONS_FUNCS = {
    "دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف": "docx_revisions.paragraph.RevisionParagraph",
    "دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف_أضف_تراكيد_ديليتيون": "docx_revisions.paragraph.RevisionParagraph.add_tracked_deletion",
    "دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف_أضف_تراكيد_ينسيرتيون": "docx_revisions.paragraph.RevisionParagraph.add_tracked_insertion",
    "دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف_تكرار_ينير_كونتينت": "docx_revisions.paragraph.RevisionParagraph.iter_inner_content",
    "دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف_ريبلاك_تراكيد": "docx_revisions.paragraph.RevisionParagraph.replace_tracked",
    "دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف_ريبلاك_تراكيد_عند": "docx_revisions.paragraph.RevisionParagraph.replace_tracked_at",
    "دوكس_ريفيسيونس_باراجراف_ريفيسيون_باراجراف_فروم_باراجراف": "docx_revisions.paragraph.RevisionParagraph.from_paragraph",
    "دوكس_ريفيسيونس_دوكومينت_ريفيسيون_دوكومينت": "docx_revisions.document.RevisionDocument",
    "دوكس_ريفيسيونس_دوكومينت_ريفيسيون_دوكومينت_اكسيبت_كل": "docx_revisions.document.RevisionDocument.accept_all",
    "دوكس_ريفيسيونس_دوكومينت_ريفيسيون_دوكومينت_جد_اند_ريبلاك_تراكيد": "docx_revisions.document.RevisionDocument.find_and_replace_tracked",
    "دوكس_ريفيسيونس_دوكومينت_ريفيسيون_دوكومينت_ريجيكت_كل": "docx_revisions.document.RevisionDocument.reject_all",
    "دوكس_ريفيسيونس_دوكومينت_ريفيسيون_دوكومينت_ساف": "docx_revisions.document.RevisionDocument.save",
    "دوكس_ريفيسيونس_ريفيسيون_تراكيد_تشانج": "docx_revisions.revision.TrackedChange",
    "دوكس_ريفيسيونس_ريفيسيون_تراكيد_تشانج_اكسيبت": "docx_revisions.revision.TrackedChange.accept",
    "دوكس_ريفيسيونس_ريفيسيون_تراكيد_تشانج_تكرار_رونس": "docx_revisions.revision.TrackedChange.iter_runs",
    "دوكس_ريفيسيونس_ريفيسيون_تراكيد_تشانج_تكرار_ينير_كونتينت": "docx_revisions.revision.TrackedChange.iter_inner_content",
    "دوكس_ريفيسيونس_ريفيسيون_تراكيد_تشانج_ريجيكت": "docx_revisions.revision.TrackedChange.reject",
    "دوكس_ريفيسيونس_ريفيسيون_تراكيد_ديليتيون": "docx_revisions.revision.TrackedDeletion",
    "دوكس_ريفيسيونس_ريفيسيون_تراكيد_ديليتيون_اكسيبت": "docx_revisions.revision.TrackedDeletion.accept",
    "دوكس_ريفيسيونس_ريفيسيون_تراكيد_ديليتيون_ريجيكت": "docx_revisions.revision.TrackedDeletion.reject",
    "دوكس_ريفيسيونس_ريفيسيون_تراكيد_ينسيرتيون": "docx_revisions.revision.TrackedInsertion",
    "دوكس_ريفيسيونس_ريفيسيون_تراكيد_ينسيرتيون_اكسيبت": "docx_revisions.revision.TrackedInsertion.accept",
    "دوكس_ريفيسيونس_ريفيسيون_تراكيد_ينسيرتيون_ريجيكت": "docx_revisions.revision.TrackedInsertion.reject",
    "دوكس_ريفيسيونس_شغّل_ريفيسيون_شغّل": "docx_revisions.run.RevisionRun",
    "دوكس_ريفيسيونس_شغّل_ريفيسيون_شغّل_احذف_تراكيد": "docx_revisions.run.RevisionRun.delete_tracked",
    "دوكس_ريفيسيونس_شغّل_ريفيسيون_شغّل_ريبلاك_تراكيد_عند": "docx_revisions.run.RevisionRun.replace_tracked_at",
    "دوكس_ريفيسيونس_شغّل_ريفيسيون_شغّل_فروم_شغّل": "docx_revisions.run.RevisionRun.from_run",
    "دوكس_ريفيسيونس_وكسمل_CT_P_بر_تشانج": "docx_revisions.oxml.CT_PPrChange",
    "دوكس_ريفيسيونس_وكسمل_CT_P_بر_تشانج_جلب_ور_أضف_ب_بر": "docx_revisions.oxml.CT_PPrChange.get_or_add_pPr",
    "دوكس_ريفيسيونس_وكسمل_CT_R_بر_تشانج": "docx_revisions.oxml.CT_RPrChange",
    "دوكس_ريفيسيونس_وكسمل_CT_R_بر_تشانج_جلب_ور_أضف_ر_بر": "docx_revisions.oxml.CT_RPrChange.get_or_add_rPr",
    "دوكس_ريفيسيونس_وكسمل_CT_تبل_بر_تشانج": "docx_revisions.oxml.CT_TblPrChange",
    "دوكس_ريفيسيونس_وكسمل_CT_تبل_بر_تشانج_جلب_ور_أضف_تبل_بر": "docx_revisions.oxml.CT_TblPrChange.get_or_add_tblPr",
    "دوكس_ريفيسيونس_وكسمل_CT_تر_بر_تشانج": "docx_revisions.oxml.CT_TrPrChange",
    "دوكس_ريفيسيونس_وكسمل_CT_تر_بر_تشانج_جلب_ور_أضف_تر_بر": "docx_revisions.oxml.CT_TrPrChange.get_or_add_trPr",
    "دوكس_ريفيسيونس_وكسمل_CT_تراك_تشانج": "docx_revisions.oxml.CT_TrackChange",
    "دوكس_ريفيسيونس_وكسمل_CT_تك_بر_تشانج": "docx_revisions.oxml.CT_TcPrChange",
    "دوكس_ريفيسيونس_وكسمل_CT_تك_بر_تشانج_جلب_ور_أضف_تك_بر": "docx_revisions.oxml.CT_TcPrChange.get_or_add_tcPr",
    "دوكس_ريفيسيونس_وكسمل_CT_سيكت_بر_تشانج": "docx_revisions.oxml.CT_SectPrChange",
    "دوكس_ريفيسيونس_وكسمل_CT_سيكت_بر_تشانج_جلب_ور_أضف_سيكت_بر": "docx_revisions.oxml.CT_SectPrChange.get_or_add_sectPr",
    "دوكس_ريفيسيونس_وكسمل_CT_شغّل_تراك_تشانج": "docx_revisions.oxml.CT_RunTrackChange",
    "دوكس_ريفيسيونس_وكسمل_CT_شغّل_تراك_تشانج_أضف_ب": "docx_revisions.oxml.CT_RunTrackChange.add_p",
    "دوكس_ريفيسيونس_وكسمل_CT_شغّل_تراك_تشانج_أضف_تبل": "docx_revisions.oxml.CT_RunTrackChange.add_tbl",
    "دوكس_ريفيسيونس_وكسمل_CT_شغّل_تراك_تشانج_أضف_ر": "docx_revisions.oxml.CT_RunTrackChange.add_r",
    "دوكس_ريفيسيونس_وكسمل_ريجيستير_ريفيسيون_يليمينتس": "docx_revisions.oxml.register_revision_elements",
}

DOCX_REVISIONS_CONSTS = {
    "دوكس_ريفيسيونس_باراجراف_TYPE_تشيكينج": "docx_revisions.paragraph.TYPE_CHECKING",
    "دوكس_ريفيسيونس_ريفيسيون_TYPE_تشيكينج": "docx_revisions.revision.TYPE_CHECKING",
    "دوكس_ريفيسيونس_وكسمل_TYPE_تشيكينج": "docx_revisions.oxml.TYPE_CHECKING",
}

IMPORT_MODULES = ['docx_revisions', 'docx_revisions.document', 'docx_revisions.oxml', 'docx_revisions.paragraph', 'docx_revisions.revision', 'docx_revisions.run']
IMPORT_CHECK = r"(?<![\w.])(?:docx_revisions)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

DOCX_REVISIONS_HELP = [
    "# docx_revisions - مكتبة docx_revisions للغة APL",
]

_DOCX_REVISIONS_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _docx_revisions_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in DOCX_REVISIONS_CONSTS:
        return DOCX_REVISIONS_CONSTS[word]
    if word in DOCX_REVISIONS_FUNCS:
        return DOCX_REVISIONS_FUNCS[word] + (open_paren or "")
    return match.group(0)


def DOCX_REVISIONS_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _DOCX_REVISIONS_TOKEN.sub(_docx_revisions_replace, text)
