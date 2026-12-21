"""Every tool page. To add a tool, write its page and append it here.

The sidebar, the Ctrl+N shortcuts and the page stack are built from this list.
"""

from xlknife.ui.pages.base import ToolPage
from xlknife.ui.pages.diff_page import DiffPage
from xlknife.ui.pages.match_page import MatchPage
from xlknife.ui.pages.merge_page import MergePage
from xlknife.ui.pages.pdf_page import PdfPage
from xlknife.ui.pages.split_page import SplitPage
from xlknife.ui.pages.unpivot_page import UnpivotPage

PAGES: list[type[ToolPage]] = [
    DiffPage,
    MergePage,
    SplitPage,
    MatchPage,
    PdfPage,
    UnpivotPage,  # last, so the other tools keep their Ctrl+N shortcuts
]
