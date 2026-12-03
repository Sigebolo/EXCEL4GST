"""GST Workpaper VBA workbook kit.

The workbook is the client-side half of the GST workpaper: it imports a bank
CSV, codes the transactions (rules first, LLM for the rest) and produces the
GST101 return plus the workpaper and audit trail.

VBA is the only runtime. The generator here builds the workbook shell
(sheets, tables, formulas, named ranges) and packages it with the VBA source
so the macros can be installed by Excel once.
"""

from .builder import build_workbook, DEFAULT_COA  # noqa: F401
from .kit import build_download  # noqa: F401
