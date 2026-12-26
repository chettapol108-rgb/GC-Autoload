Option Explicit

Public Const GC_AUTOLOAD_VERSION As String = "3.6.0"
Public Const GC_AUTOLOAD_RELEASE_DATE As String = "2026-12-26"
'==============================================================================
' GC AutoLoad
'==============================================================================
'
' VERSION HISTORY
' v3.6.0 - 2026-12-26
' - Added per-SKU HasHeader (0/1) in Database column I.
' - Shortened only the final Name A copy in each set to its first word.
' - Preserved full normalized names and all other output copies.
' - Included HasHeader in batch validation before Load Data and XML export.
'
' v3.5.2 - 2026-11-18
' - Added ALL or single-SKU selection from AutoLoad-Input!C2.
' - Single-SKU translation clears normalized and all Database SKU outputs first.
' - Included SKU selection in batch checks before Load Data and XML export.
'
' v3.5.1 - 2026-11-01
' - Moved Date/Platform to A2/B2, input headers to row 3 and data to row 4.
' - Removed the input SKU selector and copy-count previews.
' - Clear Data now clears every SKU sheet listed in Database.
' - User reported the updated workflow works.
'
' v3.5.0 - 2026-10-31
' - Added multi-SKU processing with SP, TT and ALL platform selection.
' - Read per-SKU settings from Database and route output to each SKU sheet.
' - Export separate XML files for all SKUs in the loaded batch.
' - User reported testing passed; promoted from beta to stable.
'
' v3.4.1 - 2026-10-27
' - Fixed output header validation to accept both underscores and hyphens.
' - Supported Nx_OID / Nx-OID and Nx_BC / Nx-BC header formats.
' - Preserved column-position checks before clearing existing output.
'
' v3.4 - 2026-10-24
' - Added plain-text OID copies before barcode fields in each output set.
' - Updated input configuration and normalized OID, Barcode and Qty columns.
' - Added output template validation before clearing existing SKU data.
'
' v3.3 - 2026-10-07
' - Added SKU quantity validation between Raw Input and the Qty column.
' - Added detection for quantity mismatches in explicit "*Npcs" SKU declarations.
' - Improved input validation to prevent incorrect quantities from being translated.
' - Added clearer error messages when Raw Input quantity does not match order quantity.
' - Improved validation for duplicate Order ID + SKU rows by comparing against total order quantity.
' v3.2 - 2026-09-04
' - Added full Unicode support for XML export.
' - Fixed Korean, Chinese, Japanese, and other Unicode text being removed during XML export.
' - Improved XML text cleaning to preserve valid Unicode characters.
' - Added support for emoji and extended Unicode characters in XML output.
' - Improved XML special-character handling for &, <, >, quotes, and apostrophes.
' - Improved input validation using SKU, Order ID, and quantity.
' - Added support for grouping duplicate Order ID + SKU rows and validating total quantity.
' - Improved translation error messages and highlighted invalid input rows.
' - Standardized quantity input using "p" and "pcs".
'
' v3.1 - 2026-08-24
' - Added GC AutoLoad version information to Ribbon.
' - Added support for "pcs" quantity input.
' - Normalized "pcs" to internal "p" format.
'
' v3.0 - 2026-08-24
' - Converted GC AutoLoad into a centralized Excel Add-in (.xlam).
' - Added custom Ribbon.
' - Centralized shared AutoLoad functions.
'
' v2.4.2
' - Previous standalone workbook version.
'
'==============================================================================
