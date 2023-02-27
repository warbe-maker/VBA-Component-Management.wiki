## Approaches 
- Delete and re-import
- Direct code replace
## Applicability
The Applicability depends on the following conditions
- Type of target component: For Data modules code replace is the only choice)
- Source Workbook open: When not open the Export-File is the required source
. When only direct code update is possible the code has to be extracted from the Export-File
## Conclusion
A unified update service has the following arguments
- Target As VBCmponent
- Source As Variant: May be the source VBComponent or the Export-File
## Sub-Services
- UpdateByReImport
- UpdateByCodeReplace
-- Source code from source VBComponent



 Wich approach is applicable depend on the conditions