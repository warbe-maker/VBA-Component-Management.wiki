## Approaches 
- Delete and re-import: Requires the source Export-File
- Direct code replace: The only choice for Data-Modules, requires either the source VBComponent or the source Export-File from where the code lines are extracted
## Applicability
The Applicability of the approaches depend on the following conditions
- Type of target component: For Data modules "direct code replace" is the only choice
- Source Workbook open: When not open an available source Export-File is the only choice, when only direct code update is possible the code has to be extracted from the Export-File
## Conclusion
A unified update service will have the following arguments
- Target As VBCmponent
- Source As Variant: May be the source VBComponent or the Export-File
## Sub-Services
- Sub UpdateByReImport(ByVal u_target As VBComponent, ByVal u_source As Variant)
- Sub UpdateByCodeReplace(ByVal u_target As VBComponent, ByVal u_source As Variant)
- Function CodeFromExportFile(ByVal c_exp_file As String) As Variant