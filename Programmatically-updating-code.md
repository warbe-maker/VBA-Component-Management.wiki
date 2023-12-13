## Approaches 
- Delete and re-import: Requires the source Export-File
- Direct code replace: The only choice for Data-Modules, requires either the source VBComponent or the source Export-File from where the code lines are extracted
## Applicability
The Applicability of the approaches depend on the following conditions
- Type of target component: For Data modules "direct code replace" is the only choice
- Source Workbook open: When not open an available source Export-File is the only choice, when only direct code update is possible the code has to be extracted from the Export-File
## Conclusion
Programmatically updating the code of any VB-Project component is possible (though partially quite tricky) as long as the performed code is not trying to save the Workbook at any point in time. An _UpdateByReImport_ and a _UpdateByCodeReplace_ service support the specific technical requirements.