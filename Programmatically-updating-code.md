## The issue
_Common Components_ used or hosted in a VB-Project are updated when the public version (represented by the corresponding _Export-File_ in the _Common-Components_ folder) is more up-to-date. I.e. the code differs and the last-modified-date-time is ***greater*** than this info for the used/hosted _Common Component_ maintained in the _CompMan.dat_ file in the parent folder of the serviced Workbook.
## Approaches 
### Delete and re-import
This is the method for _Common Components_ of the type _Standard Module_, _Class Module_, and _UserForm_. Imported is the Export-File in the Common-Components_ folder
### Direct code replace
This is the method used for Data-Modules along with the _Synchronization Service_ (a Data-Module will never be a _Common Component_). The method extracts the code from the _Export-File_ of the source module or directly from the _CodeModule_.
## Conclusion
Programmatically updating the code of any VB-Project component is possible and runs stable - as long as the executed code is not trying to save the Workbook at any point in time.