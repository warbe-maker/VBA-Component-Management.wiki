## The issue
_Common Components_ used or hosted in a VB-Project are updated when the public version (represented by the corresponding _Export-File_ in the _Common-Components_ folder) is more up-to-date. I.e. when the code differs and the last-modified-date-time is ***greater*** than the one of the used/hosted _Common Component_ maintained in the _CompMan.dat_ file in the parent folder of the serviced Workbook.
## Applicability of approaches
| Approach            | Class<br>Module | Data<br>Module | Standard<br>Module | UserForm  |
|---------------------|:---------------:|:--------------:|:------------------:|:---------:|
|Delete and re-import |      yes        |        no      |         yes        |    yes    |  
|Direct code replace  |      yes        |        yes     |         yes        |    *)     |

## Conclusion
Replacing the code is possible for all component types except UserForms *)

*) In fact, direct code replace may be used, provided the design (the .frx file) has not changed. Since comparing .frx files is a specific challenge, delete and re-import is the best joice for UserForms.