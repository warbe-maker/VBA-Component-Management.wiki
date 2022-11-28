While synchronizing the code of VB-Components, References, or Worksheets is fairly straight forward synchronizing Names has turned out being pretty complex and with some VB-Project difficult to manage or even impossible. Exploring the complexity is the aim of this wiki page. _target_ refers to a Name object in the Sync-Target-Workbook, _source_ refers to a - in the best case unambiguous corresponding Name object in the corresponding Sync-Source-Workbook.
## Decision table for [n corresponding](#n-corresponding) = 1
|Condition/<br>Action|                                      | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 |10|
|:-:|:------------------------------------------------------|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|
|:-:|                                                       |:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|
|C1 | [Unused source Name](#unused-source-name)             | y | n | n | n | n | n | n | n | n |   |
|C2 | same Name                                             | - | y | y | y | y | n | n | - | - |   |
|C3 | same RefersTo                                         | - | y | y | n | n | y | y | - | - |   |
|C4 | same [_Scope_](#scope)                                | - | y | n | y | n | y | n | - | - |   |
|A1 | Remove target Name                                    | x | x |   |   |   |   |   |   |   |   |
|A2 | [Replace target by source](#replace-target-by-source) |   |   | x |   | x |   | x |   |   |   |
|A3 | Replace target RefersTo by source RefersTo            |   |   |   | x |   |   |   |   |   |   |
|A4 | Replace target Name by source Name                    |   |   |   |   |   | x |   |   |   |   |
|A5 |                                                       |   |   |   |   |   |   |   |   |   |   | 

C = Condition, An = Action, y/n = yes/no, - = not relevant, x = applicable action

## Explanation of Conditions
### n corresponding
The number of corresponding Name objects may be 0, 1, or |0
- 0: The target Name is obsolete
- 1: There's exactly one source Name object which corresponds with the target Name object. The corresponding object may have the same Name and the same RefersTo and the same _Scope_ which means that this Name is already 'in sync'. The only one corresponding may however have just the same Name but a different RefersTo (which indicates a design change in the Worksheet) or it has the same RefersTo but a different Name which indicates a change of the Name.
- \>1: There are more than on Name objects which patrially match with the target Name object. Such cases cannot be avoided like one with exactly the same Name and RefersTo range but with a different focus.
### Unused source Name
The Name is neither used in any of the Sync-Source-Workbook's Worksheets formulas nor in any of the Sync-Sourcce-Workbook's VB-Components code lines.
## Explanation of Actions
### Replace target by source
The target Name object is removed and one which exactly matches the source Name object is created.

## Other
### Unique Name I'd
In order to identify and possibly cope with ambiguous Name specifications a _UniqueNameId_ is essential with the following syntax:<br>
`<name> - <refers-to>[ - <scoped-sheet-name>]`<br>
`name` is the mere name without any prefix<br>
`refers-to` is the corresponding Name property<br>
`scoped-sheet-name` is optional and missing when the Name's scope is Workbook.
### _Scope_
The _Scope_ may be the Workbook or a Worksheet (TypeOf NameObject.Parent). In case the _Scope_ is a Worksheet its Name matters and may constitute the differences between a source and a target Name object. Another difference may be a Workbook _Scope_ in the Sync-Source-Workbook and a Worksheet _Scope_ in the Sync-Target-Workbook. In any case, provided there's only one corresponding Name object in the Sync-Source-Workbook synchronization will require to [replace the target by the source Name object](#replace-target-by-source).

### Ambiguous Name specifications (number of corresponding Name objects >1)
While the _Name Manager_ allows only one specification of a Name one can create ambiguous name specification which ends up in a big mess. Clever VBA code may use a common _CreateName_ service which at least Debug.Prints a warning in VBEs  _Immediate Window_. Anyway, a comprehensive common VB-Project Synchronization service will have to deal with this.
