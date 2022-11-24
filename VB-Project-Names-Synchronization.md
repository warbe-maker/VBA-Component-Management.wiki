While synchronizing the code of VB-Components, References, or Worksheets is fairly straight forward synchronizing Names has turned out being pretty complex and in some cases risky. The complexity should become obvious by the following decision table explaining target with source Name synchronization variants. _source_ refers to the Name object in the Sync-Source-Workbook, _target_ refers to the Name object in the Sync-Target-Workbook.
## Decision table
|Condition/<br>Action|                           | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 |
|:-:|:-------------------------------------------|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|
|C1 | [n corresponding](#n-corresponding)        | 1 | 1 | 1 | 1 | 1 | 1 | 1 | 1 | 1 |
|C2 | same Name                                  | - | y | y | y | y | n | n | - | - |
|C3 | same RefersTo                              | - | y | y | n | n | y | y | - | - |
|C4 | same [_Focus_](#focus)                     | - | y | n | y | n | y | n | - | - |
|C5 | [Unused in source](#unused-in-source)      | y | n | n | n | n | n | n | n | n | 
|A1 | Remove target Name                         | x | x |   |   |   |   |   |   |   |
|A2 | Replace target by source                   |   |   | x |   | x |   | x |   |   |
|A3 | Replace target RefersTo by source RefersTo |   |   |   | x |   |   |   |   |   |
|A4 | Replace target Name by source Name         |   |   |   |   |   | x |   |   |   |
|A5 |                                            |   |   |   |   |   |   |   |   |   | 

C = Condition, An = Action, y/n = yes/no, - = not relevant, x = applicable action

## Explanation of Conditions
### n corresponding
The number of corresponding Name objects may be 0, 1, or |0
- 0: The target Name is obsolete
- 1: There's exactly one source Name object which corresponds with the target Name object
- \>1: There are more than on Name objects which patrially match with the target Name object. Such cases cannot be avoided like one with exactly the same Name and RefersTo range but with a different focus.
### Unused in source
The Name is neither used in any of the Sync-Source-Workbook's Worksheets formulas nor in any of the Sync-Sourcce-Workbook's VB-Components code lines.
## Explanation of Actions
| Action | Explanation |
|--------|-------------|
| A2 Replace target by source | The target Name object is removed and one which exactly matches the source Name object is created|

## Other explanations
### _Focus_
The _Focus_ may be the Workbook or a Worksheet (TypeOf NameObject.Parent Is Workbook or Worksheet). In case the _Focus_ is a Worksheet its Name matters and may constitute the differences between a source and a target Name object.|
             |
