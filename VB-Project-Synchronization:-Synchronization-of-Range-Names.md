While synchronizing the code of VB-Components, References, or Worksheets is fairly straight forward synchronizing Names has turned out being pretty complex and explored below.
Es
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
### Corresponding Names
The correspondence of Names distinguishes between the (enumerated) qualities:

|Quality|Meaning|
|-------|-------|
|enAndNameRefersToScope| The 'strongest' correspondence indicating that all properties ought to be identical|
|enName | |
|enRefersTo | |

The correspondence result is expressed as a string

|Result            | Meaning                                                  |
|------------------|----------------------------------------------------------|
|<none>source-1:target-0</nobr> | 1 source name corresponds with no target name = new!     |
|source-1:target-1 | 1 source name corresponds with 1 target name             |
|source-1:target-n | 1 source name corresponds with n target names: multiple names had been replaced by one name           |
|source-0:target-1 | 1 target name corresponds with no source name = obsolete |
|source-0:target-n | n target names corresponds with no source name: duplicate names have become obligatory.        |
|source-n:target-n | multiple source names correspond with multiple target names: a case where a complete replacement of all target names with the source names is the preferred solution. |

## Explanation of Actions
### Replace target by source
The target Name object is removed and one which exactly matches the source Name object is created.

## Other
### Unique Name I'd
In order to identify and possibly cope with ambiguous Name specifications a _SyncId_ with the following syntax is used:<br>
`<name> - <refers-to> scope: Worksheet <name>`<br>
or<br>
`<name> - <refers-to> scope: Workbook <name>`<br>
`name` is the mere name without any prefix<br>
`refers-to` is the corresponding Name property<br>
`scoped-sheet-name` is optional and missing when the Name's scope is Workbook.
### _Scope_
The _Scope_ may be the Workbook or a Worksheet (TypeOf NameObject.Parent). In case the _Scope_ is a Worksheet its Name matters and may constitute the differences between a source and a target Name object. Another difference may be a Workbook _Scope_ in the Sync-Source-Workbook and a Worksheet _Scope_ in the Sync-Target-Workbook. In any case, provided there's only one corresponding Name object in the Sync-Source-Workbook synchronization will require to [replace the target by the source Name object](#replace-target-by-source).

### Ambiguous Name specifications (number of corresponding Name objects >1)
While the _Name Manager_ allows only one specification of a Name one can create ambiguous name specification which ends up in a big mess. Clever VBA code may use a common _CreateName_ service which at least Debug.Prints a warning in VBEs  _Immediate Window_. Anyway, a comprehensive common VB-Project Synchronization service will have to deal with this.
