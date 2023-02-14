While synchronizing the code of VB-Components, References, and Worksheets is fairly straight forward synchronizing Names is a bit more complex. This complexity is addressed best with a fine tuned correspondence check depemding on (enumerated) qualities:

|Quality               |Meaning for the required correspondence |
|----------------------|----------------------------------------|
|enAndNameRefersToScope| A match of all properties ( = in syn The 'strongest' correspondence indicating that all properties ought to be identical|
|enName                | Only a match of the Name property is required |
|enAndNameRefersTo     | A match of the Name and the RefersTo property is the required corresponding quality|

The correspondence result is expressed as a string

|  Source:Target Relation      | Meaning                                           | Sync consequence |
|------------------------------|---------------------------------------------------|------------------|
|source&#8209;1:target&#8209;0 | 1 source name corresponds with no target name     | ***new***
|source&#8209;1:target&#8209;1 | 1 source name corresponds with 1 target name      | ***in sync*** (provided the quality is a match of all properties)|
|source&#8209;1:target&#8209;n | 1 source name corresponds with n target names     | ***multiple obsolete*** target names are obsolete and are replaced by the  multiple source Names |
|source&#8209;0:target&#8209;n | no source name corresponds with 1 target name     | ***obsolete*** n target Names
Names |

### Unique Name Id
In order to unambigously address/identify Names an id with the following syntax is used:<br>
`<name> - <refers-to> scope: Worksheet <name>`<br>
or<br>
`<name> - <refers-to> scope: Workbook <name>`<br>
`name` is the mere name without any prefix<br>
`refers-to` is the corresponding Name property<br>

### _Scope_
The _Scope_ may be the Workbook or a Worksheet (TypeOf NameObject.Parent). In case the _Scope_ is a Worksheet its Name matters and may constitute the differences between a source and a target Name object. Another difference may be a Workbook _Scope_ of the source Name and a Worksheet _Scope_ in or the target Name. In any case, provided there's only one corresponding Name object in the Sync-Source-Workbook synchronization will require to [replace the target by the source Name object](#replace-target-by-source).


