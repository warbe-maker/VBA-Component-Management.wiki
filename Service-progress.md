## Approach
The execution time for the services depend on the size of the VB-Project. The export- and the Update-Service use the `Application.Statusbar` to monitor the progress.
## Unified scheme
`<service> by <servicing> for <serviced>: <process-step> (n of m) <o1>, <o2>, <dots>`

|item |content |
|---|---|
|`<service>`|The running services name<br> ***VBProject&nbsp;Synchronization***<br>***Export&nbsp;Changed&nbsp;Components***<be>***Update Outdated Common Components***|
|`<servicing>`|The name of the servicing Workbook's name is either<br>***CompMan.xlsb*** when open or<br>***CompMan.xlsa*** when configured|
|`<serviced>` |The serviced Worbook's name|
|`<process-step>` |The running services' step, e.g. Collecting, Exporting, Updating, ... |
|`<n>` | number of processed/identified items, e.g. number of exported, number of collected, ...|
|`<m>` | number of the total number of items, e.g. the total number of components of the serviced Workbook's VBProject|
|`<o1>, <o2>,` |Collection of the names of processed items, e.g the exported component |
| `<dots>`| Decreasing number of dots starting with the total number of services items, decreasing along with already processed items.|
