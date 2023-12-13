## Export and Versioning
It all began with every now and then sudden  crashes of the VBE resulting in an unreadable VB-Project and the desire for a more robust approach which limits the danger of lost work.  
Since it is always the code which gets corrupted, but never the Workbook with ist Worksheets, frequent exports of changed components triggered by the `Before_Save`  event has become the solution of choice. This solution followed the idea of using the export files as a versioning basis when combining it with _GitHub_.  

## Automated Update of Common Components
The second main motivation for a _Component Management_ was triggered by my preference for using _Common Components_ which evolved over time along with their use. Different versions of them in various VB-Projects seemed not being very attractive. An automated update service, triggered by the `Workbook_Open` event became the solution of choice.

## Synchronization of VB-Projects
With all the experience made with the update service, a synchronization service covering all type of components of a VB-Project became realistic. While code, name, and references synchronization are no problem, changes of the design of Worksheets are by nature not synchronizable programmatically and are a subject for a dedicated wiki page.
