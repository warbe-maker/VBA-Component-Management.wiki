When CompMan.xlsb is downloaded and opened for the very first time it will setup its own default environment of files and folders as follows:
```
CompManServiced               CompMan's default "serviced" folder. Only Workbooks when opened from within this folder
|                             will be serviced. The folder may be renamed and/or moved to any desired location.
+---CompMan                   CompMan's dedicated default parent folder (also the name of the public GitHub repository)
|   |
|   +---CompMan.xlsb          CompMan's "servicing" Workbbok
|   +---source                The default folder for all exported (when changed) components
|   +---CompMan.cfg           Initialized with the self-setup defaults. Subsequently maintained through CompMan's 
|   |                         configuration Worksheet. Ensures that the configuration used with any subsequently
|   |                         downloaded verion of the CompMan.xlsb Workbook in the future
|   +---WinMerge.ini          File used for the comparison options "ignore case" and "ignore empty lines", 
|                             both kind of differences do not enforce a code update
+---Common_Components         The default folder for "Common Components"
        +---CompManClient.bas The "Common Component" hosted by CompMan for being imported into any 
                              Workbook's VB-Project for being serviced by CompMan
```
*) As an alternative to the download and self-setup of CompMan GitHub users may _fork_ the repo - thereby enabling contribution (an option at least for experienced GitHub users). 