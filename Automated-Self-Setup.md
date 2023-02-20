Under development: When CompMan.xlsb is downloaded and opened for the very first time it will setup its own default environment of folders and files as follows:
```
DevAndTest                                   CompMan's "serviced" folder (only Workbooks when opened from within
|                                            this folder will be serviced. The folder may be moved to any desired location.
+---Common-Excel-VBA-Component-Managenent    CompMan's dedicated default parent folder (also the name of the public GitHub repository)
    |
    +---CompMan.xlsb                         CompMan's "servicing" Workbbok
    +---source                               The default folder for all exported (when changed) components
    +---CompMan.ini                          Initialized with the self-setup defaults. Subsequently maintained through CompMan's 
    |                                        configuration Worksheet keeps it the configuration used with any CompMan.xlsb version
    |                                        downloaded in the future
    +---Common_Components                    The default folder for "Common Components"
        +---CompManClient.bas                The "Common Component" hosted by CompMan for being imported into any 
                                             Workbook's VB-Project for being serviced by CompMan
```


