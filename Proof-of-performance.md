Just in case performance is expected to be an issue: The _Export Service_, which runs whenever the serviced Workbook is saved takes 1 - 2 seconds for a VB-Project with 56 components, of which each is checked whether the code has changed. Because the build-in _execution trace_ used to measure the performance has almost no effect on the overall performance of the service (the below consumed 200 milliseconds) the trace is usually active. 
```
24-01-19 18:32:12 Elapsed Length  Execution trace by 'Common VBA Execution Trace Service (mTrc)' (https://github.com/warbe-maker/VBA-Trace)
24-01-19 18:32:12 seconds seconds >> Export Changed Components (by CompMan.xlsb) for CompMan.xlsb
24-01-19 18:32:12 00,0000         |  >> mCompMan.ExportChangedComponents
24-01-19 18:32:12 00,0006         |  |  >> clsServices.Initiate
24-01-19 18:32:12 00,0019         |  |  |  >> clsCompManDat.Class_Initialize
24-01-19 18:32:12 00,0022         |  |  |  |  >> clsPP.HskpngValueNames
24-01-19 18:32:12 00,0026 00,0004 |  |  |  |  << clsPP.HskpngValueNames
24-01-19 18:32:12 00,0028 00,0009 |  |  |  << clsCompManDat.Class_Initialize
24-01-19 18:32:12 00,0030         |  |  |  >> clsCommComps.Class_Initialize
24-01-19 18:32:12 00,0033         |  |  |  |  >> clsPP.HskpngValueNames
24-01-19 18:32:12 00,0036 00,0004 |  |  |  |  << clsPP.HskpngValueNames
24-01-19 18:32:12 00,0038 00,0008 |  |  |  << clsCommComps.Class_Initialize
24-01-19 18:32:12 00,0044         |  |  |  >> clsCommComps.Hskpng
24-01-19 18:32:12 00,0096         |  |  |  |  >> clsCommComps.Components
24-01-19 18:32:12 00,0496 00,0400 |  |  |  |  << clsCommComps.Components
24-01-19 18:32:12 00,0510         |  |  |  |  >> clsCommComps.HskpngSectionsObsolete
24-01-19 18:32:12 00,0733 00,0223 |  |  |  |  << clsCommComps.HskpngSectionsObsolete
24-01-19 18:32:12 00,0736         |  |  |  |  >> clsCommComps.HskpngSectionsMissing
24-01-19 18:32:12 00,1257 00,0521 |  |  |  |  << clsCommComps.HskpngSectionsMissing
24-01-19 18:32:12 00,1260         |  |  |  |  >> clsCommComps.HskpngUsedOrPrivate
24-01-19 18:32:13 00,3724 00,2464 |  |  |  |  << clsCommComps.HskpngUsedOrPrivate
24-01-19 18:32:13 00,3727         |  |  |  |  >> clsCommComps.HskpngHosted
24-01-19 18:32:13 00,3976 00,0249 |  |  |  |  << clsCommComps.HskpngHosted
24-01-19 18:32:13 00,3979         |  |  |  |  >> clsCommComps.Reorg
24-01-19 18:32:13 00,4649 00,0670 |  |  |  |  << clsCommComps.Reorg
24-01-19 18:32:13 00,4651 00,4606 |  |  |  << clsCommComps.Hskpng
24-01-19 18:32:13 00,4661 00,4655 |  |  << clsServices.Initiate
24-01-19 18:32:13 00,5098         |  |  >> clsServices.ExportChangedComponents
24-01-19 18:32:13 00,5100         |  |  |  >> mExport.ChangedComponents
24-01-19 18:32:13 00,9627         |  |  |  |  >> clsServices.RemoveTempRenamed
24-01-19 18:32:13 00,9633 00,0006 |  |  |  |  << clsServices.RemoveTempRenamed
24-01-19 18:32:13 00,9642         |  |  |  |  >> clsCommComps.PendingReleases
24-01-19 18:32:13 00,9645         |  |  |  |  |  >> clsCommComps.Components
24-01-19 18:32:13 01,0015 00,0371 |  |  |  |  |  << clsCommComps.Components
24-01-19 18:32:13 01,0068 00,0426 |  |  |  |  << clsCommComps.PendingReleases
24-01-19 18:32:13 01,0074         |  |  |  |  >> clsCommComps.PendingReleases
24-01-19 18:32:13 01,0075         |  |  |  |  |  >> clsCommComps.Components
24-01-19 18:32:13 01,0456 00,0380 |  |  |  |  |  << clsCommComps.Components
24-01-19 18:32:13 01,0509 00,0436 |  |  |  |  << clsCommComps.PendingReleases
24-01-19 18:32:13 01,0517 00,5417 |  |  |  << mExport.ChangedComponents
24-01-19 18:32:13 01,0519 00,5421 |  |  << clsServices.ExportChangedComponents
24-01-19 18:32:13 01,0521 01,0521 |  << mCompMan.ExportChangedComponents
24-01-19 18:32:13 01,0521 01,0521 << Export Changed Components (by CompMan.xlsb) for CompMan.xlsb
24-01-19 18:32:13                 Execution trace by 'Common VBA Execution Trace Service (mTrc)' (https://github.com/warbe-maker/VBA-Trace)
24-01-19 18:32:13                 Impact on the overall performance (caused by the trace itself): 0,2 milliseconds!
```