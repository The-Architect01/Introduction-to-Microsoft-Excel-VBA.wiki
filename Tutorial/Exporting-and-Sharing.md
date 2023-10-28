# How to Export and Share Solutions
Congratulations! You have successfully made your first Visual Basic Workbook. Now you might be wondering how to share it with your coworkers or friends. You have many different export options, but which export method should you use? That depends on how you developed your application to run in Excel, below are just a few options.
* Standalone Workbook – This is least dependent option. These workbooks are self-contained and can be run within any Excel Spreadsheet. These workbooks have the .xlam file extension. Go to [Export – Standalone Workbook](Exporting-and-Sharing.md#standalone-workbook).
* Dependent Workbook – The most common option. These workbooks have macros that will work only in their respective workbooks. These workbooks have the .xlsm file extension. Go to [Export – Dependent Workbook](Exporting-and-Sharing.md#dependent-workbook).
* Code Only – This is most dependent option. These files are the exported code from IDE. They contain the .bas, .frm, .frx, and .cls file extensions. Go to [Export – Code Only](Exporting-and-Sharing.md#code-only).

>[!NOTE]
>**Reading Your VBA Files**  
>When you look through your files, you might notice that the documents saved as .bas, .frm, or .cls are human-readable files, while the .frx files are not human-readable. This is because .frx files are compiled and can only be read by the Visual Basic Interpreter.
If you notice, .frx files are hidden from the user by default, you will have to modify your File Explorer settings to find them. This is because edits to them can corrupt your project.

## Export
### Standalone Workbook
1) Go to *File*, select *Save As*
2) A file dialog will pop up in a separate window
3) Select the .xlam file extension toward the bottom of the selection page.
4) Select *Save*
### Dependent Workbook
If your workbook best matches the Dependent Application model, you are in luck. To save a Visual Basic Workbook, the file extension must be .xlsm, meaning your work is done. All that is needed now is to distribute the workbook.
### Code Only
1) In the IDE right click on the file you wish to export i.e., `Module1`
2) Select *Export*
    * Remember, when you are exporting a UserForm, the computer will automatically create two files, a .frm, and a .frx. The .frm contains your code and the .frx contains the compiler code.
3) Click *Save*

## Installing Excel Workbooks
>[!WARNING]
>**SECURITY WARNING**  
>***Never*** open or import a file that looks suspicious ***OR*** from someone you do not know. The viruses that can be made with VBA are tricky to find and can be incredibly hard to remove. Remember to be safe out there.

To enable any kind of Visual Basic Workbook, there is one generic step required.
![Enabling VBA projects](../assets/Security.png)
1) Go to *File*
2) Select *Options*
3) In the popup menu, select *Trust Center*
4) Click *Trust Center Settings*
5) In the popup menu, select *Macro Settings*
6) Select the preferred setting and select *OK*
    >[!IMPORTANT]
    > If you are not sure what your preferred setting is, select *Disable VBA macros with notification*.

### Standalone Workbook
For a standalone workbook, installing is a two-step process; install and enable.
#### Install
1) Open a workbook
2) Go to the *Developer* tab - Refer back to [How to Enable the VBA Editor](../Introduction/Developing-in-Excel.md#how-to-enable-the-vba-editor) for how to enable this tab.
3) Select *Excel Add-ins*
4) From the pop-up select *Browse*
5) Navigate to the file you wish to add
6) Select *Open*
7) Make sure that the selected workbook is checked.
#### Enable
1) Go to *File*
2) Select *Options*
3) In the pop-up menu, select *Quick Access Toolbar*
4) From the dropdown menu titled *Choose Commands From*, change *Popular Commands* to *Macros*
5) Select the macro you wish to enable
6) Click *Add >>*
7) Repeat steps 5 and 6 for all macros you wish to enable

### Dependent Workbook
If the workbook you are trying to open matches this description, you are in luck. To open a .xlsm Workbook, all you need to do is open the workbook as you would normally. 
Once the workbook is opened, you may be prompted *Enable Macros*, select this *only* if you trust the workbook, upon which all macros within the document will become active.

### Code Only
1) In the VBA Editor, right click any file in the target workbook
2) Select *Import*
3) In the pop-up select which file you wish to import
    >[!NOTE]
    >When you are importing a UserForm, you will only need to import the .frm file. Your computer will automatically add all relevant code.
4) Select *Open*