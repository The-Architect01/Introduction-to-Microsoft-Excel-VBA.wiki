# Appendix

## Key Terms

### OOP
Object Oriented Programming. This is programming that allows for the programmer to reuse code and hide information from other classes within and outside of the project.

### GUI
Graphical User Interface. This allows for visual feedback from the code. Almost everything that is considered a program today utilizes a GUI.

### Control
An example of a class. These are displayed on the GUI. Everything that is in the toolbox menu is a control.

## Events
In this section, I will break down the most commonly used events connected with the three main objects that use events, UserForms, Workbooks, and Worksheets.

### UserForms

#### Initialize
This event runs when the UserForm is first created. It is helpful to use this to set the default state of the UserForm.

#### KeyPress
This event runs when the UserForm captures a key press. A key press is when a key is pressed down and lifted (it combines both KeyDown and KeyUp events). This is helpful if you want to program hotkeys or games.

#### Mouse Events
This group of events run when the UserForm detects that the state of the mouse has changed. Note: this group of events will not execute when the mouse state changes over a control on the UserForm unless that control is listening for the event. This is helpful if you want a dynamic UserForm or programming games.

#### QueryClose
This event executes when the UserForm is being closed. It is helpful to save the current state, or if you want to have a custom close event.

### Workbooks

#### Open
This event executes when the Workbook is first opened. This is a helpful event to have on hand if you wish to check if the user has access to certain sheets, hack the user, or if you want a custom load event.

#### New Sheet
This event executes when the Workbook detects that a new sheet has been added. This could be helpful to automatically name sheets or do some other formatting event.

#### SheetChange
This event executes when the Workbook detects that the user has changed the current sheet. This could be helpful to hide sheets, update sheet names, or update formulas.

### Worksheets

#### Activate
This event executes when the sheet is first selected. This event could be useful if you wish to hide columns or rows based on the current user. It might also be useful if you want to update any data before the user sees the worksheet.

#### SelectionChange
This event executes when the user changes cells. This event could be useful if you wish to update data or if you are programming a game. 

#### Calculate
This event is called when the worksheet recalculates the formulas contained within. This could be helpful if you have multiple custom calculations you wish to do or to change sheets automatically. 