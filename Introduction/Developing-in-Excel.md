# Developing in Microsoft Excel

## How to Enable the VBA Editor

Before we introduce the VBA Editor, we first must enable it.

>[!NOTE]
>By default, Microsoft Office disables this feature in each application. If you want to enable the VBA Editor for other Microsoft Office programs, you will have to repeat these steps for each program.

<br>

![How to enable VBA Editor](https://raw.githubusercontent.com/wiki/The-Architect01/Introduction-to-Microsoft-Excel-VBA/assets/Activate.png)  
To enable the VBA Editor follow the following steps:

1) In Excel (or other Microsoft Office program), go to the *Home* menu. This can be done by either opening the program or in a file already open clicking the *File* option.
2) Select the *Options* on the *Home* menu. This is located below the *Feedback* option.
3) In the *Excel Options* pop-up menu, select the *Customize Ribbon* option. Refer to the above image for an idea of what the screen should look like at this stage.
4) On the right-hand side, the *Developer* option might be unchecked. Click the white box to enable the option. A blue check mark should appear.
5) Select the *OK* option at the bottom of the screen to confirm your chages.

Now if you open a new document or navigate to an existing document, there will be a new tab on your ribbon. We will be using this tab to access the VBA Editor.

## Opening and Operating the VBA Editor

![How to open the VBA Editor](../assets/OpenEditor.png)  
To open the VBA Editor, we will want to open a document.
1) Navigate to the *Developer* tab that we activated in the previous section. If you do not see a *Developer* option between *View* and *Help*, try following the steps in the previous section.
2) Select *Visual Basic*. It should be on the far left side of the ribbon's options.

Once we are in, we will be greeted by a screen that looks similar to the one below (minus all of the letters on the buttons).  

<br>

![A view of the VBA Editor in Microsoft Excel edited to help with pointing out key features.](../assets/EditorView.png)

To better help navigate through the Editor, I have placed colored blocks with numbers, this way we can look through each important section of the editor one by one.

 ### ${\textsf{\color{orange}Toolbar}}$
 The tool bar is where many of the tools that you will use while you code. There is a lot here, but I tried to point out the ones that I find most helpful.  
1) **Debug:** This menu contains many helpful options that will help you analyze what your code is doing and when.
2) **Tools:** This menu contains three important submenus.   

    The first is labeled *References*. This is used to allow your code to access different features that it normally cannot. For instance, here is where you would find the ability to send E-mails from Microsoft Outlook within Microsoft Excel.

    The second submenu is labeled *Options*. This group of controls allows you to modify how your editor appears. Feel free to modify this so that it feels comfortable to you.

    The final submenu is *[Your Project Name] Settings*. This menu's title dynamically changes depending on what you have named your VBA project. The default name is VBAProject so it will appear most often as *VBAProject Settings*. This collection of controls allows you to add passwords or descriptions to the program.

3) **Save:** _This is extremely important to remember in the Visual Basic Editor!_ 

    Workbooks with VBA projects cannot auto-save. If you do not want to lose progress, save often. A good rule of thumb is to always save before running your code.
4) **Run Code:** These are probably the most used function that you will find in the toolbar.

    To see if your code works, you will use the run button (:arrow_forward:).
    
    If you want to pause your code, use the pause button (:pause_button:).

    If you want to stop your code running, you will use the stop button (:stop_button:). Or if the code is not responding, you can use the keyboard shortcut `ESC` to stop execution as well.

 The next few controls are not used as often as the ones discussed previously.

5) **Objects and the Toolbox:** The first of the two controls in this block is the *Objects Menu* which helps you search through all of the available *Objects* and their methods.

    The second control is the *Toolbox*. This control simply opens the *Toolbox* submenu, which allows you to add different *controls* to your *UserForm*. When you select a *UserForm* it will automatically show up.
6) **Bulk Commenting:** A tool that I find handy. This allows you to quickly comment (or uncomment) chuncks of code so that their instructions will not run.
    
 ### ${\textsf{\color{lightgreen}Project Overview}}$
 The project overview is where you are able to see and select the VBA projects across all of your open Workbooks.  

7) **Open Workbooks:** This section will display all of your currently open Workbooks. This will include any plug-ins you have active as well.
8) **Worksheet Objects:** This section will display an object for every sheet in your Workbook and your Workbook itself. These objects contain many special methods such as `SelectionChange` or `Open`.
9) **Forms:** This section contains all of the UserForm objects within the Workbook. UserForms are different from other objects discussed as they are Graphical User Interfaces or GUIs. They have special properties that relate to how they are displayed to the user.
10) **Modules:** This section contails all of the code that does not fit within the above three sections. This includes custom functions that users can use and other user visible scripts.
 
 ### ${\textsf{\color{SkyBlue}Properties Overview}}$
 The properties overview is where you can view different values of properties of objects.

11) **Selected Object:** This dropdown menu allows you to quickly shift between the classes contained within your project. It displays the name and type of the currently selected object when it is not being used.
12) **Object Properites:** This submenu contains all of the settable fields for the currently selected object. This can range from setting the reference name to setting how large a control is displayed on a UserForm.
 ### ${\textsf{\color{teal}Editor}}$
 The editor is where you can actually enter your code. The previous sections only support the changes you make here in the editor.

13) **Object Selector:** This dropdown is similar to the one in the properites overview, but will allow you to select the different events can interact with.
14) **Method Selector:** This will allow you to select the different events based on the currently selected object.
15) **Text Editor:** This is where all of your code goes. This is essentually a notepad window with some special features added to make it more streamlined for developing code.

 #### Parts of a Method
 ```VB
 Public Function AddTwoNumbers(value1 as Integer, value2 as Integer) as Integer
    AddTwoNumbers = value1 + value2
End Function
 ```
 The code above is an example of how a method, specifically a function, looks in VBA. To understand it more we will break it down into its important parts.

 The first is the method type. This is how we will tell our code how it can interact with our method. There are two modifiers in each method type. 
 
* The first modifier is called the access modifier. They are mostly set to either *private* or *public*. If it is marked as *private* then the method can only be accessed within the parent object. If it is marked as *public* then the method can be accessed outside the parent object.
* The second modifier is called the method type. This is typically set as either *sub* or *function*. Refer to the terms in [Introduction](Introduction.md).

The next part is the method identifier. This is the name that we give our function. In the case above, we are calling our new function `AddTwoNumbers`.

The next part is the parameters that will be used by our method. This section is optional. The values that are passed into the method must be of the same type specified in the header or an error will result.

The final part of the method header is the return type specifier. This is specific to only functions and determines what type the function will return. In the case above, we can see that `AddTwoNumbers` will return an integer type.

Below our method header is our method body. This is where our actual code is placed.

Finally we end our method with the terminator. This is done by using the *End* keyword matched with the method type specified in the header.