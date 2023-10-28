# Your First Project
![A picture of the final product](../assets/Final.png)

>[!IMPORTANT]
>**OneDrive's Autosave and Group Editing Features are Disabled**  
>When you create a Workbook with a VBA Project, you must save the workbook as a .xlsm file type. This file type is not compatible with the Autosave and Group Editing features that Microsoft OneDrive offers. So, remember to save frequently so you don't lose all of your hard work!

The best way to learn VBA is to do it yourself. In this section, we will be creating a simple user interface, or UI, for a set of data, specifically a reidmentary Pokédex (as shown above). If this sounds complex, don't worry, this section will guide you through the process from start to finish.

In this project, you will be using a pre-built worksheet. You can download the worksheet [here](https://github.com/The-Architect01/Introduction-to-Microsoft-Excel-VBA/raw/main/DemoV2.xlsm) or by downloading this repository. Be sure to select *Enable Editing*, not *Enable Content*, to fully open the document.

![How the demo spreadsheet looks when first opened](../assets/StartingPoint.png)

When you first open the workbook, you will see that there are two unique features. A yellow warning below the main ribbon and a button reading "Load Pokédex". If you do not see a warning, then it is likely that you have either enabled macros before and selected that all documents are safe or the worksheet that you opened does not contain any apparent macros.

Before we enable macros, try clicking the button saying "Load Pokédex". This button is tied to a macro which is tied to an event that will fire everytime that the user clicks on the button. This macro, which has been programmed for you will not run if macros are disabled and instead an error message will appear.

For this introduction, we are only going to be enabling macros for this workbook. To do so, click the "Enable Content" button in the warning.

>[!WARNING]
>**SECURITY ADVISORY**  
> Macros can be dangerous, and you should not enaable macros unless you are sure it is safe to do so!

Now that we have enabled macros, try the button again; now, you should see a popup window that looks like the one beolow. This will be the user interface that you will be developing.
![The starting form for the Pokédex](../assets/StartingPoint1.png)