# Introduction

## What is VBA
Visual Basic for Applications, commonly referred to as VBA, is a set of built-in coding libraries that come with the Microsoft Office suite of programs. These libraries are designed specifically to make the Microsoft Office suite even more powerful, with built-in tools that directly interface with the applications.  

The content of this tutorial and corresponding documentation is focused exclusively on the VBA library for Microsoft Excel, though the concepts learned can extend to other versions of Visual Basic and other programming languages as a whole.

So what can VBA do? VBA can:

* Send emails
* Custom functions
* Custom print ranges
* Increase workbook readability
* Hide data from people who shouldn't have access to it
* and much, much more  

However, there are some limitations to VBA such as:

* Use inheritance[^1]
* Use multiple threads[^2]
* Use timers with a high resolution[^3]
* Autosave

Luckily, these limitations will not likely show up in development.

## A Brief Introduction to Coding

Now that we know what VBA is, we can start learning how to code it! In this section, you will be introduced to various important terms and phrases that will be used throughout the manual. Most of these terms can also be applied to other coding languages as well.

**_Method:_** A programmable action. We will be developing multiple methods throughout this tutorial.

**_Type:_** A structure describing how data is interacted with and interpreted. They are also known as Objects or Classes. There are innumerable Classes in any programming language and almost everything you see on the screen is an example of a Type.

**_Variable:_** A container of data. Variables must always have a type so that the program knows what the data the variable has and how to access it.

**_Parameter:_** A special type of _Variable_, one that is passed when the _Method_ is first called.

**_Function:_** In VBA, it is a type of _Method_ that returns a value.

**_Subroutine:_** In VBA, it is a type of _Method_ that does not return a value.

**_Property:_** In VBA, it is a value of a _Variable_ contained in an Object.

**_Event:_** A _Method_ that is executed when a special **user** action occurs. For example, when the user clicks a certain key or hits a button.

**_String:_** A text value such as `"AbC123"` or `"@$%^"`. They are denoted by double quotes (`""`) in VBA.

**_Integer:_** A numerical whole number such as `1` or `-42`.

[^1]: A basic Object-Oriented Programming (OOP) concept. This allows for better code management and reusability.  
[^2]: A sequence of software code the computer and its CPU must execute. Essentially, you cannot have Excel 'multitask'.  
[^3]: The amount in which the application can accurately measure. Most applications can get into the milliseconds, while Excel can only measure into the seconds.