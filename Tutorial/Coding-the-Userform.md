# Coding the UserForm
In this section we will develop the user interface. By the end of this section, you should be able to do the following:
* Access and display data from a worksheet
* Be able to respond to three kinds of user driven events
* Show dynamic images

# Module 1
To start, we will want to first modify the Module that came with the workseet, *Module1*. Modules are free floating pieces of code that can be used anywhere in the spreadsheet. This is where you can place custom functions for use in your workbook or where you place special actions that are tied to specific elements, like our button, on your spreadsheet.

In *Module1*, you should see a single method called `LoadPokedex`. This method has the prefix of "sub" (short for subroutine), meaning that it will not return any value. This subroutine has only one line, and that is `Pokedex.Show`. This line will display our UserForm named Pokedex.

## Functions
In this section we will be adding three additional functions to *Module1*.
* `URLDownloadToFile`: Downloads a file from a URL.
* `GetImage`: Will download an image from the internet and returns a file address for later use.
* `Contains`: Checks if the text has a specified value within it.

### URLDownloadToFile
>[!NOTE]
>This function will save a file at the specified location overwriting any file that has the same name without user warning. Be sure to give unique names to the files when you are using this function.

>[!WARNING]
>This snippet of code is one of the reasons why macros can be so dangerous. While we are using this to download images, it can also be used to download malicious files.

Copy the following code to the top of *Module1*.
```VB
public declare PtrSafe function URLDownloadToFile lib "urlmon" _
    alias "URLDownloadToFileA" _
    (byval pCaller as Long, _
    byval szURL as String, _
    byval szFileName as String, _
    byval dwReserved as Long, _
    byval lpfnCB as Long) as Long
```
This code imports, or makes usable, a built-in function of Windows called `URLDownloadToFileA`. This function does exactly that, it takes a URL and file address and saves the data found at the URL to the file.

### GetImage
Copy the following code after the `LoadPokedex` method.
```VB
Public Function GetImage(pkmnName as String) as String
    Dim Address as String
    Dim Pkmn as String

    Pkmn = pkmnName

    If (Contains(pkmnName, " ") or Contains(pkmnName, ": ")) then
        Pkmn = Replace(Pkmn, " ", "-")
        Pkmn = Replace(Pkmn, ":-", "-")
    End If

    Address = "https://img.pokemondb.net/artwork/" & LCase(Pkmn) & ".jpg"

    Dim SaveLocation as String

    SaveLocation = Environ("Temp")
    URLDownloadToFile 0, Address, SaveLocation & "\Temp.jpg", 0, 0
    
    GetImage = SaveLocation & "\Temp.jpg"
End Function
```
This code takes a parameter, which we have named pkmnName. We then check if the pkmnName contains any spaces, and if so, we replace the spaces with hyphens. This will prevent the image from being downloaded improperly using our custom URL. We use the ampersand character (&) to show the computer that the value before and after should go with each other. We also use the LCase function to return the lower-case value of its parameter, in this case, what our variable Pkmn is. So, using Pikachu as an example, our final value of Address will be https://img.pokemondb.net/artwork/pikachu.jpg. Our function then downloads the image from our URL to the Temp folder on the hard drive and returns our save location for later use in our user interface.

### Contains
One of the limitations of the built-in Contains method, InStr, is that it returns a numeric value. However, we need to look for if the value was found. For this, we need to create a function that gives us a Boolean value, or a True/False statement.

Insert the below code under our GetImage function
```VB
public function Contains(Text as String, Value as String) as Boolean
    Contains = InStr(Text, Value) > 0
End Function
```
This function calls the built-in Contains method, `InStr`. However, `InStr` gives us the place in the String at which the Value was found. So to tell our code that we found a match, we will check if the `InStr` function is greater than 0.

# User Interface
Now that we have finished the functions that we need in Module1, we can navigate to the Pokedex. The Workbook came with the UserForm already created, but, with no code. In this section, we will review the design of the UserForm.

## Controls
The UserForm is made up of many different types of visible elements called Controls. There are many different types of controls, but this example will focus on four different controls.

* **UserForm:** A special type of control that can hold other controls.
* **Label:** A type of control specializing in displaying text that cannot be altered by the user
* **ComboBox:** A type of control that allows the user to select a value in the form of a dropdown menu. In our case it has already been set with the names of the Pokémon on our table.
* **Image:** A control that only displays an image.

## Events
Each control also has special properties that allow for user interaction called events. Though there are numerous different events, this example will only focus on three.
* **Initialize:** A UserForm specific event. It is triggered when we want to show our UserForm.
* **Click:** A generic event that will be triggered when the user clicks the control. We will be using this event for only two Labels.
* **Change:** A more specific general event that is triggered when the value of the control is changed. We will be using this event for the ComboBox.

## Pokédex Code
Now that we have reviewed what the UserForm has on it, we can start coding. In this section we will be adding two different methods and four different events.
* `UserForm_Initialize`: Sets global variables and populates the screen for the initial state. (Event)
* `LEFT_ARROW_Click`: Decreases the selection and updates the screen. (Event)
* `RIGHT_ARROW_Click`: Increases the selection and updates the screen. (Event)
* `PKMN_SELECT_Change`: Finds the Pokémon number of the selected Pokémon, moves the selection to that point, updates the screen, and then resets itself. (Event)
* `UpdateScreen`: Retrieves the data for the selected Pokémon and displays it on the UserForm.
* `GetStat`: Use worksheet functions to retrieve data from the Workbook.

We also have two different variables. These variables are called global variables, as any method in the UserForm has access to them. These variables will keep data that all functions will need access to.
* **CurrentNumber:** Stores the current Pokémon’s number.
* **DataRange:** The location of our data on our worksheet.

To begin, right click on the Pokedex in the Forms folder of the navigator and select View Code. This will reveal a blank editor. Then insert the following lines. These lines will create our global variables.

```VB
Dim CurrentNumber As Integer
Dim DataRange as Range
```
### UserForm Initialization
Below our global variables, copy the following code.
```VB
Private Sub UserForm_Initialize()
    CurrentNumber = 1
    Set DataRange = Range("A1:J810")
    UpdateScreen
End Sub
```
This code will be executed when the UserForm is first shown (or initialized). By naming our method `UserForm_Initialize`, we tell the computer that we want to assign our method to the Initialize event of UserForm. This code then assigns values to our global variables and calls another subroutine, `UpdateScreen`. We will be coding that method in a little bit.

### Left Arrow and Right Arrow Click
In our UserForm, you saw two pixelated arrows. These arrows are labels with their `Image` property set to those images. Normally, you would use an `Image` control, but because `Image` controls do not have a `Click` event, we made them labels.
These two labels have almost exactly the same code, except for a few small differences. Insert this code after our `UserForm_Initalize` method.
#### Left Arrow Click
```VB
Private Sub LEFT_ARROW_Click()
    CurrentNumber = CurrentNumber - 1
    If (CurrentNumber < 1) Then CurrentNumber = 809
    UpdateScreen
End Sub
```

#### Right Arrow Click
```VB
Private Sub RIGHT_ARROW_Click()
    CurrentNumber = CurrentNumber + 1
    If (CurrentNumber > 809) Then CurrentNumber = 1
    UpdateScreen
End Sub
```

These two methods will modify the variable CurrentNumber (the Pokédex number), left decreases the value with right increasing it. They then check if the new value of CurrentNumber is still in our data set, in our case any value between 1 and 809, if not, it will then force CurrentNumber to be the opposite extreme. They then update the screen.

### Pokémon Selection Change
Our final event code should go below our arrow click events.
```VB
Private Sub PKMN_SELECT_Change()
    If (PKMN_SELECT.Value = "Jump To PKMN") Then Exit Sub

    Dim RowValue as Range
    Set RowValue = Worksheets("Sheet1").Range("B:B").Find(What:=PKMN_SELECT.Value)
    
    CurrentNumber = RowValue.Row - 1
    Dummy.SetFocus
    UpdateScreen
    PKMN_SELECT.Value = "Jump to PKMN"
End Sub
```
This event executes every time that the user or application changes the value of our ComboBox menu. As this happens frequently, we need a way to tell if we need to handle the value change. To do this, we check if our ComboBox menu has the default value, “Jump To PKMN”. If the subroutine sees that the ComboBox’s new value is that default value, we tell the program to ‘skip’ the other steps using the Exit Sub keywords. These keywords will tell the program to end execution of the current method, however, they are in an If statement, meaning, they won’t always execute. After we check the value is a Pokémon, we then use the Range object’s find method. In this case, it is finding the row that contains our Pokémon’s data. It then sets the focus to a Dummy control so that the user can ‘escape’ the ComboBox, updates the screen and then resets the ComboBox.

### Update Screen
You might have noticed that we have frequently made references to a method that we have not added yet. Here we finally get to see what that method entails. Insert the below code underneath our `PKMN_SELECT_Change` method.
```VB
Private Sub UpdateScreen()
    PKMN_NAME.Caption = "NAME: " & GetStat(2)
    PKMN_NUMBER.Caption = "Number: " & CurrentNumber
    PKMN_IMAGE.Picture = LoadPicture(GetImage(GetStat(2)))
    PKMN_HP.Caption = "HP: " & GetStat(3)
    PKMN_ATTACK.Caption = "ATTACK: " & GetStat(4)
    PKMN_DEFENSE.Caption = "DEFENSE: " & GetStat(5)
    PKMN_SPECIAL_ATTACK.Caption = "SP. ATTACK: " & GetStat(6)
    PKMN_SPECIAL_DEFENSE.Caption = "SP. DEFENSE: " & GetStat(7)
    PKNM_SPEED.Caption = "SPEED: " & GetStat(8)
End Sub
```
This subroutine will go through the different Labels present on our UserForm and update their values to reflect the new Pokémon’s data. This method also brings back our friend the ampersand allowing us to change small things about our Label’s text. We also see that we will need to program one last function, `GetStat`.

#### GetStat
Finally, we are on our last step before our user interface is fully interactive and usable. Insert the following code below the `UpdateScreen` method.
```VB
Private Function GetStat(stat as Integer) as String
    GetStat = Application.WorksheetFunction.Vlookup(CurrentNumber, DataRange, stat, True)
End Function
```
On observing this code, we see that `GetStat` requires a parameter, this time a numerical value. It also has a large line that looks quite scary. However, this is the VBA equivalent of typing “=VLookup()” in a worksheet. The `VLookUp` function will scan each row in column A until it finds a specific value, called a key, in our case the current Pokédex number. `VLookUp` will then return a value to the right of the value specified by a column number, in our case the stat parameter. `VLookUp` is an excellent way for you to search and retrieve data quickly.

# Run The Application
Congratulations! You have reached the end of your first project. Pat yourself on the back! Now that you have finished, hit the green play button in the ribbon, or click the button on the sheet to see your hard work. If you decide to share, export as a dependent workbook.

>${\bold{\textsf{\color{lightgreen}Challenge}}}$  
>Now that you have completed your first project, try experimenting! See if you can do the following tasks on your own:
> * Add another Label displaying the Pokémon’s stat total
> * Add another Label displaying the Pokémon’s stat average