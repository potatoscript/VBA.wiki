# 📦 **Understanding Variables in VBA** 🎯  

## 🔍 **What is a Variable?**  
A **variable** is like a labeled box where you store information. 📦 Imagine you have a box with your name written on it, and inside the box, you keep a number or a word.  

For example:  
- A box labeled **"Age"** can store a number like `25`.  
- A box labeled **"Name"** can store a word like `"Lucy"`.  

In VBA, variables help us store and manage information while running a program.  

---

## 🏗️ **Declaring Variables in VBA**  

### 📝 **How to Declare a Variable**  
In VBA, you must **declare** a variable before using it. You do this with the `Dim` statement:

```vba
Dim VariableName As DataType
```

### 🎯 **Example:**
```vba
Dim MyAge As Integer  ' Declares a variable named MyAge that stores numbers
Dim MyName As String  ' Declares a variable named MyName that stores text
```

💡 **Tip:** Declaring variables helps VBA know what kind of data you will store and prevents errors.

---

## 🏷️ **Types of Variables in VBA** 📊  

VBA has different **data types** depending on what kind of data you need to store.  

| **Data Type** | **Description** | **Example** |
|--------------|----------------|-------------|
| `Integer` | Whole numbers from -32,768 to 32,767 | `Dim Age As Integer` → `Age = 25` |
| `Long` | Large whole numbers | `Dim Population As Long` → `Population = 8000000` |
| `Single` | Decimal numbers (less precise) | `Dim Temperature As Single` → `Temperature = 36.5` |
| `Double` | Decimal numbers (more precise) | `Dim Price As Double` → `Price = 99.99` |
| `String` | Text (words, sentences) | `Dim Name As String` → `Name = "Lucy"` |
| `Boolean` | True/False values | `Dim IsStudent As Boolean` → `IsStudent = True` |
| `Date` | Stores dates | `Dim Birthday As Date` → `Birthday = "2000-01-01"` |
| `Variant` | Can store any type of data (not recommended for large programs) | `Dim Data As Variant` |

---

## 🎯 **Using Variables in VBA**  

Let's put variables into action! 🔥  

### 📌 **Example 1: Storing and Displaying a Message**  
```vba
Sub GreetUser()
    Dim UserName As String  ' Declare a variable for the user's name
    UserName = "Lucy"  ' Assign a value to the variable
    MsgBox "Hello, " & UserName & "!"  ' Show a message box with the name
End Sub
```
💡 **Explanation:**  
- The `UserName` variable stores `"Lucy"`.  
- The `MsgBox` function displays `"Hello, Lucy!"`.  

---

### 📌 **Example 2: Performing Calculations with Variables**  
```vba
Sub CalculateAge()
    Dim BirthYear As Integer
    Dim CurrentYear As Integer
    Dim Age As Integer

    BirthYear = 2000  ' Store birth year
    CurrentYear = 2025  ' Store current year
    Age = CurrentYear - BirthYear  ' Calculate age

    MsgBox "You are " & Age & " years old!"  ' Show the result
End Sub
```
💡 **Explanation:**  
- `BirthYear` and `CurrentYear` store numbers.  
- `Age` stores the result of `CurrentYear - BirthYear`.  
- `MsgBox` displays the calculated age.  

---

## 🎯 **Variable Scope in VBA** 🔍  

Variables can have **different lifetimes** and **access levels**, depending on **where they are declared**.  

| **Scope** | **Declared In** | **Accessible From** | **Lifetime** |
|-----------|---------------|--------------------|-------------|
| **Procedure-Level** (Local) | Inside a `Sub` or `Function` | Only inside that procedure | Ends when the procedure ends |
| **Module-Level** | At the top of a module (outside any `Sub` or `Function`) | Any procedure within the module | Exists as long as the module is running |
| **Public (Global)** | Declared with `Public` in a module | Accessible from all modules | Exists as long as Excel is open |

### 📌 **Example 3: Procedure-Level Variable**  
```vba
Sub ShowMessage()
    Dim Message As String  ' Declared inside the procedure
    Message = "Hello, VBA!"  
    MsgBox Message  ' This works fine
End Sub

Sub AnotherSub()
    MsgBox Message  ' ❌ ERROR: "Message" is not accessible here
End Sub
```
💡 **The variable `Message` only exists inside `ShowMessage()`** and cannot be used in `AnotherSub()`.

---

### 📌 **Example 4: Module-Level Variable**  
```vba
Dim UserName As String  ' Declared at the top of the module

Sub SetName()
    UserName = "Lucy"
End Sub

Sub ShowName()
    MsgBox "Your name is " & UserName  ' This will work because UserName is accessible
End Sub
```
💡 **Since `UserName` is declared outside any `Sub`, it can be used in multiple procedures.**

---

### 📌 **Example 5: Global Variable (Public Variable)**  
```vba
Public CompanyName As String  ' Declared as Public

Sub SetCompany()
    CompanyName = "SnooScript"
End Sub

Sub ShowCompany()
    MsgBox "The company is " & CompanyName  ' This works anywhere in the project
End Sub
```
💡 **A `Public` variable can be used across different modules!** 🚀

---

## 🎯 **Constants: Variables That Don’t Change** 🔐  

A **constant** is like a variable, but once you set its value, it cannot change.  

### 📌 **Declaring a Constant**  
```vba
Const Pi As Double = 3.14159
Const AppName As String = "VBA Learning"
```
If you try to change a constant’s value, VBA will give an error.

---

## 🔥 **Mini VBA Challenge!**  
Try creating a VBA program that:  
1️⃣ Asks the user for their **name** and **birth year**.  
2️⃣ Calculates their **age**.  
3️⃣ Displays a message like `"Hello, Lucy! You are 25 years old."`  

💡 **Hint:** Use `InputBox` to get user input!

```vba
Sub UserAgeCalculator()
    Dim UserName As String
    Dim BirthYear As Integer
    Dim CurrentYear As Integer
    Dim Age As Integer

    UserName = InputBox("What is your name?")  
    BirthYear = InputBox("What year were you born in?")  
    CurrentYear = Year(Date)  ' Get the current year automatically
    Age = CurrentYear - BirthYear  

    MsgBox "Hello, " & UserName & "! You are " & Age & " years old."
End Sub
```




