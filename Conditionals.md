# ⚡ **Conditionals in VBA** 🎯  

## 🧠 **What is a Conditional?**  
A **conditional** is like a decision-making robot that chooses which path to take based on the situation. 🤖  

Imagine:  
- 🚦 If the traffic light is green → Go.  
- ⏸️ If the traffic light is red → Stop.  
- 🔄 If the traffic light is yellow → Slow down.  

In VBA, conditionals allow your program to **make decisions** and take different actions based on specified conditions. ✅  

---

## 🔥 **Why Use Conditionals in VBA?**  
1. 🎯 **Control Flow:** Directs the program to different outcomes.  
2. 🛑 **Prevents Errors:** Checks conditions before running code.  
3. ⚡ **Increases Efficiency:** Avoids unnecessary operations.  

---

## 📚 **Types of Conditionals in VBA**  

| **Conditional Type** | **Purpose** | **Best Use Case** |
|----------------------|-------------|-------------------|
| `If…Then…Else` | Checks a condition and executes a block of code. | For simple, single conditions. |
| `If…ElseIf…Else` | Checks multiple conditions in sequence. | When you have multiple choices. |
| `Select Case` | Compares a value against many possibilities. | For handling multiple possible values efficiently. |

---

## 📚 **1. If…Then…Else Statement** 🚦  

### 🚀 **What is If…Then…Else?**  
The `If…Then…Else` statement checks a condition. If the condition is **True**, it runs one block of code. If the condition is **False**, it can either do nothing or execute another block of code.  

### 📌 **Basic Syntax:**
```vba
If Condition Then
    ' Code to execute if condition is True
Else
    ' Code to execute if condition is False
End If
```

---

### 📝 **Example: Check if a Number is Positive or Negative**
```vba
Sub CheckNumber()
    Dim Num As Integer
    Num = InputBox("Enter a number:")
    
    If Num > 0 Then
        MsgBox Num & " is positive!"
    Else
        MsgBox Num & " is negative or zero!"
    End If
End Sub
```
💡 **Explanation:**  
- Checks if the number is greater than 0.  
- Displays a message based on the condition.  

---

### 🔥 **Example: Greet Based on Time of Day**
```vba
Sub GreetUser()
    Dim Hour As Integer
    Hour = Hour(Now)
    
    If Hour < 12 Then
        MsgBox "Good morning! 🌞"
    Else
        MsgBox "Good afternoon! ☕"
    End If
End Sub
```
💡 **Explanation:**  
- Checks the current hour and greets based on the time of day.  

---

## 📚 **2. If…ElseIf…Else Statement** 🔄  

### 🚀 **What is If…ElseIf…Else?**  
Use `If…ElseIf…Else` when you have **multiple conditions** to check. VBA evaluates each condition in sequence and executes the first block where the condition is **True**.  

### 📌 **Basic Syntax:**
```vba
If Condition1 Then
    ' Code to run if Condition1 is True
ElseIf Condition2 Then
    ' Code to run if Condition2 is True
Else
    ' Code to run if none of the conditions are True
End If
```

---

### 📝 **Example: Grade Evaluation System**
```vba
Sub CheckGrade()
    Dim Score As Integer
    Score = InputBox("Enter your score:")
    
    If Score >= 90 Then
        MsgBox "Grade: A 🎉"
    ElseIf Score >= 80 Then
        MsgBox "Grade: B 😊"
    ElseIf Score >= 70 Then
        MsgBox "Grade: C 🙂"
    ElseIf Score >= 60 Then
        MsgBox "Grade: D 😕"
    Else
        MsgBox "Grade: F 😢"
    End If
End Sub
```
💡 **Explanation:**  
- Checks the score and assigns the correct grade.  

---

### 🔥 **Example: Check Day of the Week**
```vba
Sub CheckDay()
    Dim DayName As String
    DayName = Format(Date, "dddd")
    
    If DayName = "Saturday" Or DayName = "Sunday" Then
        MsgBox "It's the weekend! 🎉"
    ElseIf DayName = "Monday" Then
        MsgBox "Back to work! 😩"
    Else
        MsgBox "It's a weekday! Keep going! 🚀"
    End If
End Sub
```
💡 **Explanation:**  
- Checks the day of the week and gives a message accordingly.  

---

## 📚 **3. Select Case Statement** 🎯  

### 🚀 **What is Select Case?**  
`Select Case` compares a value against multiple possible outcomes. It’s a cleaner alternative to multiple `If…ElseIf` statements.  

### 📌 **Basic Syntax:**
```vba
Select Case Expression
    Case Value1
        ' Code to execute if Expression = Value1
    Case Value2
        ' Code to execute if Expression = Value2
    Case Else
        ' Code to execute if no match is found
End Select
```

---

### 📝 **Example: Identify the Month**
```vba
Sub CheckMonth()
    Dim MonthNumber As Integer
    MonthNumber = Month(Date)
    
    Select Case MonthNumber
        Case 1
            MsgBox "It's January! ❄️"
        Case 2
            MsgBox "It's February! 💖"
        Case 3
            MsgBox "It's March! 🌸"
        Case 4
            MsgBox "It's April! 🌧️"
        Case Else
            MsgBox "It's another month! 🎉"
    End Select
End Sub
```
💡 **Explanation:**  
- Compares the current month number and displays the corresponding month.  

---

### 🔥 **Example: Detect User Role**
```vba
Sub CheckRole()
    Dim Role As String
    Role = InputBox("Enter your role (Admin, User, Guest):")
    
    Select Case LCase(Role)
        Case "admin"
            MsgBox "Welcome, Admin! 👑"
        Case "user"
            MsgBox "Welcome, User! 😊"
        Case "guest"
            MsgBox "Welcome, Guest! 🌟"
        Case Else
            MsgBox "Unknown role. Please try again. ❗"
    End Select
End Sub
```
💡 **Explanation:**  
- Converts input to lowercase (`LCase`) and matches the role.  

---

## 📝 **Comparison Operators in VBA**  

| **Operator** | **Description** | **Example** |
|--------------|-----------------|-------------|
| `=` | Equal to | `If x = 5 Then` |
| `<>` | Not equal to | `If x <> 5 Then` |
| `>` | Greater than | `If x > 5 Then` |
| `<` | Less than | `If x < 5 Then` |
| `>=` | Greater than or equal to | `If x >= 5 Then` |
| `<=` | Less than or equal to | `If x <= 5 Then` |

---

## 🤝 **Logical Operators in VBA**  

| **Operator** | **Description** | **Example** |
|--------------|-----------------|-------------|
| `And` | True if **both** conditions are true | `If x > 5 And y < 10 Then` |
| `Or` | True if **either** condition is true | `If x > 5 Or y < 10 Then` |
| `Not` | Reverses the result | `If Not x = 5 Then` |

---

## 🎯 **Advanced Conditional Techniques**  

### 🎮 **Nested If Statements**  
When you want to check conditions **within** another condition, use nested `If` statements.  

```vba
Sub CheckNestedConditions()
    Dim Score As Integer
    Score = InputBox("Enter your score:")
    
    If Score >= 60 Then
        If Score >= 90 Then
            MsgBox "Grade: A 🎉"
        Else
            MsgBox "You passed, but not an A! 😊"
        End If
    Else
        MsgBox "Sorry, you failed! 😢"
    End If
End Sub
```
💡 **Explanation:**  
- Checks if the score is 60 or higher, then checks again for an A grade.  

---

### 🔥 **Using Boolean Variables for Conditions**
```vba
Sub CheckLogin()
    Dim IsLoggedIn As Boolean
    IsLoggedIn = True
    
    If IsLoggedIn Then
        MsgBox "Welcome back, User! 😊"
    Else
        MsgBox "Please log in. 🔐"
    End If
End Sub
```
💡 **Explanation:**  
- `IsLoggedIn` is a **Boolean** variable that controls the login message.  

---

## 🧪 **Challenge: Build a Login System**  

💡 **Goal:** Create a VBA login system that checks a username and password.  

### 📌 **Code Example:**
```vba
Sub LoginSystem()
    Dim Username As String
    Dim Password As String
    
    Username = InputBox("Enter your username:")
    Password = InputBox("Enter your password:")
    
    If Username = "admin" And Password = "1234" Then
        MsgBox "Login successful! 👑"
    Else
        MsgBox "Invalid username or password! ❗"
    End If
End Sub
```

