vbscript' Turn on error bypassing before entering the loop
On Error Resume Next 

For i = 1 To 10
    ' 1. CRITICAL: Reset the Err object at the start of every loop iteration
    Err.Clear 
    
    ' 2. Your risky code goes here (e.g., division by zero, database queries)
    Dim result
    result = 100 / (5 - i) 
    
    ' 3. Check if an error occurred during this specific iteration
    If Err.Number <> 0 Then
        ' Handle the error locally (log it, output a message, etc.)
        Response.Write "Error on item " & i & ": " & Err.Description & "<br>"
        
        ' OPTIONAL: Clear again to be safe before executing adjacent logic
        Err.Clear 
    Else
        ' Execute normal behavior if no error occurred
        Response.Write "Success on item " & i & ": Result is " & result & "<br>"
    End If
Next

' Disable global error bypassing once the loop finishes to avoid hiding system bugs
On Error GoTo 0 
