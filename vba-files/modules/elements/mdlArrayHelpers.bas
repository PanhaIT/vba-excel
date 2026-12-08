
Attribute VB_Name = "mdlArrayHelpers"

' Helper function to check if a product group is in the requested list
Public Function IsInArray(valToFind As String, arr As Variant) As Boolean
    Dim element As Variant
    For Each element In arr
        If element = valToFind Then
            IsInArray = True
            Exit Function
        End If
    Next element
    IsInArray = False
End Function

Public Function numberIsInArray(valToFind As Long, arr As Variant) As Boolean
    Dim element As Variant
    For Each element In arr
        If element = valToFind Then
            numberIsInArray = True
            Exit Function
        End If
    Next element
    numberIsInArray = False
End Function