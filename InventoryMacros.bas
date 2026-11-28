Attribute VB_Name = "InventoryMacros"
Option Explicit
' Import: Alt+F11 > File > Import File > InventoryMacros.bas, then save as .xlsm
' Run AddFormButtons once (Alt+F8) to place POST / CLEAR buttons on the Data Entry Form.

Private Const FORM_SHEET As String = "Data Entry Form"

Private Function N(ByVal nm As String) As Range
    Set N = ThisWorkbook.Names(nm).RefersToRange
End Function

Private Function AddRow(ByVal sh As String, ByVal tbl As String) As ListRow
    Set AddRow = ThisWorkbook.Worksheets(sh).ListObjects(tbl).ListRows.Add
End Function

Private Function Confirm(ByVal ready As String, ByVal what As String) As Boolean
    Confirm = False
    If Not CBool(N(ready).Value) Then
        MsgBox "The form is not ready. Fix the items marked with a red cross first.", vbExclamation, "Cannot post"
        Exit Function
    End If
    Confirm = (MsgBox("Post this " & what & "?", vbYesNo + vbQuestion, "Confirm") = vbYes)
End Function

Public Sub PostPurchase()
    If Not Confirm("fPO_Ready", "purchase order") Then Exit Sub
    Dim lr As ListRow, id As String
    id = N("fPO_No").Value
    Set lr = AddRow("Purchase Register", "tblPurchases")
    With lr.Range
        .Cells(1, 1).Value = id
        .Cells(1, 2).Value = N("fPO_Date").Value
        .Cells(1, 3).Value = N("fPO_ProductID").Value
        .Cells(1, 4).Value = N("fPO_SupplierID").Value
        .Cells(1, 5).Value = N("fPO_Qty").Value
        .Cells(1, 6).Value = N("fPO_PriceEff").Value
        .Cells(1, 7).Value = N("fPO_Status").Value
    End With
    ClearPurchaseForm
    MsgBox "Purchase order " & id & " posted.", vbInformation
End Sub

Public Sub PostMovement()
    If Not Confirm("fMV_Ready", "stock transaction") Then Exit Sub
    Dim lr As ListRow, id As String
    id = N("fMV_ID").Value
    Set lr = AddRow("Stock Movement Log", "tblMovements")
    With lr.Range
        .Cells(1, 1).Value = id
        .Cells(1, 2).Value = N("fMV_Date").Value
        .Cells(1, 3).Value = N("fMV_Type").Value
        .Cells(1, 4).Value = N("fMV_Ref").Value
        .Cells(1, 5).Value = N("fMV_ProductID").Value
        .Cells(1, 6).Value = N("fMV_Qty").Value
        .Cells(1, 7).Value = N("fMV_Remarks").Value
        .Cells(1, 8).Value = N("fMV_User").Value
    End With
    ClearMovementForm
    MsgBox "Transaction " & id & " posted.", vbInformation
End Sub

Public Sub PostProduct()
    If Not Confirm("fPR_Ready", "product") Then Exit Sub
    Dim lr As ListRow, id As String
    id = N("fPR_ID").Value
    Set lr = AddRow("Product Master", "tblProducts")
    With lr.Range
        .Cells(1, 1).Value = id
        .Cells(1, 2).Value = N("fPR_Name").Value
        .Cells(1, 3).Value = N("fPR_Category").Value
        .Cells(1, 4).Value = N("fPR_Desc").Value
        .Cells(1, 5).Value = N("fPR_Unit").Value
        .Cells(1, 6).Value = N("fPR_Price").Value
        .Cells(1, 7).Value = N("fPR_Reorder").Value
        .Cells(1, 8).Value = N("fPR_Opening").Value
        .Cells(1, 9).Value = N("fPR_Supplier").Value
    End With
    ClearProductForm
    MsgBox "Product " & id & " added.", vbInformation
End Sub

Public Sub PostSupplier()
    If Not Confirm("fSU_Ready", "supplier") Then Exit Sub
    Dim lr As ListRow, id As String
    id = N("fSU_ID").Value
    Set lr = AddRow("Supplier Database", "tblSuppliers")
    lr.Range.Cells(1, 4).NumberFormat = "@"
    With lr.Range
        .Cells(1, 1).Value = id
        .Cells(1, 2).Value = N("fSU_Company").Value
        .Cells(1, 3).Value = N("fSU_Contact").Value
        .Cells(1, 4).Value = CStr(N("fSU_Phone").Value)
        .Cells(1, 5).Value = N("fSU_Email").Value
        .Cells(1, 6).Value = N("fSU_City").Value
        .Cells(1, 7).Value = N("fSU_State").Value
        .Cells(1, 8).Value = N("fSU_Terms").Value
        .Cells(1, 9).Value = N("fSU_Lead").Value
        .Cells(1, 10).Value = N("fSU_Status").Value
    End With
    ClearSupplierForm
    MsgBox "Supplier " & id & " added.", vbInformation
End Sub

Public Sub ClearPurchaseForm()
    N("fPO_Date").Formula = "=TODAY()"
    N("fPO_ProductID").ClearContents
    N("fPO_SupplierID").ClearContents
    N("fPO_Qty").ClearContents
    N("fPO_Price").ClearContents
    N("fPO_Status").Value = "Pending"
End Sub

Public Sub ClearMovementForm()
    N("fMV_Date").Formula = "=TODAY()"
    N("fMV_Type").ClearContents
    N("fMV_ProductID").ClearContents
    N("fMV_Qty").ClearContents
    N("fMV_Remarks").ClearContents
    N("fMV_User").ClearContents
End Sub

Public Sub ClearProductForm()
    Dim nm As Variant
    For Each nm In Array("fPR_Name", "fPR_Category", "fPR_Desc", "fPR_Unit", "fPR_Price", "fPR_Reorder", "fPR_Opening", "fPR_Supplier")
        N(CStr(nm)).ClearContents
    Next nm
End Sub

Public Sub ClearSupplierForm()
    Dim nm As Variant
    For Each nm In Array("fSU_Company", "fSU_Contact", "fSU_Phone", "fSU_Email", "fSU_City", "fSU_State", "fSU_Terms", "fSU_Lead")
        N(CStr(nm)).ClearContents
    Next nm
    N("fSU_Status").Value = "Active"
End Sub

Public Sub AddFormButtons()
    Dim ws As Worksheet, b As Object, i As Long
    Dim rows_ As Variant, posts As Variant, clears As Variant, labels As Variant
    Set ws = ThisWorkbook.Worksheets(FORM_SHEET)
    ws.Unprotect
    For Each b In ws.Buttons: b.Delete: Next b
    rows_ = Array(28, 50, 70, 90)
    posts = Array("PostPurchase", "PostMovement", "PostProduct", "PostSupplier")
    clears = Array("ClearPurchaseForm", "ClearMovementForm", "ClearProductForm", "ClearSupplierForm")
    labels = Array("POST PURCHASE ORDER", "POST TRANSACTION", "ADD PRODUCT", "ADD SUPPLIER")
    For i = 0 To 3
        Set b = ws.Buttons.Add(ws.Cells(rows_(i), 5).Left, ws.Cells(rows_(i), 5).Top, 150, 20)
        b.Caption = labels(i): b.OnAction = posts(i): b.Font.Bold = True
        Set b = ws.Buttons.Add(ws.Cells(rows_(i), 7).Left, ws.Cells(rows_(i), 7).Top, 110, 20)
        b.Caption = "CLEAR FORM": b.OnAction = clears(i)
    Next i
    ws.Protect
    MsgBox "Buttons added.", vbInformation
End Sub

Public Sub SaveBackup()
    Dim p As String
    p = ThisWorkbook.Path & Application.PathSeparator & "Backup_" & Format(Now, "yyyymmdd_hhnn") & "_" & ThisWorkbook.Name
    ThisWorkbook.SaveCopyAs p
    MsgBox "Backup saved: " & p, vbInformation
End Sub
