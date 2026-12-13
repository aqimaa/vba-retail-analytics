Attribute VB_Name = "modDataRules"
Option Explicit


Public Function DR_GetHeaderColumn( _
    ByVal ws As Worksheet, _
    ByVal headerName As String) As Long

    Dim lastCol As Long
    Dim col As Long
    Dim currentHeader As String

    DR_GetHeaderColumn = 0

    lastCol = ws.Cells( _
        1, ws.Columns.Count).End(xlToLeft).Column

    For col = 1 To lastCol

        If Not IsError(ws.Cells(1, col).Value) Then

            currentHeader = Trim(CStr( _
                ws.Cells(1, col).Value))

            If StrComp( _
                currentHeader, headerName, _
                vbTextCompare) = 0 Then

                DR_GetHeaderColumn = col
                Exit Function

            End If

        End If

    Next col

End Function


Public Function DR_IsBlank( _
    ByVal cellValue As Variant) As Boolean

    If IsError(cellValue) Then
        DR_IsBlank = True
        Exit Function
    End If

    If IsNull(cellValue) Or IsEmpty(cellValue) Then
        DR_IsBlank = True
        Exit Function
    End If

    DR_IsBlank = (Len(Trim(CStr(cellValue))) = 0)

End Function


Public Function DR_IsValidDate( _
    ByVal dateValue As Variant) As Boolean

    DR_IsValidDate = False

    If DR_IsBlank(dateValue) Then Exit Function
    If IsError(dateValue) Then Exit Function

    If IsDate(dateValue) Then
        DR_IsValidDate = True
    End If

End Function


Public Function DR_IsPositiveNumber( _
    ByVal numericValue As Variant) As Boolean

    DR_IsPositiveNumber = False

    If DR_IsBlank(numericValue) Then Exit Function
    If IsError(numericValue) Then Exit Function

    If Not IsNumeric(numericValue) Then Exit Function

    DR_IsPositiveNumber = (CDbl(numericValue) > 0)

End Function


Public Function DR_IsValidDiscount( _
    ByVal discountValue As Variant) As Boolean

    DR_IsValidDiscount = False

    If DR_IsBlank(discountValue) Then Exit Function
    If IsError(discountValue) Then Exit Function

    If Not IsNumeric(discountValue) Then Exit Function

    If CDbl(discountValue) >= 0 And _
       CDbl(discountValue) <= 1 Then

        DR_IsValidDiscount = True

    End If

End Function


Public Function DR_NormalizeCategory( _
    ByVal categoryValue As Variant) As String

    If DR_IsBlank(categoryValue) Then
        DR_NormalizeCategory = ""
        Exit Function
    End If

    DR_NormalizeCategory = StrConv( _
        LCase(Trim(CStr(categoryValue))), _
        vbProperCase)

End Function


Public Function DR_GetSeverity( _
    ByVal issueType As String) As String

    Select Case UCase(Trim(issueType))

        Case "MISSING_VALUE", _
             "UNKNOWN_BRANCH_ID", _
             "UNKNOWN_PRODUCT_ID", _
             "UNKNOWN_CUSTOMER_ID", _
             "UNKNOWN_SALESPERSON_ID", _
             "UNKNOWN_ORDER_STATUS", _
             "UNKNOWN_PAYMENT_METHOD"

            DR_GetSeverity = "WARNING"

        Case "DUPLICATE_ID", _
             "INVALID_DATE", _
             "INVALID_QUANTITY", _
             "INVALID_DISCOUNT", _
             "INVALID_PRICE", _
             "INVALID_DATA_TYPE", _
             "REVENUE_MISMATCH", _
             "GROSS_PROFIT_MISMATCH"

            DR_GetSeverity = "CRITICAL"

        Case "INCONSISTENT_CATEGORY"

            DR_GetSeverity = "INFO"

        Case Else

            DR_GetSeverity = "WARNING"

    End Select

End Function


Public Function DR_GetRecommendedAction( _
    ByVal issueType As String) As String

    Select Case UCase(Trim(issueType))

        Case "MISSING_VALUE"

            DR_GetRecommendedAction = _
                "Review missing value. Do not invent data."

        Case "DUPLICATE_ID"

            DR_GetRecommendedAction = _
                "Review duplicate records before exclusion."

        Case "INVALID_DATE"

            DR_GetRecommendedAction = _
                "Verify the original transaction date."

        Case "INVALID_QUANTITY"

            DR_GetRecommendedAction = _
                "Verify quantity. It must be greater than zero."

        Case "INVALID_DISCOUNT"

            DR_GetRecommendedAction = _
                "Verify discount. Allowed range is 0 to 1."

        Case "INVALID_PRICE"

            DR_GetRecommendedAction = _
                "Verify unit price against the source record."

        Case "INCONSISTENT_CATEGORY"

            DR_GetRecommendedAction = _
                "Standardize category capitalization."

        Case "UNKNOWN_BRANCH_ID", _
             "UNKNOWN_PRODUCT_ID", _
             "UNKNOWN_CUSTOMER_ID", _
             "UNKNOWN_SALESPERSON_ID"

            DR_GetRecommendedAction = _
                "Verify the ID against the corresponding master data."

        Case "UNKNOWN_ORDER_STATUS"

            DR_GetRecommendedAction = _
                "Verify order status against approved status values."

        Case "UNKNOWN_PAYMENT_METHOD"

            DR_GetRecommendedAction = _
                "Verify payment method against approved values."

        Case "REVENUE_MISMATCH"

            DR_GetRecommendedAction = _
                "Recalculate revenue and compare with source data."

        Case "GROSS_PROFIT_MISMATCH"

            DR_GetRecommendedAction = _
                "Recalculate gross profit and compare with source data."

        Case Else

            DR_GetRecommendedAction = _
                "Review this issue and determine the appropriate action."

    End Select

End Function

