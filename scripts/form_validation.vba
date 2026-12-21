' ==============================================================================
' 程式名稱: Data_Quality_Validation.vba
' 核心功能: 基於元數據 (Metadata-driven) 的自動化資料品質與型別檢核
' 商業價值: 確保匯入的數百個臨床欄位 (如日期、數值) 符合預期型別，
'           若有髒數據 (Dirty Data) 則自動攔截並寫入錯誤清單，確保後續 TCPI 指標計算正確。
' 使用技術: DAO.Recordset, 動態 SQL, 迴圈遍歷與錯誤處理
' ==============================================================================

Private Sub checkAllTableSync_Click()
    Dim db As DAO.Database
    Dim rsRule As DAO.Recordset, rsData As DAO.Recordset, rsError As DAO.Recordset
    Dim sqlRule As String, sqlData As String
    Dim currentTable As String, currentField As String, expectedType As String
    Dim lastTable As String
    Dim rowID As Variant, valueToCheck As Variant
    Dim errorCount As Long
    Dim fieldExists As Boolean, rowIDExists As Boolean

    Set db = CurrentDb
    
    ' 1. 讀取資料字典/規則表 (Metadata)
    sqlRule = "SELECT * FROM 欄位型別規則 ORDER BY 表格名稱"
    Set rsRule = db.OpenRecordset(sqlRule)

    ' 2. 初始化/重建錯誤日誌表 (Error Log Table)
    On Error Resume Next
    db.Execute "DROP TABLE 欄位型別錯誤清單"
    On Error GoTo 0

    db.Execute _
        "CREATE TABLE 欄位型別錯誤清單 (" & _
        "表格名稱 TEXT(50), 流水號 TEXT(50), 欄位名稱 TEXT(50), 欄位值 TEXT(255), 預期型別 TEXT(20))"
    Set rsError = db.OpenRecordset("欄位型別錯誤清單", dbOpenDynaset)

    lastTable = ""
    errorCount = 0

    ' 3. 動態遍歷所有資料表與欄位進行品質檢核
    Do While Not rsRule.EOF
        currentTable = rsRule!表格名稱
        currentField = rsRule!欄位名稱
        expectedType = LCase(rsRule!預期資料型別1)

        ' 若切換至新資料表，則重新開啟 Recordset 以節省記憶體
        If lastTable <> currentTable Then
            If Not rsData Is Nothing Then rsData.Close
            sqlData = "SELECT * FROM [" & currentTable & "]"
            Set rsData = db.OpenRecordset(sqlData, dbOpenSnapshot)
            lastTable = currentTable
        End If

        ' 檢核欄位是否存在
        fieldExists = False
        rowIDExists = False
        Dim i As Integer
        For i = 0 To rsData.Fields.Count - 1
            If rsData.Fields(i).Name = currentField Then fieldExists = True
            If rsData.Fields(i).Name = "流水號" Then rowIDExists = True
        Next i

        ' 4. 核心邏輯：執行資料型別嚴格比對
        If fieldExists And rowIDExists Then
            rsData.MoveFirst
            Do While Not rsData.EOF
                rowID = Nz(rsData!流水號, "")
                valueToCheck = rsData.Fields(currentField).Value
                Dim hasError As Boolean: hasError = False

                ' 依據規則表定義，進行資料型別驗證
                Select Case expectedType
                    Case "int" ' 整數檢查
                        If Not IsNumeric(valueToCheck) Or valueToCheck <> Int(valueToCheck) Then hasError = True
                    Case "float" ' 浮點數/數值檢查
                        If Not IsNumeric(valueToCheck) Then hasError = True
                    Case "date", "time" ' 日期時間格式檢查
                        If Not IsDate(valueToCheck) Then hasError = True
                    ' text 型別預設通過
                End Select

                ' 5. 若發現髒數據，寫入錯誤日誌 (Log Error)
                If hasError Then
                    rsError.AddNew
                    rsError!表格名稱 = currentTable
                    rsError!流水號 = rowID
                    rsError!欄位名稱 = currentField
                    rsError!欄位值 = Nz(valueToCheck, "")
                    rsError!預期型別 = expectedType
                    rsError.Update
                    errorCount = errorCount + 1
                End If

                rsData.MoveNext
            Loop
        End If

        rsRule.MoveNext
    Loop

    ' 6. 釋放資源與結果提示
    If Not rsData Is Nothing Then rsData.Close
    rsRule.Close: rsError.Close
    Set rsData = Nothing: Set rsRule = Nothing: Set rsError = Nothing: Set db = Nothing

    If errorCount = 0 Then
        MsgBox "所有臨床數據皆符合型別規則，資料品質優良！", vbInformation
    Else
        MsgBox "檢核完成！發現 " & errorCount & " 筆資料異常，請至 [欄位型別錯誤清單] 進行資料清洗。", vbExclamation
    End If

End Sub
