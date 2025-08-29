


Private Sub CommandButton1_Click()


Order = Cells(3, 13)
ClearData2


Set con = CreateObject("adodb.connection")
Set rs = CreateObject("adodb.recordset")


con.Open "Driver={SQL Server};server=192.168.100.151;uid=MaskinPLC;pwd=MaskinPLC;database=P22078"
 


Serial = Cells(3, 3)


srtQuery = "SELECT [ProductNumber],[ControlType]       ,ControlTypes.Name      ,[Unit]      ,[Decimals]      ,[NominalValue]      ,[UpperLimit]      ,[LowerLimit]      ,[ActValue]      ,[IsOK]      ,[SerialNumber]      ,[TimeStamp]      ,[ToNoumber]      ,[WC_Machine]       FROM [P22078].[dbo].[TrackData] inner JOIN ControlTypes ON TrackData.ControlType = ControlTypes.ID "
rs.Open srtQuery, con





Dim cols As Integer
cols = 1



 Do While Not rs.EOF
 
 Sheets(1).Cells(cols + 10, 1) = rs.Fields(0)
 Sheets(1).Cells(cols + 10, 2) = rs.Fields(1)
 Sheets(1).Cells(cols + 10, 3) = rs.Fields(2)
 Sheets(1).Cells(cols + 10, 4) = rs.Fields(3)
 Sheets(1).Cells(cols + 10, 5) = rs.Fields(4)
 Sheets(1).Cells(cols + 10, 6) = rs.Fields(5)
 Sheets(1).Cells(cols + 10, 7) = rs.Fields(6)
 Sheets(1).Cells(cols + 10, 8) = rs.Fields(7)
 Sheets(1).Cells(cols + 10, 9) = rs.Fields(8)
 Sheets(1).Cells(cols + 10, 10) = rs.Fields(9)
 Sheets(1).Cells(cols + 10, 11) = rs.Fields(10)
 Sheets(1).Cells(cols + 10, 12) = rs.Fields(11)
 Sheets(1).Cells(cols + 10, 13) = rs.Fields(12)
 Sheets(1).Cells(cols + 10, 14) = rs.Fields(13)

 
 
 
 
 
 cols = cols + 1
        rs.MoveNext
    Loop
    
    
    
    
    
    




con.Close


End Sub





Private Sub CommandButton3_Click()



Order = Cells(3, 13)
ClearData2


Set con = CreateObject("adodb.connection")
Set rs = CreateObject("adodb.recordset")


con.Open "Driver={SQL Server};server=192.168.100.151;uid=MaskinPLC;pwd=MaskinPLC;database=P22078"
 


Serial = Cells(3, 3)


srtQuery = "SELECT [ProductNumber],[ControlType]       ,ControlTypes.Name      ,[Unit]      ,[Decimals]      ,[NominalValue]      ,[UpperLimit]      ,[LowerLimit]      ,[ActValue]      ,[IsOK]      ,[SerialNumber]      ,[TimeStamp]      ,[ToNoumber]      ,[WC_Machine]       FROM [P22078].[dbo].[TrackData] inner JOIN ControlTypes ON TrackData.ControlType = ControlTypes.ID where ToNoumber='" & Order & "'"
rs.Open srtQuery, con





Dim cols As Integer
cols = 1



 Do While Not rs.EOF
 
 Sheets(1).Cells(cols + 10, 1) = rs.Fields(0)
 Sheets(1).Cells(cols + 10, 2) = rs.Fields(1)
 Sheets(1).Cells(cols + 10, 3) = rs.Fields(2)
 Sheets(1).Cells(cols + 10, 4) = rs.Fields(3)
 Sheets(1).Cells(cols + 10, 5) = rs.Fields(4)
 Sheets(1).Cells(cols + 10, 6) = rs.Fields(5)
 Sheets(1).Cells(cols + 10, 7) = rs.Fields(6)
 Sheets(1).Cells(cols + 10, 8) = rs.Fields(7)
 Sheets(1).Cells(cols + 10, 9) = rs.Fields(8)
 Sheets(1).Cells(cols + 10, 10) = rs.Fields(9)
 Sheets(1).Cells(cols + 10, 11) = rs.Fields(10)
 Sheets(1).Cells(cols + 10, 12) = rs.Fields(11)
 Sheets(1).Cells(cols + 10, 13) = rs.Fields(12)
 Sheets(1).Cells(cols + 10, 14) = rs.Fields(13)

 
 
 
 
 
 cols = cols + 1
        rs.MoveNext
    Loop
    
    
    
    
    
    




con.Close




End Sub




Private Sub CommandButton4_Click()

Dim fetchDate As Date
Dim con As Object
Dim rs As Object
Dim srtQuery As String
Dim cols As Integer

' Hämta datum från cell C3
If IsDate(Cells(3, 3).Value) Then
    fetchDate = Cells(3, 3).Value
Else
    MsgBox "Ange ett giltigt datum i cell C3.", vbExclamation
    Exit Sub
End If

' Rensa tidigare data
ClearData2

' Öppna anslutning till databasen
Set con = CreateObject("adodb.connection")
Set rs = CreateObject("adodb.recordset")
con.Open "Driver={SQL Server};server=192.168.100.151;uid=MaskinPLC;pwd=MaskinPLC;database=P22078"

' SQL-fråga med datumintervall
Dim fromDate As Date
Dim toDate As Date

' Hämta från och till datum från celler C3 och D3
If IsDate(Cells(3, 3).Value) And IsDate(Cells(3, 4).Value) Then
    fromDate = Cells(3, 3).Value
    toDate = Cells(3, 4).Value
Else
    MsgBox "Ange giltiga datum i cellerna C3 och D3.", vbExclamation
    Exit Sub
End If

srtQuery = "SELECT [ProductNumber],[ControlType],ControlTypes.Name,[Unit],[Decimals]," & _
           "[NominalValue],[UpperLimit],[LowerLimit],[ActValue],[IsOK],[SerialNumber]," & _
           "[TimeStamp],[ToNoumber],[WC_Machine] " & _
           "FROM [P22078].[dbo].[TrackData] INNER JOIN ControlTypes ON TrackData.ControlType = ControlTypes.ID " & _
           "WHERE CAST([TimeStamp] AS DATE) >= '" & Format(fromDate, "yyyy-MM-dd") & "' " & _
           "AND CAST([TimeStamp] AS DATE) <= '" & Format(toDate, "yyyy-MM-dd") & "'"      
rs.Open srtQuery, con

' Skriv ut resultat i bladet
cols = 1
Do While Not rs.EOF
    Sheets(1).Cells(cols + 10, 1) = rs.Fields(0)
    Sheets(1).Cells(cols + 10, 2) = rs.Fields(1)
    Sheets(1).Cells(cols + 10, 3) = rs.Fields(2)
    Sheets(1).Cells(cols + 10, 4) = rs.Fields(3)
    Sheets(1).Cells(cols + 10, 5) = rs.Fields(4)
    Sheets(1).Cells(cols + 10, 6) = rs.Fields(5)
    Sheets(1).Cells(cols + 10, 7) = rs.Fields(6)
    Sheets(1).Cells(cols + 10, 8) = rs.Fields(7)
    Sheets(1).Cells(cols + 10, 9) = rs.Fields(8)
    Sheets(1).Cells(cols + 10, 10) = rs.Fields(9)
    Sheets(1).Cells(cols + 10, 11) = rs.Fields(10)
    Sheets(1).Cells(cols + 10, 12) = rs.Fields(11)
    Sheets(1).Cells(cols + 10, 13) = rs.Fields(12)
    Sheets(1).Cells(cols + 10, 14) = rs.Fields(13)
    cols = cols + 1
    rs.MoveNext
Loop

' Stäng anslutningen
con.Close

MsgBox "Data hämtades för datum: " & fetchDate, vbInformation

End Sub








Sub ClearData2()



Range("A11:N32000").ClearContents





End Sub


