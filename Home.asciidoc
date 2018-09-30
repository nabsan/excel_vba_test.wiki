
''' vba:aaa.vba
Option Explicit

Sub Macro1()
'
' Macro1 Macro
'
    Dim curdate As String
    Dim hashmap As Object
    Dim lastList(4) As String
    Dim i As Long
    Dim L As Long
    Dim kstr As String
    Dim klst As Variant
    Dim fltStr As String
    Dim cnt As Long
    cnt = 0
    
    kstr = "MST1,CUS1,1X,2X,SX,DX1,DX2,DX3,DX4,DX5,CX,AX,JX,FX"
    klst = Split(kstr, ",")
    fltStr = "aaa"
    
    
    Set hashmap = CreateObject("Scripting.Dictionary")
    
'
    Worksheets("Sheet1").Range("B2").Select
    For i = 0 To 300
       curdate = ActiveCell.Offset(0, i).Value
       If (Len(curdate) > 0) Then
          If (Month(DateAdd("d", CDate(curdate), 1)) <> Month(curdate)) Then
            Debug.Print curdate
            'hashmap.Item(curdate).Value = curdate
            lastList(cnt) = ActiveCell.Offset(0, i).Column
            Debug.Print ActiveCell.Offset(0, i).Column & ":(" & i & ")"
            cnt = cnt + 1
          End If
       End If
    Next i
    
    '配列の中身
    For i = 0 To UBound(lastList)
       
       If (Len(lastList(i)) > 0) Then
          
          Debug.Print "lastlist=" & i & ":" & lastList(i)
          Debug.Print Worksheets("Sheet1").Cells(2, CLng(lastList(i)))
       End If
    Next i
    
    'あらかじめ登録している名簿順にサーチする。
    Dim c As Range
    Dim firstAddress As String
    For i = LBound(klst) To UBound(klst)
      Debug.Print "dbg:" & klst(i)
      With Worksheets("Sheet1").UsedRange.Columns(1)
        Set c = .Find(what:=fltStr & "*" & klst(i) & "*", LookIn:=xlValues, lookat:=xlPart)
        If Not c Is Nothing Then
          Debug.Print "|-Exist" & c.Address
          firstAddress = c.Address
          Do
            Debug.Print "|------" & c.Address & " : "; c.Value
            For L = 0 To UBound(lastList)
       
               If (Len(lastList(L)) > 0) Then
                    Debug.Print "|--------" & .Cells(c.Row, CLng(lastList(L))).Value
               End If
            Next L
            
            Set c = .FindNext(c)
            If c Is Nothing Then Exit Do
          Loop Until c.Address = firstAddress
        Else
          Debug.Print "|-Nothing"
        End If
      End With
    Next i
End Sub

Public Sub changeReferenceStyle()
  If Application.ReferenceStyle = xlA1 Then
      Application.ReferenceStyle = xlR1C1
  Else
     Application.ReferenceStyle = xlA1
  End If
  
  
End Sub
'''