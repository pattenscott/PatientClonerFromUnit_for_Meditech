Public Class Form1

    Dim strUnitFilePath As String
    Dim strPTNTfilePath As String
    Dim UnitRowsHashTable As New Hashtable
    Dim PTNTRowsHashTable As New Hashtable
    Dim NewPatientsHashTable As New Hashtable
    Dim blnMakeACopyOfAllPTNTs As Boolean

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        'For each Unit Row
        ' Get the IPN and the Facility
        ' Open the PTNT file and find the row with the matching IPN
        ' overwrite the PTNT facility using the Unit's Facility
        ' Save this PTNT record using a key of IPN,Facility 
        '       This way you dont have to worry about recreating the same record over and over.
        'Next

        Try

            'strUnitFilePath = "C:\Users\patte\Desktop\PtntCloner\UNIT.txt"
            'strPTNTfilePath = "C:\Users\patte\Desktop\PtntCloner\ptnt.txt"

            If MsgBox("Make a copy of all patients even if they don't have a Unit?", MsgBoxStyle.YesNo, "Allow everyone in?") = MsgBoxResult.Yes Then
                blnMakeACopyOfAllPTNTs = True
            Else
                blnMakeACopyOfAllPTNTs = False
            End If

            LoadUnitFile()
            LoadPTNTFile()
            ParseUNITFile()
            ParsePTNTfile()
            ConfigureUnits()
            ConfigurePTNTs()
            CreatePatients()
            SaveOutPut(Buildoutputstring)
            MsgBox("DONE", MsgBoxStyle.Information, "DONE")
            Me.Dispose()

        Catch ex As Exception
            MsgBox(ex.ToString)
        End Try


    End Sub


    Private Sub CreatePatients()
        Try

            If blnMakeACopyOfAllPTNTs = True Then
                For Each PTNTde As DictionaryEntry In PTNTRowsHashTable

                    Dim MyclsPTNTRow As clsPTNTrow = PTNTde.Value

                    CreateAPatient(MyclsPTNTRow.strLine, MyclsPTNTRow.strFacility, MyclsPTNTRow.strFacility)

                Next
            End If


            For Each UNITde As DictionaryEntry In UnitRowsHashTable

                Dim MyclsUnitRow As clsUNITrow = UNITde.Value

                For Each PTNTde As DictionaryEntry In PTNTRowsHashTable

                    Dim MyclsPTNTRow As clsPTNTrow = PTNTde.Value

                    If MyclsUnitRow.strIPN = MyclsPTNTRow.strIPN Then
                        CreateAPatient(MyclsPTNTRow.strLine, MyclsUnitRow.strFacility, MyclsPTNTRow.strFacility)
                    End If

                Next
            Next

        Catch ex As Exception
            MsgBox(ex.ToString)
        End Try
    End Sub

    Private Sub SaveOutPut(ByVal strOutputString As String)
        My.Computer.FileSystem.WriteAllText(strPTNTfilePath & ".out.txt", strOutputString, False)
    End Sub

    Private Function Buildoutputstring() As String
        Try
            Dim sb As New System.Text.StringBuilder()
            For Each NewPTNTde As DictionaryEntry In NewPatientsHashTable
                sb.Append(NewPTNTde.Value.ToString & vbCrLf)
            Next
            Return sb.ToString
        Catch ex As Exception
            MsgBox(ex.ToString)
        End Try
    End Function

    Private Sub CreateAPatient(ByVal strROW As String, ByVal NewFacility As String, ByVal OldFacility As String)
        Try
            Dim OldValue As String = "|" & OldFacility & "|"
            Dim NewValue As String = "|" & NewFacility & "|"
            Dim sNewRow As String = strROW.Replace(OldValue, NewValue)

            Dim sCheckToExist As String = NewPatientsHashTable.Item(sNewRow)

            If sCheckToExist Is Nothing Then
                NewPatientsHashTable.Add(sNewRow, sNewRow)
            End If

        Catch ex As Exception
            MsgBox(ex.ToString)
        End Try
    End Sub

    Private Sub LoadUnitFile()

        Dim fd As OpenFileDialog = New OpenFileDialog()

        fd.Title = "Open UNIT File"
        fd.InitialDirectory = "C:\"
        fd.Filter = "All files (*.*)|*.*|All files (*.*)|*.*"
        fd.FilterIndex = 2
        fd.RestoreDirectory = True

        If fd.ShowDialog() = DialogResult.OK Then
            strUnitFilePath = fd.FileName
        Else
            End
        End If
    End Sub

    Private Sub LoadPTNTFile()
        Dim fd As OpenFileDialog = New OpenFileDialog()

        fd.Title = "Open PTNT File"
        fd.InitialDirectory = "C:\"
        fd.Filter = "All files (*.*)|*.*|All files (*.*)|*.*"
        fd.FilterIndex = 2
        fd.RestoreDirectory = True

        If fd.ShowDialog() = DialogResult.OK Then
            strPTNTfilePath = fd.FileName
        Else
            End
        End If
    End Sub

    Private Sub ParseUNITFile()
        Try
            Dim sFULLREAD As String = My.Computer.FileSystem.ReadAllText(strUnitFilePath)
            Dim sSeperator As String = vbCrLf
            Dim sParsed() As String = sFULLREAD.Split(sSeperator)

            For i As Integer = sParsed.GetLowerBound(0) To sParsed.GetUpperBound(0)
                If sParsed(i).Length > 0 Then

                    Dim myUnitRow As New clsUNITrow
                    myUnitRow.strLine = sParsed(i)
                    UnitRowsHashTable.Add(i, myUnitRow)

                End If
            Next

        Catch ex As Exception
            MsgBox(ex.ToString)
        End Try
    End Sub

    Private Sub ParsePTNTfile()
        Try
            Dim sFULLREAD As String = My.Computer.FileSystem.ReadAllText(strPTNTfilePath)
            Dim sSeperator As String = vbCrLf
            Dim sParsed() As String = sFULLREAD.Split(sSeperator)

            For i As Integer = sParsed.GetLowerBound(0) To sParsed.GetUpperBound(0)
                If sParsed(i).Length > 0 Then

                    Dim myRow As New clsPTNTrow
                    myRow.strLine = sParsed(i)
                    PTNTRowsHashTable.Add(i, myRow)

                End If
            Next

        Catch ex As Exception
            MsgBox(ex.ToString)
        End Try
    End Sub

    Private Sub ConfigureUnits()
        Try
            For Each de As DictionaryEntry In UnitRowsHashTable
                Dim sSeperator As String = "|"
                Dim MyclsUnitRow As clsUNITrow = de.Value
                Dim sParsed() As String = MyclsUnitRow.strLine.Split(sSeperator)
                MyclsUnitRow.strIPN = sParsed(31)
                MyclsUnitRow.strFacility = sParsed(30)
            Next
        Catch ex As Exception
            MsgBox(ex.ToString)
        End Try
    End Sub

    Private Sub ConfigurePTNTs()
        Try
            For Each de As DictionaryEntry In PTNTRowsHashTable
                Dim sSeperator As String = "|"
                Dim MyclsPTNTRow As clsPTNTrow = de.Value
                Dim sParsed() As String = MyclsPTNTRow.strLine.Split(sSeperator)
                MyclsPTNTRow.strIPN = sParsed(0)
                MyclsPTNTRow.strFacility = sParsed(28)
            Next
        Catch ex As Exception
            MsgBox(ex.ToString)
        End Try
    End Sub

End Class

Friend Class clsUNITrow
    Friend strLine As String
    Friend strIPN As String
    Friend strFacility As String
End Class

Friend Class clsPTNTrow
    Friend strLine As String
    Friend strIPN As String
    Friend strFacility As String
End Class