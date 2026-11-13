Imports System.Windows.Forms

Public NotInheritable Class ExcelWorksheetAdderCoverPageTests

    Public Shared Sub AddCoverPage()
        Dim baseFile As String

        Using dialog As New OpenFileDialog()
            dialog.Title = "Select Destination Workbook"
            dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
            dialog.Multiselect = False

            If dialog.ShowDialog() <> DialogResult.OK Then
                Console.WriteLine("Operation cancelled.")
                Return
            End If

            baseFile = dialog.FileName
        End Using

        Dim adder As New ExcelWorksheetAdderCoverPage()

        Dim reportProgress As Action(Of Integer) =
            Sub(value)
                Console.WriteLine("Progress: " & value & "%")
            End Sub

        Dim reportStatus As Action(Of String) =
            Sub(value)
                Console.WriteLine(value)
            End Sub

        adder.AddCoverPage(baseFile, reportProgress, reportStatus)

        Console.WriteLine("Cover Page added successfully.")
    End Sub

End Class