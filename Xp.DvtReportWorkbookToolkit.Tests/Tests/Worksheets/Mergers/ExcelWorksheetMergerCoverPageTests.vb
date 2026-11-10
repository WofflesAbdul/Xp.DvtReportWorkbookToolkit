Imports System.Windows.Forms

Public NotInheritable Class ExcelWorksheetMergerCoverPageTests

    Public Shared Sub MergeCoverPage()
        Dim baseFile As String
        Dim sourceFile As String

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

        Using dialog As New OpenFileDialog()
            dialog.Title = "Select Source Workbook"
            dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
            dialog.Multiselect = False

            If dialog.ShowDialog() <> DialogResult.OK Then
                Console.WriteLine("Operation cancelled.")
                Return
            End If

            sourceFile = dialog.FileName
        End Using

        If String.Equals(baseFile, sourceFile, StringComparison.OrdinalIgnoreCase) Then
            Console.WriteLine("The source and destination workbooks must be different.")
            Return
        End If

        Dim merger As New ExcelWorksheetMergerCoverPage()

        Dim reportProgress As Action(Of Integer) =
            Sub(value)
                Console.WriteLine("Progress: " & value & "%")
            End Sub

        Dim reportStatus As Action(Of String) =
            Sub(value)
                Console.WriteLine(value)
            End Sub

        merger.MergeCoverPage(baseFile, sourceFile, reportProgress, reportStatus)

        Console.WriteLine("Cover Page merged successfully.")
    End Sub

End Class