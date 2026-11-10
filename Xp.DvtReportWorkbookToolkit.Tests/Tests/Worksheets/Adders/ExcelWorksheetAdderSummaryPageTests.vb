Imports System.IO
Imports System.Windows.Forms

Public NotInheritable Class ExcelWorksheetAdderSummaryPageTests

    Public Shared Sub AddSummaryPage()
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

        Dim templateFile As String = Path.Combine(
            Path.GetTempPath(),
            "DvtReportTemplate.xltx")

        ExcelTemplate.ExportTemplate(templateFile)

        Dim adder As New ExcelWorksheetAdderSummaryPage()

        Dim reportProgress As Action(Of Integer) =
            Sub(value)
                Console.WriteLine("Progress: " & value & "%")
            End Sub

        Dim reportStatus As Action(Of String) =
            Sub(value)
                Console.WriteLine(value)
            End Sub

        adder.AddSummaryPage(baseFile, templateFile, reportProgress, reportStatus)

        Console.WriteLine("Summary Page added successfully.")
    End Sub

End Class