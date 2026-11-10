Imports System.IO
Imports System.Windows.Forms

Public NotInheritable Class ExcelWorkbookCreatorTests

    Public Shared Sub CreateNewExcel()
        Using dialog As New SaveFileDialog()
            dialog.Title = "Create New DVT Workbook"
            dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
            dialog.FileName = "DvtReport.xlsx"
            dialog.DefaultExt = "xlsx"
            dialog.AddExtension = True
            dialog.OverwritePrompt = True

            If dialog.ShowDialog() <> DialogResult.OK Then
                Console.WriteLine("Operation cancelled.")
                Return
            End If

            Dim directoryPath As String = Path.GetDirectoryName(dialog.FileName)
            Dim fileName As String = Path.GetFileName(dialog.FileName)

            Dim createdFile As String = Xp.DvtReportWorkbookToolkit.ExcelWorkbookCreator.CreateNewExcel(directoryPath, fileName)

            Console.WriteLine("Workbook created: " & createdFile)
        End Using
    End Sub

End Class