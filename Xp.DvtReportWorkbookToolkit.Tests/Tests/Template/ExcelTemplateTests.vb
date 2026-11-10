Imports System.Windows.Forms

Public NotInheritable Class ExcelTemplateTests

    Public Shared Sub ExportTemplate()
        Using dialog As New SaveFileDialog()
            dialog.Title = "Export DVT Report Template"
            dialog.Filter = "Excel Template (*.xltx)|*.xltx"
            dialog.FileName = "DvtReportTemplate.xltx"
            dialog.DefaultExt = "xltx"
            dialog.AddExtension = True
            dialog.OverwritePrompt = True

            If dialog.ShowDialog() <> DialogResult.OK Then
                Console.WriteLine("Export cancelled.")
                Return
            End If

            Xp.DvtReportWorkbookToolkit.ExcelTemplate.ExportTemplate(dialog.FileName)

            Console.WriteLine("Template exported to: " & dialog.FileName)
        End Using
    End Sub

End Class