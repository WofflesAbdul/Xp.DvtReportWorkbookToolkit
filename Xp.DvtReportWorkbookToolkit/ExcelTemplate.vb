
Imports System.IO
Imports System.Reflection

''' <summary>
''' Provides access to the embedded DVT report template.
''' </summary>
Public NotInheritable Class ExcelTemplate

    Private Const TemplateResourceName As String = "Xp.DvtReportWorkbookToolkit.Resources.DvtReportTemplate.xltx"

    Private Sub New()
    End Sub

    ''' <summary>
    ''' Exports the embedded DVT report template to the specified destination.
    ''' </summary>
    ''' <param name="destinationPath">The destination file path.</param>
    Public Shared Sub ExportTemplate(destinationPath As String)
        If String.IsNullOrWhiteSpace(destinationPath) Then
            Throw New ArgumentException("A destination path must be provided.", NameOf(destinationPath))
        End If

        Using resourceStream As Stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(TemplateResourceName)
            If resourceStream Is Nothing Then
                Throw New FileNotFoundException(
                    "The embedded DVT report template could not be found.",
                    TemplateResourceName)
            End If

            Using destinationStream As New FileStream(destinationPath, FileMode.Create, FileAccess.Write)
                resourceStream.CopyTo(destinationStream)
            End Using
        End Using
    End Sub

End Class
