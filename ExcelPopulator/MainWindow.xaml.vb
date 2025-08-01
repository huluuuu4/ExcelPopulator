Imports System.IO
Imports System.Diagnostics
Imports Microsoft.Win32
Imports ClosedXML.Excel
Imports System.Threading
Imports System.Text.RegularExpressions

' A simple class to hold progress information
Public Class ProgressReport
    Public Property Message As String
End Class

Public Class MainWindow
    Private masterFilePath As String
    Private sourceFilePaths As New List(Of String)

    Private Sub SelectMasterFile_Click(sender As Object, e As RoutedEventArgs)
        Dim openFileDialog As New OpenFileDialog()
        openFileDialog.Filter = "Excel Files (*.xlsx, *.xlsm)|*.xlsx;*.xlsm"
        openFileDialog.Title = "Select the Master Template File"

        If openFileDialog.ShowDialog() = True Then
            masterFilePath = openFileDialog.FileName
            MasterFileText.Text = Path.GetFileName(masterFilePath)
            UpdatePopulateButtonState()
        End If
    End Sub

    Private Sub SelectSourceFiles_Click(sender As Object, e As RoutedEventArgs)
        Dim openFileDialog As New OpenFileDialog()
        openFileDialog.Filter = "Excel Files (*.xlsx, *.xlsm)|*.xlsx;*.xlsm"
        openFileDialog.Title = "Select Source Data Files"
        openFileDialog.Multiselect = True

        If openFileDialog.ShowDialog() = True Then
            sourceFilePaths.Clear()
            sourceFilePaths.AddRange(openFileDialog.FileNames)
            SourceFilesText.Text = $"{sourceFilePaths.Count} files selected."
            UpdatePopulateButtonState()
        End If
    End Sub

    Private Async Sub PopulateData_Click(sender As Object, e As RoutedEventArgs)
        Dim progressWindow As New ProgressWindow()
        progressWindow.Show()

        PopulateButton.IsEnabled = False
        StatusText.Text = "Starting..."

        ' This object will receive progress updates ON THE UI THREAD automatically.
        Dim progress As IProgress(Of ProgressReport) = New Progress(Of ProgressReport)(Sub(report)
                                                                                           progressWindow.StatusText.Text = report.Message
                                                                                       End Sub)

        Try
            ' Await the result from the new background processing function.
            Dim result = Await ProcessFilesAsync(progress)

            ' --- All UI work below happens AFTER the background task is truly complete ---
            progressWindow.Close()

            If result.Success Then
                StatusText.Text = $"Done! Processed: {result.Processed}, Skipped: {result.Skipped}."
                MessageBox.Show($"Processing complete." & vbCrLf &
                            $"Successfully processed {result.Processed} files." & vbCrLf &
                            $"Skipped {result.Skipped} files due to errors." & vbCrLf &
                            $"Output saved to: {result.FilePath}", "Success", MessageBoxButton.OK, MessageBoxImage.Information)

                Dim openResult As MessageBoxResult = MessageBox.Show("Do you want to open the generated file?",
                                                              "Open File?", MessageBoxButton.YesNo, MessageBoxImage.Question)
                If openResult = MessageBoxResult.Yes Then
                    ' --- FIX: Use ProcessStartInfo to correctly open the document ---
                    Dim startInfo As New ProcessStartInfo(result.FilePath) With {
                    .UseShellExecute = True
                }
                    Process.Start(startInfo)
                End If
            Else
                ' This handles cases where the task couldn't even start or failed critically.
                StatusText.Text = "Process failed."
                MessageBox.Show(result.FilePath, "Processing Failed", MessageBoxButton.OK, MessageBoxImage.Error)
            End If

        Catch ex As Exception
            ' This is a final catch-all for any other unexpected errors.
            progressWindow.Close()
            StatusText.Text = "A critical error occurred."
            MessageBox.Show("A critical error stopped the process: " & ex.Message, "Critical Error", MessageBoxButton.OK, MessageBoxImage.Stop)
        Finally
            PopulateButton.IsEnabled = True
        End Try
    End Sub

    ''' <summary>
    ''' This function now contains ALL the background work.
    ''' </summary>
    Private Function ProcessFilesAsync(progress As IProgress(Of ProgressReport)) As Task(Of (Success As Boolean, Processed As Integer, Skipped As Integer, FilePath As String))
        Return Task.Run(Function()
                            Dim outputDirectory As String = Path.GetDirectoryName(masterFilePath)
                            Dim outputFilePath As String = Path.Combine(outputDirectory, $"Populated_Report_{DateTime.Now:yyyyMMddHHmmss}.xlsx")
                            Dim filesProcessed As Integer = 0
                            Dim filesSkipped As Integer = 0
                            Dim totalFiles = sourceFilePaths.Count

                            Try
                                Using targetWorkbook As New XLWorkbook(masterFilePath)
                                    Dim targetSheet As IXLWorksheet = targetWorkbook.Worksheet(1)

                                    ' FIX: Set the starting row to 7.
                                    Dim nextRow As Integer = 7

                                    For i As Integer = 0 To totalFiles - 1
                                        Dim sourcePath = sourceFilePaths(i)

                                        progress.Report(New ProgressReport With {.Message = $"Processing file {i + 1} of {totalFiles}: {Path.GetFileName(sourcePath)}"})

                                        Try
                                            Using sourceWorkbook As New XLWorkbook(sourcePath)
                                                Dim sourceSheet As IXLWorksheet = sourceWorkbook.Worksheet(1)

                                                For Each sourceRow In sourceSheet.RowsUsed().Skip(1)
                                                    Dim mobileNumberRaw As String = sourceRow.Cell("X").GetValue(Of String)().Trim()
                                                    Dim mobileNumberFinal As String = ""
                                                    Dim gradeRaw As String = sourceRow.Cell("Z").GetValue(Of String)()
                                                    Dim gradeFinal As String = "" ' Default to empty
                                                    Dim sectionRaw As String = sourceRow.Cell("AA").GetValue(Of String)()
                                                    Dim sectionFinal As String = ""

                                                    If Not String.IsNullOrEmpty(gradeRaw) Then
                                                        ' --- NEW: First, check for special cases like "KINDER" ---
                                                        If gradeRaw.ToUpper().Contains("KINDER") Then
                                                            ' If it's a KINDER level, just standardize the text and use it directly.
                                                            ' This replaces hyphens or multiple spaces with a single space.
                                                            gradeFinal = Regex.Replace(gradeRaw, "@\s*-\s*|\s+", " ").Trim().ToUpper()

                                                            ' --- ELSE: If not a special case, handle the numeric grades as before ---
                                                        Else
                                                            ' Find the first sequence of one or more digits (\d+)
                                                            Dim match As Match = Regex.Match(gradeRaw, "\d+")

                                                            If match.Success Then
                                                                ' If a number is found, build the standard "GRADE {number}" string
                                                                gradeFinal = $"GRADE {match.Value}"
                                                            Else
                                                                ' Fallback for any other non-numeric text
                                                                gradeFinal = gradeRaw.Trim().ToUpper()
                                                            End If
                                                        End If
                                                    End If


                                                    If Not String.IsNullOrEmpty(sectionRaw) Then
                                                        ' Convert to uppercase first
                                                        Dim tempSection As String = sectionRaw.ToUpper()

                                                        ' Replace multiple spaces with a single space
                                                        tempSection = Regex.Replace(tempSection, "\s+", " ")

                                                        ' Standardize spacing around periods (e.g., "ST.LUCY" or "ST . LUCY" both become "ST. LUCY")
                                                        tempSection = Regex.Replace(tempSection, "\s*\.\s*", ". ")

                                                        ' Trim any space from the start or end and assign to the final variable
                                                        sectionFinal = tempSection.Trim()
                                                    End If
                                                    If Not String.IsNullOrEmpty(mobileNumberRaw) Then
                                                        If mobileNumberRaw.StartsWith("9") Then
                                                            ' If it starts with 9, remove hyphens and add a leading 0.
                                                            mobileNumberFinal = "0" & mobileNumberRaw.Replace("-", "")
                                                        ElseIf mobileNumberRaw.StartsWith("0") Then
                                                            ' If it already starts with 0, just remove hyphens.
                                                            mobileNumberFinal = mobileNumberRaw.Replace("-", "")
                                                        Else
                                                            ' For any other case, just remove hyphens as a default.
                                                            mobileNumberFinal = mobileNumberRaw.Replace("-", "")
                                                        End If
                                                    End If

                                                    ' Your mapping and writing logic...

                                                    Dim StudentNumber As String = sourceRow.Cell("E").GetValue(Of String)()
                                                    Dim processingNumber As String = sourceRow.Cell("J").GetValue(Of String)() & ".jpg"
                                                    'Dim mobileNumberRaw As String = sourceRow.Cell("X").GetValue(Of String)()
                                                    'Dim mobileNumberClean As String = mobileNumberRaw.Replace("-", "")
                                                    'Dim mobileNumberFinal As String = "0" & mobileNumberClean
                                                    Dim firstName As String = sourceRow.Cell("F").GetValue(Of String)()
                                                    Dim middleName As String = sourceRow.Cell("G").GetValue(Of String)()
                                                    Dim lastName As String = sourceRow.Cell("H").GetValue(Of String)()
                                                    Dim nameExtension As String = sourceRow.Cell("I").GetValue(Of String)()
                                                    Dim street As String = sourceRow.Cell("K").GetValue(Of String)()
                                                    Dim barangay As String = sourceRow.Cell("L").GetValue(Of String)()
                                                    Dim city As String = sourceRow.Cell("M").GetValue(Of String)()
                                                    Dim cityProvince As String = sourceRow.Cell("N").GetValue(Of String)()
                                                    Dim completeaddress As String = street & ", " & barangay & ", " & city & ", " & cityProvince
                                                    Dim birthdayMonth As String = sourceRow.Cell("P").GetValue(Of String)()
                                                    Dim birthdayDay As String = sourceRow.Cell("Q").GetValue(Of String)()
                                                    Dim birthdayYear As String = sourceRow.Cell("R").GetValue(Of String)()
                                                    Dim guardianName As String = sourceRow.Cell("V").GetValue(Of String)()
                                                    Dim guardianRelation As String = sourceRow.Cell("W").GetValue(Of String)()
                                                    Dim lrn As String = sourceRow.Cell("E").GetValue(Of String)()
                                                    'Dim grade As String = sourceRow.Cell("Z").GetValue(Of String)()
                                                    'Dim section As String = sourceRow.Cell("AA").GetValue(Of String)()
                                                    Dim strand As String = sourceRow.Cell("AB").GetValue(Of String)()
                                                    Dim adviserName As String = sourceRow.Cell("AC").GetValue(Of String)()
                                                    Dim chipcode As String = sourceRow.Cell("A").GetValue(Of String)()

                                                    targetSheet.Cell(nextRow, "A").Value = processingNumber
                                                    targetSheet.Cell(nextRow, "B").Value = firstName
                                                    targetSheet.Cell(nextRow, "C").Value = middleName
                                                    targetSheet.Cell(nextRow, "D").Value = lastName
                                                    targetSheet.Cell(nextRow, "E").Value = nameExtension
                                                    targetSheet.Cell(nextRow, "G").Value = barangay
                                                    targetSheet.Cell(nextRow, "I").Value = cityProvince
                                                    targetSheet.Cell(nextRow, "K").Value = birthdayMonth
                                                    targetSheet.Cell(nextRow, "L").Value = birthdayDay
                                                    targetSheet.Cell(nextRow, "M").Value = birthdayYear
                                                    targetSheet.Cell(nextRow, "H").Value = city
                                                    targetSheet.Cell(nextRow, "O").Value = guardianName
                                                    targetSheet.Cell(nextRow, "P").Value = guardianRelation
                                                    targetSheet.Cell(nextRow, "Q").Value = mobileNumberFinal
                                                    targetSheet.Cell(nextRow, "W").Value = lrn
                                                    targetSheet.Cell(nextRow, "X").Value = gradeFinal
                                                    targetSheet.Cell(nextRow, "Y").Value = sectionFinal
                                                    targetSheet.Cell(nextRow, "Z").Value = strand
                                                    targetSheet.Cell(nextRow, "AA").Value = adviserName
                                                    targetSheet.Cell(nextRow, "F").Value = street
                                                    targetSheet.Cell(nextRow, "U").Value = StudentNumber
                                                    targetSheet.Cell(nextRow, "T").Value = completeaddress
                                                    targetSheet.Cell(nextRow, "R").Value = chipcode

                                                    nextRow += 1
                                                Next
                                            End Using
                                            filesProcessed += 1
                                        Catch fileEx As Exception
                                            filesSkipped += 1
                                            Application.Current.Dispatcher.Invoke(Sub()
                                                                                      MessageBox.Show($"Could not process the file:" & vbCrLf &
                                            $"{Path.GetFileName(sourcePath)}" & vbCrLf & vbCrLf &
                                            $"Error: {fileEx.Message}", "File Error", MessageBoxButton.OK, MessageBoxImage.Error)
                                                                                  End Sub)
                                        End Try
                                    Next

                                    progress.Report(New ProgressReport With {.Message = "Saving the final report..."})
                                    targetWorkbook.SaveAs(outputFilePath)

                                    Return (Success:=True, Processed:=filesProcessed, Skipped:=filesSkipped, FilePath:=outputFilePath)
                                End Using
                            Catch mainEx As Exception
                                Return (Success:=False, Processed:=filesProcessed, Skipped:=filesSkipped, FilePath:=mainEx.Message)
                            End Try
                        End Function)
    End Function

    Private Sub UpdatePopulateButtonState()
        If Not String.IsNullOrEmpty(masterFilePath) AndAlso sourceFilePaths.Count > 0 Then
            PopulateButton.IsEnabled = True
        Else
            PopulateButton.IsEnabled = False
        End If
    End Sub
End Class