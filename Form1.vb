Imports System.Data.SqlClient
Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Windows.Forms
Imports System.Globalization

Public Class FormTAV128Processor
    Inherits Form

    Private connectionString As String = "Server=PRAEDICTA-SQL;Database=TAV128_DB;Integrated Security=True;"
    Private conn As SqlConnection
    Private logBuilder As New StringBuilder()

    ' Controls
    Private WithEvents btnConnect As Button
    Private WithEvents btnSearchFiles As Button
    Private WithEvents btnProcess As Button
    Private lblStatus As Label
    Private lstFiles As ListBox
    Private txtLog As TextBox
    Private progressBar As ProgressBar

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        ' Set form properties
        Me.Text = "TAV128 Data Processor - מעבד נתוני שטר נאמנות"
        Me.Size = New Size(900, 700)
        Me.StartPosition = FormStartPosition.CenterScreen

        ' Create controls
        btnConnect = New Button With {
            .Text = "התחבר למסד נתונים" & vbCrLf & "Connect to Database",
            .Location = New Point(20, 20),
            .Size = New Size(200, 50),
            .Font = New Font("Arial", 10, FontStyle.Bold)
        }

        btnSearchFiles = New Button With {
            .Text = "חפש קבצים" & vbCrLf & "Search Files",
            .Location = New Point(240, 20),
            .Size = New Size(200, 50),
            .Font = New Font("Arial", 10, FontStyle.Bold),
            .Enabled = False
        }

        btnProcess = New Button With {
            .Text = "עבד והכנס נתונים" & vbCrLf & "Process & Insert Data",
            .Location = New Point(460, 20),
            .Size = New Size(200, 50),
            .Font = New Font("Arial", 10, FontStyle.Bold),
            .Enabled = False
        }

        lblStatus = New Label With {
            .Text = "סטטוס: לא מחובר | Status: Not Connected",
            .Location = New Point(20, 80),
            .Size = New Size(640, 25),
            .Font = New Font("Arial", 10, FontStyle.Bold),
            .ForeColor = Color.Red
        }

        Dim lblFiles As New Label With {
            .Text = "קבצים שנמצאו | Files Found:",
            .Location = New Point(20, 115),
            .Size = New Size(640, 25),
            .Font = New Font("Arial", 9, FontStyle.Bold)
        }

        lstFiles = New ListBox With {
            .Location = New Point(20, 145),
            .Size = New Size(640, 150),
            .Font = New Font("Courier New", 9)
        }

        Dim lblLog As New Label With {
            .Text = "יומן עיבוד | Processing Log:",
            .Location = New Point(20, 305),
            .Size = New Size(640, 25),
            .Font = New Font("Arial", 9, FontStyle.Bold)
        }

        txtLog = New TextBox With {
            .Location = New Point(20, 335),
            .Size = New Size(840, 300),
            .Multiline = True,
            .ScrollBars = ScrollBars.Both,
            .Font = New Font("Courier New", 8),
            .ReadOnly = True
        }

        progressBar = New ProgressBar With {
            .Location = New Point(680, 20),
            .Size = New Size(180, 25)
        }

        ' Add controls to form
        Me.Controls.AddRange({btnConnect, btnSearchFiles, btnProcess,
                             lblStatus, lblFiles, lstFiles, lblLog, txtLog, progressBar})
    End Sub

    Private Sub BtnConnect_Click(sender As Object, e As EventArgs) Handles btnConnect.Click
        Try
            If conn IsNot Nothing AndAlso conn.State = ConnectionState.Open Then
                conn.Close()
                lblStatus.Text = "סטטוס: מנותק | Status: Disconnected"
                lblStatus.ForeColor = Color.Red
                btnSearchFiles.Enabled = False
                btnConnect.Text = "התחבר למסד נתונים" & vbCrLf & "Connect to Database"
                AddLog("Disconnected from database")
            Else
                conn = New SqlConnection(connectionString)
                conn.Open()
                lblStatus.Text = "סטטוס: מחובר | Status: Connected to PRAEDICTA-SQL/TAV128_DB"
                lblStatus.ForeColor = Color.Green
                btnSearchFiles.Enabled = True
                btnConnect.Text = "התנתק" & vbCrLf & "Disconnect"
                AddLog("Successfully connected to PRAEDICTA-SQL/TAV128_DB")
            End If
        Catch ex As Exception
            MessageBox.Show("שגיאת חיבור | Connection Error: " & ex.Message,
                          "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            AddLog("Connection Error: " & ex.Message)
        End Try
    End Sub

    Private Sub BtnSearchFiles_Click(sender As Object, e As EventArgs) Handles btnSearchFiles.Click
        Try
            lstFiles.Items.Clear()
            Dim sourcePath As String = "P:\alexs\newKuf\ת128\"

            If Not Directory.Exists(sourcePath) Then
                MessageBox.Show("תיקיית המקור לא נמצאה | Source directory not found: " & sourcePath,
                              "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                AddLog("Source directory not found: " & sourcePath)
                Return
            End If

            Dim files As String() = Directory.GetFiles(sourcePath, "*.htm")
            If files.Length = 0 Then
                files = Directory.GetFiles(sourcePath, "*.html")
            End If

            If files.Length > 0 Then
                For Each file As String In files
                    Dim fileInfo As New FileInfo(file)
                    lstFiles.Items.Add(fileInfo.Name & " (" & FormatFileSize(fileInfo.Length) & ")")
                Next

                btnProcess.Enabled = True
                AddLog($"Found {files.Length} file(s) in {sourcePath}")
                MessageBox.Show($"נמצאו {files.Length} קבצים | Found {files.Length} files",
                              "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Else
                AddLog("No HTM/HTML files found in source directory")
                MessageBox.Show("לא נמצאו קבצים | No files found",
                              "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
            End If

        Catch ex As Exception
            MessageBox.Show("שגיאה בחיפוש קבצים | Error searching files: " & ex.Message,
                          "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            AddLog("File search error: " & ex.Message)
        End Try
    End Sub

    Private Sub BtnProcess_Click(sender As Object, e As EventArgs) Handles btnProcess.Click
        If lstFiles.Items.Count = 0 Then
            MessageBox.Show("אין קבצים לעיבוד | No files to process",
                          "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If

        Dim result As DialogResult = MessageBox.Show(
            $"האם לעבד {lstFiles.Items.Count} קבצים?" & vbCrLf &
            $"Process {lstFiles.Items.Count} files?",
            "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        If result = DialogResult.Yes Then
            Try
                Dim sourcePath As String = "P:\alexs\newKuf\ת128\"
                Dim archivePath As String = "P:\alexs\newKuf\ת128\OLD\"

                ' Create archive directory if it doesn't exist
                If Not Directory.Exists(archivePath) Then
                    Directory.CreateDirectory(archivePath)
                    AddLog("Created archive directory: " & archivePath)
                End If

                Dim files As String() = Directory.GetFiles(sourcePath, "*.htm")
                If files.Length = 0 Then
                    files = Directory.GetFiles(sourcePath, "*.html")
                End If

                progressBar.Maximum = files.Length
                progressBar.Value = 0

                Dim successCount As Integer = 0
                Dim errorCount As Integer = 0

                For Each file As String In files
                    Try
                        AddLog($"Processing: {Path.GetFileName(file)}")

                        ' Read file with Windows-1255 encoding
                        Dim content As String = System.IO.File.ReadAllText(file, Encoding.GetEncoding(1255))

                        ' Extract data from HTML
                        Dim tav128Data As TAV128Data = ExtractTAV128Data(content, file)

                        ' Insert into database
                        InsertTAV128Data(tav128Data)

                        ' Move file to archive
                        Dim destFile As String = Path.Combine(archivePath, Path.GetFileName(file))
                        If System.IO.File.Exists(destFile) Then
                            System.IO.File.Delete(destFile)
                        End If
                        System.IO.File.Move(file, destFile)

                        successCount += 1
                        AddLog($"✓ Successfully processed: {Path.GetFileName(file)}")

                    Catch ex As Exception
                        errorCount += 1
                        AddLog($"✗ Error processing {Path.GetFileName(file)}: {ex.Message}")
                    End Try

                    progressBar.Value += 1
                    Application.DoEvents()
                Next

                AddLog("=" & New String("="c, 70))
                AddLog($"Processing completed: {successCount} successful, {errorCount} errors")
                AddLog("=" & New String("="c, 70))

                MessageBox.Show($"עיבוד הסתיים | Processing completed:" & vbCrLf &
                              $"הצלחה | Success: {successCount}" & vbCrLf &
                              $"שגיאות | Errors: {errorCount}",
                              "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)

                ' Refresh file list
                BtnSearchFiles_Click(sender, e)

            Catch ex As Exception
                MessageBox.Show("שגיאה בעיבוד | Processing error: " & ex.Message,
                              "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                AddLog("Processing error: " & ex.Message)
            End Try
        End If
    End Sub

    Private Function ExtractTAV128Data(content As String, filePath As String) As TAV128Data
        Dim data As New TAV128Data()

        Try
            ' Extract header information - matching existing database structure
            data.SecurityNumber = ExtractFieldValue(content, "SecurityNumber")
            data.HeaderProofValue = ExtractFieldValue(content, "HeaderProofValue")

            ' If HeaderProofValue is empty, extract from filename
            If String.IsNullOrEmpty(data.HeaderProofValue) Then
                data.HeaderProofValue = ExtractProofValueFromFilename(filePath)
                AddLog($"  → HeaderProofValue extracted from filename: {data.HeaderProofValue}")
            End If

            data.IssueDate = ParseDate(ExtractFieldValue(content, "DateOfOffering"))

            data.EntityNameHebrew = ExtractFieldValue(content, "ShemYeshutIvrit")
            data.EntityNameEnglish = ExtractFieldValue(content, "ShemYeshutLoazit")
            data.RegistryNumber = ExtractFieldValue(content, "HeaderMisparBaRasham")
            data.EntityID = ExtractFieldValue(content, "MezahehHotem")

            Dim sendDateStr As String = ExtractSendDate(content)
            data.SendDate = ParseDate(sendDateStr)
            data.SendTime = ExtractFieldValue(content, "ShaaShidur")

            data.FormNumber = ExtractFieldValue(content, "MisparTofes")
            data.IsPublic = ExtractFieldValue(content, "PumbiLoPumbi").Contains("פומבי")

            ' New or change trust deed
            data.IsNewTrustDeed = CheckFieldChecked(content, "NewTrustDeed")
            data.IsChangeTrustDeed = CheckFieldChecked(content, "ChangeTrustDeed")

            data.TrustDeedFilePath = ExtractFieldValue(content, "TrustDeedFile")
            data.OfferingReportReference = ExtractFieldValue(content, "Field271")
            data.SeriesName = ExtractFieldValue(content, "NameOfSeries")
            data.ChangeDescription = ExtractFieldValue(content, "Changes")
            data.IsChangeInCourt = ExtractFieldValue(content, "IsChangeInCourt")
            data.TrusteeName = ExtractFieldValue(content, "Trustee")
            data.FreeTextN = ExtractFieldValue(content, "TextHofshi")

            ' Company details
            data.CompanyShortName = ExtractFieldValue(content, "HeaderSemelBursa")
            data.CompanyAddress = ExtractCompanyAddress(content)
            data.CompanyPhone = ExtractFieldValue(content, "HeaderTelephone1")
            data.CompanyFax = ExtractFieldValue(content, "HeaderFax1")
            data.CompanyEmail = ExtractFieldValue(content, "HeaderDoarElectroniMedaveach")
            data.CompanyWebsite = ExtractFieldValue(content, "CompanyUrl")
            data.PreviousEntityNames = ExtractFieldValue(content, "ShemYeshutKodem")

            ' Reporter information
            data.ReporterName = ExtractFieldValue(content, "FooterShemMedaveach")
            data.ReporterPosition = ExtractFieldValue(content, "TafkidBaTaagid")
            data.ReporterCompany = ExtractFieldValue(content, "FooterShemHevra")
            data.ReporterAddress = ExtractReporterAddress(content)
            data.ReporterPhone = ExtractFieldValue(content, "Telephone")
            data.ReporterEmail = ExtractFieldValue(content, "FooterDoarElectroniMedaveach")

            ' Extract payment schedule
            data.MaturityDates = ExtractMaturityDates(content, data.SecurityNumber, data.HeaderProofValue, data.IssueDate)

            ' Extract financial covenants
            data.FinancialCovenants = ExtractFinancialCovenants(content, data.SecurityNumber, data.HeaderProofValue, data.IssueDate)

            ' Extract authorized signatories
            data.AuthorizedSignatories = ExtractAuthorizedSignatories(content, data.SecurityNumber, data.HeaderProofValue, data.IssueDate)

            ' Additional metadata
            data.SourceFile = Path.GetFileName(filePath)
            data.ProcessDate = DateTime.Now

        Catch ex As Exception
            Throw New Exception($"Error extracting data: {ex.Message}")
        End Try

        Return data
    End Function

    'Private Function ExtractFieldValue(content As String, fieldAlias As String) As String
    '    Try
    '        ' Try multiple patterns to find the field value
    '        Dim patterns As String() = {
    '            $"FieldAlias=""{fieldAlias}""[^>]*>([^<]*)<",
    '            $"id=[^>]*FieldAlias=""{fieldAlias}""[^>]*>([^<]*)<",
    '            $"<SPAN[^>]*FieldAlias=""{fieldAlias}""[^>]*>([^<]*)</SPAN>",
    '            $"<TEXTAREA[^>]*FieldAlias=""{fieldAlias}""[^>]*>([^<]*)</TEXTAREA>"
    '        }

    '        For Each pattern In patterns
    '            Dim match As Match = Regex.Match(content, pattern, RegexOptions.Singleline)
    '            If match.Success AndAlso Not String.IsNullOrWhiteSpace(match.Groups(1).Value) Then
    '                Return match.Groups(1).Value.Trim()
    '            End If
    '        Next

    '    Catch ex As Exception
    '        ' Return empty string if extraction fails
    '    End Try

    '    Return String.Empty
    'End Function
    '======================================


    ' הפונקציה המתוקנת
    Private Function ExtractFieldValue(content As String, fieldAlias As String) As String
        Try
            ' דפוס 1: SPAN עם fieldalias
            Dim pattern1 As String = "<SPAN[^>]*fieldalias=""" + fieldAlias + """[^>]*>([^<]*)</SPAN>"
            Dim match1 As Match = Regex.Match(content, pattern1, RegexOptions.IgnoreCase Or RegexOptions.Singleline)
            If match1.Success AndAlso match1.Groups.Count > 1 Then
                Dim val As String = match1.Groups(1).Value.Trim()
                If val <> "" Then Return val
            End If

            ' דפוס 2: TEXTAREA עם fieldalias
            Dim pattern2 As String = "<TEXTAREA[^>]*fieldalias=""" + fieldAlias + """[^>]*>([^<]*)</TEXTAREA>"
            Dim match2 As Match = Regex.Match(content, pattern2, RegexOptions.IgnoreCase Or RegexOptions.Singleline)
            If match2.Success AndAlso match2.Groups.Count > 1 Then
                Dim val As String = match2.Groups(1).Value.Trim()
                If val <> "" Then Return val
            End If

            ' דפוס 3: כל תג עם fieldalias
            Dim pattern3 As String = "fieldalias=""" + fieldAlias + """[^>]*>([^<]*)<"
            Dim match3 As Match = Regex.Match(content, pattern3, RegexOptions.IgnoreCase Or RegexOptions.Singleline)
            If match3.Success AndAlso match3.Groups.Count > 1 Then
                Dim val As String = match3.Groups(1).Value.Trim()
                If val <> "" Then Return val
            End If

            ' דפוס 4: A tag עם href (קובץ מצורף)
            Dim pattern4 As String = "<A[^>]*fieldalias=""" + fieldAlias + """[^>]*href=""([^""]*)"""
            Dim match4 As Match = Regex.Match(content, pattern4, RegexOptions.IgnoreCase Or RegexOptions.Singleline)
            If match4.Success AndAlso match4.Groups.Count > 1 Then
                Dim filePath As String = match4.Groups(1).Value.Trim()
                If filePath <> "" Then
                    ' נסה לחלץ שם קובץ
                    If filePath.Contains("\") Then
                        Return filePath.Substring(filePath.LastIndexOf("\") + 1)
                    ElseIf filePath.Contains("/") Then
                        Return filePath.Substring(filePath.LastIndexOf("/") + 1)
                    Else
                        Return filePath
                    End If
                End If
            End If

        Catch ex As Exception
            ' אם יש שגיאה, החזר ריק
        End Try

        Return String.Empty
    End Function


    '========================================
    Private Function CheckFieldChecked(content As String, fieldAlias As String) As Boolean
        Try
            Dim pattern As String = $"FieldAlias=""{fieldAlias}""[^>]*CHECKED"
            Return Regex.IsMatch(content, pattern, RegexOptions.IgnoreCase)
        Catch
            Return False
        End Try
    End Function

    Private Function ExtractSendDate(content As String) As String
        Try
            ' Extract date from format: 06/11/2025
            Dim pattern As String = "שודר במגנא:.*?(\d{2}/\d{2}/\d{4})"
            Dim match As Match = Regex.Match(content, pattern, RegexOptions.Singleline)
            If match.Success Then
                Return match.Groups(1).Value
            End If
        Catch
        End Try
        Return String.Empty
    End Function

    Private Function ExtractProofValueFromFilename(filePath As String) As String
        Try
            ' Extract from filename pattern: File2025-01-084594.htm -> 2025-01-084594
            Dim fileName As String = Path.GetFileNameWithoutExtension(filePath)

            ' Try pattern: File{ProofValue}
            Dim pattern As String = "File(\d{4}-\d{2}-\d{6})"
            Dim match As Match = Regex.Match(fileName, pattern)
            If match.Success Then
                Return match.Groups(1).Value
            End If

            ' Try pattern: just the proof value format anywhere in filename
            pattern = "(\d{4}-\d{2}-\d{6})"
            match = Regex.Match(fileName, pattern)
            If match.Success Then
                Return match.Groups(1).Value
            End If

            AddLog($"  Warning: Could not extract HeaderProofValue from filename: {fileName}")
        Catch ex As Exception
            AddLog($"  Warning: Error extracting HeaderProofValue from filename: {ex.Message}")
        End Try
        Return String.Empty
    End Function

    Private Function ExtractCompanyAddress(content As String) As String
        Try
            Dim street As String = ExtractFieldValue(content, "HeaderRehov")
            Dim number As String = ExtractFieldValue(content, "HeaderMisparBait")
            Dim city As String = ExtractFieldValue(content, "HeaderYeshuv")
            Dim zip As String = ExtractFieldValue(content, "HeaderMikud")

            Return $"{street} {number}, {city} {zip}".Trim()
        Catch
            Return String.Empty
        End Try
    End Function

    Private Function ExtractReporterAddress(content As String) As String
        Try
            Dim street As String = ExtractFieldValue(content, "Street")
            Dim number As String = ExtractFieldValue(content, "StreetNumber")
            Dim city As String = ExtractFieldValue(content, "City")
            Dim zip As String = ExtractFieldValue(content, "ZipCode")

            Return $"{street} {number}, {city} {zip}".Trim()
        Catch
            Return String.Empty
        End Try
    End Function

    Private Function ParseDate(dateStr As String) As Date?
        Try
            If String.IsNullOrWhiteSpace(dateStr) Then Return Nothing

            ' Try DD/MM/YYYY format
            Dim parts As String() = dateStr.Split("/"c)
            If parts.Length = 3 Then
                Dim day As Integer = Integer.Parse(parts(0))
                Dim month As Integer = Integer.Parse(parts(1))
                Dim year As Integer = Integer.Parse(parts(2))
                Return New Date(year, month, day)
            End If
        Catch
        End Try
        Return Nothing
    End Function

    'Private Function ExtractMaturityDates(content As String, secNum As String, proofVal As String, issueDate As Date?) As List(Of MaturityDate)
    '    Dim dates As New List(Of MaturityDate)()

    '    Try
    '        Dim pattern As String = "<tbody[^>]*name=""MaturityDatesTable""[^>]*>(.*?)</tbody>"
    '        Dim tableMatch As Match = Regex.Match(content, pattern, RegexOptions.Singleline)

    '        If tableMatch.Success Then
    '            Dim tableContent As String = tableMatch.Groups(1).Value
    '            Dim rowPattern As String = "<tr[^>]*valign=""top"">(.*?)</tr>"
    '            Dim rows As MatchCollection = Regex.Matches(tableContent, rowPattern, RegexOptions.Singleline)

    '            Dim rowNum As Integer = 1
    '            For Each row As Match In rows
    '                Dim item As New MaturityDate()
    '                item.SecurityNumber = secNum
    '                item.HeaderProofValue = proofVal
    '                item.IssueDate = issueDate
    '                item.RowNumber = rowNum

    '                Extract payment date
    '                Dim datePattern As String = "FieldAlias=""DateOfPayment""[^>]*>([^<]*)<"
    '                Dim dateMatch As Match = Regex.Match(row.Groups(1).Value, datePattern)
    '                If dateMatch.Success Then
    '                    item.PaymentDate = ParseDate(dateMatch.Groups(1).Value.Trim())
    '                End If

    '                Extract principal percent
    '                Dim principalPattern As String = "FieldAlias=""Principal""[^>]*>([^<]*)<"
    '                Dim principalMatch As Match = Regex.Match(row.Groups(1).Value, principalPattern)
    '                If principalMatch.Success Then
    '                    item.PrincipalPercent = ParseDecimal(principalMatch.Groups(1).Value.Trim())
    '                End If

    '                Extract interest percent
    '                Dim interestPattern As String = "FieldAlias=""Rate""[^>]*>([^<]*)<"
    '                Dim interestMatch As Match = Regex.Match(row.Groups(1).Value, interestPattern)
    '                If interestMatch.Success Then
    '                    item.InterestPercent = ParseDecimal(interestMatch.Groups(1).Value.Trim())
    '                End If

    '                dates.Add(item)
    '                rowNum += 1
    '            Next
    '        End If

    '    Catch ex As Exception
    '        AddLog($"  Warning: Error extracting maturity dates: {ex.Message}")
    '    End Try

    '    Return dates
    'End Function
    '===================================================================================


    Private Function ExtractMaturityDates(content As String, secNum As String, proofVal As String, issueDate As Date?) As List(Of MaturityDate)
        Dim dates As New List(Of MaturityDate)()

        Try
            ' חפש את הטבלה
            Dim pattern As String = "<tbody[^>]*name=""MaturityDatesTable""[^>]*>(.*?)</tbody>"
            Dim tableMatch As Match = Regex.Match(content, pattern, RegexOptions.Singleline Or RegexOptions.IgnoreCase)

            If tableMatch.Success Then
                Dim tableContent As String = tableMatch.Groups(1).Value
                Dim rowPattern As String = "<tr[^>]*valign=""top"">(.*?)</tr>"
                Dim rows As MatchCollection = Regex.Matches(tableContent, rowPattern, RegexOptions.Singleline Or RegexOptions.IgnoreCase)

                Dim rowNum As Integer = 1

                For Each row As Match In rows
                    Dim item As New MaturityDate()
                    item.SecurityNumber = secNum
                    item.HeaderProofValue = proofVal
                    item.IssueDate = issueDate
                    item.RowNumber = rowNum

                    Dim rowContent As String = row.Groups(1).Value

                    ' Extract payment date
                    Dim datePattern As String = "fieldalias=""DateOfPayment""[^>]*>([^<]*)<"
                    Dim dateMatch As Match = Regex.Match(rowContent, datePattern, RegexOptions.IgnoreCase)
                    If dateMatch.Success Then
                        Dim dateValue As String = dateMatch.Groups(1).Value.Trim()
                        If dateValue <> "" AndAlso dateValue <> "_________" Then
                            item.PaymentDate = ParseDateValue(dateValue)
                        End If
                    End If

                    ' Extract principal
                    Dim principalPattern As String = "fieldalias=""Principal""[^>]*>([^<]*)<"
                    Dim principalMatch As Match = Regex.Match(rowContent, principalPattern, RegexOptions.IgnoreCase)
                    If principalMatch.Success Then
                        Dim principalValue As String = principalMatch.Groups(1).Value.Trim()
                        If principalValue <> "" AndAlso principalValue <> "_________" Then
                            item.PrincipalPercent = ParseDecimalValue(principalValue)
                        End If
                    End If

                    ' Extract rate
                    Dim ratePattern As String = "fieldalias=""Rate""[^>]*>([^<]*)<"
                    Dim rateMatch As Match = Regex.Match(rowContent, ratePattern, RegexOptions.IgnoreCase)
                    If rateMatch.Success Then
                        Dim rateValue As String = rateMatch.Groups(1).Value.Trim()
                        If rateValue <> "" AndAlso rateValue <> "_________" Then
                            item.InterestPercent = ParseDecimalValue(rateValue)
                        End If
                    End If

                    dates.Add(item)
                    rowNum = rowNum + 1
                Next
            End If

        Catch ex As Exception
            ' Log error
            Debug.WriteLine("Error extracting maturity dates: " & ex.Message)
        End Try

        Return dates
    End Function

    Private Function ParseDateValue(dateStr As String) As Date?
        Try
            If String.IsNullOrWhiteSpace(dateStr) Then
                Return Nothing
            End If

            Dim parsedDate As Date

            ' נסה dd/MM/yyyy
            If Date.TryParseExact(dateStr, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, parsedDate) Then
                Return parsedDate
            End If

            ' נסה פורמט כללי
            If Date.TryParse(dateStr, parsedDate) Then
                Return parsedDate
            End If

        Catch ex As Exception
            ' Return Nothing
        End Try

        Return Nothing
    End Function

    Private Function ParseDecimalValue(value As String) As Decimal?
        Try
            If String.IsNullOrWhiteSpace(value) Then
                Return Nothing
            End If

            Dim result As Decimal

            If Decimal.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, result) Then
                Return result
            End If

        Catch ex As Exception
            ' Return Nothing
        End Try

        Return Nothing
    End Function
    '================================================================================

    Private Function ExtractFinancialCovenants(content As String, secNum As String, proofVal As String, issueDate As Date?) As List(Of FinancialCovenant)
        Dim covenants As New List(Of FinancialCovenant)()

        Try
            Dim pattern As String = "<tbody[^>]*name=""CriteriasTable""[^>]*>(.*?)</tbody>"
            Dim tableMatch As Match = Regex.Match(content, pattern, RegexOptions.Singleline)

            If tableMatch.Success Then
                Dim tableContent As String = tableMatch.Groups(1).Value
                Dim rowPattern As String = "<tr[^>]*valign=""top"">(.*?)</tr>"
                Dim rows As MatchCollection = Regex.Matches(tableContent, rowPattern, RegexOptions.Singleline)

                Dim rowNum As Integer = 1
                For Each row As Match In rows
                    Dim covenant As New FinancialCovenant()
                    covenant.SecurityNumber = secNum
                    covenant.HeaderProofValue = proofVal
                    covenant.IssueDate = issueDate
                    covenant.RowNumber = rowNum

                    ' Extract covenant type
                    Dim typePattern As String = "FieldAlias=""Covenant""[^>]*>([^<]*)<"
                    Dim typeMatch As Match = Regex.Match(row.Groups(1).Value, typePattern)
                    If typeMatch.Success Then
                        covenant.CovenantType = typeMatch.Groups(1).Value.Trim()
                    End If

                    ' Extract covenant other description
                    Dim otherPattern As String = "FieldAlias=""CovenantOther""[^>]*>([^<]*)</TEXTAREA>"
                    Dim otherMatch As Match = Regex.Match(row.Groups(1).Value, otherPattern, RegexOptions.Singleline)
                    If otherMatch.Success Then
                        covenant.CovenantOtherDescription = otherMatch.Groups(1).Value.Trim()
                    End If

                    ' Extract covenant details
                    Dim detailsPattern As String = "FieldAlias=""CovenantDescription""[^>]*>([^<]*)</TEXTAREA>"
                    Dim detailsMatch As Match = Regex.Match(row.Groups(1).Value, detailsPattern, RegexOptions.Singleline)
                    If detailsMatch.Success Then
                        covenant.CovenantDetails = detailsMatch.Groups(1).Value.Trim()
                    End If

                    covenants.Add(covenant)
                    rowNum += 1
                Next
            End If

        Catch ex As Exception
            AddLog($"  Warning: Error extracting financial covenants: {ex.Message}")
        End Try

        Return covenants
    End Function

    Private Function ExtractAuthorizedSignatories(content As String, secNum As String, proofVal As String, issueDate As Date?) As List(Of AuthorizedSignatory)
        Dim signatories As New List(Of AuthorizedSignatory)()

        Try
            Dim pattern As String = "<tbody[^>]*name=""TableSignature""[^>]*>(.*?)</tbody>"
            Dim tableMatch As Match = Regex.Match(content, pattern, RegexOptions.Singleline)

            If tableMatch.Success Then
                Dim tableContent As String = tableMatch.Groups(1).Value
                Dim rowPattern As String = "<tr[^>]*valign=""top"">(.*?)</tr>"
                Dim rows As MatchCollection = Regex.Matches(tableContent, rowPattern, RegexOptions.Singleline)

                Dim rowNum As Integer = 1
                For Each row As Match In rows
                    Dim signatory As New AuthorizedSignatory()
                    signatory.SecurityNumber = secNum
                    signatory.HeaderProofValue = proofVal
                    signatory.IssueDate = issueDate
                    signatory.RowNumber = rowNum

                    ' Extract signer name
                    Dim namePattern As String = "FieldAlias=""SignerName""[^>]*>([^<]*)</TEXTAREA>"
                    Dim nameMatch As Match = Regex.Match(row.Groups(1).Value, namePattern, RegexOptions.Singleline)
                    If nameMatch.Success Then
                        signatory.SignerName = nameMatch.Groups(1).Value.Trim()
                    End If

                    ' Extract signer role
                    Dim rolePattern As String = "FieldAlias=""SignerRole""[^>]*>([^<]*)<"
                    Dim roleMatch As Match = Regex.Match(row.Groups(1).Value, rolePattern)
                    If roleMatch.Success Then
                        signatory.SignerRole = roleMatch.Groups(1).Value.Trim()
                    End If

                    ' Extract custom role text if exists
                    Dim roleTextPattern As String = "FieldAlias=""SignerRoleText""[^>]*>([^<]*)</TEXTAREA>"
                    Dim roleTextMatch As Match = Regex.Match(row.Groups(1).Value, roleTextPattern, RegexOptions.Singleline)
                    If roleTextMatch.Success AndAlso Not roleTextMatch.Groups(1).Value.Contains("_________") Then
                        signatory.SignerRoleText = roleTextMatch.Groups(1).Value.Trim()
                    End If

                    signatories.Add(signatory)
                    rowNum += 1
                Next
            End If

        Catch ex As Exception
            AddLog($"  Warning: Error extracting signatories: {ex.Message}")
        End Try

        Return signatories
    End Function

    Private Function ParseDecimal(value As String) As Decimal?
        Try
            If String.IsNullOrWhiteSpace(value) Then Return Nothing
            Return Decimal.Parse(value.Replace(",", "."), Globalization.CultureInfo.InvariantCulture)
        Catch
            Return Nothing
        End Try
    End Function

    Private Sub InsertTAV128Data(data As TAV128Data)
        Try
            ' Validate required fields
            If String.IsNullOrEmpty(data.SecurityNumber) Then
                Throw New Exception("SecurityNumber is required but is empty")
            End If

            If String.IsNullOrEmpty(data.HeaderProofValue) Then
                Throw New Exception("HeaderProofValue is required but is empty")
            End If

            If Not data.IssueDate.HasValue Then
                Throw New Exception("IssueDate is required but is empty")
            End If

            Using trans As SqlTransaction = conn.BeginTransaction()
                Try
                    ' Insert header record
                    Dim cmdHeader As New SqlCommand("
                        INSERT INTO TAV128_TrustDeedHeaders (
                            SecurityNumber, HeaderProofValue, IssueDate, EntityNameHebrew, EntityNameEnglish,
                            RegistryNumber, EntityID, SendDate, SendTime, FormNumber, IsPublic,
                            IsNewTrustDeed, IsChangeTrustDeed, TrustDeedFilePath, OfferingReportReference,
                            SeriesName, ChangeDescription, IsChangeInCourt, TrusteeName, FreeTextN,
                            PreviousReferences, CompanyShortName, CompanyAddress, CompanyPhone, CompanyFax,
                            CompanyEmail, CompanyWebsite, PreviousEntityNames, ReporterName, ReporterPosition,
                            ReporterCompany, ReporterAddress, ReporterPhone, ReporterEmail, CreatedDate
                        ) VALUES (
                            @SecurityNumber, @HeaderProofValue, @IssueDate, @EntityNameHebrew, @EntityNameEnglish,
                            @RegistryNumber, @EntityID, @SendDate, @SendTime, @FormNumber, @IsPublic,
                            @IsNewTrustDeed, @IsChangeTrustDeed, @TrustDeedFilePath, @OfferingReportReference,
                            @SeriesName, @ChangeDescription, @IsChangeInCourt, @TrusteeName, @FreeTextN,
                            @PreviousReferences, @CompanyShortName, @CompanyAddress, @CompanyPhone, @CompanyFax,
                            @CompanyEmail, @CompanyWebsite, @PreviousEntityNames, @ReporterName, @ReporterPosition,
                            @ReporterCompany, @ReporterAddress, @ReporterPhone, @ReporterEmail, @CreatedDate
                        )", conn, trans)

                    cmdHeader.Parameters.AddWithValue("@SecurityNumber", If(String.IsNullOrEmpty(data.SecurityNumber), DBNull.Value, CObj(data.SecurityNumber)))
                    cmdHeader.Parameters.AddWithValue("@HeaderProofValue", If(String.IsNullOrEmpty(data.HeaderProofValue), DBNull.Value, CObj(data.HeaderProofValue)))
                    cmdHeader.Parameters.AddWithValue("@IssueDate", If(data.IssueDate.HasValue, CObj(data.IssueDate.Value), DBNull.Value))
                    cmdHeader.Parameters.AddWithValue("@EntityNameHebrew", If(String.IsNullOrEmpty(data.EntityNameHebrew), DBNull.Value, CObj(data.EntityNameHebrew)))
                    cmdHeader.Parameters.AddWithValue("@EntityNameEnglish", If(String.IsNullOrEmpty(data.EntityNameEnglish), DBNull.Value, CObj(data.EntityNameEnglish)))
                    cmdHeader.Parameters.AddWithValue("@RegistryNumber", If(String.IsNullOrEmpty(data.RegistryNumber), DBNull.Value, CObj(data.RegistryNumber)))
                    cmdHeader.Parameters.AddWithValue("@EntityID", If(String.IsNullOrEmpty(data.EntityID), DBNull.Value, CObj(data.EntityID)))
                    cmdHeader.Parameters.AddWithValue("@SendDate", If(data.SendDate.HasValue, CObj(data.SendDate.Value), DBNull.Value))
                    cmdHeader.Parameters.AddWithValue("@SendTime", If(String.IsNullOrEmpty(data.SendTime), DBNull.Value, CObj(data.SendTime)))
                    cmdHeader.Parameters.AddWithValue("@FormNumber", If(String.IsNullOrEmpty(data.FormNumber), DBNull.Value, CObj(data.FormNumber)))
                    cmdHeader.Parameters.AddWithValue("@IsPublic", data.IsPublic)
                    cmdHeader.Parameters.AddWithValue("@IsNewTrustDeed", data.IsNewTrustDeed)
                    cmdHeader.Parameters.AddWithValue("@IsChangeTrustDeed", data.IsChangeTrustDeed)
                    cmdHeader.Parameters.AddWithValue("@TrustDeedFilePath", If(String.IsNullOrEmpty(data.TrustDeedFilePath), DBNull.Value, CObj(data.TrustDeedFilePath)))
                    cmdHeader.Parameters.AddWithValue("@OfferingReportReference", If(String.IsNullOrEmpty(data.OfferingReportReference), DBNull.Value, CObj(data.OfferingReportReference)))
                    cmdHeader.Parameters.AddWithValue("@SeriesName", If(String.IsNullOrEmpty(data.SeriesName), DBNull.Value, CObj(data.SeriesName)))
                    cmdHeader.Parameters.AddWithValue("@ChangeDescription", If(String.IsNullOrEmpty(data.ChangeDescription), DBNull.Value, CObj(data.ChangeDescription)))
                    cmdHeader.Parameters.AddWithValue("@IsChangeInCourt", If(String.IsNullOrEmpty(data.IsChangeInCourt), DBNull.Value, CObj(data.IsChangeInCourt)))
                    cmdHeader.Parameters.AddWithValue("@TrusteeName", If(String.IsNullOrEmpty(data.TrusteeName), DBNull.Value, CObj(data.TrusteeName)))
                    cmdHeader.Parameters.AddWithValue("@FreeTextN", If(String.IsNullOrEmpty(data.FreeTextN), DBNull.Value, CObj(data.FreeTextN)))
                    cmdHeader.Parameters.AddWithValue("@PreviousReferences", DBNull.Value)
                    cmdHeader.Parameters.AddWithValue("@CompanyShortName", If(String.IsNullOrEmpty(data.CompanyShortName), DBNull.Value, CObj(data.CompanyShortName)))
                    cmdHeader.Parameters.AddWithValue("@CompanyAddress", If(String.IsNullOrEmpty(data.CompanyAddress), DBNull.Value, CObj(data.CompanyAddress)))
                    cmdHeader.Parameters.AddWithValue("@CompanyPhone", If(String.IsNullOrEmpty(data.CompanyPhone), DBNull.Value, CObj(data.CompanyPhone)))
                    cmdHeader.Parameters.AddWithValue("@CompanyFax", If(String.IsNullOrEmpty(data.CompanyFax), DBNull.Value, CObj(data.CompanyFax)))
                    cmdHeader.Parameters.AddWithValue("@CompanyEmail", If(String.IsNullOrEmpty(data.CompanyEmail), DBNull.Value, CObj(data.CompanyEmail)))
                    cmdHeader.Parameters.AddWithValue("@CompanyWebsite", If(String.IsNullOrEmpty(data.CompanyWebsite), DBNull.Value, CObj(data.CompanyWebsite)))
                    cmdHeader.Parameters.AddWithValue("@PreviousEntityNames", If(String.IsNullOrEmpty(data.PreviousEntityNames), DBNull.Value, CObj(data.PreviousEntityNames)))
                    cmdHeader.Parameters.AddWithValue("@ReporterName", If(String.IsNullOrEmpty(data.ReporterName), DBNull.Value, CObj(data.ReporterName)))
                    cmdHeader.Parameters.AddWithValue("@ReporterPosition", If(String.IsNullOrEmpty(data.ReporterPosition), DBNull.Value, CObj(data.ReporterPosition)))
                    cmdHeader.Parameters.AddWithValue("@ReporterCompany", If(String.IsNullOrEmpty(data.ReporterCompany), DBNull.Value, CObj(data.ReporterCompany)))
                    cmdHeader.Parameters.AddWithValue("@ReporterAddress", If(String.IsNullOrEmpty(data.ReporterAddress), DBNull.Value, CObj(data.ReporterAddress)))
                    cmdHeader.Parameters.AddWithValue("@ReporterPhone", If(String.IsNullOrEmpty(data.ReporterPhone), DBNull.Value, CObj(data.ReporterPhone)))
                    cmdHeader.Parameters.AddWithValue("@ReporterEmail", If(String.IsNullOrEmpty(data.ReporterEmail), DBNull.Value, CObj(data.ReporterEmail)))
                    cmdHeader.Parameters.AddWithValue("@CreatedDate", DateTime.Now)

                    cmdHeader.ExecuteNonQuery()
                    AddLog($"  → Inserted header: {data.SecurityNumber} - {data.SeriesName}")

                    ' Insert maturity dates
                    For Each maturity As MaturityDate In data.MaturityDates
                        Dim cmdMaturity As New SqlCommand("
                            INSERT INTO TAV128_MaturityDates (
                                SecurityNumber, HeaderProofValue, IssueDate, RowNumber,
                                PaymentDate, PrincipalPercent, InterestPercent, CreatedDate
                            ) VALUES (
                                @SecurityNumber, @HeaderProofValue, @IssueDate, @RowNumber,
                                @PaymentDate, @PrincipalPercent, @InterestPercent, @CreatedDate
                            )", conn, trans)

                        cmdMaturity.Parameters.AddWithValue("@SecurityNumber", If(String.IsNullOrEmpty(maturity.SecurityNumber), DBNull.Value, CObj(maturity.SecurityNumber)))
                        cmdMaturity.Parameters.AddWithValue("@HeaderProofValue", If(String.IsNullOrEmpty(maturity.HeaderProofValue), DBNull.Value, CObj(maturity.HeaderProofValue)))
                        cmdMaturity.Parameters.AddWithValue("@IssueDate", If(maturity.IssueDate.HasValue, CObj(maturity.IssueDate.Value), DBNull.Value))
                        cmdMaturity.Parameters.AddWithValue("@RowNumber", maturity.RowNumber)
                        cmdMaturity.Parameters.AddWithValue("@PaymentDate", If(maturity.PaymentDate.HasValue, CObj(maturity.PaymentDate.Value), DBNull.Value))
                        cmdMaturity.Parameters.AddWithValue("@PrincipalPercent", If(maturity.PrincipalPercent.HasValue, CObj(maturity.PrincipalPercent.Value), DBNull.Value))
                        cmdMaturity.Parameters.AddWithValue("@InterestPercent", If(maturity.InterestPercent.HasValue, CObj(maturity.InterestPercent.Value), DBNull.Value))
                        cmdMaturity.Parameters.AddWithValue("@CreatedDate", DateTime.Now)
                        cmdMaturity.ExecuteNonQuery()
                    Next
                    AddLog($"  → Inserted {data.MaturityDates.Count} maturity dates")

                    ' Insert financial covenants
                    For Each covenant As FinancialCovenant In data.FinancialCovenants
                        Dim cmdCovenant As New SqlCommand("
                            INSERT INTO TAV128_FinancialCovenants (
                                SecurityNumber, HeaderProofValue, IssueDate, RowNumber,
                                CovenantType, CovenantOtherDescription, CovenantDetails, CreatedDate
                            ) VALUES (
                                @SecurityNumber, @HeaderProofValue, @IssueDate, @RowNumber,
                                @CovenantType, @CovenantOtherDescription, @CovenantDetails, @CreatedDate
                            )", conn, trans)

                        cmdCovenant.Parameters.AddWithValue("@SecurityNumber", If(String.IsNullOrEmpty(covenant.SecurityNumber), DBNull.Value, CObj(covenant.SecurityNumber)))
                        cmdCovenant.Parameters.AddWithValue("@HeaderProofValue", If(String.IsNullOrEmpty(covenant.HeaderProofValue), DBNull.Value, CObj(covenant.HeaderProofValue)))
                        cmdCovenant.Parameters.AddWithValue("@IssueDate", If(covenant.IssueDate.HasValue, CObj(covenant.IssueDate.Value), DBNull.Value))
                        cmdCovenant.Parameters.AddWithValue("@RowNumber", covenant.RowNumber)
                        cmdCovenant.Parameters.AddWithValue("@CovenantType", If(String.IsNullOrEmpty(covenant.CovenantType), DBNull.Value, CObj(covenant.CovenantType)))
                        cmdCovenant.Parameters.AddWithValue("@CovenantOtherDescription", If(String.IsNullOrEmpty(covenant.CovenantOtherDescription), DBNull.Value, CObj(covenant.CovenantOtherDescription)))
                        cmdCovenant.Parameters.AddWithValue("@CovenantDetails", If(String.IsNullOrEmpty(covenant.CovenantDetails), DBNull.Value, CObj(covenant.CovenantDetails)))
                        cmdCovenant.Parameters.AddWithValue("@CreatedDate", DateTime.Now)
                        cmdCovenant.ExecuteNonQuery()
                    Next
                    AddLog($"  → Inserted {data.FinancialCovenants.Count} financial covenants")

                    ' Insert authorized signatories
                    For Each signatory As AuthorizedSignatory In data.AuthorizedSignatories
                        Dim cmdSignatory As New SqlCommand("
                            INSERT INTO TAV128_AuthorizedSignatories (
                                SecurityNumber, HeaderProofValue, IssueDate, RowNumber,
                                SignerName, SignerRole, SignerRoleText, CreatedDate
                            ) VALUES (
                                @SecurityNumber, @HeaderProofValue, @IssueDate, @RowNumber,
                                @SignerName, @SignerRole, @SignerRoleText, @CreatedDate
                            )", conn, trans)

                        cmdSignatory.Parameters.AddWithValue("@SecurityNumber", If(String.IsNullOrEmpty(signatory.SecurityNumber), DBNull.Value, CObj(signatory.SecurityNumber)))
                        cmdSignatory.Parameters.AddWithValue("@HeaderProofValue", If(String.IsNullOrEmpty(signatory.HeaderProofValue), DBNull.Value, CObj(signatory.HeaderProofValue)))
                        cmdSignatory.Parameters.AddWithValue("@IssueDate", If(signatory.IssueDate.HasValue, CObj(signatory.IssueDate.Value), DBNull.Value))
                        cmdSignatory.Parameters.AddWithValue("@RowNumber", signatory.RowNumber)
                        cmdSignatory.Parameters.AddWithValue("@SignerName", If(String.IsNullOrEmpty(signatory.SignerName), DBNull.Value, CObj(signatory.SignerName)))
                        cmdSignatory.Parameters.AddWithValue("@SignerRole", If(String.IsNullOrEmpty(signatory.SignerRole), DBNull.Value, CObj(signatory.SignerRole)))
                        cmdSignatory.Parameters.AddWithValue("@SignerRoleText", If(String.IsNullOrEmpty(signatory.SignerRoleText), DBNull.Value, CObj(signatory.SignerRoleText)))
                        cmdSignatory.Parameters.AddWithValue("@CreatedDate", DateTime.Now)
                        cmdSignatory.ExecuteNonQuery()
                    Next
                    AddLog($"  → Inserted {data.AuthorizedSignatories.Count} authorized signatories")

                    trans.Commit()
                    '=================================================================================================================
                    ' Call stored procedure to update annual percentage
                    Try
                        AddLog($"  → Calling stored procedure: usp_Update_AnnualPercentage_Both_Tables")

                        Dim cmdSP As New SqlCommand("EXEC [dbSecurity].[dbo].[usp_Update_AnnualPercentage_Both_Tables] @SecurityNumber", conn)
                        cmdSP.Parameters.AddWithValue("@SecurityNumber", data.SecurityNumber)

                        Dim rowsAffected As Integer = cmdSP.ExecuteNonQuery()

                        AddLog($"  ✓ Stored procedure executed successfully - Rows affected: {rowsAffected}")
                        AddLog($"  ✓ Annual percentage updated for SecurityNumber: {data.SecurityNumber}")

                    Catch ex As Exception
                        AddLog($"  ⚠ Warning: Stored procedure failed: {ex.Message}")
                        ' Don't throw - let the main insert succeed even if SP fails
                    End Try

                    '=================================================================================================================

                Catch ex As Exception
                    trans.Rollback()
                    Throw New Exception($"Transaction failed: {ex.Message}")
                End Try
            End Using

        Catch ex As Exception
            Throw New Exception($"Database insert error: {ex.Message}")
        End Try
    End Sub

    Private Sub AddLog(message As String)
        logBuilder.AppendLine($"[{DateTime.Now:HH:mm:ss}] {message}")
        If txtLog IsNot Nothing Then
            txtLog.Text = logBuilder.ToString()
            txtLog.SelectionStart = txtLog.Text.Length
            txtLog.ScrollToCaret()
        End If
    End Sub

    Private Function FormatFileSize(bytes As Long) As String
        If bytes < 1024 Then Return $"{bytes} B"
        If bytes < 1048576 Then Return $"{bytes \ 1024} KB"
        Return $"{bytes \ 1048576} MB"
    End Function

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing Then
            If conn IsNot Nothing AndAlso conn.State = ConnectionState.Open Then
                conn.Close()
            End If
        End If
        MyBase.Dispose(disposing)
    End Sub
End Class

' Data classes matching existing database structure
Public Class TAV128Data
    ' Header fields
    Public Property SecurityNumber As String
    Public Property HeaderProofValue As String
    Public Property IssueDate As Date?
    Public Property EntityNameHebrew As String
    Public Property EntityNameEnglish As String
    Public Property RegistryNumber As String
    Public Property EntityID As String
    Public Property SendDate As Date?
    Public Property SendTime As String
    Public Property FormNumber As String
    Public Property IsPublic As Boolean
    Public Property IsNewTrustDeed As Boolean
    Public Property IsChangeTrustDeed As Boolean
    Public Property TrustDeedFilePath As String
    Public Property OfferingReportReference As String
    Public Property SeriesName As String
    Public Property ChangeDescription As String
    Public Property IsChangeInCourt As String
    Public Property TrusteeName As String
    Public Property FreeTextN As String
    Public Property CompanyShortName As String
    Public Property CompanyAddress As String
    Public Property CompanyPhone As String
    Public Property CompanyFax As String
    Public Property CompanyEmail As String
    Public Property CompanyWebsite As String
    Public Property PreviousEntityNames As String
    Public Property ReporterName As String
    Public Property ReporterPosition As String
    Public Property ReporterCompany As String
    Public Property ReporterAddress As String
    Public Property ReporterPhone As String
    Public Property ReporterEmail As String

    ' Related data
    Public Property MaturityDates As New List(Of MaturityDate)
    Public Property FinancialCovenants As New List(Of FinancialCovenant)
    Public Property AuthorizedSignatories As New List(Of AuthorizedSignatory)

    ' Metadata
    Public Property SourceFile As String
    Public Property ProcessDate As DateTime
End Class

Public Class MaturityDate
    Public Property SecurityNumber As String
    Public Property HeaderProofValue As String
    Public Property IssueDate As Date?
    Public Property RowNumber As Integer
    Public Property PaymentDate As Date?
    Public Property PrincipalPercent As Decimal?
    Public Property InterestPercent As Decimal?
End Class

Public Class FinancialCovenant
    Public Property SecurityNumber As String
    Public Property HeaderProofValue As String
    Public Property IssueDate As Date?
    Public Property RowNumber As Integer
    Public Property CovenantType As String
    Public Property CovenantOtherDescription As String
    Public Property CovenantDetails As String
End Class

Public Class AuthorizedSignatory
    Public Property SecurityNumber As String
    Public Property HeaderProofValue As String
    Public Property IssueDate As Date?
    Public Property RowNumber As Integer
    Public Property SignerName As String
    Public Property SignerRole As String
    Public Property SignerRoleText As String
End Class