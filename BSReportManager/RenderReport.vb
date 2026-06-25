Module RenderReport
    Public qta1 As New BSReportManager.BSReportsTableAdapters.QueriesTableAdapter

    Public Sub Main()
        ' hide console window
        Dim rmProcess As Process = Process.GetCurrentProcess()
        Dim hWind As Integer = rmProcess.MainWindowHandle

        Dim procid As Integer = 0
        My.User.InitializeWithWindowsUser()
        Dim s = My.User.Name
        Session.UserLogin = Mid(s, InStrRev(s, "\") + 1, 99)
        Session.UserComputer = Mid(s, 1, InStrRev(s, "\") - 1)

        Console.WriteLine("Started at " & Date.Now().ToShortTimeString)
        'Console.ReadKey()
        qta1.spProgressInsert(1, "Render", "Startup: version: " & My.Settings.ProgramVersion)
        qta1.spReportServerUpdate(Session.UserComputer, "Started", "")

        ' ensure environment variable is set up pointing to Barstock root in Dropbox ******************** BSDROPBOX
        Try
            Session.UserDropBox = My.Application.GetEnvironmentVariable("BSDROPBOX")
        Catch ex As Exception
            Console.WriteLine("'BSDROPBOX' environment variable not found - ABORTING")
            qta1.spProgressInsert(1, "Render", "'BSDROPBOX' environment variable not found - ABORTING")
            End
        End Try

        ' BSAPP - current application/database - default Barstock
        Try
            Session.UserApp = My.Application.GetEnvironmentVariable("BSAPP")
        Catch ex As Exception
            Session.UserApp = "Barstock"
        End Try

        ' ensure environment variable is set up pointing to Barstock transfers in Dropbox - poss derive from dropbox
        Try
            Session.UserTransfer = My.Application.GetEnvironmentVariable("BSTRANSFER")
        Catch ex As Exception
            Session.UserTransfer = Session.UserDropBox & "\Transfer\BS2014-"
        End Try

        Dim reportRoot As String = "/" & Session.UserApp & "/"
        qta1.spProgressInsert(1, "Render", "Report root " & reportRoot)
        Dim destPath As String = ""
        Dim reportName As String = ""
        Dim format As String = "PDF"
        Dim formatOutput As String = "." & format
        Dim msg As String = ""
        If format = "EXCEL" Then formatOutput = ".XLS"

        Dim qid As Integer = 0
        Dim copies As Integer = 0
        Dim printerName As String = ""
        Dim i As Integer = 0
        Dim lastqid As Integer = 0
        Dim printed As Integer = 0
        ' get environment variable for TEMP to use as startup pdf destination
        Dim temp As String = ""
        Try
            temp = My.Application.GetEnvironmentVariable("TEMP") & "\Header.pdf"
        Catch ex As Exception
            Console.WriteLine("'TEMP' environment variable not found - ABORTING")
            qta1.spProgressInsert(1, "Render", "'TEMP' environment variable not found - ABORTING")
            End
        End Try
        Dim fg As Integer = 0
        Dim eg As Integer = 0
        Dim fb As Integer = 0
        Dim eb As Integer = 0
        qta1.spReportQueueStartUp(temp)
        qta1.spReportQueueNext(i, qid, Session.PremisesId, reportName, copies, format, printerName, destPath, fg, eg, fb, eb)
        'msg = RunReport(Session.PremisesId, reportRoot, "Header", "PDF", ".pdf", destPath, 0)
        Console.WriteLine(qid.ToString & reportName)
        'Console.ReadKey()
        While qid > 0
            i = i + 1
            lastqid = qid
            qta1.spProgressInsert(Session.PremisesId, "Render", "Start " & qid.ToString & " Report " & reportName)
            qta1.spReportQueueUpdateState(qid, "Started", Now(), Nothing, "")
            msg = RunReport(Session.PremisesId, reportRoot, reportName, format, formatOutput, destPath, copies, fg, eg, fb, eb)
            If msg = "" Then
                printed = 0
                If copies > 0 Then                                      ' try to print
                    qta1.spProgressInsert(Session.PremisesId, "Render", "Start printing " & qid.ToString)
                    qta1.spReportQueueUpdateState(qid, "Printing", Now(), Nothing, "")
                    printed = PrintReport(destPath, printerName, copies)
                    If printed <> copies Then msg = "Print failure"
                    qta1.spProgressInsert(Session.PremisesId, "Render", "End printing " & qid.ToString & " " & msg)
                End If
                If printed = copies Then
                    qta1.spReportQueueUpdateState(qid, "Completed", Nothing, Now(), "")
                Else
                    qta1.spReportQueueUpdateState(qid, "Failed", Nothing, Now(), "Printed: " & printed.ToString & " Copies: " & copies.ToString)
                End If
            Else
                qta1.spReportQueueUpdateState(qid, "Failed", Nothing, Now(), msg)
            End If
            qta1.spReportQueueNext(i, qid, Session.PremisesId, reportName, copies, format, printerName, destPath, fg, eg, fb, eb)
            Console.WriteLine(qid.ToString & reportName)
            'Console.ReadKey()
            If qid = lastqid Then
                Console.WriteLine("Abort " & qid.ToString & reportName)
                qta1.spProgressInsert(Session.PremisesId, "Render", "Abort - stuck on " & qid.ToString & " Report " & reportName)
                'Console.ReadKey()
                End
            End If
        End While
        qta1.spProgressInsert(1, "Render", "Finish")
    End Sub

    Private Function PrintReport(pdfFileName As String, printer As String, copies As Integer) As Integer
        PrintReport = 0
        Dim copy As Integer = 0
        ' could check if printer available and reset to default if not
        ' start process call to AcroRd32 for each copy
        For copy = 1 To copies
            Dim proc As New Process()
            proc.StartInfo.WindowStyle = ProcessWindowStyle.Hidden
            proc.StartInfo.Verb = "print"
            proc.StartInfo.FileName = My.Settings.PDFreader
            proc.StartInfo.Arguments = String.Format("/p /h /t ""{0}"" ""{1}""", pdfFileName, printer)
            proc.StartInfo.UseShellExecute = False
            proc.StartInfo.CreateNoWindow = True
            proc.Start()
            proc.StartInfo.WindowStyle = ProcessWindowStyle.Hidden
            proc.WaitForExit(1000)
            If Not proc.HasExited Then proc.WaitForExit(10000)
            proc.EnableRaisingEvents = True
            proc.Close()
            KillAdobe("AcroRd32")
        Next
        PrintReport = copies
    End Function

    Private Function KillAdobe(name As String) As Boolean
        For Each clsProcess In Process.GetProcesses()
            If clsProcess.ProcessName.StartsWith(name) Then
                'MsgBox(clsProcess.Id.ToString & " " & clsProcess.ProcessName)
                clsProcess.Kill()
            End If
        Next
        Return True
    End Function

    Private Function RunReport(premid As Integer, reportRoot As String, reportName As String, format As String, formatOutput As String, destPath As String, copies As Integer, fg As Integer, eg As Integer, fb As Integer, eb As Integer) As String
        Dim rs As New BSReportManager.ReportExecutionService.ReportExecutionService()
        Dim result As Byte() = Nothing
        Dim historyID As String = Nothing
        Dim devInfo As String = "<DeviceInfo><Toolbar>False</Toolbar></DeviceInfo>"

        RunReport = ""
        Dim reportPath As String = reportRoot & reportName
        Dim destFile As String = destPath
        qta1.spReportServerUpdate(Session.UserComputer, "Report started", reportPath & "" & destFile)

        rs.Credentials = System.Net.CredentialCache.DefaultCredentials
        rs.Url = "http://localhost/reportserver_sqlexpress/ReportExecution2005.asmx"
        ' Prepare report parameter.
        Dim parameters(4) As ReportExecutionService.ParameterValue
        parameters(0) = New ReportExecutionService.ParameterValue()
        parameters(0).Name = "premid"
        parameters(0).Value = premid.ToString
        Dim i As Integer = 1
        If fg > 0 Or eg > 0 Then
            parameters(i) = New ReportExecutionService.ParameterValue()
            parameters(i).Name = "firstGroup"
            parameters(i).Value = fg.ToString
            i += 1
            parameters(i) = New ReportExecutionService.ParameterValue()
            parameters(i).Name = "endGroup"
            parameters(i).Value = eg.ToString
            i += 1
            qta1.spProgressInsert(premid, reportPath & " Groups: ", fg.ToString & " " & eg.ToString)
        End If
        If fb > 0 Or eb > 0 Then
            parameters(i) = New ReportExecutionService.ParameterValue()
            parameters(i).Name = "firstBar"
            parameters(i).Value = fb.ToString
            i += 1
            parameters(i) = New ReportExecutionService.ParameterValue()
            parameters(i).Name = "endBar"
            parameters(i).Value = eb.ToString
            i += 1
            qta1.spProgressInsert(premid, reportPath & " Bars: ", fb.ToString & " " & eb.ToString & " " & (i - 1).ToString & " " & parameters(i - 1).Name & " " & parameters(i - 1).Value)
        End If
 
        Dim credentials As ReportExecutionService.DataSourceCredentials() = Nothing
        Dim showHideToggle As String = Nothing
        Dim encoding As String = ""
        Dim mimeType As String = ""
        Dim warnings As ReportExecutionService.Warning() = Nothing
        Dim reportHistoryParameters As ReportExecutionService.ParameterValue() = Nothing
        Dim streamIDs As String() = Nothing

        Dim execInfo As New ReportExecutionService.ExecutionInfo
        Dim execHeader As New ReportExecutionService.ExecutionHeader()
        Dim SessionId As String
        Dim extension As String = ""

        Try
            rs.ExecutionHeaderValue = execHeader
            execInfo = rs.LoadReport(reportPath, historyID)
            rs.SetExecutionParameters(parameters, "en-gb")

            SessionId = rs.ExecutionHeaderValue.ExecutionID
            Console.WriteLine("SessionID: {0}", rs.ExecutionHeaderValue.ExecutionID)
            qta1.spProgressInsert(premid, "Render", "Report: " & reportPath & " SessionID: " & rs.ExecutionHeaderValue.ExecutionID.ToString & " to: " & destFile)
        Catch
            Console.WriteLine("LoadReport: " & reportPath & " failure ")
            qta1.spProgressInsert(premid, "Render", "LoadReport: " & reportPath & " failure ")
            RunReport = "Load failure: " & " "
            WriteErrorLog("Load failure", "", premid, reportPath, destFile, execInfo.ExecutionDateTime, fb, eb, fg, eg)
        End Try

        Try
            result = rs.Render(format, devInfo, extension, encoding, mimeType, warnings, streamIDs)

            execInfo = rs.GetExecutionInfo()

            Console.WriteLine("Execution date and time: {0}", execInfo.ExecutionDateTime)
            qta1.spProgressInsert(premid, "Render", "Report: " & reportPath & " Execution date and time: " & execInfo.ExecutionDateTime.ToString)

        Catch e As System.Web.Services.Protocols.SoapException
            Console.WriteLine(e.Detail.OuterXml)
            qta1.spProgressInsert(premid, "Render", "Report: " & reportPath & " " & e.Detail.OuterXml)
            RunReport &= "Render failure: " & e.Detail.OuterXml & " "
            WriteErrorLog("Render failure", e.Detail.OuterXml, premid, reportPath, destFile, execInfo.ExecutionDateTime, fb, eb, fg, eg)
        End Try

        ' Write the contents of the report to an MHTML file.
        Try
            Dim stream As New System.IO.FileStream(destFile, IO.FileMode.Create)
            'Console.WriteLine("File created.")
            qta1.spProgressInsert(premid, "Render", "Report: " & reportPath & " File created " & destFile)
            stream.Write(result, 0, result.Length)
            'Console.WriteLine("Result written to the file.")
            qta1.spProgressInsert(premid, "Render", "Report: " & reportPath & " Result written to the file " & destFile)
            stream.Close()
        Catch e As Exception
            Console.WriteLine(e.Message)
            qta1.spProgressInsert(premid, "Render", "Report: " & reportPath & " Write file fail " & destFile & " " & e.Message)
            RunReport &= "Write to file failure: " & e.Message
            WriteErrorLog("Write to file failure: ", e.Message, premid, reportPath, destFile, execInfo.ExecutionDateTime, fb, eb, fg, eg)
        End Try
        qta1.spReportServerUpdate(Session.UserComputer, "Report ended", reportPath & "" & destFile)
    End Function

    Private Function SetErrorPath(sUser As String) As String
        Dim s = Session.UserTransfer & sUser
        If Not My.Computer.FileSystem.DirectoryExists(s) Then My.Computer.FileSystem.CreateDirectory(s)
        ' add date
        s &= "\" & "ReportErrorLog-" & DateTime.Now.ToString("yyyyMMdd.hhmmss") & ".txt"
        SetErrorPath = s
    End Function

    Private Sub WriteErrorLog(reason As String, xml As String, premid As Integer, reportpath As String, destfile As String, ed As DateTime, fb As Integer, eb As Integer, fg As Integer, eg As Integer)
        Dim ErrorPath As String = SetErrorPath(Session.UserLogin)
        Dim ErrorLog = My.Computer.FileSystem.OpenTextFileWriter(ErrorPath, True)
        ErrorLog.WriteLine(reason)
        ErrorLog.WriteLine("Report variables:")     ' reportpath, sessionid, premid, parameters
        ErrorLog.WriteLine("Report path      : " & reportpath)
        'ErrorLog.WriteLine("SessionID        : " & rs.ExecutionHeaderValue.ExecutionID.ToString)
        ErrorLog.WriteLine("Premises         : " & premid.ToString)
        ErrorLog.WriteLine("Parameters       : " & " Bars: ", fb.ToString & " " & eb.ToString & " Groups: ", fg.ToString & " " & eg.ToString)
        ErrorLog.WriteLine("Destination      : " & destfile)
        ErrorLog.WriteLine("Execution time   : " & ed.ToString)
        ErrorLog.WriteLine(xml)
        ErrorLog.WriteLine("-------------------------------------------------------------------------------------------------------" & vbCrLf)
        ErrorLog.Close()
    End Sub
End Module

