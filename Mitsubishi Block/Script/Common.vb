Imports System.Console
Imports System.ConsoleColor
Imports System.IO
Imports System.IO.Directory
Imports System.Runtime.CompilerServices
Imports System.Threading.Thread
Imports System.Windows.Forms
Imports System.Windows.Forms.MessageBox
Imports System.Windows.Forms.MessageBoxButtons
Imports System.Windows.Forms.MessageBoxDefaultButton
Imports System.Windows.Forms.MessageBoxIcon

Friend Module Common
#Region "Helper"
    ''' <summary>
    ''' Update valid license.
    ''' </summary>
    Friend Sub UpdVldLic()
        My.Settings.Chk_Key = True
        My.Settings.Save()
    End Sub

    ''' <summary>
    ''' Carry the settings (the licence check) over from the previous version after an update.
    ''' </summary>
    Friend Sub UpgradeSettings()
        Try
            If My.Settings.UpgradeRequired Then
                My.Settings.Upgrade()
                My.Settings.UpgradeRequired = False
                My.Settings.Save()
            End If
        Catch ex As Exception
            ' unreadable old settings: start with the defaults
        End Try
    End Sub

    ''' <summary>
    ''' Fade in form.
    ''' </summary>
    <Extension()>
    Friend Sub FIFrm(frm As Form)
        While frm.Opacity < 1
            frm.Opacity += 0.05
            frm.Update()
            Sleep(10)
        End While
    End Sub

    ''' <summary>
    ''' Fade out form.
    ''' </summary>
    <Extension()>
    Friend Sub FOFrm(frm As Form)
        While frm.Opacity > 0
            frm.Opacity -= 0.05
            frm.Update()
            Sleep(10)
        End While
    End Sub
#End Region

#Region "Master"
    ''' <summary>
    ''' First run: check for an update, then calculate until the user stops.
    ''' </summary>
    Friend Sub FstRunApp()
        HdrSty("アップデートの確認...")
        CheckForUpdate()
        Do
            RunApp()
        Loop While AskContinue()
    End Sub

    ''' <summary>
    ''' One calculation.
    ''' </summary>
    Private Sub RunApp()
        Dim w = InpSum("W", "w", "")
        Dim h = InpSum("H", "h", $"W = {FmtNum(w)}" & vbCrLf)
        ' Process
        Dim p = PerimeterM(w, h)
        Dim s = SurfaceM2(w, h)
        Dim block = BlockCount(p, s)
        ' Output
        Dim values = {FmtNum(w), FmtNum(h), FmtNum(p), FmtNum(s), FmtNum(block)}
        Dim width = values.Max(Function(v) v.Length)
        Intro()
        HxSty(vbTab & "Ｗ (mm)" & vbTab & vbTab & ": " & values(0).PadLeft(width) & vbCrLf)
        HxSty(vbTab & "Ｈ (mm)" & vbTab & vbTab & ": " & values(1).PadLeft(width) & vbCrLf)
        RsltSty(vbTab & "Ｐ (m)" & vbTab & vbTab & ": " & values(2).PadLeft(width) & vbCrLf)
        RsltSty(vbTab & "Ｓ (m²)" & vbTab & vbTab & ": " & values(3).PadLeft(width) & vbCrLf)
        RsltSty(vbTab & "ブロック (個)" & vbTab & ": " & values(4).PadLeft(width) & vbCrLf)
    End Sub

    ''' <summary>
    ''' Input the parts of one side and return their total in mm.
    ''' The first part is required; after it, an empty value or 0 ends the list.
    ''' </summary>
    ''' <param name="total">Name of the total (W or H).</param>
    ''' <param name="part">Name of one part (w or h).</param>
    ''' <param name="before">History shown above, from the sides already entered.</param>
    ''' <returns>Total in mm.</returns>
    Private Function InpSum(total As String, part As String, before As String) As Decimal
        Dim sum = 0D
        Dim sHx = ""
        Dim i = 0
        Do
            Intro()
            HxSty(before)
            If i > 0 Then
                HxSty($"{total} = {sHx}" & vbCrLf)
            End If
            Dim mm As Decimal
            If Not InpLen(vbTab & $"{part}{i + 1} = ", mm) Then
                If i > 0 Then
                    Return sum
                End If
                Continue Do ' the first part is required
            End If
            sum += mm
            sHx &= If(i > 0, " + ", "") & FmtNum(mm)
            i += 1
        Loop
    End Function
#End Region

#Region "Main"
    ''' <summary>
    ''' Create directory advanced.
    ''' </summary>
    ''' <param name="path">Folder path.</param>
    Friend Sub CrtDirAdv(path As String)
        If Not Exists(path) Then
            CreateDirectory(path)
        End If
    End Sub

    ''' <summary>
    ''' Delete file advanced.
    ''' </summary>
    ''' <param name="path">File path.</param>
    Friend Sub DelFileAdv(path As String)
        If File.Exists(path) Then
            File.Delete(path)
        End If
    End Sub
#End Region

#Region "Timer"
    ''' <summary>
    ''' Start timer advanced.
    ''' </summary>
    <Extension()>
    Friend Sub StrtAdv(tmr As Timer)
        If Not tmr.Enabled Then
            tmr.Start()
        End If
    End Sub

    ''' <summary>
    ''' Stop timer advanced.
    ''' </summary>
    <Extension()>
    Friend Sub StopAdv(tmr As Timer)
        If tmr.Enabled Then
            tmr.Stop()
        End If
    End Sub
#End Region

#Region "Actor"
    ''' <summary>
    ''' Header style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub HdrSty(caption As String)
        ForegroundColor = DarkYellow
        Write(caption)
    End Sub

    ''' <summary>
    ''' Intro style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub IntroSty(caption As String)
        ForegroundColor = Blue
        Write(caption)
    End Sub

    ''' <summary>
    ''' Credit style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub CreditSty(caption As String)
        ForegroundColor = DarkGray
        Write(caption)
    End Sub

    ''' <summary>
    ''' Title style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub TitSty(caption As String)
        ForegroundColor = Green
        Write(caption)
    End Sub

    ''' <summary>
    ''' Input style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub InpSty(caption As String)
        ForegroundColor = Cyan
        Write(caption)
    End Sub

    ''' <summary>
    ''' History style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub HxSty(caption As String)
        ForegroundColor = Gray
        Write(caption)
    End Sub

    ''' <summary>
    ''' Result style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub RsltSty(caption As String)
        ForegroundColor = DarkCyan
        Write(caption)
    End Sub

    ''' <summary>
    ''' Error style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Friend Sub ErrSty(caption As String)
        ForegroundColor = Red
        Write(caption)
    End Sub

    ''' <summary>
    ''' Prefix input.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub PrefInp(caption As String)
        InpSty(caption)
        ForegroundColor = White
    End Sub

    ''' <summary>
    ''' Intro, with the input rules.
    ''' </summary>
    Private Sub Intro()
        Clear()
        IntroSty(My.Resources.gr_name & vbCrLf)
        IntroSty(My.Resources.cc_text & vbCrLf)
        TitSty(vbCrLf & My.Resources.app_true_name & vbCrLf)
        CreditSty("※ 30 未満の数値はモジュール (×910 mm)、30 以上は mm。mm で指定する場合は「25mm」のように入力。" & vbCrLf)
        CreditSty("※ W・H は各区間の合計で、長方形として計算します。空欄または 0 で次へ進みます。" & vbCrLf & vbCrLf)
    End Sub

    ''' <summary>
    ''' Ask whether to calculate again.
    ''' </summary>
    ''' <returns>True to continue.</returns>
    Private Function AskContinue() As Boolean
        CreditSty(vbCrLf & "続行するには、任意のキーを押してください...")
        WaitKey()
        Return Show("続けたいですか？", "質問", YesNo, Question, Button2) = DialogResult.Yes
    End Function

    ''' <summary>
    ''' Wait for a key, also when the input is redirected.
    ''' </summary>
    Friend Sub WaitKey()
        Try
            ReadKey(True)
        Catch ex As InvalidOperationException
            ' input redirected: nothing to wait for
        End Try
    End Sub

    ''' <summary>
    ''' Read a line; end the app when the input is closed.
    ''' </summary>
    ''' <returns>Line typed.</returns>
    Private Function ReadInput() As String
        Dim line = ReadLine()
        If line Is Nothing Then
            Environment.Exit(0)
        End If
        Return line
    End Function

    ''' <summary>
    ''' Input a length in mm (values below 30 are modules of 910 mm).
    ''' Asks again on text that is not a number.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    ''' <param name="mm">Length in mm.</param>
    ''' <returns>False when the user leaves it empty or types 0.</returns>
    Private Function InpLen(caption As String, ByRef mm As Decimal) As Boolean
        Do
            PrefInp(caption)
            Select Case ParseLength(ReadInput(), mm)
                Case LengthInput.Valid
                    Return True
                Case LengthInput.Done
                    Return False
                Case Else
                    ErrSty(vbCrLf & "数値を入力してください（例: 1500、1,500、2.5、25mm）。" & vbCrLf)
            End Select
        Loop
    End Function
#End Region
End Module
