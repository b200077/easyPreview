Imports System.IO
Imports System.Runtime.InteropServices
Imports System.Text
Imports System.Text.Json
Imports LibVLCSharp.Shared

''' <summary>一個視窗關閉前的狀態，重新開啟時用來復原。</summary>
Public Class SessionState
    Public Property Path As String = ""
    Public Property Items As New List(Of String)
    Public Property Search As String = ""
    Public Property Selected As New List(Of Integer)
    Public Property SubCount As Integer
    Public Property SubIndex As Integer = -1
    Public Property Target As String = "main"
    ''' <summary>Nothing = 不知道（保留開啟清單時自動套用的設定）</summary>
    Public Property Options As List(Of String) = Nothing
    Public Property Device As String = Nothing
    Public Property Media As String = Nothing
    Public Property Playing As Boolean
    Public Property Position As Long
    Public Property Volume As Integer = -1
    Public Property X As Integer
    Public Property Y As Integer
    Public Property Width As Integer
    Public Property Height As Integer
    Public Property Maximized As Boolean
    Public Property Minimized As Boolean
    ''' <summary>圖片或影片放大到 Form2，Form1 隱藏中</summary>
    Public Property Enlarged As Boolean
    Public Property Remote As Boolean
End Class

' 一鍵關閉與復原（由 tools\easypreview.py 使用，只接受視窗 pipe，手機的 /order 不放行）：
'   canclose          檢查現在能不能關閉，message = "ok" 或不能關的原因
'   suspend           把狀態寫到 Documents\easyPreview\session，然後關閉視窗
'   EasyPreview.exe --restore <json>   用該狀態開啟視窗
Partial Public Class Form1
    Private Const RestoreArgument As String = "--restore"
    ' 用屬性而不是欄位：欄位會比 Form1.vb 的 recordPath 先初始化，得到錯的路徑
    Private ReadOnly Property SessionPath As String
        Get
            Return IO.Path.Combine(recordPath, "session")
        End Get
    End Property
    Private suspending As Boolean = False   ' 為了更新而關閉，不算使用者關閉視窗
    Private restoring As Boolean = False
    Private restoredSession As String = Nothing
    Private restoreError As String = Nothing

    <DllImport("user32.dll")>
    Private Shared Function IsWindowEnabled(hWnd As IntPtr) As <MarshalAs(UnmanagedType.Bool)> Boolean
    End Function

    Private Function CannotCloseReason() As String
        If suspending Then Return "正在關閉"
        If restoring Then Return "還在復原"
        ' 有對話框（MsgBox、存檔視窗等）時，同一個程式的其他視窗都會被停用
        If Not IsWindowEnabled(Handle) Then Return "有對話框還沒關閉"
        If IsTextList(PathComboBox.Text) AndAlso File.Exists(PathComboBox.Text) AndAlso Not ListReady() Then Return "清單還在讀取"
        Return Nothing
    End Function

    ' 檔案讀完，而且刪除重複項目也結束了（它結束時會把清單整份換掉）
    Private Function ListReady() As Boolean
        Return dataHasRead AndAlso removingRepeats = 0
    End Function

    ' 回傳 True 表示這是關閉相關的指令，已處理
    Private Function HandleSessionCommand(command As String) As Boolean
        If command <> "canclose" AndAlso command <> "suspend" Then Return False
        remoteMessage = If(CannotCloseReason(), "ok")
        If command = "suspend" AndAlso remoteMessage = "ok" Then
            Try
                Directory.CreateDirectory(sessionPath)
                Dim file As String = IO.Path.Combine(sessionPath, $"{Now:yyyyMMddHHmmss}_{Process.GetCurrentProcess().Id}.json")
                IO.File.WriteAllText(file, JsonSerializer.Serialize(CaptureSession()), New UTF8Encoding(False))
                suspending = True
                CloseAfterReply()
            Catch ex As Exception
                remoteMessage = "無法記錄狀態：" & ex.Message
            End Try
        End If
        Return True
    End Function

    Private Async Sub CloseAfterReply()
        Await Task.Delay(300)   ' 讓 pipe 先把回覆送出去
        Close()
    End Sub

    Private Function IsTextList(path As String) As Boolean
        If String.IsNullOrEmpty(path) Then Return False
        Dim dot As Integer = path.LastIndexOf("."c)
        Return dot >= 0 AndAlso Ext_judge(path.Substring(dot), "文字")
    End Function

    Private Function CaptureSession() As SessionState
        Dim searching As Boolean = Not String.IsNullOrEmpty(SearchTextBox.Text)
        Dim area As Rectangle = If(WindowState = FormWindowState.Normal, Bounds, RestoreBounds)
        Dim state As New SessionState With {
            .Path = PathComboBox.Text,
            .Search = SearchTextBox.Text,
            .Items = If(searching, backup.ToList(), FileCollection.Items.Cast(Of Object).Select(Function(i) i.ToString()).ToList()),
            .Selected = FileCollection.SelectedIndices.Cast(Of Integer).ToList(),
            .SubCount = SubFileCollection.Items.Count,
            .SubIndex = SubFileCollection.SelectedIndex,
            .Target = If(targetList Is SubFileCollection, "sub", "main"),
            .Options = OptionCheckedListBox.CheckedItems.Cast(Of Object).Select(Function(i) i.ToString()).ToList(),
            .Device = DeviceComboBox.SelectedItem?.ToString(),
            .X = area.X, .Y = area.Y, .Width = area.Width, .Height = area.Height,
            .Maximized = WindowState = FormWindowState.Maximized,
            .Minimized = WindowState = FormWindowState.Minimized,
            .Enlarged = Not Visible AndAlso Form2.Visible,
            .Remote = remoteCts IsNot Nothing
        }
        If _mediaPlayer?.Media IsNot Nothing Then
            state.Media = _mediaPlayer.Media.Mrl
            state.Playing = _mediaPlayer.Media.State = VLCState.Playing
            state.Position = Math.Max(0L, _mediaPlayer.Time)
            state.Volume = _mediaPlayer.Volume
        End If
        Return state
    End Function

    Private Shared Function IsRestoreLaunch() As Boolean
        Dim args As String() = Environment.GetCommandLineArgs()
        Return args.Length > 2 AndAlso args(1) = RestoreArgument
    End Function

    Private Async Sub RestoreSession() Handles MyBase.Shown
        If Not IsRestoreLaunch() OrElse restoredSession IsNot Nothing Then Return
        Dim file As String = Environment.GetCommandLineArgs()(2)
        restoring = True
        restoredSession = IO.Path.GetFileName(file)
        Try
            Await ApplySession(JsonSerializer.Deserialize(Of SessionState)(IO.File.ReadAllText(file, Encoding.UTF8)))
        Catch ex As Exception
            restoreError = ex.Message
            MessageLabel.Text = "復原失敗：" & ex.Message
            Console.WriteLine(ex.ToString())
        Finally
            restoring = False
        End Try
    End Sub

    Private Async Function ApplySession(state As SessionState) As Task
        ' 1. 有檔案就照平常的方式開啟
        Dim fromFile As Boolean = IsTextList(state.Path) AndAlso File.Exists(state.Path)
        If fromFile OrElse Directory.Exists(state.Path) Then PathComboBox.Text = state.Path
        If fromFile Then Await WaitUntil(AddressOf ListReady, 60000)
        ' 讀取失敗：不要動清單，避免自動存檔蓋掉檔案
        If fromFile AndAlso Not ListReady() Then Throw New TimeoutException("清單讀取逾時")

        ' 2. 選項與輸出裝置。會擋住預覽的選項最後才勾，否則選取時不會顯示內容
        Dim blocking As String() = {"鎖定", "Close Preview", "Close Load File"}
        If state.Options IsNot Nothing Then
            For Each name As String In OptionCheckedListBox.Items.Cast(Of Object).Select(Function(i) i.ToString()).ToList()
                Dim checked As Boolean = state.Options.Contains(name) AndAlso Not blocking.Contains(name)
                If checked <> CBool(CheckedListBox1_isCheck(name)) Then CheckedListBox1_setCheck(name, checked)
            Next
        End If
        If Not String.IsNullOrEmpty(state.Device) AndAlso DeviceComboBox.Items.Contains(state.Device) AndAlso
            Not state.Device.Equals(DeviceComboBox.SelectedItem) Then DeviceComboBox.SelectedItem = state.Device

        ' 3. 換成記錄的清單。要在選項之後：開檔時會自動勾 Auto Save，先換的話會把沒存檔的修改寫進檔案
        Dim current = FileCollection.Items.Cast(Of Object).Select(Function(i) i.ToString())
        If state.Items.Count > 0 AndAlso Not current.SequenceEqual(state.Items) Then
            FileCollection.BeginUpdate()
            FileCollection.Items.Clear()
            FileCollection.Items.AddRange(state.Items.ToArray())
            FileCollection.EndUpdate()
        End If
        backup = state.Items.ToList()
        If Not String.IsNullOrEmpty(state.Search) Then SearchTextBox.Text = state.Search
        Refresh_listbox_numbers()

        ' 4. 選取。原本沒在播放就先靜音，避免選取時自動播放出聲
        If state.Media IsNot Nothing AndAlso Not state.Playing Then _mediaPlayer.Mute = True
        Try
            Dim selected = state.Selected.Where(Function(i) i < FileCollection.Items.Count).ToList()
            If Not FileCollection.SelectedIndices.Cast(Of Integer).SequenceEqual(selected) Then
                FileCollection.ClearSelected()
                For Each index As Integer In selected
                    FileCollection.SetSelected(index, True)
                Next
            End If
            If state.SubIndex >= 0 Then
                Await WaitUntil(Function() SubFileCollection.Items.Count = state.SubCount, 5000)
                If SubFileCollection.Items.Count = state.SubCount AndAlso SubFileCollection.SelectedIndex <> state.SubIndex Then
                    SubFileCollection.ClearSelected()
                    SubFileCollection.SelectedIndex = state.SubIndex
                End If
            End If

            ' 5. 播放位置
            If state.Media IsNot Nothing Then Await RestorePlayback(state)
        Finally
            _mediaPlayer.Mute = False
        End Try

        If state.Options IsNot Nothing Then
            For Each name As String In blocking.Where(Function(n) state.Options.Contains(n))
                CheckedListBox1_setCheck(name, True)
            Next
        End If

        ' 6. 視窗。選項會在稍後調整寬度（OptionBox_CheckedChanged），所以最後才設定大小
        Await Task.Delay(300)
        targetList = If(state.Target = "sub" AndAlso SubFileCollection.Items.Count > 0, SubFileCollection, FileCollection)
        Dim area As New Rectangle(state.X, state.Y, state.Width, state.Height)
        If area.Width > 0 AndAlso Screen.AllScreens.Any(Function(s) s.WorkingArea.IntersectsWith(area)) Then Bounds = area
        If state.Enlarged AndAlso Visible Then
            If videoPanel.Visible AndAlso VideoView1.Visible AndAlso _mediaPlayer.Media IsNot Nothing Then
                VideoView1_DoubleClick(Me, EventArgs.Empty)
            ElseIf PictureBox1.Visible Then
                PictureBox1_DoubleClick(Me, EventArgs.Empty)
            End If
        ElseIf state.Maximized Then
            WindowState = FormWindowState.Maximized
        ElseIf state.Minimized Then
            WindowState = FormWindowState.Minimized
        End If
        If state.Remote Then ClaimRemotePipe()
    End Function

    Private Async Function RestorePlayback(state As SessionState) As Task
        Await WaitUntil(Function() _mediaPlayer.Media IsNot Nothing AndAlso _mediaPlayer.Media.Mrl = state.Media AndAlso
                            _mediaPlayer.Media.State = VLCState.Playing, 10000)
        If _mediaPlayer.Media Is Nothing OrElse _mediaPlayer.Media.Mrl <> state.Media Then Return
        If state.Position > 0 Then _mediaPlayer.Time = state.Position
        If state.Volume >= 0 Then
            _mediaPlayer.Volume = state.Volume
            TrackBar1.Value = Math.Max(TrackBar1.Minimum, Math.Min(TrackBar1.Maximum, state.Volume))
        End If
        If Not state.Playing Then
            _mediaPlayer.SetPause(True)
            Button24.Text = "播放"
            Await WaitUntil(Function() _mediaPlayer.Media.State <> VLCState.Playing, 2000)
        End If
    End Function

    Private Shared Async Function WaitUntil(condition As Func(Of Boolean), timeoutMs As Integer) As Task
        Dim watch As Stopwatch = Stopwatch.StartNew()
        While Not condition() AndAlso watch.ElapsedMilliseconds < timeoutMs
            Await Task.Delay(100)
        End While
    End Function
End Class
