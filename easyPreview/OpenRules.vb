Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions

''' <summary>openRules.ini 的一個 [區段]：開啟清單時要自動套用的設定。</summary>
Public Class OpenRule
    Public Property Name As String = ""
    Private ReadOnly values As New Dictionary(Of String, String())(StringComparer.OrdinalIgnoreCase)

    Default Public Property Item(key As String) As String()
        Get
            Dim result As String() = Nothing
            Return If(values.TryGetValue(key, result), result, New String() {})
        End Get
        Set(value As String())
            values(key) = value
        End Set
    End Property

    Public Function IsTrue(key As String) As Boolean
        Return Item(key).Contains("true", StringComparer.OrdinalIgnoreCase)
    End Function

    Public Function IsMatch(filePath As String) As Boolean
        Return Item("match").Any(Function(k) filePath.IndexOf(k, StringComparison.OrdinalIgnoreCase) >= 0)
    End Function
End Class

''' <summary>
''' 讀取 Documents\easyPreview\openRules.ini。
''' 檔案不存在時寫出預設內容；檔案有修改時，下次取用會自動重新讀取，不必重開程式。
''' </summary>
Public NotInheritable Class OpenRules
    Private Const CommonSection As String = "common"

    Public Shared ReadOnly FilePath As String = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
        "Documents", "easyPreview", "openRules.ini")

    Private Shared sections As List(Of OpenRule) = Parse(DefaultContent.Split({vbCrLf, vbLf}, StringSplitOptions.None))
    Private Shared loadedTime As Date = Date.MinValue

    Private Sub New()
    End Sub

    ''' <summary>[common] 區段，不存在時回傳空規則。</summary>
    Public Shared Function Common() As OpenRule
        Reload()
        Return If(sections.FirstOrDefault(AddressOf IsCommon), New OpenRule())
    End Function

    ''' <summary>由上往下第一個符合路徑的規則，沒有則為 Nothing。</summary>
    Public Shared Function Find(filePath As String) As OpenRule
        Reload()
        Return sections.FirstOrDefault(Function(r) Not IsCommon(r) AndAlso r.IsMatch(filePath))
    End Function

    Private Shared Function IsCommon(rule As OpenRule) As Boolean
        Return String.Equals(rule.Name, CommonSection, StringComparison.OrdinalIgnoreCase)
    End Function

    Private Shared Sub Reload()
        Try
            If Not File.Exists(FilePath) Then
                Directory.CreateDirectory(Path.GetDirectoryName(FilePath))
                File.WriteAllText(FilePath, DefaultContent, New UTF8Encoding(True))
            End If
            Dim writeTime As Date = File.GetLastWriteTimeUtc(FilePath)
            If writeTime = loadedTime Then Return
            sections = Parse(File.ReadAllLines(FilePath, Encoding.UTF8))
            loadedTime = writeTime
        Catch ex As Exception When TypeOf ex Is IOException OrElse TypeOf ex Is UnauthorizedAccessException
            ' 檔案正被編輯器占用等情況：沿用上一次讀到的規則，下次再試
            Console.WriteLine($"openRules.ini 讀取失敗: {ex.Message}")
        End Try
    End Sub

    Private Shared Function Parse(lines As IEnumerable(Of String)) As List(Of OpenRule)
        Dim result As New List(Of OpenRule)
        Dim current As OpenRule = Nothing
        For Each rawLine As String In lines
            Dim line As String = rawLine.Trim()
            If line = "" OrElse line.StartsWith(";") Then Continue For

            If line.StartsWith("[") AndAlso line.EndsWith("]") Then
                current = New OpenRule With {.Name = line.Substring(1, line.Length - 2).Trim()}
                result.Add(current)
                Continue For
            End If

            Dim pos As Integer = line.IndexOf("="c)
            If current Is Nothing OrElse pos <= 0 Then Continue For
            current(line.Substring(0, pos).Trim()) = ParseValues(line.Substring(pos + 1).Trim())
        Next
        Return result
    End Function

    ' 支援 {"a", "b"}，也接受不加引號的單一值：true、耳機
    Private Shared Function ParseValues(text As String) As String()
        Dim quoted = Regex.Matches(text, """([^""]*)""").Cast(Of Match)().Select(Function(m) m.Groups(1).Value)
        Dim items = If(text.Contains(""""), quoted, text.Trim("{"c, "}"c).Split(","c))
        ' 空字串會符合所有路徑，必須濾掉
        Return items.Select(Function(x) x.Trim()).Where(Function(x) x <> "").ToArray()
    End Function

    Private Const DefaultContent As String =
"; 開啟清單檔時自動套用的設定。存檔後，下次開啟清單就會生效，不必重開程式。
;
; [common] 以外的每個 [區段] 是一條規則，名稱可自訂。
; 由上往下比對，只套用第一條符合的規則，所以順序代表優先權。
;
;   match       = 路徑包含其中任一關鍵字就符合（不分大小寫）
;   check       = 要勾選的選項（名稱須與程式中的選項相同）
;   uncheck     = 要取消勾選的選項
;   device      = 音訊輸出裝置名稱的關鍵字，可填多個，依序使用第一個找得到的
;   watch       = 要監看新檔案的資料夾
;   fileWatcher = true 時啟用 FileWatcher（監看 [common] 的 fileWatcherPaths）

[common]
; 程式啟動時的預設輸出裝置，留空 = 系統預設
device = {}
; 每次開啟清單都會勾選，autoCheckExcludeExt 的副檔名除外
check = {""Auto Save""}
autoCheckExcludeExt = {"".txt""}
fileWatcherPaths = {""C:\"", ""E:\"", ""F:\""}

[clip]
match = {""clip""}
check = {""使用nconvert"", ""重複移到最底"", ""執行後移到最後一項""}
fileWatcher = true

[網頁]
match = {""網站"", ""網頁"", ""[web]"", ""dlsite"", ""hanime""}
check = {""重複移到最底"", ""隱藏預覽""}

[開啟]
match = {""開啟""}
check = {""執行後移到最後一項"", ""重複移到最底""}

[ASMR]
match = {""ASMR""}
check = {""ASMR播放模式"", ""移動時選取原項""}
uncheck = {""隱藏壓縮檔案集合""}
device = {""耳機""}

[音樂]
match = {""音樂""}
device = {""喇叭""}

[遊戲]
match = {""遊戲""}
check = {""locale emulator"", ""隱藏預覽"", ""隱藏壓縮檔案集合"", ""重複移到最底"", ""執行後移到最後一項""}
watch = {""F:\galgame"", ""F:\工口rpg""}
"
End Class
