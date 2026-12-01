Imports System.ComponentModel
Imports System.Drawing.Drawing2D
Imports System.Drawing.Imaging

''' <summary>
''' Form2 用的 PictureBox。非漫畫模式時行為與一般 PictureBox 完全相同；
''' 漫畫模式時自己管理垂直捲動：圖片縮放到控制項寬度，只畫可見區域，
''' 並快取「目前寬度下的縮放圖」，捲動時只做 1:1 裁切貼圖，不再每次重新插值整張大圖。
''' </summary>
Public Class MangaPictureBox
    Inherits PictureBox

    ' 快取上限（像素數）。32bpp 約 160MB；超過就不快取，改成每次只從原圖裁切可見區域縮放繪製
    Private Const MaxCachePixels As Long = 40000000L
    Private Const ResizeRebuildDelay As Integer = 150   ' 拖曳調整視窗大小時，停下來才重建快取

    Private ReadOnly vBar As New VScrollBar()
    Private ReadOnly rebuildTimer As New System.Windows.Forms.Timer()

    Private _mangaMode As Boolean
    Private scrollY As Integer
    Private lastImage As Image          ' 偵測 Image 是否被換掉
    Private imgSize As Size             ' 換圖時記一次，避免在 OnPaint 反覆讀取
    Private lastContentHeight As Integer

    Private cache As Bitmap             ' 目前寬度下的縮放結果
    Private cacheSource As Image
    Private cacheWidth As Integer

    Public Sub New()
        SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                 ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw, True)
        DoubleBuffered = True
        UpdateStyles()

        vBar.Dock = DockStyle.Right
        vBar.Visible = False
        Controls.Add(vBar)
        AddHandler vBar.ValueChanged, Sub(s, e) SetScroll(vBar.Value, False)
        AddHandler rebuildTimer.Tick, AddressOf RebuildTimer_Tick
    End Sub

    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property MangaMode As Boolean
        Get
            Return _mangaMode
        End Get
        Set(value As Boolean)
            If _mangaMode = value Then Return
            _mangaMode = value
            scrollY = 0
            lastImage = Nothing     ' 強制重新同步圖片資訊
            ReleaseCache()
            vBar.Visible = value
            If value Then
                SyncImage()
                UpdateScrollBar()
                RequestRebuild(1)
            End If
            Invalidate()
        End Set
    End Property

    Public Sub ScrollToTop()
        SetScroll(0, True)
    End Sub

    Public Sub ScrollBy(dy As Integer)
        SetScroll(scrollY + dy, True)
    End Sub

    '===== 尺寸計算 =====
    Private Function ContentWidth() As Integer
        Return Math.Max(1, ClientSize.Width - vBar.Width)
    End Function

    Private Function ContentHeight() As Integer
        If imgSize.Width <= 0 Then Return 0
        Return CInt(Math.Min(Integer.MaxValue \ 2, Math.Round(CDbl(imgSize.Height) * ContentWidth() / imgSize.Width)))
    End Function

    ''' <summary>外部（Form1/Form2）直接設定 Image 時，在這裡偵測並重置。</summary>
    Private Sub SyncImage()
        Dim img As Image = Image
        If img Is lastImage Then Return
        lastImage = img
        imgSize = If(img Is Nothing, Size.Empty, img.Size)
        scrollY = 0
        ReleaseCache()
        UpdateScrollBar()
        If img IsNot Nothing Then RequestRebuild(1)
    End Sub

    Private Sub SetScroll(y As Integer, syncBar As Boolean)
        If Not _mangaMode Then Return
        SyncImage()
        Dim maxY As Integer = Math.Max(0, ContentHeight() - ClientSize.Height)
        y = Math.Max(0, Math.Min(y, maxY))
        If y = scrollY Then Return
        scrollY = y
        If syncBar AndAlso vBar.Value <> y Then vBar.Value = y   ' ValueChanged 回呼時值相同，會直接 Return
        Invalidate()
    End Sub

    Private Sub UpdateScrollBar()
        If Not _mangaMode Then Return
        Dim ch As Integer = ContentHeight()
        Dim vh As Integer = Math.Max(1, ClientSize.Height)
        lastContentHeight = ch
        scrollY = Math.Max(0, Math.Min(scrollY, ch - vh))
        vBar.Minimum = 0
        vBar.Maximum = Math.Max(0, ch - 1)
        vBar.LargeChange = vh
        vBar.SmallChange = 60
        vBar.Enabled = ch > vh
        vBar.Value = Math.Min(scrollY, vBar.Maximum)
    End Sub

    '===== 快取 =====
    Private Sub RequestRebuild(delay As Integer)
        rebuildTimer.Stop()
        rebuildTimer.Interval = Math.Max(1, delay)
        rebuildTimer.Start()
    End Sub

    Private Sub RebuildTimer_Tick(sender As Object, e As EventArgs)
        rebuildTimer.Stop()
        RebuildCache()
        Invalidate()
    End Sub

    Private Sub RebuildCache()
        ReleaseCache()
        Dim img As Image = Image
        If Not _mangaMode OrElse img Is Nothing OrElse img IsNot lastImage OrElse imgSize.Width <= 0 Then Return
        Dim cw As Integer = ContentWidth()
        Dim ch As Integer = ContentHeight()
        If ch <= 0 OrElse CLng(cw) * ch > MaxCachePixels Then Return   ' 太大就走直接裁切繪製

        Dim bmp As Bitmap = Nothing
        Try
            bmp = New Bitmap(cw, ch, PixelFormat.Format32bppPArgb)   ' PArgb 是 GDI+ 貼圖最快的格式
            Using g As Graphics = Graphics.FromImage(bmp), ia As New ImageAttributes()
                g.InterpolationMode = InterpolationMode.HighQualityBicubic
                g.PixelOffsetMode = PixelOffsetMode.HighQuality
                g.CompositingQuality = CompositingQuality.HighQuality
                ia.SetWrapMode(WrapMode.TileFlipXY)   ' 避免縮放邊緣出現半透明細線
                g.DrawImage(img, New Rectangle(0, 0, cw, ch), 0, 0, imgSize.Width, imgSize.Height, GraphicsUnit.Pixel, ia)
            End Using
            cache = bmp
            cacheSource = img
            cacheWidth = cw
        Catch ex As Exception When TypeOf ex Is OutOfMemoryException OrElse TypeOf ex Is ArgumentException
            bmp?.Dispose()   ' 記憶體不足：維持無快取，OnPaint 走直接繪製
        End Try
    End Sub

    Private Sub ReleaseCache()
        If cache IsNot Nothing Then cache.Dispose()
        cache = Nothing
        cacheSource = Nothing
        cacheWidth = 0
    End Sub

    '===== 繪製 =====
    Protected Overrides Sub OnPaintBackground(e As PaintEventArgs)
        If _mangaMode Then Return   ' 背景在 OnPaint 一起畫（同一個雙重緩衝裡）
        MyBase.OnPaintBackground(e)
    End Sub

    Protected Overrides Sub OnPaint(pe As PaintEventArgs)
        If Not _mangaMode Then
            MyBase.OnPaint(pe)
            Return
        End If

        SyncImage()
        Dim g As Graphics = pe.Graphics
        Using bg As New SolidBrush(BackColor)
            g.FillRectangle(bg, pe.ClipRectangle)
        End Using

        Dim img As Image = Image
        If img Is Nothing OrElse imgSize.Width <= 0 Then Return

        Dim cw As Integer = ContentWidth()
        Dim visibleH As Integer = Math.Min(ClientSize.Height, ContentHeight() - scrollY)
        If visibleH <= 0 Then Return
        ' 只畫「可見區域 ∩ 這次要重畫的區域」
        Dim dest As Rectangle = Rectangle.Intersect(New Rectangle(0, 0, cw, visibleH), pe.ClipRectangle)
        If dest.Width <= 0 OrElse dest.Height <= 0 Then Return

        If cache IsNot Nothing AndAlso cacheSource Is img AndAlso cacheWidth = cw Then
            ' 快取命中：1:1 裁切貼圖，不做插值
            g.InterpolationMode = InterpolationMode.NearestNeighbor
            g.PixelOffsetMode = PixelOffsetMode.None
            g.DrawImage(cache, dest, New Rectangle(dest.X, dest.Y + scrollY, dest.Width, dest.Height), GraphicsUnit.Pixel)
        Else
            ' 快取還沒好（剛換圖／正在調整大小）或圖太大：只從原圖裁切可見區域縮放
            Dim scale As Double = imgSize.Width / CDbl(cw)
            Dim src As New RectangleF(CSng(dest.X * scale), CSng((dest.Y + scrollY) * scale),
                                      CSng(dest.Width * scale), CSng(dest.Height * scale))
            g.InterpolationMode = InterpolationMode.HighQualityBilinear
            g.PixelOffsetMode = PixelOffsetMode.Half
            g.DrawImage(img, New RectangleF(dest.X, dest.Y, dest.Width, dest.Height), src, GraphicsUnit.Pixel)
        End If
    End Sub

    '===== 輸入／版面 =====
    Protected Overrides Sub OnMouseWheel(e As MouseEventArgs)
        If _mangaMode Then
            ScrollBy(-e.Delta)
            Dim h = TryCast(e, HandledMouseEventArgs)
            If h IsNot Nothing Then h.Handled = True
            Return
        End If
        MyBase.OnMouseWheel(e)
    End Sub

    Protected Overrides Sub OnResize(e As EventArgs)
        If _mangaMode Then
            SyncImage()
            ' 寬度改變圖高也會變，以比例保留閱讀位置
            Dim newH As Integer = ContentHeight()
            If lastContentHeight > 0 AndAlso newH <> lastContentHeight Then
                scrollY = CInt(CLng(scrollY) * newH \ lastContentHeight)
            End If
            UpdateScrollBar()
            If cache IsNot Nothing AndAlso cacheWidth <> ContentWidth() Then RequestRebuild(ResizeRebuildDelay)
            If cache Is Nothing AndAlso Image IsNot Nothing Then RequestRebuild(ResizeRebuildDelay)
        End If
        MyBase.OnResize(e)
    End Sub

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing Then
            rebuildTimer.Dispose()
            ReleaseCache()
        End If
        MyBase.Dispose(disposing)
    End Sub
End Class
