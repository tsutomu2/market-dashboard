Attribute VB_Name = "AutoTradeDemo"
'==============================================================
' 自動売買のデモ（合図と仮想売買だけ。注文は一切出しません）
'  ルール：短期トレードの「よくある負けパターン」の対策
'   ・流れ（中期線の向き＋長期線との位置）と同じ方向だけ
'   ・中期線まで下がって（上がって）きた押し目・戻りで
'   ・入る足のMACDのクロスが確定してから、次の足の始値で入る
'   ・損切りは直近の安値（高値）の少し外。許容損失に収まるロット数
'   ・利確は損切り幅×倍率。MACDの逆クロスでも手じまい（設定）
'   ・損切りの後は数本待ち、しばらく逆方向に入らない（ドテン禁止）
'   ・1日の損失上限に来たら、その日は終わり
'  使い方：Setup を一度実行 →「集計」シートのボタン
'==============================================================
Option Explicit

Private Const SH_SET As String = "設定"
Private Const SH_BAR As String = "足データ"
Private Const SH_CALC As String = "計算"
Private Const SH_TRD As String = "取引"
Private Const SH_SUM As String = "集計"

Private gSet As Object          ' 設定（見出し→値）
Private gNextWatch As Date      ' 監視の次の時刻
Private gLastSigKey As String   ' 前回知らせた合図

Private n As Long
Private dt() As Double, o() As Double, h() As Double, l() As Double, c() As Double
Private ma() As Double, ml() As Double, md() As Double, sg() As Double

'---------------- 最初の準備 ----------------
Public Sub Setup()
    Dim ws As Worksheet, nmList As Variant, i As Long
    nmList = Array(SH_SUM, SH_SET, SH_BAR, SH_CALC, SH_TRD)
    For i = 0 To UBound(nmList)
        If Not SheetExists(CStr(nmList(i))) Then
            Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
            ws.Name = CStr(nmList(i))
        End If
    Next i
    WriteDefaultSettings
    With ThisWorkbook.Worksheets(SH_BAR)
        If .Range("A1").Value = "" Then
            .Range("A1:E1").Value = Array("日時", "始値", "高値", "安値", "終値")
            .Range("A1:E1").Font.Bold = True
        End If
    End With
    MakeButtons
    ThisWorkbook.Worksheets(SH_SUM).Activate
    MsgBox "準備ができました。" & vbCrLf & _
        "①「デモの足を作る」→ ②「検証する」の順に押してください。" & vbCrLf & _
        "このデモは注文を出しません。", vbInformation, "自動売買デモ"
End Sub

Private Function SheetExists(ByVal nm As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nm)
    SheetExists = Not ws Is Nothing
    On Error GoTo 0
End Function

Private Sub WriteDefaultSettings()
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Worksheets(SH_SET)
    If ws.Range("A1").Value <> "" Then Exit Sub   ' 変えた設定は消さない
    r = 1
    AddSet ws, r, "資金(円)", 1000000, "参考。ロット数は下の許容損失で決めます"
    AddSet ws, r, "1回の許容損失(円)", 10000, "損切りになったときの損をこの額に収めるロット数にします"
    AddSet ws, r, "1日の損失上限(円)", 30000, "その日の損がここまで来たら、その日は入りません"
    AddSet ws, r, "倍率(1円動いたときの1枚の損益)", 1, "楽天CFD 日本225=1、日経225マイクロ=10、ミニ=100"
    AddSet ws, r, "スプレッド・手数料(円)", 5, "1回の売買で値段から引く分"
    AddSet ws, r, "最大ロット(枚)", 150, ""
    AddSet ws, r, "中期線(本)", 25, "ボリンジャーの真ん中の線と同じ長さ"
    AddSet ws, r, "長期線(本)", 75, ""
    AddSet ws, r, "MACD短期", 12, ""
    AddSet ws, r, "MACD長期", 26, ""
    AddSet ws, r, "MACDシグナル", 9, ""
    AddSet ws, r, "中期線の向きを見る本数", 5, "この本数前より中期線が上なら上向き"
    AddSet ws, r, "押し目とみなす中期線からの距離(円)", 20, "安値がこの範囲まで中期線に近づいたら押し目"
    AddSet ws, r, "押し目を探す本数", 5, "直近この本数の中に押し目があれば可"
    AddSet ws, r, "中期線から離れすぎ(円)", 60, "終値が中期線からこれ以上離れていたら追わない（高値づかみ防止）"
    AddSet ws, r, "損切り：安値を探す本数", 10, "直近この本数の安値（売りは高値）の外に損切り"
    AddSet ws, r, "損切りの余裕(円)", 20, "安値のさらにこの円数だけ外"
    AddSet ws, r, "損切り幅の上限(円)", 150, "これより遠い損切りになる場面は見送り"
    AddSet ws, r, "利確倍率(損切り幅の何倍)", 1.5, ""
    AddSet ws, r, "MACDの逆クロスで手じまい(1=する)", 1, ""
    AddSet ws, r, "損切り後に待つ本数", 3, ""
    AddSet ws, r, "損切り後に逆方向を禁止する本数", 30, "ドテン禁止"
    AddSet ws, r, "売り(ショート)も使う(1=使う)", 1, "0にすると買いだけ"
    AddSet ws, r, "足データの開始行", 2, "「足データ」シートの何行目から読むか"
    AddSet ws, r, "日付の列", 1, "A=1, B=2 …"
    AddSet ws, r, "時刻の列(0=日付の列に日時)", 0, "日付と時刻が別の列なら時刻の列番号"
    AddSet ws, r, "始値の列", 2, ""
    AddSet ws, r, "高値の列", 3, ""
    AddSet ws, r, "安値の列", 4, ""
    AddSet ws, r, "終値の列", 5, ""
    AddSet ws, r, "デモの本数", 1200, "1日400本（8:45～15:24）で日をまたぎます"
    AddSet ws, r, "デモの乱数の種(0=毎回ちがう)", 1, ""
    AddSet ws, r, "デモの始値", 59500, ""
    AddSet ws, r, "監視の間隔(秒)", 60, "「監視開始」で、この間隔ごとに今の合図を確かめます"
    ws.Range("A1:C1").Value = Array("項目", "値", "説明")
    ws.Range("A1:C1").Font.Bold = True
    ws.Range("B2:B" & r).Interior.Color = RGB(255, 247, 224)
    ws.Columns("A:C").AutoFit
End Sub

Private Sub AddSet(ws As Worksheet, ByRef r As Long, ByVal label As String, ByVal v As Double, ByVal note As String)
    r = r + 1
    ws.Cells(r, 1).Value = label
    ws.Cells(r, 2).Value = v
    ws.Cells(r, 3).Value = note
End Sub

Private Sub MakeButtons()
    Dim ws As Worksheet, b As Variant, i As Long, shp As Shape
    Set ws = ThisWorkbook.Worksheets(SH_SUM)
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, 4) = "btn_" Then ws.Shapes(i).Delete
    Next i
    b = Array( _
        Array("① デモの足を作る", "MakeDemoBars"), _
        Array("② 検証する", "RunBacktest"), _
        Array("③ 今の合図", "CheckNow"), _
        Array("④ 監視開始", "StartWatch"), _
        Array("⑤ 監視停止", "StopWatch"))
    For i = 0 To UBound(b)
        Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, 10 + i * 118, 6, 110, 30)
        shp.Name = "btn_" & i
        shp.TextFrame2.TextRange.Text = b(i)(0)
        shp.TextFrame2.TextRange.Font.Size = 11
        shp.TextFrame2.TextRange.Font.Bold = msoTrue
        shp.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        shp.TextFrame2.VerticalAnchor = msoAnchorMiddle
        shp.Fill.ForeColor.RGB = IIf(i = 1, RGB(47, 93, 158), RGB(90, 90, 90))
        shp.Line.Visible = msoFalse
        shp.OnAction = b(i)(1)
    Next i
    ws.Rows("1:2").RowHeight = 22
End Sub

'---------------- 設定の読み込み ----------------
Private Sub LoadSettings()
    Dim ws As Worksheet, r As Long
    Set gSet = CreateObject("Scripting.Dictionary")
    Set ws = ThisWorkbook.Worksheets(SH_SET)
    r = 2
    Do While ws.Cells(r, 1).Value <> ""
        gSet(CStr(ws.Cells(r, 1).Value)) = ws.Cells(r, 2).Value
        r = r + 1
    Loop
End Sub

Private Function P(ByVal key As String) As Double
    If Not gSet.Exists(key) Then Err.Raise 513, , "「設定」シートに「" & key & "」がありません。"
    P = CDbl(gSet(key))
End Function

'---------------- デモの足を作る ----------------
Public Sub MakeDemoBars()
    Dim ws As Worksheet, total As Long, perDay As Long, i As Long, d As Long, t As Long
    Dim px As Double, base As Double, rw As Double, tr As Double, op As Double, cl As Double
    Dim seed As Double, trends As Variant, arr() As Variant, day0 As Date, dmy As Single
    LoadSettings
    total = CLng(P("デモの本数")): perDay = 400
    seed = P("デモの乱数の種(0=毎回ちがう)")
    If seed = 0 Then
        Randomize
    Else
        dmy = Rnd(-1)
        Randomize seed
    End If
    trends = Array(0.5, -0.4, 0)    ' 1日目：振れながら上げ、2日目：下げ、3日目：もみ合い
    ReDim arr(1 To total, 1 To 5)
    px = P("デモの始値"): day0 = DateSerial(2026, 12, 1)
    For i = 0 To total - 1
        d = i \ perDay: t = i Mod perDay
        If t = 0 Then base = px: rw = 0
        tr = trends(d Mod 3)
        rw = rw + Gauss() * 6
        op = px
        cl = base + tr * t + 60 * Sin(2 * 3.14159265358979 * t / 90) + rw
        arr(i + 1, 1) = day0 + d + TimeSerial(8, 45 + t, 0)
        arr(i + 1, 2) = Round(op, 0)
        arr(i + 1, 5) = Round(cl, 0)
        arr(i + 1, 3) = Round(Application.Max(op, cl) + Abs(Gauss()) * 4, 0)
        arr(i + 1, 4) = Round(Application.Min(op, cl) - Abs(Gauss()) * 4, 0)
        px = cl
    Next i
    Set ws = ThisWorkbook.Worksheets(SH_BAR)
    ws.Cells.Clear
    ws.Range("A1:E1").Value = Array("日時", "始値", "高値", "安値", "終値")
    ws.Range("A1:E1").Font.Bold = True
    ws.Range("A2").Resize(total, 5).Value = arr
    ws.Range("A2").Resize(total, 1).NumberFormatLocal = "yyyy/mm/dd hh:mm"
    ws.Columns("A:E").AutoFit
    MsgBox "練習用の1分足を " & total & " 本作りました（3日分のくり返し：振れながら上げ／下げ／もみ合い）。" & vbCrLf & _
        "次に「② 検証する」を押してください。", vbInformation, "自動売買デモ"
End Sub

Private Function Gauss() As Double
    Dim u1 As Double, u2 As Double
    Do: u1 = Rnd: Loop While u1 <= 0.0000001
    u2 = Rnd
    Gauss = Sqr(-2 * Log(u1)) * Cos(2 * 3.14159265358979 * u2)
End Function

'---------------- 足データの読み込みと計算 ----------------
Private Function LoadBars() As Boolean
    Dim ws As Worksheet, r As Long, r0 As Long, last As Long, k As Long
    Dim cD As Long, cT As Long, cO As Long, cH As Long, cL As Long, cC As Long, v As Variant
    Set ws = ThisWorkbook.Worksheets(SH_BAR)
    r0 = CLng(P("足データの開始行"))
    cD = CLng(P("日付の列")): cT = CLng(P("時刻の列(0=日付の列に日時)"))
    cO = CLng(P("始値の列")): cH = CLng(P("高値の列")): cL = CLng(P("安値の列")): cC = CLng(P("終値の列"))
    last = ws.Cells(ws.Rows.Count, cC).End(xlUp).Row
    n = 0
    If last < r0 Then Exit Function
    ReDim dt(0 To last - r0), o(0 To last - r0), h(0 To last - r0), l(0 To last - r0), c(0 To last - r0)
    For r = r0 To last
        v = ws.Cells(r, cC).Value
        If IsNumeric(v) And Not IsEmpty(v) Then
            If CDbl(v) > 0 Then
                dt(k) = ToDt(ws.Cells(r, cD).Value)
                If cT > 0 Then dt(k) = Int(dt(k)) + ToTime(ws.Cells(r, cT).Value)
                o(k) = CDbl(ws.Cells(r, cO).Value): h(k) = CDbl(ws.Cells(r, cH).Value)
                l(k) = CDbl(ws.Cells(r, cL).Value): c(k) = CDbl(v)
                k = k + 1
            End If
        End If
    Next r
    n = k
    LoadBars = (n > 0)
End Function

Private Function ToDt(ByVal v As Variant) As Double
    If IsDate(v) Then
        ToDt = CDbl(CDate(v))
    ElseIf IsNumeric(v) Then
        ToDt = CDbl(v)
    Else
        ToDt = 0
    End If
End Function

Private Function ToTime(ByVal v As Variant) As Double
    If IsNumeric(v) Then
        ToTime = CDbl(v) - Int(CDbl(v))
    ElseIf IsDate(v) Then
        ToTime = CDbl(TimeValue(v))
    End If
End Function

Private Sub CalcIndicators()
    Dim i As Long, s As Double, nM As Long, nL As Long, kF As Double, kS As Double, kG As Double
    Dim eF As Double, eS As Double
    ReDim ma(0 To n - 1), ml(0 To n - 1), md(0 To n - 1), sg(0 To n - 1)
    nM = CLng(P("中期線(本)")): nL = CLng(P("長期線(本)"))
    SmaInto c, nM, ma
    SmaInto c, nL, ml
    kF = 2 / (P("MACD短期") + 1): kS = 2 / (P("MACD長期") + 1): kG = 2 / (P("MACDシグナル") + 1)
    For i = 0 To n - 1
        If i = 0 Then
            eF = c(0): eS = c(0)
        Else
            eF = eF + kF * (c(i) - eF): eS = eS + kS * (c(i) - eS)
        End If
        md(i) = eF - eS
        If i = 0 Then sg(i) = md(i) Else sg(i) = sg(i - 1) + kG * (md(i) - sg(i - 1))
    Next i
End Sub

Private Sub SmaInto(src() As Double, ByVal m As Long, dst() As Double)
    Dim i As Long, s As Double
    For i = 0 To n - 1
        s = s + src(i)
        If i >= m Then s = s - src(i - m)
        If i >= m - 1 Then dst(i) = s / m Else dst(i) = 0
    Next i
End Sub

Private Function FirstBar() As Long
    Dim a As Long
    a = CLng(P("長期線(本)"))
    a = Application.Max(a, CLng(P("MACD長期") + P("MACDシグナル")), CLng(P("損切り：安値を探す本数")), _
        CLng(P("中期線(本)") + P("中期線の向きを見る本数")))
    FirstBar = a + 1
End Function

'---------------- 合図の判定（確定した足 i で）----------------
' 戻り値：+1 買い / -1 売り / 0 なし。why に各条件の○×を入れる
Private Function SignalAt(ByVal i As Long, ByRef why As String) As Long
    Dim d As Long, k As Long, trend As Boolean, pb As Boolean, side As Boolean, cross As Boolean, nearOk As Boolean
    Dim nSlope As Long, nPb As Long, nearW As Double, farW As Double, txt As String
    SignalAt = 0: why = ""
    If i < FirstBar() Then why = "足がまだ足りません（" & FirstBar() & "本必要）": Exit Function
    nSlope = CLng(P("中期線の向きを見る本数")): nPb = CLng(P("押し目を探す本数"))
    nearW = P("押し目とみなす中期線からの距離(円)"): farW = P("中期線から離れすぎ(円)")
    For d = 1 To -1 Step -2
        If d = -1 And P("売り(ショート)も使う(1=使う)") <> 1 Then Exit For
        If d = 1 Then
            trend = (ma(i) > ma(i - nSlope)) And (ma(i) > ml(i))
            side = c(i) > ma(i)
            cross = (md(i) > sg(i)) And (md(i - 1) <= sg(i - 1))
        Else
            trend = (ma(i) < ma(i - nSlope)) And (ma(i) < ml(i))
            side = c(i) < ma(i)
            cross = (md(i) < sg(i)) And (md(i - 1) >= sg(i - 1))
        End If
        pb = False
        For k = i - nPb + 1 To i
            If d = 1 Then
                If l(k) <= ma(k) + nearW Then pb = True
            Else
                If h(k) >= ma(k) - nearW Then pb = True
            End If
        Next k
        nearOk = Abs(c(i) - ma(i)) <= farW
        txt = IIf(d = 1, "【買い】", "【売り】") & _
            "流れ" & OX(trend) & " 押し目" & OX(pb) & " 中期線の" & IIf(d = 1, "上", "下") & OX(side) & _
            " MACD" & IIf(d = 1, "GC", "DC") & "確定" & OX(cross) & " 離れすぎでない" & OX(nearOk)
        why = why & IIf(why = "", "", vbLf) & txt
        If trend And pb And side And cross And nearOk Then SignalAt = d: Exit Function
    Next d
End Function

Private Function OX(ByVal b As Boolean) As String
    OX = IIf(b, "○", "×")
End Function

'---------------- 仮想売買（全部の足を順に）----------------
' 終わったときの状態を返す（今の合図に使う）
Private Function Simulate(ByRef trades As Collection, ByRef calcOut As Variant) As String
    Dim i As Long, k As Long, pos As Long, pend As Long, lots As Long, entI As Long, firstI As Long
    Dim ent As Double, stp As Double, tp As Double, dist As Double, ex As Double, pnl As Double, dayPnl As Double
    Dim curDay As Double, dayStopped As Boolean, coolUntil As Long, banUntil As Long, banDir As Long
    Dim reason As String, why As String, s As Long, lastWhy As String, status As String
    Dim risk As Double, dayLim As Double, mult As Double, spr As Double, maxLot As Double, nLow As Long
    Dim buf As Double, maxStop As Double, rr As Double, macdExit As Boolean, coolN As Long, banN As Long

    risk = P("1回の許容損失(円)"): dayLim = P("1日の損失上限(円)"): mult = P("倍率(1円動いたときの1枚の損益)")
    spr = P("スプレッド・手数料(円)"): maxLot = P("最大ロット(枚)"): nLow = CLng(P("損切り：安値を探す本数"))
    buf = P("損切りの余裕(円)"): maxStop = P("損切り幅の上限(円)"): rr = P("利確倍率(損切り幅の何倍)")
    macdExit = (P("MACDの逆クロスで手じまい(1=する)") = 1)
    coolN = CLng(P("損切り後に待つ本数")): banN = CLng(P("損切り後に逆方向を禁止する本数"))

    Set trades = New Collection
    ReDim calcOut(1 To n, 1 To 12)
    coolUntil = -1: banUntil = -1: curDay = -1
    For i = 0 To n - 1
        status = ""
        If Int(dt(i)) <> curDay Then curDay = Int(dt(i)): dayPnl = 0: dayStopped = False
        ' 1) 前の足の合図 → この足の始値で入る
        If pend <> 0 And pos = 0 Then
            ent = o(i)
            If pend = 1 Then
                stp = l(i - 1)
                For k = i - nLow To i - 1
                    If l(k) < stp Then stp = l(k)
                Next k
                stp = stp - buf
            Else
                stp = h(i - 1)
                For k = i - nLow To i - 1
                    If h(k) > stp Then stp = h(k)
                Next k
                stp = stp + buf
            End If
            dist = (ent - stp) * pend
            If dist <= 0 Then
                status = "見送り：始値が損切りの外"
            ElseIf dist > maxStop Then
                status = "見送り：損切り幅 " & Format(dist, "0") & "円が上限を超える"
            Else
                lots = Int(risk / ((dist + spr) * mult))
                If lots > maxLot Then lots = maxLot
                If lots < 1 Then
                    status = "見送り：許容損失では1枚も持てない"
                Else
                    pos = pend: entI = i: tp = ent + pend * dist * rr
                    status = IIf(pos = 1, "買い", "売り") & " " & lots & "枚 @" & Format(ent, "#,##0") & _
                        "（損切り " & Format(stp, "#,##0") & "・利確 " & Format(tp, "#,##0") & "）"
                    calcOut(i + 1, 11) = IIf(pos = 1, ent, CVErr(xlErrNA))
                    calcOut(i + 1, 12) = IIf(pos = -1, ent, CVErr(xlErrNA))
                End If
            End If
            pend = 0
        End If
        ' 2) 持っているなら、この足で損切り・利確・手じまい
        If pos <> 0 Then
            reason = ""
            If pos = 1 Then
                If i > entI And o(i) <= stp Then
                    ex = o(i): reason = "損切り（窓）"
                ElseIf l(i) <= stp Then
                    ex = stp: reason = "損切り"
                ElseIf h(i) >= tp Then
                    ex = tp: reason = "利確"
                ElseIf macdExit And md(i) < sg(i) And md(i - 1) >= sg(i - 1) Then
                    ex = c(i): reason = "MACDの逆クロス"
                End If
            Else
                If i > entI And o(i) >= stp Then
                    ex = o(i): reason = "損切り（窓）"
                ElseIf h(i) >= stp Then
                    ex = stp: reason = "損切り"
                ElseIf l(i) <= tp Then
                    ex = tp: reason = "利確"
                ElseIf macdExit And md(i) > sg(i) And md(i - 1) <= sg(i - 1) Then
                    ex = c(i): reason = "MACDの逆クロス"
                End If
            End If
            If reason <> "" Then
                pnl = ((ex - ent) * pos - spr) * lots * mult
                dayPnl = dayPnl + pnl
                trades.Add Array(dt(entI), IIf(pos = 1, "買い", "売り"), ent, lots, stp, tp, dt(i), ex, reason, pnl, dayPnl)
                If pnl < 0 Then coolUntil = i + coolN: banUntil = i + banN: banDir = -pos
                If dayPnl <= -dayLim Then dayStopped = True
                status = status & IIf(status = "", "", "／") & reason & " " & Format(pnl, "+#,##0;-#,##0") & "円"
                pos = 0
            End If
        End If
        ' 3) 持っていなければ、この足（確定）で合図を見る
        If pos = 0 Then
            s = SignalAt(i, why)
            lastWhy = why
            If dayStopped Then
                If s <> 0 Then status = status & IIf(status = "", "", "／") & "合図あり→1日の損失上限で見送り"
                s = 0
            ElseIf i <= coolUntil And s <> 0 Then
                status = status & IIf(status = "", "", "／") & "合図あり→損切り後の待ち"
                s = 0
            ElseIf i <= banUntil And s = banDir And s <> 0 Then
                status = status & IIf(status = "", "", "／") & "合図あり→ドテン禁止"
                s = 0
            End If
            If s <> 0 Then
                pend = s
                status = status & IIf(status = "", "", "／") & "合図：" & IIf(s = 1, "買い", "売り") & "（次の足の始値で）"
            End If
        End If
        calcOut(i + 1, 1) = dt(i): calcOut(i + 1, 2) = o(i): calcOut(i + 1, 3) = h(i)
        calcOut(i + 1, 4) = l(i): calcOut(i + 1, 5) = c(i)
        calcOut(i + 1, 6) = IIf(ma(i) = 0, CVErr(xlErrNA), Round(ma(i), 1))
        calcOut(i + 1, 7) = IIf(ml(i) = 0, CVErr(xlErrNA), Round(ml(i), 1))
        calcOut(i + 1, 8) = Round(md(i), 2): calcOut(i + 1, 9) = Round(sg(i), 2)
        calcOut(i + 1, 10) = status
        If IsEmpty(calcOut(i + 1, 11)) Then calcOut(i + 1, 11) = CVErr(xlErrNA)
        If IsEmpty(calcOut(i + 1, 12)) Then calcOut(i + 1, 12) = CVErr(xlErrNA)
    Next i
    ' 最後の足の時点の状態
    If pos <> 0 Then
        Simulate = "保有中：" & IIf(pos = 1, "買い", "売り") & " " & lots & "枚 @" & Format(ent, "#,##0") & _
            "　損切り " & Format(stp, "#,##0") & "・利確 " & Format(tp, "#,##0") & "　（今の終値 " & Format(c(n - 1), "#,##0") & "）"
    ElseIf pend <> 0 Then
        Simulate = "合図：" & IIf(pend = 1, "買い", "売り") & "（次の足の始値で入る）" & vbLf & lastWhy
    ElseIf dayStopped Then
        Simulate = "今日は終わり：1日の損失上限（" & Format(dayLim, "#,##0") & "円）に来ました"
    Else
        Simulate = "合図なし（待つ）" & vbLf & lastWhy
    End If
    Simulate = Simulate & vbLf & "今日の損益 " & Format(dayPnl, "+#,##0;-#,##0;0") & "円"
End Function

'---------------- ② 検証する ----------------
Public Sub RunBacktest()
    RunCore True
End Sub

'---------------- ③ 今の合図 ----------------
Public Sub CheckNow()
    RunCore False
End Sub

Private Sub RunCore(ByVal showMsg As Boolean)
    Dim trades As Collection, calcOut As Variant, st As String, t As Variant, i As Long
    Dim ws As Worksheet, arr() As Variant, wins As Long, losses As Long, total As Double
    Dim peak As Double, eq As Double, dd As Double, streak As Long, maxStreak As Long, sumW As Double, sumL As Double
    On Error GoTo EH
    Application.ScreenUpdating = False
    LoadSettings
    If Not LoadBars() Then
        Application.ScreenUpdating = True
        MsgBox "「足データ」シートに足がありません。①「デモの足を作る」を押すか、1分足を入れてください。", vbExclamation
        Exit Sub
    End If
    CalcIndicators
    st = Simulate(trades, calcOut)

    ' 計算シート
    Set ws = ThisWorkbook.Worksheets(SH_CALC)
    ws.Cells.Clear
    ws.Range("A1:L1").Value = Array("日時", "始値", "高値", "安値", "終値", "中期線", "長期線", "MACD", "シグナル", "この足でのこと", "買い印", "売り印")
    ws.Range("A1:L1").Font.Bold = True
    ws.Range("A2").Resize(n, 12).Value = calcOut
    ws.Range("A2").Resize(n, 1).NumberFormatLocal = "yyyy/mm/dd hh:mm"
    ws.Columns("A:I").AutoFit

    ' 取引シート
    Set ws = ThisWorkbook.Worksheets(SH_TRD)
    ws.Cells.Clear
    ws.Range("A1:K1").Value = Array("入った時刻", "方向", "入った値段", "枚数", "損切り", "利確", "出た時刻", "出た値段", "理由", "損益(円)", "その日の累計(円)")
    ws.Range("A1:K1").Font.Bold = True
    If trades.Count > 0 Then
        ReDim arr(1 To trades.Count, 1 To 11)
        i = 0
        For Each t In trades
            i = i + 1
            arr(i, 1) = t(0): arr(i, 2) = t(1): arr(i, 3) = t(2): arr(i, 4) = t(3)
            arr(i, 5) = Round(t(4), 0): arr(i, 6) = Round(t(5), 0): arr(i, 7) = t(6): arr(i, 8) = Round(t(7), 0)
            arr(i, 9) = t(8): arr(i, 10) = Round(t(9), 0): arr(i, 11) = Round(t(10), 0)
            eq = eq + t(9)
            If eq > peak Then peak = eq
            If peak - eq > dd Then dd = peak - eq
            If t(9) > 0 Then
                wins = wins + 1: sumW = sumW + t(9): streak = 0
            Else
                losses = losses + 1: sumL = sumL + t(9): streak = streak + 1
                If streak > maxStreak Then maxStreak = streak
            End If
        Next t
        total = eq
        ws.Range("A2").Resize(trades.Count, 11).Value = arr
        ws.Range("A2").Resize(trades.Count, 1).NumberFormatLocal = "mm/dd hh:mm"
        ws.Range("G2").Resize(trades.Count, 1).NumberFormatLocal = "mm/dd hh:mm"
        ws.Range("C2:F" & trades.Count + 1).NumberFormatLocal = "#,##0"
        ws.Range("H2:H" & trades.Count + 1).NumberFormatLocal = "#,##0"
        ws.Range("J2:K" & trades.Count + 1).NumberFormatLocal = "+#,##0;[赤]-#,##0;0"
    End If
    ws.Columns("A:K").AutoFit

    ' 集計シート
    Set ws = ThisWorkbook.Worksheets(SH_SUM)
    ws.Range("A3:H40").Clear
    ws.Range("A4").Value = "今の状態（最後の足 " & Format(dt(n - 1), "mm/dd hh:mm") & "）"
    ws.Range("A4").Font.Bold = True
    ws.Range("A5").Value = st
    ws.Range("A5:H5").Merge
    ws.Range("A5").WrapText = True
    ws.Rows(5).RowHeight = 80
    ws.Range("A5").VerticalAlignment = xlTop
    If Left$(st, 3) = "合図：" Then
        ws.Range("A5").Interior.Color = IIf(InStr(st, "買い") > 0, RGB(227, 243, 232), RGB(251, 228, 225))
    Else
        ws.Range("A5").Interior.Color = RGB(245, 245, 242)
    End If
    ws.Range("A7").Value = "検証の結果（足 " & n & " 本・" & Format(dt(0), "mm/dd") & "～" & Format(dt(n - 1), "mm/dd") & "）"
    ws.Range("A7").Font.Bold = True
    PutRow ws, 8, "取引の回数", trades.Count
    PutRow ws, 9, "勝ち／負け", wins & " ／ " & losses
    PutRow ws, 10, "勝率", IIf(trades.Count > 0, Format(wins / Application.Max(1, trades.Count), "0%"), "-")
    PutRow ws, 11, "損益の合計(円)", Round(total, 0)
    PutRow ws, 12, "平均の勝ち(円)", IIf(wins > 0, Round(sumW / Application.Max(1, wins), 0), "-")
    PutRow ws, 13, "平均の負け(円)", IIf(losses > 0, Round(sumL / Application.Max(1, losses), 0), "-")
    PutRow ws, 14, "最大の連敗", maxStreak
    PutRow ws, 15, "最大の落ち込み(円)", Round(-dd, 0)
    ws.Range("B8:B15").HorizontalAlignment = xlRight
    ws.Range("B11,B12,B13,B15").NumberFormatLocal = "+#,##0;[赤]-#,##0;0"
    ws.Range("A17").Value = "※ デモです。注文は出しません。過去の足での結果は、これからの結果を約束しません。"
    ws.Range("A17").Font.Color = RGB(150, 60, 50)
    ws.Columns("A").ColumnWidth = 22
    ws.Columns("B").ColumnWidth = 16
    DrawChart
    Application.ScreenUpdating = True
    If showMsg Then
        ws.Activate
        MsgBox "検証しました：" & trades.Count & "回・勝ち " & wins & "・損益 " & Format(total, "+#,##0;-#,##0;0") & "円" & vbCrLf & _
            "1回ずつの中身は「取引」、足ごとの判断は「計算」シートにあります。", vbInformation, "自動売買デモ"
    End If
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "止まりました：" & Err.Description, vbExclamation, "自動売買デモ"
End Sub

Private Sub PutRow(ws As Worksheet, ByVal r As Long, ByVal label As String, ByVal v As Variant)
    ws.Cells(r, 1).Value = label
    ws.Cells(r, 2).Value = v
End Sub

'---------------- グラフ（終値・中期線・長期線・売買の印）----------------
Private Sub DrawChart()
    Dim ws As Worksheet, cs As Worksheet, co As ChartObject, ch As Chart, last As Long, i As Long
    Set ws = ThisWorkbook.Worksheets(SH_SUM)
    Set cs = ThisWorkbook.Worksheets(SH_CALC)
    For Each co In ws.ChartObjects
        co.Delete
    Next co
    last = n + 1
    Set co = ws.ChartObjects.Add(ws.Range("D7").Left, ws.Range("D7").Top, 640, 300)
    Set ch = co.Chart
    ch.ChartType = xlLine
    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop
    AddSeries ch, cs, "終値", 5, last, RGB(40, 40, 40), False
    AddSeries ch, cs, "中期線", 6, last, RGB(47, 93, 158), False
    AddSeries ch, cs, "長期線", 7, last, RGB(200, 60, 50), False
    AddSeries ch, cs, "買い", 11, last, RGB(31, 122, 77), True
    AddSeries ch, cs, "売り", 12, last, RGB(192, 57, 43), True
    ch.HasTitle = True
    ch.ChartTitle.Text = "終値と売買の印（▲買い・▼売り）"
    ch.Axes(xlCategory).CategoryType = xlCategoryScale   ' 日時を日付の目盛りにしない（1日に固まるため）
    ch.Axes(xlCategory).TickLabels.NumberFormat = "mm/dd hh:mm"
    ch.Axes(xlCategory).TickLabelSpacing = Application.Max(1, n \ 8)
    ch.Axes(xlValue).MinimumScaleIsAuto = True
    ch.HasLegend = True
    ch.Legend.Position = xlLegendPositionBottom
End Sub

Private Sub AddSeries(ch As Chart, cs As Worksheet, ByVal nm As String, ByVal col As Long, ByVal last As Long, _
        ByVal clr As Long, ByVal markerOnly As Boolean)
    Dim s As Series
    Set s = ch.SeriesCollection.NewSeries
    s.Name = nm
    s.Values = cs.Range(cs.Cells(2, col), cs.Cells(last, col))
    s.XValues = cs.Range(cs.Cells(2, 1), cs.Cells(last, 1))
    If markerOnly Then
        s.ChartType = xlLineMarkers
        s.Format.Line.Visible = msoFalse
        s.MarkerStyle = IIf(nm = "買い", xlMarkerStyleTriangle, xlMarkerStyleDiamond)
        s.MarkerSize = 9
        s.MarkerBackgroundColor = clr
        s.MarkerForegroundColor = clr
    Else
        s.Format.Line.ForeColor.RGB = clr
        s.Format.Line.Weight = IIf(nm = "終値", 1.25, 1.5)
        s.MarkerStyle = xlMarkerStyleNone
    End If
End Sub

'---------------- ④⑤ 監視（一定の間隔で「今の合図」）----------------
Public Sub StartWatch()
    LoadSettings
    StopWatch
    gLastSigKey = ""
    WatchTick
    MsgBox "監視を始めました（" & P("監視の間隔(秒)") & "秒ごと）。止めるときは「⑤ 監視停止」。" & vbCrLf & _
        "新しい合図が出ると、音と画面の下の表示で知らせます。注文は出しません。", vbInformation, "自動売買デモ"
End Sub

Public Sub WatchTick()
    Dim st As String, key As String
    RunCore False
    If n = 0 Then GoTo Resched
    st = CStr(ThisWorkbook.Worksheets(SH_SUM).Range("A5").Value)
    If Left$(st, 3) = "合図：" Then
        key = Format(dt(n - 1), "yyyymmddhhnn") & Left$(st, 6)
        If key <> gLastSigKey Then
            gLastSigKey = key
            Beep
            Application.StatusBar = "【新しい合図】" & Format(dt(n - 1), "hh:mm") & " " & Split(st, vbLf)(0)
        End If
    End If
Resched:
    gNextWatch = Now + TimeSerial(0, 0, CLng(P("監視の間隔(秒)")))
    Application.OnTime gNextWatch, "WatchTick"
End Sub

Public Sub StopWatch()
    On Error Resume Next
    If gNextWatch <> 0 Then Application.OnTime gNextWatch, "WatchTick", , False
    gNextWatch = 0
    Application.StatusBar = False
    On Error GoTo 0
End Sub
