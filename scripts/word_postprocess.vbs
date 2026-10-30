' Постобработка .docx в Microsoft Word (вызывается из generate.py):
'  1) таблица, перешедшая на следующую страницу, разрезается по границе
'     страницы; над продолжением ставится «Продолжение таблицы N» (без
'     абзацного отступа, «прилеплено» к таблице) и повторяется головка;
'  2) если на первой странице таблицы помещаются только подпись и головка
'     (или головка и одна строка), разрезать нечего: подпись и таблица
'     переносятся на следующую страницу целиком – иначе головка
'     продублируется в продолжении и место будет потрачено впустую;
'  3) симметрично: продолжение не может состоять меньше чем из двух
'     строк данных – при необходимости точка разреза сдвигается раньше;
'  4) обновляются поля (номера страниц в содержании);
'  5) проверяется заполнение страниц: если контент страницы заканчивается
'     в первой четверти текстовой области, выводится предупреждение
'     («капля» текста – такие хвосты нужно дописывать или переверстывать).
' Запуск: cscript //nologo word_postprocess.vbs <путь.docx>
Option Explicit

Const wdParagraph = 4
Const wdActiveEndPageNumber = 3
Const wdVerticalPositionRelativeToPage = 6
Const MIN_FIRST = 4      ' разрыв не раньше 4-й строки: на первой странице головка + минимум 2 строки данных
Const MIN_LAST = 2       ' в продолжении минимум 2 строки данных
Const TOP_MARGIN_PT = 56.7   ' 20 мм
Const TEXT_HEIGHT_PT = 728.5 ' 257 мм

Dim w, d, re, i, j, t, nt, sep, num, prevPage, pg, guard, hdr, r
Dim moved, jsplit, lp, k, p1, p2, vr, vpos, fill

Function StartPage(rng)
    Dim x
    Set x = rng.Duplicate
    x.Collapse 1
    StartPage = x.Information(wdActiveEndPageNumber)
End Function

Function TableNumber(tbl)
    Dim p, m
    TableNumber = ""
    Set p = tbl.Range.Previous(wdParagraph, 1)
    If p Is Nothing Then Exit Function
    Set m = re.Execute(p.Text)
    If m.Count > 0 Then TableNumber = m(0).SubMatches(1)
End Function

' перенос подписи и таблицы на следующую страницу (без разреза)
Sub PushTable(tbl)
    tbl.Range.Previous(wdParagraph, 1).ParagraphFormat.PageBreakBefore = True
End Sub

' разрез таблицы перед строкой jsplit с оформлением продолжения
Sub SplitTableAt(tbl, jsplit, num)
    Dim hdr, r, nt, sep
    ' копия головки вставляется перед строкой jsplit и становится
    ' первой строкой продолжения
    Set hdr = tbl.Rows(1).Range
    Set r = tbl.Rows(jsplit).Range
    r.Collapse 1
    r.FormattedText = hdr.FormattedText
    Set nt = tbl.Split(jsplit)
    ' головка продолжения не остаётся одна внизу страницы
    nt.Rows(1).Range.ParagraphFormat.KeepWithNext = True
    Set sep = nt.Range.Previous(wdParagraph, 1)
    sep.InsertBefore "Продолжение таблицы " & num
    With sep.ParagraphFormat
        .LeftIndent = 0
        .FirstLineIndent = 0
        .Alignment = 0
        .SpaceBefore = 0
        .SpaceAfter = 0
        .KeepWithNext = True
    End With
    sep.Font.Bold = False
    sep.Font.Italic = False
    sep.Font.Name = "Times New Roman"
    sep.Font.Size = 14
End Sub

Set re = New RegExp
re.Pattern = "^(Продолжение таблицы|Таблица)\s+([0-9]+(\.[0-9]+)*)"

Set w = CreateObject("Word.Application")
w.Visible = False
w.DisplayAlerts = 0
Set d = w.Documents.Open(WScript.Arguments(0), False, False)
d.Repaginate

i = 1
guard = 0
Do While i <= d.Tables.Count And guard < 1000
    guard = guard + 1
    Set t = d.Tables(i)
    num = TableNumber(t)
    moved = False
    If num <> "" And t.Rows.Count > 2 Then
        prevPage = StartPage(t.Rows(1).Range)
        For j = 2 To t.Rows.Count
            pg = StartPage(t.Rows(j).Range)
            If pg <> prevPage Then
                If j < MIN_FIRST Then
                    PushTable t
                    moved = True
                Else
                    jsplit = j
                    If t.Rows.Count - j + 1 < MIN_LAST Then
                        jsplit = t.Rows.Count - MIN_LAST + 1
                    End If
                    If jsplit < MIN_FIRST Then
                        PushTable t
                        moved = True
                    Else
                        SplitTableAt t, jsplit, num
                        d.Repaginate
                    End If
                End If
                Exit For
            End If
        Next
    End If
    If moved Then
        ' перенесённую таблицу проверяем заново: она может снова
        ' не поместиться на одной странице
        d.Repaginate
    Else
        i = i + 1
    End If
Loop

d.Fields.Update
d.Repaginate
d.Fields.Update
d.Repaginate
WScript.Echo "pages: " & d.ComputeStatistics(2)

' контроль заполнения страниц: «капля» в конце раздела – меньше
' четверти текстовой области (последняя страница документа не считается)
lp = d.ComputeStatistics(2)
For k = 1 To lp - 1
    p1 = d.GoTo(1, 1, k).Start
    p2 = d.GoTo(1, 1, k + 1).Start - 1
    If p2 - p1 > 10 Then  ' пустые листы под бланк задания пропускаем
        Set vr = d.Range(p2, p2)
        vpos = vr.Information(wdVerticalPositionRelativeToPage)
        fill = (vpos - TOP_MARGIN_PT) / TEXT_HEIGHT_PT
        If fill < 0.25 Then
            WScript.Echo "warning: page " & k & " filled " & Int(fill * 100) & "%"
        End If
    End If
Next

d.Save
d.Close False
w.Quit
