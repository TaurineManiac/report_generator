' Постобработка .docx в Microsoft Word (вызывается из generate.py):
'  1) таблица, перешедшая на следующую страницу, разрезается по границе
'     страницы; над продолжением ставится «Продолжение таблицы N» (без
'     абзацного отступа, «прилеплено» к таблице) и повторяется головка;
'  2) обновляются поля (номера страниц в содержании).
' Запуск: cscript //nologo word_postprocess.vbs <путь.docx>
Option Explicit

Const wdParagraph = 4
Const wdActiveEndPageNumber = 3

Dim w, d, re, i, j, t, nt, sep, num, prevPage, pg, guard, hdr, r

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
    If num <> "" And t.Rows.Count > 2 Then
        prevPage = StartPage(t.Rows(1).Range)
        For j = 2 To t.Rows.Count
            pg = StartPage(t.Rows(j).Range)
            If pg <> prevPage Then
                ' копия головки вставляется перед строкой j и становится
                ' первой строкой продолжения
                Set hdr = t.Rows(1).Range
                Set r = t.Rows(j).Range
                r.Collapse 1
                r.FormattedText = hdr.FormattedText
                Set nt = t.Split(j)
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
                d.Repaginate
                Exit For
            End If
        Next
    End If
    i = i + 1
Loop

d.Fields.Update
d.Repaginate
d.Fields.Update
WScript.Echo "pages: " & d.ComputeStatistics(2)
d.Save
d.Close False
w.Quit
