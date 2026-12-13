Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports Autodesk.Civil.ApplicationServices
Imports Autodesk.Civil.DatabaseServices
Imports System.IO
Imports Microsoft.Office.Interop
Imports Microsoft.Office.Interop.Word

Imports Application = Autodesk.AutoCAD.ApplicationServices.Application
Public Class ImportPoint
    '=============================================================================================
    'отрисовка полигона на основе соординат точек из таблицы Excel (1 - номер точки,2-X,3-Y,4-имя блока)    '
    <CommandMethod("ReadCoordParcelByExcel")>
    Public Sub ReadCoordParcelByExcel()
        Dim docCol As Autodesk.AutoCAD.ApplicationServices.DocumentCollection = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager
        Dim acDoc As Autodesk.AutoCAD.ApplicationServices.Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim acCurDb As Database = acDoc.Database
        Dim Ed As Autodesk.AutoCAD.EditorInput.Editor = docCol.MdiActiveDocument.Editor
        Dim CivilDoc As CivilDocument = Autodesk.Civil.ApplicationServices.CivilApplication.ActiveDocument()
        Try
            Dim strDWGName As String = acDoc.Name
            Dim objBase As Object = Application.GetSystemVariable("DWGTITLED")
            If System.Convert.ToInt16(objBase) > 0 Then
                Dim obj1 As Object = Application.GetSystemVariable("DBMOD")
                If Not (System.Convert.ToInt16(obj1) = 0) Then
                    acDoc.Database.SaveAs(strDWGName, True, DwgVersion.Current, acDoc.Database.SecurityParameters)
                End If
            End If
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
        End Try
        'находим все директории с файлами
        Dim myPath As System.Reflection.Assembly = System.Reflection.Assembly.GetExecutingAssembly() 'патч к сборке
        Dim PathFile As String = myPath.Location 'строка путь к файлу со сборкой
        'отделяем имя файла от папки
        Dim parentPatch1 As String = IO.Directory.GetParent(PathFile).FullName
        'определяем имя родительской папки для папки где находится сборка
        Dim parentPatch2 As String = IO.Directory.GetParent(parentPatch1).FullName
        Dim PutchTables As String = "d:\AutodeskCivilTools\FileResources\Sample\" 'пути для шаблона к образцам блоков
        If IO.Directory.Exists(parentPatch2 & "\FileResources\Sample\") Then
            PutchTables = parentPatch2 & "\FileResources\Sample\"
        End If
        Dim ArrayTemplates As String() = Nothing
        Dim CountArrayTemplates As Integer = 0
        Dim PutchTemplateFile As String = ""
        'читаем шаблоны условных знаков
        If IO.Directory.Exists(PutchTables) = True Then
            Try
                For Each fileDWG As String In Directory.GetFiles(PutchTables)
                    'читаем расширение
                    Dim ext As String = Path.GetExtension(fileDWG)
                    If ext Like ".dwg" Then
                        Dim tr1 As Transaction = HostApplicationServices.WorkingDatabase.TransactionManager.StartTransaction()
                        Using tr1
                            Dim acBlkTbl As BlockTable = tr1.GetObject(acCurDb.BlockTableId, OpenMode.ForRead)
                            If acBlkTbl.Has("PROJECT_POINT") = False Then
                                Dim boolCopyBlk As Boolean = CadastralBlockStyle.CopyBlockReferenceByDestDraw(fileDWG, "PROJECT_POINT")
                                If boolCopyBlk = True Then
                                    tr1.Commit()
                                    Exit For
                                End If
                            End If
                        End Using
                    End If
                Next
            Catch ex As IOException
            Catch ex As UnauthorizedAccessException
            Catch ex As ArgumentException
            End Try
        Else
            MsgBox("Файл шаблона не найден. Макро превано!!!")
            Exit Sub
        End If
        Dim tr As Transaction = HostApplicationServices.WorkingDatabase.TransactionManager.StartTransaction()
        Try
            Using tr
                Dim acBlkTbl As BlockTable
                acBlkTbl = tr.GetObject(acCurDb.BlockTableId, OpenMode.ForRead)
                Dim acBlkTblRec As BlockTableRecord
                acBlkTblRec = tr.GetObject(acBlkTbl(BlockTableRecord.ModelSpace),
                                      OpenMode.ForWrite)
                '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                'Выбираем файл
                Dim ArrayDataWrite As String(,) = Nothing
                Dim CountArrayDataWrite As Integer = 0
                Dim opFile As New System.Windows.Forms.OpenFileDialog()
                opFile.InitialDirectory = "c:\"
                opFile.Filter = "Excel files (*.xlsx)|*.xlsx"
                opFile.RestoreDirectory = True
                opFile.ShowDialog()
                Dim fFile1 As String = opFile.FileName
                If IsNothing(fFile1) = True Then Exit Sub
                If fFile1.Trim.Length = 0 Then Exit Sub
                Dim xlApp As Excel.Application = Nothing
                Dim xlBook As Excel.Workbook = Nothing
                Dim xlSheets As Excel.Worksheet = Nothing
                xlApp = CreateObject("Excel.Application")
                xlBook = xlApp.Workbooks.Open(fFile1)
                Dim xlsheet As Excel.Worksheet
                xlsheet = xlBook.Worksheets.Item(1) 'делаем ссылку на этот лист
                Dim ArrayData As String(,) = Nothing
                Dim CountArrayData As Integer = 0
                Dim ErrCount As Integer = 0
                'запрос на обработку всей выбранной полилинии или только ее части
                Dim pIntOpts As PromptKeywordOptions = New PromptKeywordOptions("")
                pIntOpts.Message = vbCrLf & "Поменять местами X,Y? "
                pIntOpts.Keywords.Add("Да")
                pIntOpts.Keywords.Add("Нет")
                pIntOpts.Keywords.Default = "Нет"
                pIntOpts.AllowNone = True
                Dim pIntRes As PromptResult = acDoc.Editor.GetKeywords(pIntOpts)

                Dim boolInsBlk As Boolean = False
                If acBlkTbl.Has("PROJECT_POINT") = True Then
                    boolInsBlk = True
                End If
                For indRows As Integer = 1 To xlsheet.Rows.Count - 1
                    Dim flag As Boolean = False
                    Dim NumPoint As String = xlsheet.Cells(indRows, 1).value
                    If IsNothing(NumPoint) = True Then
                        NumPoint = ""
                    End If
                    Dim x1 As String = xlsheet.Cells(indRows, 2).value
                    If IsNothing(x1) = True Then
                        x1 = ""
                    End If
                    x1 = x1.Replace(",", ".")
                    Dim y1 As String = xlsheet.Cells(indRows, 3).value
                    If IsNothing(y1) = True Then
                        y1 = ""
                    End If
                    y1 = y1.Replace(",", ".")
                    Dim desk As String = xlsheet.Cells(indRows, 4).value
                    If IsNothing(desk) = True Then
                        desk = ""
                    End If
                    If x1.Trim.Length > 0 And y1.Trim.Length > 0 Then
                        ReDim Preserve ArrayData(3, CountArrayData)
                        ArrayData(0, CountArrayData) = NumPoint
                        If pIntRes.StringResult Like "Нет" Then
                            ArrayData(1, CountArrayData) = x1
                            ArrayData(2, CountArrayData) = y1
                        Else
                            ArrayData(1, CountArrayData) = y1
                            ArrayData(2, CountArrayData) = x1
                        End If
                        ArrayData(3, CountArrayData) = desk
                        CountArrayData += 1
                        ErrCount = 0
                    Else
                        If ErrCount > 20 Then
                            Exit For
                        Else
                            If IsArray(ArrayData) = True Then
                                If ArrayData.GetUpperBound(1) > 0 Then
                                    Dim acPoly As Polyline = New Polyline()
                                    acPoly.SetDatabaseDefaults()
                                    For i As Integer = 0 To ArrayData.GetUpperBound(1)
                                        Try
                                            Dim x As Double = Val(ArrayData(2, i))
                                            Dim y As Double = Val(ArrayData(1, i))
                                            acPoly.AddVertexAt(i, New Point2d(x, y), 0, 0, 0)
                                            Dim NamePoint As String = ArrayData(0, i)
                                            If boolInsBlk = True Then
                                                If NamePoint.Trim.Length > 0 Then
                                                    Dim blk As BlockReference = AcadFunction.FuncInsertDrawingBlk(New Point3d(x, y, 0), "PROJECT_POINT")
                                                    Dim ArrayAttrib As String(,) = Nothing
                                                    ReDim ArrayAttrib(1, 0)
                                                    ArrayAttrib(0, 0) = "NUM_GEOPOINT"
                                                    ArrayAttrib(1, 0) = NamePoint
                                                    Dim boolInsAttarib As Boolean = AcadFunction.FuncWriteAllBlockAttr(blk, ArrayAttrib)
                                                End If
                                            End If
                                        Catch ex As System.Exception
                                        End Try
                                    Next i
                                    acBlkTblRec.AppendEntity(acPoly)
                                    tr.AddNewlyCreatedDBObject(acPoly, True)
                                    Erase ArrayData
                                    CountArrayData = 0
                                End If
                            End If
                            ErrCount += 1
                        End If
                    End If
                Next indRows
                tr.Commit()
                xlBook.Close()
                xlsheet = Nothing
                xlBook = Nothing
                xlApp.Quit()
                xlApp = Nothing
            End Using
        Catch ex As Exception
        End Try
    End Sub
End Class
