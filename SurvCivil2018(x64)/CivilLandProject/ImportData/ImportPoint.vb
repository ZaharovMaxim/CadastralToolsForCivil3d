Option Strict On

Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports CadastralTools
Imports PsData = Autodesk.Aec.PropertyData.DatabaseServices
Imports Application = Autodesk.AutoCAD.ApplicationServices.Application
Imports System.IO

Public Class ImportPoint
    <CommandMethod("ImportCadastralPoint")>
    Public Sub ImportCadastralPoint()
        Dim doc = Application.DocumentManager.MdiActiveDocument
        Try
            Dim directory = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
            Using form As New FormImportPoint(directory)
                If Application.ShowModalDialog(form) <> System.Windows.Forms.DialogResult.OK Then Return
                Dim result = DrawPoints(doc.Database, form.Data, form.Block, form.DrawLines)
                doc.Editor.WriteMessage(vbLf & result)
            End Using
        Catch ex As System.Exception
            doc.Editor.WriteMessage(vbLf & "Импорт отменён. " & ex.Message)
            Application.ShowAlertDialog("Импорт отменён." & vbCrLf & ex.Message)
        End Try
    End Sub

    ' Один импорт — одна транзакция. При любой ошибке не оставляем часть файла в чертеже.
    Friend Shared Function DrawPoints(db As Database, data As ImportPointFile, block As ImportPointBlock, drawLines As Boolean) As String
        Dim countBlocks As Integer = 0, countLines As Integer = 0
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim table = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
            Dim model = DirectCast(tr.GetObject(table(BlockTableRecord.ModelSpace), OpenMode.ForWrite), BlockTableRecord)
            Dim layer = db.Clayer
            Dim style As StyleCadastralBlock = Nothing
            Dim definitionId As ObjectId = ObjectId.Null, psId As ObjectId = ObjectId.Null
            Dim attributes As New List(Of AttributeDefinition)
            If block IsNot Nothing Then
                block.ValidateHeaders(data.Headers)
                style = PrepareBlock(db, table, block)
                definitionId = table(block.Name)
                Dim definition = DirectCast(tr.GetObject(definitionId, OpenMode.ForRead), BlockTableRecord)
                For Each id As ObjectId In definition
                    Dim att = TryCast(tr.GetObject(id, OpenMode.ForRead), AttributeDefinition)
                    If att IsNot Nothing AndAlso Not att.Constant Then attributes.Add(att)
                Next
                For Each header In data.Headers
                    If block.Tags.Contains(header) AndAlso Not attributes.Any(Function(a) String.Equals(a.Tag, header, StringComparison.OrdinalIgnoreCase)) Then
                        Throw ImportPointFile.RowError(1, $"В блоке {block.Name} в DWG отсутствует изменяемый атрибут «{header}».")
                    End If
                Next
                If block.Defaults.Count > 0 Then
                    psId = FuncPropertySet.FuncCreateTablePSByXML(block.XmlFile, block.PropertyTable)
                    If psId.IsNull Then Throw New InvalidOperationException($"Не удалось создать PropertySet «{block.PropertyTable}».")
                End If
            End If

            For Each group In data.Groups
                Dim sourceRow As Integer = group.Points(0).RowNumber
                Try
                    If drawLines AndAlso group.Points.Count >= 2 Then
                        Using pl As New Polyline(group.Points.Count)
                            pl.SetDatabaseDefaults(db)
                            pl.LayerId = layer
                            For Each point In group.Points
                                sourceRow = point.RowNumber
                                ' Геодезический Y соответствует X AutoCAD, геодезический X — Y AutoCAD.
                                pl.AddVertexAt(pl.NumberOfVertices, New Point2d(point.Y, point.X), 0, 0, 0)
                            Next
                            pl.Closed = group.Closed
                            model.AppendEntity(pl)
                            tr.AddNewlyCreatedDBObject(pl, True)
                            countLines += 1
                        End Using
                    End If
                    If block Is Nothing Then Continue For
                    For Each point In group.Points
                        sourceRow = point.RowNumber
                        Dim position As New Point3d(point.Y, point.X, point.Z)
                        Dim reference As New BlockReference(position, definitionId)
                        model.AppendEntity(reference)
                        tr.AddNewlyCreatedDBObject(reference, True)
                        If Not style.setStyle(reference) Then Throw New InvalidOperationException("Не удалось применить стиль блока.")
                        reference.LineWeight = CType(CInt(style.WeightLine), LineWeight)
                        For Each att In attributes
                            Dim instance As New AttributeReference()
                            instance.SetAttributeFromBlock(att, reference.BlockTransform)
                            Dim value As String = Nothing
                            If ImportPointBlock.TryValue(point, att.Tag, value) Then instance.TextString = value
                            reference.AttributeCollection.AppendAttribute(instance)
                            tr.AddNewlyCreatedDBObject(instance, True)
                            instance.AdjustAlignment(db)
                        Next
                        WritePointData(tr, reference, block, psId, point)
                        countBlocks += 1
                    Next
                Catch ex As System.Exception
                    Throw ImportPointFile.RowError(sourceRow, ex.Message)
                End Try
            Next
            tr.Commit()
        End Using
        Return $"Импорт завершён. Блоков {countBlocks}, полилиний {countLines}."
    End Function

    ' Используем библиотеку блоков из DWG рядом с XML. Существующее определение сохраняем.
    Private Shared Function PrepareBlock(db As Database, table As BlockTable, block As ImportPointBlock) As StyleCadastralBlock
        Dim style As New StyleCadastralBlock With {
            .DBDrawing = db, .TemplateXML = block.XmlFile, .TemplateDWG = Path.ChangeExtension(block.XmlFile, ".dwg"),
            .NameBlock = block.Name}
        Dim props = DirectCast(block.Properties.Clone(), String(,))
        If table.Has(block.Name) Then
            ' createBlockStyle копирует блок при непустом Name.
            CadastralTools.MathFunction.setValueToArray2d(props, "Name", "", 0, 1)
        ElseIf Not File.Exists(style.TemplateDWG) Then
            Throw New FileNotFoundException("Не найден DWG шаблона " & style.TemplateDWG)
        End If
        If Not style.createBlockStyle(props) OrElse Not table.Has(block.Name) Then
            Throw New InvalidOperationException($"Не удалось загрузить блок «{block.Name}» из {style.TemplateDWG}.")
        End If
        Select Case CadastralTools.MathFunction.findValueToArray2d(props, "LineWidth")
            Case "ПоСлою", "ByLayer", ""
                style.WeightLine = CDbl(LineWeight.ByLayer)
            Case "ПоБлоку", "ByBlock"
                style.WeightLine = CDbl(LineWeight.ByBlock)
        End Select
        Return style
    End Function

    ' Пишем поля по фактическим именам и типам в DWG, сохраняя значения шаблона для пропущенных столбцов.
    Private Shared Sub WritePointData(tr As Transaction, reference As BlockReference, block As ImportPointBlock, psId As ObjectId, point As ImportedPoint)
        Dim values As New Dictionary(Of String, String)(block.Defaults, StringComparer.OrdinalIgnoreCase)
        For Each key In block.Defaults.Keys
            Dim value As String = Nothing
            If ImportPointBlock.TryValue(point, key, value) Then values(key) = value
        Next
        Dim parent As String = Nothing
        values.TryGetValue("IDRNG", parent)
        Dim item = CadastralTools.CadastralPoint.createDataPoint(block.Category, block.Table, block.Description,
            block.PropertyTable, If(parent, ""), values, reference.Handle.ToString())
        If values.ContainsKey("LOCALID") Then
            If String.IsNullOrWhiteSpace(values("LOCALID")) Then values("LOCALID") = item.IdElement
            item.IdElement = values("LOCALID")
            item.KeyParameter = JsonValidator.convertDictionaryToJson(values)
        End If
        If Not psId.IsNull Then
            If Not FuncPropertySet.FuncAddDataSetProperties(reference, psId, tr) Then Throw New InvalidOperationException("Не удалось присоединить " & block.PropertyTable)
            Dim id = PsData.PropertyDataServices.GetPropertySet(reference, psId)
            Dim ps = DirectCast(tr.GetObject(id, OpenMode.ForWrite), PsData.PropertySet)
            Dim written As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For Each field As PsData.PropertySetData In ps.PropertySetData
                Dim key = ps.PropertyIdToName(field.Id)
                Dim value As String = Nothing
                If Not values.TryGetValue(key, value) Then Continue For
                Select Case field.DataType
                    Case Autodesk.Aec.PropertyData.DataType.Real
                        Dim real As Double = 0
                        If value <> "" AndAlso Not ImportPointFile.TryNumber(value, real) Then Throw New FormatException($"Поле «{key}» должно содержать число.")
                        field.SetData(real)
                    Case Autodesk.Aec.PropertyData.DataType.Integer
                        Dim number As Integer = 0
                        If value <> "" AndAlso Not Integer.TryParse(value, number) Then Throw New FormatException($"Поле «{key}» должно содержать целое число.")
                        field.SetData(number)
                    Case Else
                        field.SetData(value)
                End Select
                written.Add(key)
            Next
            For Each key In point.Values.Keys
                If values.ContainsKey(key) AndAlso Not written.Contains(key) Then Throw New InvalidOperationException($"В таблице {block.PropertyTable} чертежа отсутствует поле «{key}».")
            Next
        End If
        If Not FuncXRecords.setXRecords(DirectCast(reference, Entity), item, tr) Then Throw New InvalidOperationException("Не удалось записать StructureElement точки.")
    End Sub
End Class
