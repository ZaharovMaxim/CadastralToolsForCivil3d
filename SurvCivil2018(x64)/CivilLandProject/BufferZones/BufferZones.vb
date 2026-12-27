Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports AecPS = Autodesk.Aec.PropertyData.DatabaseServices
Imports Application = Autodesk.AutoCAD.ApplicationServices.Application
Imports NetTopologySuite.Geometries
Imports CadastralTools

Public Class CadastralBufferZones
    Private ReadOnly converter As New AcadNetTopologySuite()
    Private ReadOnly planFactory As New GeometryFactory()

    ' Считываем исходные линии в системе координат активного чертежа. Записываем только итоговые контуры.
    <CommandMethod("CreateBufferZones")>
    Public Sub CreateBufferZones()
        Dim doc = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim ed = doc.Editor
        Dim db = doc.Database
        Try
            Dim picked = ed.GetNestedEntity(vbLf & "Выберите полилинию для построения зоны: ")
            If picked.Status <> PromptStatus.OK Then Return
            Dim sourceDb = picked.ObjectId.Database
            Dim containers = picked.GetContainers()
            Dim nested = containers IsNot Nothing AndAlso containers.Length > 0
            Dim transform = If(nested, picked.Transform, Matrix3d.Identity)
            Dim lineIds As List(Of ObjectId)
            Dim pickedLine As LineString
            Dim closedCount As Integer
            Dim source As ZoneSource
            Dim sourceLocalId As String
            Using sourceTr = sourceDb.TransactionManager.StartTransaction()
                Dim poly = TryCast(sourceTr.GetObject(picked.ObjectId, OpenMode.ForRead), Polyline)
                If poly Is Nothing Then Throw New ArgumentException("Выбранный объект не является полилинией.")
                ' Для связи нужна именно выбранная часть, даже если зона строится по всей составной линии.
                Dim selected = ReadContourData(sourceTr, poly, New List(Of ContourTable), keysOnly:=True)
                sourceLocalId = selected.LocalId
                pickedLine = ReadZoneLine(poly, transform, nested)
                lineIds = GetZoneLineIds(poly, selected)
                closedCount = lineIds.Where(Function(id) DirectCast(sourceTr.GetObject(id, OpenMode.ForRead), Polyline).Closed).Count()
                source = New ZoneSource(poly)
                sourceTr.Commit()
            End Using

            If sourceLocalId.Length = 0 Then
                ed.WriteMessage(vbLf & "У выбранной полилинии нет LOCALID. Поле IDRNG зоны останется пустым.")
            End If
            Dim root = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
            Using settings As New CadastralTools.FormBufferZone(root, closedCount = lineIds.Count) With {
                .SourceLocalId = sourceLocalId}
                settings.ConfigureMultipleLines(lineIds.Count, closedCount > 0, pickedLine.IsClosed)
                Application.ShowModalDialog(settings)
                If Not settings.boolShow Then Return
                source.Data = New BufferZoneData(settings.zoneData, settings.zoneProperties)
                If settings.singleSide Then
                    CreateOneSide(ed, db, source, pickedLine, settings)
                    Return
                End If

                ' Остальные части нужны только для построения полной зоны.
                Dim lines As New List(Of LineString)(lineIds.Count)
                Using sourceTr = sourceDb.TransactionManager.StartTransaction()
                    For Each id In lineIds
                        If id = picked.ObjectId Then
                            lines.Add(pickedLine)
                        Else
                            Dim part = DirectCast(sourceTr.GetObject(id, OpenMode.ForRead), Polyline)
                            lines.Add(ReadZoneLine(part, transform, nested))
                        End If
                    Next
                    sourceTr.Commit()
                End Using
                Dim zones = BufferZones.CreateZones(lines, settings.zoneWidth, settings.axisOffset,
                                                     settings.endCapSegments, cornerSegments:=settings.cornerSegments)
                Using tr = db.TransactionManager.StartTransaction()
                    Dim style = CreateZoneStyle(db, settings)
                    DrawParts(db, tr, source, zones, settings.templatePath, style)
                    tr.Commit()
                End Using
                ed.WriteMessage(vbLf & "Полилиний: " & lines.Count & ". Контуров зоны: " & zones.Count &
                                ". Площадь: " & zones.Sum(Function(part) part.Area).ToString("0.###") & " м².")
            End Using
        Catch ex As System.Exception
            Application.ShowAlertDialog("Создание буферной зоны: " & ex.Message)
        End Try
    End Sub

    ''' <summary>Один раз создаёт слой и тип линии выбранного стиля в активном чертеже для всех частей зоны.</summary>
    Private Shared Function CreateZoneStyle(db As Database, settings As FormBufferZone) As StyleCadastralPolyline
        Dim properties = settings.ReadLineStyleProperties()
        Dim style As New StyleCadastralPolyline With {
            .DBDrawing = db, .TemplateXML = settings.templatePath,
            .TemplateDWG = IO.Path.ChangeExtension(settings.templatePath, ".dwg")}
        If Not style.createLineStyle(properties) Then Throw New InvalidOperationException("Не удалось создать стиль границы зоны.")
        ' Значения веса в шаблоне задаются в сотых долях мм. AutoCAD принимает только стандартные веса.
        Dim weight = style.WeightLine
        If weight >= 0 Then
            style.WeightLine = [Enum].GetValues(GetType(LineWeight)).Cast(Of LineWeight)().
                Where(Function(item) CInt(item) >= 0).
                OrderBy(Function(item) Math.Abs(CInt(item) - weight)).Select(Function(item) CInt(item)).First()
        End If
        Return style
    End Function

    ''' <summary>Запрашивает сторону один раз для всей выбранной полилинии, в том числе из Xref.</summary>
    Private Sub CreateOneSide(ed As Editor, db As Database, source As ZoneSource, line As LineString, settings As FormBufferZone)
        Dim distance As Double
        Do
            Dim point = PickZonePoint(ed, If(line.IsClosed, "Укажите точку снаружи или внутри контура: ",
                                                            "Укажите точку со стороны смещения полилинии: "))
            If point Is Nothing Then Return
            distance = BufferZones.GetOffsetDistance(line, point, settings.zoneWidth, settings.axisOffset)
            If distance <> 0 Then Exit Do
            ed.WriteMessage(vbLf & "Сторона не определена. Укажите точку рядом с нужным отрезком, вне линии.")
        Loop
        Dim offsetLine = BufferZones.CreateOffsetLine(line, distance, settings.cornerSegments)
        Using tr = db.TransactionManager.StartTransaction()
            Dim style = CreateZoneStyle(db, settings)
            DrawOffsetLine(db, tr, source, offsetLine, settings.templatePath, style)
            tr.Commit()
        End Using
        ed.WriteMessage(vbLf & "Построена полилиния. Смещение: " & Math.Abs(distance).ToString("0.####") & " м.")
    End Sub

    ''' <summary>Создаёт одну полилинию в активном DWG и записывает стиль, PROJECT_ZONA и StructureElement.</summary>
    Private Sub DrawOffsetLine(db As Database, tr As Transaction, source As ZoneSource, line As LineString,
                               templatePath As String, style As StyleCadastralPolyline)
        Dim blocks = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
        Dim model = DirectCast(tr.GetObject(blocks(BlockTableRecord.ModelSpace), OpenMode.ForWrite), BlockTableRecord)
        Using outline As New Polyline()
            outline.SetDatabaseDefaults(db)
            model.AppendEntity(outline)
            tr.AddNewlyCreatedDBObject(outline, True)
            WriteLineVertices(tr, outline, line)
            ApplyZoneStyle(tr, outline, style)
            WriteContourProperties(db, tr, outline, source, source.Data, templatePath, False)
        End Using
    End Sub

    Private Function GetZoneLineIds(poly As Polyline, selected As BufferZoneData) As List(Of ObjectId)
        Dim dictMObject As New Dictionary(Of Integer, StructureElement)
        ' IdStructure у новой зоны указывает на родителя, а не на группу исходных линий.
        Dim globalID = selected.Element.IdStructure
        If selected.HasRecord AndAlso selected.GroupField <> "IDRNG" AndAlso
            Not String.IsNullOrWhiteSpace(globalID) AndAlso globalID <> "-" Then
            Dim listCadastralObject = SelectCadastralObject.getCadastralObject(poly.Database)
            dictMObject = CadastralTools.SelectCadastralObject.getCadastralObjectByGlobalID(globalID, listCadastralObject)
        End If

        ' Handle уникален только внутри исходной базы. Для всех линий берём ту же вставку Xref.
        Dim ids As New HashSet(Of ObjectId)
        Dim lines As New List(Of ObjectId)
        For Each tempDataStructure As StructureElement In dictMObject.Values
            Dim hgObject = tempDataStructure.IdObject
            Dim number As Long
            Dim idPline = ObjectId.Null
            If Not Long.TryParse(hgObject, Globalization.NumberStyles.HexNumber, Globalization.CultureInfo.InvariantCulture, number) OrElse
                number <= 0 OrElse Not poly.Database.TryGetObjectId(New Handle(number), idPline) OrElse
                idPline.IsNull OrElse idPline.IsErased Then
                Throw New InvalidOperationException("Не найдена исходная полилиния с Handle " & hgObject & ".")
            End If
            If idPline.ObjectClass.DxfName = "LWPOLYLINE" AndAlso ids.Add(idPline) Then lines.Add(idPline)
        Next
        If lines.Count = 0 Then lines.Add(poly.ObjectId)
        Return lines
    End Function

    ''' <summary>Читает прямолинейную ось или границу, переводит её в координаты чертежа и проецирует на XY.</summary>
    Private Function ReadZoneLine(poly As Polyline, transform As Matrix3d, nested As Boolean) As LineString
        Dim count = If(poly.Closed, poly.NumberOfVertices, poly.NumberOfVertices - 1)
        For index As Integer = 0 To count - 1
            If poly.GetBulgeAt(index) <> 0 Then
                Throw New ArgumentException("Полилиния " & poly.Handle.ToString() & " содержит дуговые сегменты.")
            End If
        Next
        Dim path = converter.CreateLineString(poly)
        If path Is Nothing Then Throw New ArgumentException("У полилинии " & poly.Handle.ToString() & " нет длины.")

        ' Для наклонной вставки Xref высоту учитываем до проекции. Для буфера сохраняем исходную точность XY.
        Dim points(path.NumPoints - 1) As Coordinate
        For index As Integer = 0 To points.Length - 1
            Dim vertex = path.GetCoordinateN(index)
            If nested Then
                Dim point = New Point3d(vertex.X, vertex.Y, vertex.Z).TransformBy(transform)
                points(index) = New Coordinate(point.X, point.Y)
            Else
                points(index) = New Coordinate(vertex.X, vertex.Y)
            End If
        Next
        Dim result = planFactory.CreateLineString(points)
        If result.Length <= 0 Then
            Throw New ArgumentException("У полилинии " & poly.Handle.ToString() & " нет длины.")
        End If
        Return result
    End Function

    Private Shared Function PickZonePoint(ed As Editor, prompt As String) As Coordinate
        Dim picked = ed.GetPoint(vbLf & prompt)
        If picked.Status <> PromptStatus.OK Then Return Nothing
        Return New Coordinate(picked.Value.X, picked.Value.Y)
    End Function

    ' Снимок исходного объекта. Для вложенных полилиний хранится только геометрия в координатах активного DWG.
    Private Class ZoneSource
        Public Shape As Polygon
        Public Data As BufferZoneData
        Public ReadOnly Tables As New List(Of ContourTable)
        Public Original As ObjectId = ObjectId.Null
        Public ReadOnly Holes As New List(Of ObjectId)
        Public Occupied As New HashSet(Of Integer)
        Public ReadOnly Color As Integer
        Public ReadOnly LineType As String
        Public ReadOnly Scale As Double
        Public ReadOnly Weight As LineWeight
        Public ReadOnly Layer As ObjectId
        Public ReadOnly Elevation As Double

        Public Sub New(poly As Polyline)
            Color = poly.ColorIndex
            LineType = poly.Linetype
            Scale = poly.LinetypeScale
            Weight = poly.LineWeight
            Layer = poly.LayerId
            Elevation = poly.Elevation
        End Sub

        Public Sub ReleaseNumber()
            If Not Original.IsNull Then Occupied.Remove(DataFormatting.GetNumberInParenthesis(Data.Number))
        End Sub
    End Class

    ' Снимок ручных полей не хранит открытые объекты AEC после завершения транзакции Xref.
    ' Числа и логические значения копируются в исходном типе. Автополя вычисляет сам AEC.
    Private Class ContourTable
        Inherits BufferZones.PropertyTable

        Public ReadOnly Definition As ObjectId

        Public Sub New(tr As Transaction, ps As AecPS.PropertySet, keysOnly As Boolean)
            MyBase.New(ps.PropertySetDefinitionName)
            Definition = ps.PropertySetDefinition
            Dim schema = DirectCast(tr.GetObject(Definition, OpenMode.ForRead), AecPS.PropertySetDefinition)
            For Each prop As AecPS.PropertyDefinition In schema.Definitions
                If prop.Automatic OrElse TypeOf prop Is AecPS.PropertyDefinitionFormula Then Continue For
                If keysOnly AndAlso Not IsIdentifier(prop.Name) Then Continue For
                Dim field = ps.GetPropertySetDataAt(prop.Id)
                If field Is Nothing Then Continue For
                Fields(prop.Name) = If(field.IsUnspecified, Nothing, field.GetData())
            Next
        End Sub
    End Class

    ' При нескольких наборах StructureElement указывает основной. Остальные переносятся отдельно.
    Private Shared Function ReadContourData(tr As Transaction, poly As Polyline, tables As List(Of ContourTable),
                                            Optional keysOnly As Boolean = False) As BufferZoneData
        Dim record As StructureElement = Nothing
        FuncXRecords.getXRecords(poly, record)
        For Each id As ObjectId In AecPS.PropertyDataServices.GetPropertySets(poly)
            Dim ps = DirectCast(tr.GetObject(id, OpenMode.ForRead), AecPS.PropertySet)
            tables.Add(New ContourTable(tr, ps, keysOnly))
        Next
        Return BufferZones.ResolveContourData(record, tables)
    End Function

    ' Индекс строится один раз на пространство чертежа, в том числе при групповой обрезке.
    Private Class ZoneIndex
        Public ReadOnly Holes As New Dictionary(Of String, List(Of ObjectId))(StringComparer.OrdinalIgnoreCase)
        Public ReadOnly Parents As New Dictionary(Of String, ObjectId)(StringComparer.OrdinalIgnoreCase)
        Public ReadOnly Groups As New Dictionary(Of String, HashSet(Of Integer))(StringComparer.OrdinalIgnoreCase)

        Public Sub New(tr As Transaction, owner As ObjectId)
            Dim space = DirectCast(tr.GetObject(owner, OpenMode.ForRead), BlockTableRecord)
            For Each id As ObjectId In space
                If id.ObjectClass.DxfName <> "LWPOLYLINE" Then Continue For
                Dim poly = DirectCast(tr.GetObject(id, OpenMode.ForRead), Polyline)
                If poly.ExtensionDictionary.IsNull Then Continue For
                Dim link = FuncPropertySet.FindObjectPropertySet(tr, poly, BufferZoneData.IslandTable)
                If link IsNot Nothing Then
                    Dim parent = Convert.ToString(link.GetAt(link.PropertyNameToId("IDKOUNTER")))
                    If String.IsNullOrWhiteSpace(parent) Then Continue For
                    If Not Holes.ContainsKey(parent) Then Holes(parent) = New List(Of ObjectId)
                    Holes(parent).Add(id)
                    Continue For
                End If
                Dim data = ReadContourData(tr, poly, New List(Of ContourTable), True)
                Dim localId = data.LocalId
                Dim groupId = data.NumberGroupKey
                Dim number = data.Number
                If Not String.IsNullOrWhiteSpace(localId) Then
                    Parents(localId) = If(Parents.ContainsKey(localId), ObjectId.Null, id)
                End If
                If String.IsNullOrWhiteSpace(groupId) Then Continue For
                Dim suffix = DataFormatting.GetNumberInParenthesis(number)
                If suffix <= 0 Then Continue For
                If Not Groups.ContainsKey(groupId) Then Groups(groupId) = New HashSet(Of Integer)
                Groups(groupId).Add(suffix)
            Next
        End Sub
    End Class

    Private Function ReadArea(tr As Transaction, poly As Polyline, transform As Matrix3d, nested As Boolean,
                              indexes As Dictionary(Of ObjectId, ZoneIndex), Optional cutter As Boolean = False) As ZoneSource
        If poly Is Nothing OrElse Not poly.Closed Then Throw New ArgumentException("Выберите замкнутую полилинию.")
        If FuncPropertySet.FindObjectPropertySet(tr, poly, BufferZoneData.IslandTable) IsNot Nothing Then
            Throw New ArgumentException("Выберите внешний контур вместо островка.")
        End If
        Dim source As New ZoneSource(poly)
        source.Data = ReadContourData(tr, poly, source.Tables, cutter)
        Dim shell = ReadZoneLine(poly, transform, nested)
        Dim holes As New List(Of LineString)
        Dim localId = source.Data.LocalId
        Dim groupId = source.Data.NumberGroupKey
        If Not nested Then source.Original = poly.ObjectId
        If Not String.IsNullOrWhiteSpace(localId) OrElse Not String.IsNullOrWhiteSpace(groupId) Then
            Dim owner = poly.OwnerId
            If Not indexes.ContainsKey(owner) Then indexes(owner) = New ZoneIndex(tr, owner)
            Dim lookup = indexes(owner)
            If Not nested AndAlso lookup.Groups.ContainsKey(groupId) Then source.Occupied = lookup.Groups(groupId)
            If lookup.Holes.ContainsKey(localId) Then
                If lookup.Parents.ContainsKey(localId) AndAlso lookup.Parents(localId).IsNull Then
                    Throw New InvalidOperationException("Несколько границ имеют одинаковый LOCALID. Нельзя определить принадлежность островков.")
                End If
                For Each id In lookup.Holes(localId)
                    Dim island = DirectCast(tr.GetObject(id, OpenMode.ForRead), Polyline)
                    If Not island.Closed Then Throw New InvalidOperationException("Островок " & island.Handle.ToString() & " не замкнут.")
                    holes.Add(ReadZoneLine(island, transform, nested))
                    If Not nested Then source.Holes.Add(id)
                Next
            End If
        End If
        source.Shape = CadastralTools.FuncNetTopologySuite.BuildZonePolygon(shell, holes)
        Return source
    End Function

    ' Выбранная вставка определяет преобразование для контура и всех связанных с ним отверстий.
    Private Function ReadPickedArea(picked As PromptNestedEntityResult, db As Database,
                                    indexes As Dictionary(Of ObjectId, ZoneIndex), Optional cutter As Boolean = False) As ZoneSource
        Dim sourceDb = picked.ObjectId.Database
        Dim containers = picked.GetContainers()
        Dim nested = Not Object.Equals(sourceDb, db) OrElse (containers IsNot Nothing AndAlso containers.Length > 0)
        Using tr = sourceDb.TransactionManager.StartTransaction()
            Dim poly = TryCast(tr.GetObject(picked.ObjectId, OpenMode.ForRead), Polyline)
            Dim area = ReadArea(tr, poly, If(nested, picked.Transform, Matrix3d.Identity), nested, indexes, cutter)
            tr.Commit()
            Return area
        End Using
    End Function

    ' Используем имеющееся определение таблицы, при его отсутствии — тот же XML, что и у формы зоны.
    Private Function ZoneDefinition(name As String, templatePath As String) As ObjectId
        Dim id = FuncPropertySet.FuncReturnIDDictSetProperties(name)
        If Not id.IsNull Then Return id
        If Not String.IsNullOrEmpty(templatePath) Then
            id = FuncPropertySet.FuncCreateTablePSByXML(templatePath, name)
        Else
            Dim root = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
            For Each path In TemplateXML.readTemplatesXML(root).Values
                Dim fields As String(,) = Nothing
                If Not TemplateXML.FuncReadTablePSToXML(path, name, fields) Then Continue For
                id = FuncPropertySet.FuncCreateTablePSByXML(path, name)
                If Not id.IsNull Then Exit For
            Next
        End If
        If id.IsNull Then Throw New InvalidOperationException("Не найдена таблица " & name)
        Return id
    End Function

    Private Sub ApplyZoneProperties(tr As Transaction, poly As Polyline, name As String, definition As ObjectId,
                                    fields As Dictionary(Of String, String))
        If FuncPropertySet.FindObjectPropertySet(tr, poly, name) Is Nothing AndAlso
           Not FuncPropertySet.FuncAddDataSetProperties(poly, definition, tr) Then
            Throw New InvalidOperationException("Не удалось присвоить таблицу " & name)
        End If
        FuncPropertySet.UpdatePropertyValues(tr, poly, name, fields)
    End Sub

    ' Если в активном DWG нет определения из Xref, переносим его без замены местных таблиц.
    Private Shared Function ContourDefinition(db As Database, tr As Transaction, table As ContourTable) As ObjectId
        If Object.Equals(table.Definition.Database, db) Then Return table.Definition
        Dim definitions As New AecPS.DictionaryPropertySetDefinitions(db)
        If Not definitions.Has(table.Name, tr) Then
            Using ids As New ObjectIdCollection(), mapping As New IdMapping()
                ids.Add(table.Definition)
                table.Definition.Database.WblockCloneObjects(ids, definitions.DictionaryId, mapping, DuplicateRecordCloning.Ignore, False)
            End Using
        End If
        If Not definitions.Has(table.Name, tr) Then Throw New InvalidOperationException("Не удалось перенести PropertySet " & table.Name)
        Return definitions.GetAt(table.Name)
    End Function

    ' На исходной полилинии меняем только идентификаторы и номер. На новых частях
    ' воспроизводим все наборы первого контура, включая пользовательские таблицы без XML.
    Private Sub WriteContourProperties(db As Database, tr As Transaction, outline As Polyline,
                                       source As ZoneSource, part As BufferZoneData, templatePath As String, hasHoles As Boolean)
        Dim original = outline.ObjectId = source.Original
        If source.Tables.Count = 0 AndAlso part.PropertyTable = BufferZoneData.TableName Then
            ' Создание из формы или восстановление зоны из старой записи без набора AEC.
            Dim definition = ZoneDefinition(part.PropertyTable, templatePath)
            Dim schema = DirectCast(tr.GetObject(definition, OpenMode.ForRead), AecPS.PropertySetDefinition)
            Dim fields As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
            For Each prop As AecPS.PropertyDefinition In schema.Definitions
                If prop.Automatic OrElse TypeOf prop Is AecPS.PropertyDefinitionFormula Then Continue For
                If part.Values.ContainsKey(prop.Name) Then fields(prop.Name) = part.Values(prop.Name)
            Next
            If part.GroupField = "IDRNG" AndAlso (Not fields.ContainsKey("IDRNG") OrElse Not fields.ContainsKey("LOCALID")) Then
                Throw New InvalidOperationException("Обновите таблицу PROJECT_ZONA в чертеже. Нужны поля IDRNG и LOCALID.")
            End If
            ApplyZoneProperties(tr, outline, part.PropertyTable, definition, fields)
        End If

        For Each table In source.Tables
            Dim main = String.Equals(table.Name, part.PropertyTable, StringComparison.OrdinalIgnoreCase)
            If original AndAlso Not main Then Continue For
            Dim ps = FuncPropertySet.FindObjectPropertySet(tr, outline, table.Name)
            If ps Is Nothing Then
                Dim definition = ContourDefinition(db, tr, table)
                If Not FuncPropertySet.FuncAddDataSetProperties(outline, definition, tr) Then
                    Throw New InvalidOperationException("Не удалось присвоить таблицу " & table.Name)
                End If
                ps = FuncPropertySet.FindObjectPropertySet(tr, outline, table.Name)
            End If
            If ps Is Nothing Then Throw New InvalidOperationException("Не найден PropertySet " & table.Name)
            For Each pair In table.Fields
                Dim value = table.PartValue(pair, part)
                If original AndAlso Object.Equals(value, pair.Value) Then Continue For
                If Not ps.IsWriteEnabled Then tr.GetObject(ps.ObjectId, OpenMode.ForWrite)
                Try
                    Dim fieldId = ps.PropertyNameToId(pair.Key)
                    If value Is Nothing Then
                        ps.GetPropertySetDataAt(fieldId).IsUnspecified = True
                    Else
                        ps.SetAt(fieldId, value)
                    End If
                Catch ex As System.Exception
                    Throw New InvalidOperationException("Не удалось перенести поле " & table.Name & "." & pair.Key & ". " & ex.Message, ex)
                End Try
            Next
        Next

        ' Простой контур не получает таблицу зоны. При появлении отверстий нужен
        ' только идентификатор родителя в XRecord для последующего чтения IDKOUNTER.
        If source.Tables.Count = 0 AndAlso String.IsNullOrEmpty(part.PropertyTable) AndAlso
            Not source.Data.HasRecord AndAlso Not hasHoles Then Return
        Dim data = part.Element
        data.IdObject = outline.Handle.ToString()
        Dim entity As Entity = outline
        If Not FuncXRecords.setXRecords(entity, data, tr) Then Throw New InvalidOperationException("Не удалось записать StructureElement контура.")
    End Sub

    ' Ссылочные объекты не получают доступ на запись. Старые островки удаляются в общей транзакции.
    Private Sub EraseSource(tr As Transaction, source As ZoneSource, keepShell As Boolean)
        If source.Original.IsNull Then Return
        For Each id In source.Holes
            tr.GetObject(id, OpenMode.ForWrite).Erase()
        Next
        If Not keepShell Then tr.GetObject(source.Original, OpenMode.ForWrite).Erase()
    End Sub

    Private Shared Sub ApplyZoneStyle(tr As Transaction, boundary As Polyline, style As StyleCadastralPolyline)
        Dim entity As Entity = boundary
        If Not style.setStyle(entity, tr) OrElse boundary.Layer <> style.NameLayer OrElse
            boundary.Linetype <> style.TypeLine OrElse boundary.ColorIndex <> style.Color OrElse
            CInt(boundary.LineWeight) <> style.WeightLine OrElse
            (style.ScaleTypeLine > 0 AndAlso boundary.LinetypeScale <> style.ScaleTypeLine) OrElse
            (style.LineGWidth > 0 AndAlso boundary.ConstantWidth <> style.LineGWidth) Then
            Throw New InvalidOperationException("Не удалось применить стиль границы на слое «" & style.NameLayer & "».")
        End If
    End Sub

    ' Общая запись для создания и редактирования. Первая часть сохраняет Handle исходной местной границы.
    Private Sub DrawParts(db As Database, tr As Transaction, source As ZoneSource, parts As List(Of Polygon),
                          Optional templatePath As String = Nothing, Optional style As StyleCadastralPolyline = Nothing)
        source.ReleaseNumber()
        EraseSource(tr, source, parts.Count > 0)
        If parts.Count = 0 Then Return
        Dim islandDefinition = ObjectId.Null
        If parts.Any(Function(part) part.NumInteriorRings > 0) Then islandDefinition = ZoneDefinition(BufferZoneData.IslandTable, templatePath)
        Dim lineTypes = DirectCast(tr.GetObject(db.LinetypeTableId, OpenMode.ForRead), LinetypeTable)
        Dim builder As New AcadNetTopologySuite(db)
        Dim records = source.Data.MakeParts(parts.Count, Not source.Original.IsNull, source.Occupied)
        For index As Integer = 0 To parts.Count - 1
            Dim outline As Polyline = Nothing
            If index = 0 AndAlso Not source.Original.IsNull Then
                outline = DirectCast(tr.GetObject(source.Original, OpenMode.ForWrite), Polyline)
            End If
            Dim islandIds As New List(Of ObjectId)
            Dim drawn = builder.createPolylineByPolygon(parts(index), outline, islandIds)
            If drawn Is Nothing OrElse islandIds.Count <> parts(index).NumInteriorRings Then
                Throw New InvalidOperationException("Не удалось построить все контуры зоны.")
            End If
            outline = DirectCast(tr.GetObject(drawn.ObjectId, OpenMode.ForWrite), Polyline)
            If style IsNot Nothing Then
                ApplyZoneStyle(tr, outline, style)
            ElseIf outline.ObjectId <> source.Original Then
                outline.ColorIndex = source.Color
                If lineTypes.Has(source.LineType) Then outline.Linetype = source.LineType
                outline.LinetypeScale = source.Scale
                outline.LineWeight = source.Weight
                If Not source.Original.IsNull Then
                    outline.LayerId = source.Layer
                    outline.Elevation = source.Elevation
                End If
            End If
            Dim partData = records(index)
            WriteContourProperties(db, tr, outline, source, partData, templatePath, islandIds.Count > 0)
            For i As Integer = 0 To islandIds.Count - 1
                Dim island = DirectCast(tr.GetObject(islandIds(i), OpenMode.ForWrite), Polyline)
                island.Elevation = outline.Elevation
                If style IsNot Nothing Then
                    ApplyZoneStyle(tr, island, style)
                Else
                    island.Layer = outline.Layer
                    island.ColorIndex = outline.ColorIndex
                    island.Linetype = outline.Linetype
                    island.LinetypeScale = outline.LinetypeScale
                    island.LineWeight = outline.LineWeight
                End If
                Dim fields = partData.IslandProperties(i + 1)
                fields("ParentDesk") = partData.Element.Description
                CreateCadastralObject.WriteManualProperties(tr, island, BufferZoneData.IslandTable, islandDefinition, fields)
            Next
        Next
    End Sub

    ' Все изменения одной команды фиксируются вместе. Отмена выбора или ошибка отменяет и удаление старых контуров.
    Private Sub EditZones(operation As Func(Of Editor, Database, Transaction, String))
        Dim doc = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Try
            Using tr = doc.Database.TransactionManager.StartTransaction()
                Dim message = operation(doc.Editor, doc.Database, tr)
                If message Is Nothing Then Return
                tr.Commit()
                doc.Editor.WriteMessage(vbLf & message)
            End Using
        Catch ex As System.Exception
            doc.Editor.WriteMessage(vbLf & "Изменение контуров: " & ex.Message)
        End Try
    End Sub

    <CommandMethod("UnionBufferZones")>
    Public Sub UnionBufferZones()
        EditZones(AddressOf MergeZones)
    End Sub

    ' Первая граница — образец оформления и свойств. Если она из ссылки, все исходники остаются на месте.
    Private Function MergeZones(ed As Editor, db As Database, tr As Transaction) As String
        Dim indexes As New Dictionary(Of ObjectId, ZoneIndex)
        Dim sources As New List(Of ZoneSource)
        Dim selected As New HashSet(Of String)
        Do
            Dim options As New PromptNestedEntityOptions(If(sources.Count = 0, vbLf & "Выберите первый контур с исходными свойствами: ",
                                                            vbLf & "Следующий контур (Enter — объединить): "))
            options.AllowNone = True
            Dim pick = ed.GetNestedEntity(options)
            If pick.Status = PromptStatus.None Then Exit Do
            If pick.Status <> PromptStatus.OK Then Return Nothing
            Dim path = If(pick.GetContainers(), New ObjectId() {})
            Dim key = pick.ObjectId.ToString() & "/" & String.Join("/", path.Select(Function(id) id.ToString()))
            If Not selected.Add(key) Then
                ed.WriteMessage(vbLf & "Контур уже выбран.")
                Continue Do
            End If
            sources.Add(ReadPickedArea(pick, db, indexes))
        Loop
        Return MergeSelectedZones(db, tr, sources)
    End Function

    ' Все выбранные границы участвуют в расчёте. Удаляем только местные контуры
    ' с теми же таблицами, что у первого. Порядок таблиц и значения полей не важны.
    Private Function MergeSelectedZones(db As Database, tr As Transaction, sources As List(Of ZoneSource)) As String
        If sources.Count < 2 Then Return "Для объединения нужны хотя бы два контура."
        Dim first = sources(0)
        Dim names As New HashSet(Of String)(first.Tables.Select(Function(table) table.Name), StringComparer.OrdinalIgnoreCase)
        Dim matching = sources.Where(Function(source) names.SetEquals(source.Tables.Select(Function(table) table.Name))).ToList()
        Dim parts = BufferZones.MergeZones(sources.Select(Function(item) item.Shape).ToList(),
                                           matching.Select(Function(item) item.Shape).ToList())
        If matching.Count = 1 AndAlso Not first.Original.IsNull AndAlso parts(0).EqualsTopologically(first.Shape) Then
            Return "Граница первого контура не изменилась. Остальные контуры сохранены."
        End If
        If Not first.Original.IsNull Then
            For Each source In matching.Skip(1)
                source.ReleaseNumber()
                EraseSource(tr, source, False)
            Next
        End If
        DrawParts(db, tr, first, parts)
        Return "Контуров выбрано: " & sources.Count & ". Контуров после объединения: " & parts.Count & "."
    End Function

    <CommandMethod("DifferenceBufferZones")>
    Public Sub DifferenceBufferZones()
        EditZones(AddressOf TrimZones)
    End Sub

    ' Изменяем только одну местную границу. Все вычитаемые области читаем до начала записи.
    Private Function TrimZones(ed As Editor, db As Database, tr As Transaction) As String
        Dim indexes As New Dictionary(Of ObjectId, ZoneIndex)
        Dim options As New PromptEntityOptions(vbLf & "Выберите замкнутый контур, который нужно подрезать или разделить: ")
        options.SetRejectMessage(vbLf & "Выберите полилинию.")
        options.AddAllowedClass(GetType(Polyline), True)
        Dim target As Polyline
        Do
            Dim pick = ed.GetEntity(options)
            If pick.Status <> PromptStatus.OK Then Return Nothing
            target = DirectCast(tr.GetObject(pick.ObjectId, OpenMode.ForRead), Polyline)
            If target.Closed AndAlso FuncPropertySet.FindObjectPropertySet(tr, target, BufferZoneData.IslandTable) Is Nothing Then Exit Do
            ed.WriteMessage(vbLf & "Нужна замкнутая полилиния внешнего контура.")
        Loop
        Dim source = ReadArea(tr, target, Matrix3d.Identity, False, indexes)
        Dim cutters As New List(Of Polygon)
        Dim selected As New HashSet(Of String)
        Do
            Dim prompt As New PromptNestedEntityOptions(vbLf & "Выберите вычитаемый контур (Enter — выполнить вычитание): ")
            prompt.AllowNone = True
            prompt.Keywords.Add("Group", "Группа", "Группа")
            Dim pick = ed.GetNestedEntity(prompt)
            If pick.Status = PromptStatus.None Then Exit Do
            If pick.Status = PromptStatus.Keyword Then
                Dim groupOptions As New PromptSelectionOptions With {.MessageForAdding = vbLf & "Выберите вычитаемые контуры: "}
                Dim filter As New SelectionFilter({New TypedValue(DxfCode.Start, "LWPOLYLINE")})
                Dim selection = ed.GetSelection(groupOptions, filter)
                If selection.Status <> PromptStatus.OK Then Return Nothing
                For Each id As ObjectId In selection.Value.GetObjectIds()
                    AddLocalCutter(tr, id, source, indexes, selected, cutters)
                Next
                Exit Do
            End If
            If pick.Status <> PromptStatus.OK Then Return Nothing
            Dim path = If(pick.GetContainers(), New ObjectId() {})
            If path.Length = 0 AndAlso Object.Equals(pick.ObjectId.Database, db) Then
                If Not AddLocalCutter(tr, pick.ObjectId, source, indexes, selected, cutters) Then
                    ed.WriteMessage(vbLf & "Укажите другую замкнутую внешнюю границу, которая ещё не выбрана.")
                End If
            Else
                ' Разные вставки одной ссылки имеют разные преобразования.
                Dim key = pick.ObjectId.ToString() & "/" & String.Join("/", path.Select(Function(id) id.ToString()))
                If selected.Add(key) Then cutters.Add(ReadPickedArea(pick, db, indexes, True).Shape)
            End If
        Loop
        Return SubtractSelectedAreas(db, tr, source, cutters)
    End Function

    ' При выборе рамкой могут попасть сама граница, её островки и уже выбранные полилинии.
    Private Function AddLocalCutter(tr As Transaction, id As ObjectId, source As ZoneSource,
                                    indexes As Dictionary(Of ObjectId, ZoneIndex), selected As HashSet(Of String),
                                    cutters As List(Of Polygon)) As Boolean
        If id = source.Original OrElse id.IsErased OrElse Not selected.Add(id.ToString()) Then Return False
        Dim poly = TryCast(tr.GetObject(id, OpenMode.ForRead), Polyline)
        If poly Is Nothing OrElse Not poly.Closed Then Return False
        If FuncPropertySet.FindObjectPropertySet(tr, poly, BufferZoneData.IslandTable) IsNot Nothing Then Return False
        cutters.Add(ReadArea(tr, poly, Matrix3d.Identity, False, indexes, True).Shape)
        Return True
    End Function

    Private Function SubtractSelectedAreas(db As Database, tr As Transaction, source As ZoneSource,
                                           cutters As List(Of Polygon)) As String
        If cutters.Count = 0 Then Return "Вычитаемые контуры не выбраны."
        Dim parts = New CadastralTools.FuncNetTopologySuite().SubtractBufferZones(source.Shape, cutters)
        If parts.Count = 1 AndAlso parts(0) Is source.Shape Then Return "Исходный контур не изменился."
        DrawParts(db, tr, source, parts)
        If parts.Count = 0 Then Return "Исходный контур полностью перекрыт и удалён."
        Return "Вычитаемых контуров: " & cutters.Count & ". Получено частей: " & parts.Count & "."
    End Function

    <CommandMethod("DeleteVertexZones")>
    Public Sub DeleteVertexZona()
        EditZones(AddressOf RemoveVertices)
    End Sub

    ' Редактируется только выбранное кольцо. Проверяется весь полигон, включая остальные островки.
    Private Function RemoveVertices(ed As Editor, db As Database, tr As Transaction) As String
        Dim picked = ed.GetEntity(vbLf & "Выберите внешний контур или островок: ")
        If picked.Status <> PromptStatus.OK Then Return Nothing
        Dim target = TryCast(tr.GetObject(picked.ObjectId, OpenMode.ForRead), Polyline)
        If target Is Nothing OrElse Not target.Closed Then Throw New ArgumentException("Выберите замкнутую полилинию.")
        Dim indexes As New Dictionary(Of ObjectId, ZoneIndex)
        Dim shell = target
        Dim island = FuncPropertySet.FindObjectPropertySet(tr, target, BufferZoneData.IslandTable)
        If island IsNot Nothing Then
            Dim lookup As New ZoneIndex(tr, target.OwnerId)
            indexes.Add(target.OwnerId, lookup)
            Dim parent As ObjectId
            Dim key = Convert.ToString(island.GetAt(island.PropertyNameToId("IDKOUNTER")))
            If Not lookup.Parents.TryGetValue(key, parent) OrElse parent.IsNull Then
                Throw New InvalidOperationException("Не удалось однозначно определить внешний контур островка.")
            End If
            shell = DirectCast(tr.GetObject(parent, OpenMode.ForRead), Polyline)
        End If
        Dim source = ReadArea(tr, shell, Matrix3d.Identity, False, indexes)
        Dim ringIndex = source.Holes.IndexOf(target.ObjectId)
        If island IsNot Nothing AndAlso ringIndex < 0 Then Throw New InvalidOperationException("Нарушена связь островка с зоной.")
        Dim first = PickZonePoint(ed, "Выберите начало участка: ")
        If first Is Nothing Then Return Nothing
        Dim last = PickZonePoint(ed, "Выберите конец участка: ")
        If last Is Nothing Then Return Nothing
        Dim result = CadastralTools.FuncNetTopologySuite.DeleteZoneVertices(source.Shape, first, last, ringIndex)
        Dim ring = If(ringIndex < 0, result.ExteriorRing, result.GetInteriorRingN(ringIndex))
        WriteLineVertices(tr, target, ring)
        Return "Участок границы заменён отрезком."
    End Function

    Private Sub WriteLineVertices(tr As Transaction, target As Polyline, line As LineString)
        Dim coords = line.Coordinates
        Dim count = If(line.IsClosed, coords.Length - 1, coords.Length)
        If Not target.IsWriteEnabled Then tr.GetObject(target.ObjectId, OpenMode.ForWrite)
        While target.NumberOfVertices > count
            target.RemoveVertexAt(target.NumberOfVertices - 1)
        End While
        For i As Integer = 0 To count - 1
            Dim point As New Point2d(coords(i).X, coords(i).Y)
            If i < target.NumberOfVertices Then
                target.SetPointAt(i, point)
            Else
                target.AddVertexAt(i, point, 0, 0, 0)
            End If
        Next
        target.Closed = line.IsClosed
    End Sub

    <CommandMethod("SplitBufferZones")>
    Public Sub SplitBufferZones()
        EditZones(AddressOf CutZone)
    End Sub

    ' Режущую полилинию не меняем. Все полученные части записываем в активный чертёж.
    Private Function CutZone(ed As Editor, db As Database, tr As Transaction) As String
        Dim pick = ed.GetNestedEntity(vbLf & "Выберите разрезаемый контур: ")
        If pick.Status <> PromptStatus.OK Then Return Nothing
        Dim source = ReadPickedArea(pick, db, New Dictionary(Of ObjectId, ZoneIndex))
        Dim cut = ed.GetNestedEntity(vbLf & "Выберите режущую полилинию: ")
        If cut.Status <> PromptStatus.OK Then Return Nothing
        Dim line As LineString
        Using readTr = cut.ObjectId.Database.TransactionManager.StartTransaction()
            Dim poly = TryCast(readTr.GetObject(cut.ObjectId, OpenMode.ForRead), Polyline)
            If poly Is Nothing Then Throw New ArgumentException("Для разреза требуется полилиния.")
            Dim containers = cut.GetContainers()
            Dim nested = containers IsNot Nothing AndAlso containers.Length > 0
            line = ReadZoneLine(poly, If(nested, cut.Transform, Matrix3d.Identity), nested)
            readTr.Commit()
        End Using
        Dim parts = CadastralTools.FuncNetTopologySuite.SplitBufferZone(source.Shape, line)
        DrawParts(db, tr, source, parts)
        Return "Число частей после разреза: " & parts.Count & "."
    End Function
End Class
