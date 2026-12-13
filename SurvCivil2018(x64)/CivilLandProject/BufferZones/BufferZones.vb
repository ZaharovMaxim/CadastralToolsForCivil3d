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
            Dim lines As List(Of LineString)
            Dim source As ZoneSource
            Using sourceTr = sourceDb.TransactionManager.StartTransaction()
                Dim poly = TryCast(sourceTr.GetObject(picked.ObjectId, OpenMode.ForRead), Polyline)
                If poly Is Nothing Then Throw New ArgumentException("Выбранный объект не является полилинией.")
                Dim containers = picked.GetContainers()
                Dim nested = containers IsNot Nothing AndAlso containers.Length > 0
                Dim transform = If(nested, picked.Transform, Matrix3d.Identity)
                lines = ReadZoneLines(sourceTr, poly, transform, nested)
                source = New ZoneSource(poly)
                sourceTr.Commit()
            End Using

            Dim root = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
            Using settings As New CadastralTools.FormBufferZone(root, lines.All(Function(item) item.IsClosed))
                settings.ConfigureMultipleLines(lines.Count, lines.Any(Function(item) item.IsClosed))
                Application.ShowModalDialog(settings)
                If Not settings.boolShow Then Return
                Dim first As Coordinate = Nothing
                Dim last As Coordinate = Nothing
                Dim via As Coordinate = Nothing
                If lines.Count = 1 AndAlso settings.boolSection Then
                    first = PickZonePoint(ed, "Укажите начало участка: ")
                    If first Is Nothing Then Return
                    last = PickZonePoint(ed, "Укажите конец участка: ")
                    If last Is Nothing Then Return
                    If lines(0).IsClosed Then
                        via = PickZonePoint(ed, "Укажите точку на нужной части контура между границами участка: ")
                        If via Is Nothing Then Return
                    End If
                End If

                Dim buffers As New List(Of Polygon)
                For Each sourceLine As LineString In lines
                    buffers.Add(CadastralTools.FuncNetTopologySuite.CreateOffsetBufferZone(
                        sourceLine, settings.zoneWidth, settings.axisOffset, settings.endCapSegments,
                        first, last, via, settings.cornerSegments))
                Next
                Dim zones = New CadastralTools.FuncNetTopologySuite().CombineBufferZones(buffers)
                source.Data = New BufferZoneData(settings.zoneData, settings.zoneProperties)
                Using tr = db.TransactionManager.StartTransaction()
                    DrawParts(db, tr, source, zones, settings.templatePath)
                    tr.Commit()
                End Using
                ed.WriteMessage(vbLf & "Полилиний: " & lines.Count & ". Контуров зоны: " & zones.Count &
                                ". Площадь: " & zones.Sum(Function(part) part.Area).ToString("0.###") & " м².")
            End Using
        Catch ex As System.Exception
            Application.ShowAlertDialog("Создание буферной зоны: " & ex.Message)
        End Try
    End Sub

    Private Function ReadZoneLines(sourceTr As Transaction, poly As Polyline, transform As Matrix3d,
                                   nested As Boolean) As List(Of LineString)
        Dim dataStructures As StructureElement = Nothing
        Dim dictMObject As New Dictionary(Of Integer, StructureElement)
        If FuncXRecords.getXRecords(poly, dataStructures) AndAlso dataStructures IsNot Nothing AndAlso
            Not String.IsNullOrWhiteSpace(dataStructures.IdStructure) Then
            Dim globalID = dataStructures.IdStructure
            Dim listCadastralObject = SelectCadastralObject.getCadastralObject(poly.Database)
            dictMObject = CadastralTools.SelectCadastralObject.getCadastralObjectByGlobalID(globalID, listCadastralObject)
        End If

        ' Handle уникален только внутри исходной базы. Для всех линий берём ту же вставку Xref.
        Dim ids As New HashSet(Of ObjectId)
        Dim lines As New List(Of LineString)
        For Each tempDataStructure As StructureElement In dictMObject.Values
            Dim hgObject = tempDataStructure.IdObject
            Dim number As Long
            Dim idPline = ObjectId.Null
            If Not Long.TryParse(hgObject, Globalization.NumberStyles.HexNumber, Globalization.CultureInfo.InvariantCulture, number) OrElse
                number <= 0 OrElse Not poly.Database.TryGetObjectId(New Handle(number), idPline) OrElse
                idPline.IsNull OrElse idPline.IsErased Then
                Throw New InvalidOperationException("Не найдена исходная полилиния с Handle " & hgObject & ".")
            End If
            If Not ids.Add(idPline) Then Continue For
            Dim sourcePoly = TryCast(sourceTr.GetObject(idPline, OpenMode.ForRead), Polyline)
            If sourcePoly Is Nothing Then Continue For
            lines.Add(ReadZoneLine(sourcePoly, transform, nested))
        Next
        If lines.Count = 0 Then lines.Add(ReadZoneLine(poly, transform, nested))
        Return lines
    End Function

    Private Function ReadZoneLine(poly As Polyline, transform As Matrix3d, nested As Boolean) As LineString
        Dim count = If(poly.Closed, poly.NumberOfVertices, poly.NumberOfVertices - 1)
        For index As Integer = 0 To count - 1
            If poly.GetBulgeAt(index) <> 0 Then
                Throw New ArgumentException("Полилиния " & poly.Handle.ToString() & " содержит дуговые сегменты.")
            End If
        Next
        Dim result = CreateLineStringFromPolyline(poly, transform, nested, includeClosingSegment:=True)
        If result Is Nothing OrElse result.Length <= 0 Then
            Throw New ArgumentException("У полилинии " & poly.Handle.ToString() & " нет длины.")
        End If
        Return result
    End Function

    Private Shared Function PickZonePoint(ed As Editor, prompt As String) As Coordinate
        Dim picked = ed.GetPoint(vbLf & prompt)
        If picked.Status <> PromptStatus.OK Then Return Nothing
        Return New Coordinate(picked.Value.X, picked.Value.Y)
    End Function
    Private Function CreateLineStringFromPolyline(ByVal pl As Polyline, ByVal xform As Matrix3d, ByVal boolTransform As Boolean,
                                                  Optional includeClosingSegment As Boolean = False) As LineString
        If pl.NumberOfVertices < 2 Then
            Return Nothing
        End If
        Dim listCoord As New List(Of Coordinate)
        For i As Integer = 0 To pl.NumberOfVertices - 1
            Dim pt As Point3d = pl.GetPoint3dAt(i)
            If boolTransform = True Then
                pt = pt.TransformBy(xform)
            End If
            listCoord.Add(New Coordinate(pt.X, pt.Y))
        Next
        If includeClosingSegment AndAlso pl.Closed AndAlso Not listCoord(0).Equals2D(listCoord(listCoord.Count - 1)) Then
            listCoord.Add(New Coordinate(listCoord(0)))
        End If
        Dim gf As New GeometryFactory()
        Return gf.CreateLineString(listCoord.ToArray())
    End Function

    ' Снимок исходного объекта. Для вложенных полилиний хранится только геометрия в координатах активного DWG.
    Private Class ZoneSource
        Public Shape As Polygon
        Public Data As BufferZoneData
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
            If Not Original.IsNull Then Occupied.Remove(DataFormatting.GetNumberInParenthesis(Data.Values("ConditionalNumber")))
        End Sub
    End Class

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
                Dim ps = FuncPropertySet.FindObjectPropertySet(tr, poly, BufferZoneData.TableName)
                Dim localId As String, groupId As String, number As String
                If ps IsNot Nothing Then
                    localId = Convert.ToString(ps.GetAt(ps.PropertyNameToId("LOCALID")))
                    groupId = Convert.ToString(ps.GetAt(ps.PropertyNameToId("GLOBALID")))
                    number = Convert.ToString(ps.GetAt(ps.PropertyNameToId("ConditionalNumber")))
                Else
                    Dim data As StructureElement = Nothing
                    If Not FuncXRecords.getXRecords(poly, data) OrElse data Is Nothing OrElse data.TablePS <> BufferZoneData.TableName Then Continue For
                    localId = data.IdElement
                    groupId = data.IdStructure
                    number = JsonValidator.GetValueFromJson(data.KeyParameter, "ConditionalNumber")
                End If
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
            Throw New ArgumentException("Выберите внешний контур зоны вместо островка.")
        End If
        Dim source As New ZoneSource(poly)
        Dim record As StructureElement = Nothing
        FuncXRecords.getXRecords(poly, record)
        Dim ps = FuncPropertySet.FindObjectPropertySet(tr, poly, BufferZoneData.TableName)
        Dim values As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        If ps IsNot Nothing Then
            For Each field As AecPS.PropertySetData In ps.PropertySetData
                values(ps.PropertyIdToName(field.Id)) = Convert.ToString(field.GetData())
            Next
        ElseIf Not cutter AndAlso record IsNot Nothing AndAlso Not String.IsNullOrEmpty(record.TablePS) AndAlso
               record.TablePS <> BufferZoneData.TableName Then
            Throw New ArgumentException("У выбранной полилинии другая таблица: " & record.TablePS)
        End If
        source.Data = New BufferZoneData(record, values)
        Dim shell = ReadZoneLine(poly, transform, nested)
        Dim holes As New List(Of LineString)
        Dim localId = source.Data.Values("LOCALID")
        Dim groupId = source.Data.Values("GLOBALID")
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

    ' Ссылочные объекты не получают доступ на запись. Старые островки удаляются в общей транзакции.
    Private Sub EraseSource(tr As Transaction, source As ZoneSource, keepShell As Boolean)
        If source.Original.IsNull Then Return
        For Each id In source.Holes
            tr.GetObject(id, OpenMode.ForWrite).Erase()
        Next
        If Not keepShell Then tr.GetObject(source.Original, OpenMode.ForWrite).Erase()
    End Sub

    ' Общая запись для создания и редактирования. Первая часть сохраняет Handle исходной местной границы.
    Private Sub DrawParts(db As Database, tr As Transaction, source As ZoneSource, parts As List(Of Polygon),
                          Optional templatePath As String = Nothing)
        source.ReleaseNumber()
        EraseSource(tr, source, parts.Count > 0)
        If parts.Count = 0 Then Return
        Dim definition = ZoneDefinition(BufferZoneData.TableName, templatePath)
        Dim islandDefinition = ObjectId.Null
        If parts.Any(Function(part) part.NumInteriorRings > 0) Then islandDefinition = ZoneDefinition(BufferZoneData.IslandTable, templatePath)
        Dim lineTypes = DirectCast(tr.GetObject(db.LinetypeTableId, OpenMode.ForRead), LinetypeTable)
        Dim builder As New CreateDWGObject(db)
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
            If outline.ObjectId <> source.Original Then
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
            ApplyZoneProperties(tr, outline, BufferZoneData.TableName, definition, partData.Values)
            Dim data = partData.Element
            data.IdObject = outline.Handle.ToString()
            Dim entity As Entity = outline
            If Not FuncXRecords.setXRecords(entity, data, tr) Then Throw New InvalidOperationException("Не удалось записать StructureElement зоны.")
            For i As Integer = 0 To islandIds.Count - 1
                Dim island = DirectCast(tr.GetObject(islandIds(i), OpenMode.ForWrite), Polyline)
                island.Layer = outline.Layer
                island.Elevation = outline.Elevation
                island.ColorIndex = outline.ColorIndex
                island.Linetype = outline.Linetype
                island.LinetypeScale = outline.LinetypeScale
                island.LineWeight = outline.LineWeight
                ApplyZoneProperties(tr, island, BufferZoneData.IslandTable, islandDefinition, partData.IslandProperties(i + 1))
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
            doc.Editor.WriteMessage(vbLf & "Изменение буферных зон: " & ex.Message)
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
            Dim options As New PromptNestedEntityOptions(If(sources.Count = 0, vbLf & "Выберите первую зону: ",
                                                            vbLf & "Следующая зона (Enter — объединить): "))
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
        If sources.Count < 2 Then Return "Для объединения нужны хотя бы две зоны."
        Dim parts = New CadastralTools.FuncNetTopologySuite().CombineBufferZones(sources.Select(Function(item) item.Shape).ToList())
        Dim first = sources(0)
        If Not first.Original.IsNull Then
            For Each source In sources.Skip(1)
                source.ReleaseNumber()
                EraseSource(tr, source, False)
            Next
        End If
        DrawParts(db, tr, first, parts)
        Return "Зон выбрано: " & sources.Count & ". Контуров после объединения: " & parts.Count & "."
    End Function

    <CommandMethod("DifferenceBufferZones")>
    Public Sub DifferenceBufferZones()
        EditZones(AddressOf TrimZones)
    End Sub

    ' Режущий контур может находиться в Xref. В выборке активного DWG пропускаем его и полилинии островков.
    Private Function TrimZones(ed As Editor, db As Database, tr As Transaction) As String
        Dim indexes As New Dictionary(Of ObjectId, ZoneIndex)
        Dim pick = ed.GetNestedEntity(vbLf & "Выберите замкнутую границу вычитаемой области: ")
        If pick.Status <> PromptStatus.OK Then Return Nothing
        Dim cutter = ReadPickedArea(pick, db, indexes, True)
        Dim options As New PromptSelectionOptions With {.MessageForAdding = vbLf & "Выберите обрезаемые зоны: "}
        Dim selection = ed.GetSelection(options)
        If selection.Status <> PromptStatus.OK Then Return Nothing
        Dim tools As New CadastralTools.FuncNetTopologySuite()
        Dim changed As Integer = 0
        Dim erased As Integer = 0
        For Each id As ObjectId In selection.Value.GetObjectIds().Distinct()
            If id = cutter.Original OrElse id.IsErased Then Continue For
            Dim poly = TryCast(tr.GetObject(id, OpenMode.ForRead), Polyline)
            If poly Is Nothing OrElse Not poly.Closed Then Continue For
            If FuncPropertySet.FindObjectPropertySet(tr, poly, BufferZoneData.IslandTable) IsNot Nothing Then Continue For
            Dim source = ReadArea(tr, poly, Matrix3d.Identity, False, indexes)
            Dim parts = tools.SubtractBufferZone(source.Shape, cutter.Shape)
            If parts.Count = 1 AndAlso parts(0) Is source.Shape Then Continue For
            DrawParts(db, tr, source, parts)
            If parts.Count = 0 Then erased += 1
            changed += 1
        Next
        Return "Обработано зон: " & changed & ". Полностью удалено: " & erased & "."
    End Function

    <CommandMethod("DeleteVertexZones")>
    Public Sub DeleteVertexZona()
        EditZones(AddressOf RemoveVertices)
    End Sub

    ' Редактируется только выбранное кольцо. Проверяется весь полигон, включая остальные островки.
    Private Function RemoveVertices(ed As Editor, db As Database, tr As Transaction) As String
        Dim picked = ed.GetEntity(vbLf & "Выберите границу зоны или островка: ")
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
        WriteEditedRing(tr, target, ring)
        Return "Участок границы заменён отрезком."
    End Function

    Private Sub WriteEditedRing(tr As Transaction, target As Polyline, ring As LineString)
        Dim coords = ring.Coordinates
        tr.GetObject(target.ObjectId, OpenMode.ForWrite)
        While target.NumberOfVertices > coords.Length - 1
            target.RemoveVertexAt(target.NumberOfVertices - 1)
        End While
        For i As Integer = 0 To coords.Length - 2
            Dim point As New Point2d(coords(i).X, coords(i).Y)
            If i < target.NumberOfVertices Then
                target.SetPointAt(i, point)
            Else
                target.AddVertexAt(i, point, 0, 0, 0)
            End If
        Next
    End Sub

    <CommandMethod("SplitBufferZones")>
    Public Sub SplitBufferZones()
        EditZones(AddressOf CutZone)
    End Sub

    ' Режущую полилинию не меняем. Все полученные части записываем в активный чертёж.
    Private Function CutZone(ed As Editor, db As Database, tr As Transaction) As String
        Dim pick = ed.GetNestedEntity(vbLf & "Выберите разрезаемую зону: ")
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
