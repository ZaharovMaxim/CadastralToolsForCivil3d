Imports Autodesk.AutoCAD.Runtime
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports System.IO
Imports System
Imports Autodesk.Civil.ApplicationServices
Imports Autodesk.AutoCAD.Interop
Imports Autodesk.AutoCAD.Windows
Imports CadastralTools
Imports NetTopologySuite
Imports NetTopologySuite.Geometries
Imports Autodesk.AutoCAD.GraphicsInterface
Imports System.Xml
Imports Polyline = Autodesk.AutoCAD.DatabaseServices.Polyline

Public Class CadastralPoint
    '===================================================================================================================
    'автонумерация полигонов
    '===================================================================================================================
    <CommandMethod("AutoNumberCadastralObject")>
    Public Sub AutoNumberCadastralObject()
        RunNumbering(False)
    End Sub

    <CommandMethod("ReNumberCadastralPolygon")>
    Public Sub ReNumberCadastralObject()
        RunNumbering(True)
    End Sub

    Private Shared Sub RunNumbering(renumber As Boolean)
        Dim doc = Application.DocumentManager.MdiActiveDocument
        SaveActiveDocument(doc)
        Try
            Using settings As New FormCreatePointCadastral(AcadFunction.FuncReadCurrentAnnotativeScaleDWG(),
                                                           FuncFiles.getSupportFolderPath("Civil3DToolsUtility"))
                settings.ShowDialog()
                If Not settings.boolShow Then Return
                Using locker = doc.LockDocument(), tr = doc.Database.TransactionManager.StartTransaction()
                    Dim style = PointStyle(tr, doc.Database, settings)
                    Dim points = SelectCadastralObject.getPointByListBlockReference(doc.Database, style.NameBlock)
                    Dim start = If(renumber, 1, CadastralTools.CadastralPoint.getLargNumber(points, settings.nameAttribyteNumber))
                    Dim number = AskPointNumber(doc.Editor, start)
                    If number < 1 Then Return
                    Dim selection = doc.Editor.GetSelection()
                    If selection.Status <> PromptStatus.OK Then Return
                    NumberContours(tr, doc, settings, style, selection.Value, points, number, renumber)
                    tr.Commit()
                End Using
            End Using
        Catch ex As System.Exception
            doc.Editor.WriteMessage(vbLf & "Нумерация отменена. " & ex.Message)
        End Try
    End Sub

    Private Shared Function AskPointNumber(ed As Editor, start As Integer) As Integer
        Dim options As New PromptIntegerOptions(vbLf & "Введите начальный номер точки: ") With {
            .AllowNegative = False, .AllowZero = False, .AllowNone = True, .DefaultValue = start}
        Dim answer = ed.GetInteger(options)
        If answer.Status = PromptStatus.None Then Return start
        If answer.Status <> PromptStatus.OK Then Return 0
        Return answer.Value
    End Function

    Private Shared Function PointStyle(tr As Transaction, db As Database, settings As FormCreatePointCadastral) As StyleCadastralBlock
        Dim props As String(,) = {}
        If Not TemplateXML.FuncReadPropertiesObjectToXML(settings.PutchTemlateXML, settings.categoryZN, settings.tableZN,
                StructureElement.typeGeometryObject.block, settings.deskBlockStyle, props) Then
            Throw New InvalidOperationException("В шаблоне не найдено описание блока " & settings.deskBlockStyle)
        End If
        Dim name = CadastralTools.MathFunction.findValueToArray2d(props, "Name")
        If String.IsNullOrWhiteSpace(name) Then Throw New InvalidOperationException("В шаблоне отсутствует имя блока.")
        Dim table = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
        Dim style As New StyleCadastralBlock With {.DBDrawing = db, .TemplateDWG = settings.PutchTemlateDwg,
                                                   .TemplateXML = settings.PutchTemlateXML, .NameBlock = name}
        If table.Has(name) Then CadastralTools.MathFunction.setValueToArray2d(props, "Name", "", 0, 1)
        If Not style.createBlockStyle(props) OrElse Not table.Has(name) Then
            Throw New InvalidOperationException("Не удалось загрузить блок " & name & " из " & style.TemplateDWG)
        End If
        style.ScaleBlock *= settings.scalePoint
        Return style
    End Function

    ' Считываем фактический Handle выбранной полилинии. В копии объекта XRecord может содержать старый Handle.
    Private Shared Function ReadContour(tr As Transaction, id As ObjectId, settings As FormCreatePointCadastral) As StructureElement
        If id.IsNull OrElse id.IsErased OrElse id.ObjectClass.DxfName <> "LWPOLYLINE" Then Return Nothing
        Dim pl = TryCast(tr.GetObject(id, OpenMode.ForRead), Polyline)
        Dim data As StructureElement = Nothing
        If pl Is Nothing OrElse Not FuncXRecords.getXRecords(pl, data) OrElse data Is Nothing Then Return Nothing
        If data.TypeGeometry <> settings.typeGeometry OrElse
            Not String.Equals(Trim(If(data.Description, "")), settings.deskObjectStyle.Trim(), StringComparison.OrdinalIgnoreCase) Then Return Nothing
        If data.TablePS = "CADASTRAL_OSTROV" Then Return Nothing
        data.IdObject = pl.Handle.ToString()
        If String.IsNullOrWhiteSpace(data.KeyParameter) Then data.KeyParameter = "{}"
        Return data
    End Function

    ' В перенумерации по-прежнему учитываем все контуры выбранного проектного номера.
    ' Объекты без номера обрабатываем отдельно, в порядке выбора.
    Private Shared Function OrderedContours(tr As Transaction, db As Database, settings As FormCreatePointCadastral,
                                            selection As SelectionSet, renumber As Boolean) As List(Of StructureElement)
        Dim result As New List(Of StructureElement)
        Dim selected As New List(Of StructureElement)
        Dim numbers As New HashSet(Of Integer)
        Dim selectionIds = selection.GetObjectIds()
        Dim ids As New HashSet(Of ObjectId)(selectionIds)
        For Each id In selectionIds
            Dim item = ReadContour(tr, id, settings)
            If item Is Nothing Then Continue For
            If renumber AndAlso Not String.IsNullOrEmpty(item.TablePS) Then
                Dim entity = DirectCast(tr.GetObject(id, OpenMode.ForRead), Entity)
                For Each field In {"ConditionalNumber", "Category"}
                    Dim value = FuncPropertySet.FuncReadValueSetProperties(entity, field, item.TablePS)
                    If Not String.IsNullOrWhiteSpace(value) AndAlso value <> "-" AndAlso
                        value <> CadastralTools.JsonValidator.GetValueFromJson(item.KeyParameter, field) Then
                        item.KeyParameter = CadastralTools.JsonValidator.SetJsonFieldValue(item.KeyParameter, field, value)
                        If Not FuncXRecords.setXRecords(entity, item, tr) Then Throw New InvalidOperationException("Ошибка записи " & field)
                    End If
                Next
            End If
            selected.Add(item)
            Dim n = ProjectNumber(item)
            If n > 0 Then numbers.Add(n)
        Next
        If renumber AndAlso numbers.Count > 0 Then
            Dim space = DirectCast(tr.GetObject(db.CurrentSpaceId, OpenMode.ForRead), BlockTableRecord)
            For Each id As ObjectId In space
                If ids.Contains(id) Then Continue For
                Dim other = ReadContour(tr, id, settings)
                If other IsNot Nothing AndAlso numbers.Contains(ProjectNumber(other)) Then selected.Add(other)
            Next
        End If
        For Each group In selected.GroupBy(Function(item) ProjectNumber(item)).OrderBy(Function(g) If(g.Key > 0, CLng(g.Key), Long.MaxValue))
            If group.Key <= 0 Then
                result.AddRange(group)
            Else
                Dim sorted = CadastralTools.SelectCadastralObject.sortingCountersCadastralObject(group.ToList())
                result.AddRange(sorted.OrderBy(Function(pair) pair.Key).Select(Function(pair) pair.Value))
            End If
        Next
        Return result
    End Function

    Private Shared Function ProjectNumber(data As StructureElement) As Integer
        For Each field As String In CadastralTools.SelectCadastralObject.listProjectNumber
            Dim value = CadastralTools.JsonValidator.GetValueFromJson(data.KeyParameter, field)
            Dim number = CadastralTools.DataFormatting.GetNumberBeforeParenthesis(value)
            If number > 0 Then Return number
        Next
        Return 0
    End Function

    Private Shared Function PointDelta(settings As FormCreatePointCadastral, data As StructureElement) As String
        If Not settings.boolIcnarisity Then
            Dim category As String = CadastralTools.JsonValidator.GetValueFromJson(data.KeyParameter, "Category")
            If Not String.IsNullOrWhiteSpace(category) Then
                Dim delta = CadastralTools.CadastralInfo.getDeltaPositionPointByCategoryEarth(category)
                If delta > 0 Then Return CStr(delta)
            End If
        End If
        Return CStr(settings.icnarisityPoint)
    End Function

    ''' <summary>
    ''' Формирует порядок нумерации по вершинам DWG. Вершины аппроксимации дуг в список не попадают.
    ''' Направление и начальная вершина меняются только в расчётной копии.
    ''' В чертеже меняются лишь координаты при явно включённом округлении до сантиметров.
    ''' </summary>
    Private Shared Function NumberingVertices(tr As Transaction, pl As Polyline, settings As FormCreatePointCadastral,
                                             polygon As Boolean) As List(Of (VertexIndex As Integer, Prev As Coordinate, Current As Coordinate, [Next] As Coordinate))
        If pl.NumberOfVertices < 2 OrElse (polygon AndAlso Not pl.Closed) Then
            Throw New InvalidOperationException("Некорректный контур " & pl.Handle.ToString())
        End If
        Dim coords As New List(Of Coordinate)
        Dim count = pl.NumberOfVertices
        Dim rounded As New List(Of Point2d)
        For i As Integer = 0 To count - 1
            Dim pt = pl.GetPoint2dAt(i)
            Dim x = If(settings.boolRoundVertex, Math.Round(pt.X, 2), pt.X)
            Dim y = If(settings.boolRoundVertex, Math.Round(pt.Y, 2), pt.Y)
            If settings.boolRoundVertex Then rounded.Add(New Point2d(x, y))
            Dim vertex As New Coordinate(x, y)
            If coords.Count > 0 AndAlso coords.Last().Equals2D(vertex) Then
                If settings.boolRoundVertex AndAlso Not pt.Equals(pl.GetPoint2dAt(i - 1)) Then
                    Throw New InvalidOperationException($"Округление объединяет соседние вершины контура {pl.Handle}. Отключите округление.")
                End If
                Continue For
            End If
            coords.Add(vertex)
        Next
        If pl.Closed AndAlso coords.Count > 1 AndAlso coords.First().Equals2D(coords.Last()) Then
            If settings.boolRoundVertex AndAlso Not pl.GetPoint2dAt(0).Equals(pl.GetPoint2dAt(count - 1)) Then
                Throw New InvalidOperationException($"Округление объединяет первую и последнюю вершины контура {pl.Handle}.")
            End If
            coords.RemoveAt(coords.Count - 1)
        End If
        If coords.Count < 2 Then Throw New InvalidOperationException($"У контура {pl.Handle} нет различных вершин.")
        If settings.boolRoundVertex Then
            If Not pl.Closed AndAlso coords.First().Equals2D(coords.Last()) AndAlso Not pl.GetPoint2dAt(0).Equals(pl.GetPoint2dAt(count - 1)) Then
                Throw New InvalidOperationException($"Округление замыкает открытую полилинию {pl.Handle}.")
            End If
            tr.GetObject(pl.ObjectId, OpenMode.ForWrite)
            For i As Integer = 0 To count - 1
                pl.SetPointAt(i, rounded(i))
            Next
        End If
        If pl.Closed Then coords.Add(coords.First().Copy())
        Dim factory = GeometryFactory.Default
        If polygon AndAlso coords.Count >= 4 Then
            Dim shape = factory.CreatePolygon(coords.ToArray())
            If settings.boolSEVertex Then shape = CadastralTools.FuncNetTopologySuite.NorthWestVertexFirst(shape)
            If settings.boolClockVertex Then shape = CadastralTools.FuncNetTopologySuite.ReversePolygonPreserveOrientation(shape)
            Return CadastralTools.CadastralPoint.GetPolygonVertexTriplets(shape)
        End If
        Return CadastralTools.CadastralPoint.GetLineStringVertexTriplets(factory.CreateLineString(coords.ToArray()))
    End Function

    ' Сначала внешний контур, затем его островки. Все точки сохраняют LOCALID внешнего контура.
    Private Shared Function ContourVertices(tr As Transaction, data As StructureElement, settings As FormCreatePointCadastral) As List(Of (VertexIndex As Integer, Prev As Coordinate, Current As Coordinate, [Next] As Coordinate))
        Dim pl = DirectCast(tr.GetObject(GetObjectIdByHandle(data.IdObject), OpenMode.ForRead), Polyline)
        Dim polygon = (data.TypeGeometry = StructureElement.typeGeometryObject.polygon)
        Dim result = NumberingVertices(tr, pl, settings, polygon)
        If Not polygon Then Return result
        Dim shape = SelectCadastralObject.getCadastralPolygonWithHoles(pl, True)
        If shape Is Nothing Then Return result
        For Each ring In shape.InteriorRings
            Dim hole = TryCast(ring.UserData, StructureElement)
            If hole Is Nothing OrElse hole.TablePS <> "CADASTRAL_OSTROV" Then Continue For
            Dim inner = DirectCast(tr.GetObject(GetObjectIdByHandle(hole.IdObject), OpenMode.ForRead), Polyline)
            result.AddRange(NumberingVertices(tr, inner, settings, True))
        Next
        Return result
    End Function

    Private Const PointTable As String = "CADASTRAL_POINT"

    ' У старых точек TablePS и IdStructure могли быть переставлены. Настоящий ID остался в KeyParameter.
    Private Shared Function PointOwner(data As StructureElement) As String
        If data.IdStructure <> PointTable Then Return data.IdStructure
        Return CStr(CadastralTools.JsonValidator.GetValueFromJson(data.KeyParameter, "IDRNG"))
    End Function

    Private Shared Sub SavePointData(tr As Transaction, block As BlockReference, data As StructureElement, definition As ObjectId)
        If definition.IsNull Then Throw New InvalidOperationException("В шаблоне отсутствует таблица " & PointTable)
        If Not FuncXRecords.setXRecords(block, data, tr) Then Throw New InvalidOperationException("Не записан XRecord точки " & block.Handle.ToString())
        Dim attached = Autodesk.Aec.PropertyData.DatabaseServices.PropertyDataServices.GetPropertySets(block)
        If Not attached.Cast(Of ObjectId)().Any(Function(id) DirectCast(tr.GetObject(id, OpenMode.ForRead), Autodesk.Aec.PropertyData.DatabaseServices.PropertySet).PropertySetDefinitionName = PointTable) Then
            If Not FuncPropertySet.FuncAddDataSetProperties(block, definition, tr) Then
                Throw New InvalidOperationException("Не удалось присоединить " & PointTable & " к точке " & block.Handle.ToString())
            End If
        End If
        If Not FuncPropertySet.FuncWriteDataSetByStructureElement(block, data) OrElse
            FuncPropertySet.FuncReadValueSetProperties(block, "IDRNG", PointTable) <> data.IdStructure OrElse
            FuncPropertySet.FuncReadValueSetProperties(block, "Number", PointTable) <> CStr(CadastralTools.JsonValidator.GetValueFromJson(data.KeyParameter, "Number")) Then
            Throw New InvalidOperationException($"Проверьте поля IDRNG и Number таблицы {PointTable} у точки {block.Handle}.")
        End If
    End Sub

    ''' <summary>
    ''' Создаёт новую точку или перенумеровывает существующую, сохраняя её Handle и LOCALID.
    ''' В атрибут номера попадает префикс с номером, в PropertySet эти значения записываются отдельно.
    ''' </summary>
    Private Shared Function WriteNumberedPoint(tr As Transaction, settings As FormCreatePointCadastral, style As StyleCadastralBlock,
                                               definition As ObjectId, owner As String, number As Integer, delta As String,
                                               position As Point3d, labelPosition As Double(), Optional existing As BlockReference = Nothing) As BlockReference
        If String.IsNullOrWhiteSpace(owner) Then Throw New InvalidOperationException("У контура нет LOCALID.")
        Dim fields As New Dictionary(Of String, String) From {
            {"LABEL", settings.deskBlockStyle}, {"Number", CStr(number)}, {"PrefNumber", settings.prefNumber},
            {"Delta", delta}, {"FastDesk", settings.zakrPoint}, {"MethodCoordinates", settings.metodCoord}, {"IDRNG", owner}}
        Dim values As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
            {"DELTA", delta}, {"FASTDESK", settings.zakrPoint}, {"METHODCOORDINATES", settings.metodCoord}}
        values(settings.nameAttribyteNumber) = settings.prefNumber & number
        Dim block = existing
        Dim data As StructureElement = Nothing
        If block Is Nothing Then
            Dim attributes As New List(Of StyleCadastralAttributeBlock)
            Dim props = settings.arrayAttribytes
            For i As Integer = 1 To props.GetUpperBound(0)
                Dim tag = CadastralTools.MathFunction.findValueToArray2d(props, "TagAttribute", 0, i)
                Dim attr As New StyleCadastralAttributeBlock With {.TagAttribute = tag,
                    .DefinitionAttribute = CadastralTools.MathFunction.findValueToArray2d(props, "DefinitionAttribute", 0, i),
                    .XAttribute = position.X, .YAttribute = position.Y}
                If values.ContainsKey(tag) Then attr.TextStringAttribute = values(tag)
                If String.Equals(tag, settings.nameAttribyteNumber, StringComparison.OrdinalIgnoreCase) Then
                    attr.HeightAttribute = settings.scalePoint * settings.hText
                    attr.XAttribute = labelPosition(0)
                    attr.YAttribute = labelPosition(1)
                    attr.HorizontalAlignment = labelPosition(2)
                    attr.VerticalAlignment = labelPosition(3)
                End If
                attributes.Add(attr)
            Next
            block = CreateDWGObject.CreateBlock(position, style, attributes)
            If block Is Nothing Then Throw New InvalidOperationException($"Не удалось вставить блок {style.NameBlock} для точки {number}.")
            data = CadastralTools.CadastralPoint.createDataPoint(settings.categoryZN, settings.tableZN, settings.deskBlockStyle,
                tablePS:=PointTable, idStructures:=owner, propertiesPoint:=fields, handle:=block.Handle.ToString())
        Else
            If Not FuncXRecords.getXRecords(block, data) OrElse data Is Nothing Then Throw New InvalidOperationException("Нет XRecord у точки " & block.Handle.ToString())
            data.TablePS = PointTable
            data.IdStructure = owner
            For Each pair In fields
                data.KeyParameter = CadastralTools.JsonValidator.SetJsonFieldValue(data.KeyParameter, pair.Key, pair.Value)
            Next
            For Each id As ObjectId In block.AttributeCollection
                Dim attr = DirectCast(tr.GetObject(id, OpenMode.ForRead), AttributeReference)
                If Not values.ContainsKey(attr.Tag) Then Continue For
                tr.GetObject(id, OpenMode.ForWrite)
                attr.TextString = values(attr.Tag)
            Next
        End If
        Dim tags = StyleCadastralAttributeBlock.readArrtibutes(style.DBDrawing, block)
        If tags Is Nothing OrElse Not tags.Any(Function(pair) String.Equals(pair.Key, settings.nameAttribyteNumber, StringComparison.OrdinalIgnoreCase) AndAlso
                pair.Value = values(settings.nameAttribyteNumber)) Then
            Throw New InvalidOperationException($"Не записан атрибут {settings.nameAttribyteNumber} блока {style.NameBlock}.")
        End If
        SavePointData(tr, block, data, definition)
        Return block
    End Function

    Private Shared Sub NumberContours(tr As Transaction, doc As Document, settings As FormCreatePointCadastral,
                                      style As StyleCadastralBlock, selection As SelectionSet, points As Dictionary(Of String, Point),
                                      number As Integer, renumber As Boolean)
        Dim contours = OrderedContours(tr, doc.Database, settings, selection, renumber)
        If contours.Count = 0 Then
            doc.Editor.WriteMessage(vbLf & "Среди выбранных объектов нет контуров типа " & settings.deskObjectStyle)
            Return
        End If
        Dim definition = FuncPropertySet.FuncCreateTablePSByXML(settings.PutchTemlateXML, PointTable)
        Dim pending As New HashSet(Of String)
        If renumber Then
            Dim owners As New HashSet(Of String)(contours.Select(Function(item) item.IdElement))
            For Each entry In points
                If owners.Contains(GetAttributeValue(entry.Value, "IDRNG")) Then pending.Add(entry.Key)
            Next
        End If
        Dim used As New HashSet(Of String)
        Dim repaired As Integer = 0, first = number
        For Each data As StructureElement In contours
            Dim owner = data.IdElement
            If String.IsNullOrWhiteSpace(owner) Then Throw New InvalidOperationException("Отсутствует LOCALID у контура " & data.IdObject)
            If ProjectNumber(data) = 0 Then doc.Editor.WriteMessage(vbLf & "Контур без проектного номера обработан в конце. Handle " & data.IdObject)
            Dim delta = PointDelta(settings, data)
            For Each vertex In ContourVertices(tr, data, settings)
                Dim pt As New Point(vertex.Current)
                Dim matches = If(renumber OrElse settings.boolDublePoint,
                                 CadastralTools.CadastralPoint.getPointsByCoordinates(pt, points, settings.tolerance),
                                 New Dictionary(Of String, Point))
                Dim found As Boolean = False
                ' При малом расстоянии между вершинами сначала проверяем ближайшую свободную точку своего контура.
                For Each entry In matches.OrderBy(Function(pair) pair.Value.Distance(pt))
                    If GetAttributeValue(entry.Value, "IDRNG") <> owner Then Continue For
                    Dim id = GetObjectIdByHandle(entry.Key)
                    If id.IsNull OrElse id.IsErased Then Continue For
                    Dim block = DirectCast(tr.GetObject(id, OpenMode.ForRead), BlockReference)
                    If Not renumber Then
                        ' Повторный запуск восстанавливает старую связь, не меняя номер существующей точки.
                        Dim old As StructureElement = Nothing
                        If FuncXRecords.getXRecords(block, old) AndAlso old IsNot Nothing AndAlso
                            old.IdStructure = PointTable AndAlso PointOwner(old) = owner Then
                            tr.GetObject(id, OpenMode.ForWrite)
                            old.TablePS = PointTable
                            old.IdStructure = owner
                            SavePointData(tr, block, old, definition)
                            repaired += 1
                        End If
                        Continue For
                    End If
                    If Not used.Add(entry.Key) Then Continue For
                    tr.GetObject(id, OpenMode.ForWrite)
                    WriteNumberedPoint(tr, settings, style, definition, owner, number, delta, block.Position, Nothing, block)
                    found = True
                    Exit For
                Next
                If found Then
                    number += 1
                    Continue For
                End If
                If settings.boolDublePoint AndAlso matches.Count > 0 Then Continue For

                Dim insAttr As Double() = {}
                If Not CadastralTools.CadastralPoint.calculatePositionAttributeBlock(New Point(vertex.Prev), pt, New Point(vertex.Next),
                        insAttr, settings.offsetText * settings.scalePoint, True) Then
                    Throw New InvalidOperationException("Не удалось вычислить положение номера " & number)
                End If
                Dim position As New Point3d(pt.X, pt.Y, 0)
                Dim inserted = WriteNumberedPoint(tr, settings, style, definition, owner, number, delta, position, insAttr)
                Dim handle = inserted.Handle.ToString()
                pt.UserData = New Dictionary(Of String, String) From {{settings.nameAttribyteNumber, settings.prefNumber & number}, {"IDRNG", owner}}
                points.Add(handle, pt)
                used.Add(handle)
                number += 1
            Next
        Next

        ' В список удаления входят только старые точки обработанных контуров.
        pending.ExceptWith(used)
        If pending.Count > 0 AndAlso MsgBox($"Удалить лишние точки обработанных контуров ({pending.Count})?", MsgBoxStyle.OkCancel) = MsgBoxResult.Ok Then
            For Each handle In pending
                EraseGeoPoint(tr, GetObjectIdByHandle(handle))
            Next
        End If
        doc.Editor.WriteMessage(vbLf & $"Присвоено номеров {number - first}. Восстановлено связей {repaired}.")
    End Sub
    '===================================================================================================================
    'ручная нумерация полигонов: точку вставки блока указывает пользователь
    'Установки — то же диалоговое окно и тот же стиль блока, что и в AutoNumberCadastralObject
    '===================================================================================================================
    <CommandMethod("CreateCadastralPoint")>
    Public Sub CreateCadastralPoint()
        Dim doc = Application.DocumentManager.MdiActiveDocument
        Dim ed = doc.Editor
        Dim db = doc.Database
        SaveActiveDocument(doc)
        Try
            Using settings As New FormCreatePointCadastral(AcadFunction.FuncReadCurrentAnnotativeScaleDWG(),
                                                           FuncFiles.getSupportFolderPath("Civil3DToolsUtility"))
                settings.ShowDialog()
                If Not settings.boolShow Then Return
                Using locker = doc.LockDocument()
                    Dim style As StyleCadastralBlock
                    Dim definition As ObjectId
                    Dim points As Dictionary(Of String, Point)
                    Dim number As Integer
                    Using tr = db.TransactionManager.StartTransaction()
                        style = PointStyle(tr, db, settings)
                        points = SelectCadastralObject.getPointByListBlockReference(db, style.NameBlock)
                        number = AskPointNumber(ed, CadastralTools.CadastralPoint.getLargNumber(points, settings.nameAttribyteNumber))
                        If number < 1 Then Return
                        definition = FuncPropertySet.FuncCreateTablePSByXML(settings.PutchTemlateXML, PointTable)
                        tr.Commit()
                    End Using
                    Dim first = number
                    Dim options As New PromptEntityOptions(vbLf & "Укажите вершину полилинии (Enter — завершить нумерацию): ")
                    options.SetRejectMessage(vbLf & "Выберите полилинию.")
                    options.AddAllowedClass(GetType(Polyline), False)
                    options.AllowNone = True
                    Do
                        Dim picked = ed.GetEntity(options)
                        If picked.Status <> PromptStatus.OK Then Exit Do
                        Using tr = db.TransactionManager.StartTransaction()
                            Dim pl = DirectCast(tr.GetObject(picked.ObjectId, OpenMode.ForRead), Polyline)
                            Dim data As StructureElement = Nothing
                            If Not FuncXRecords.getXRecords(pl, data) OrElse data Is Nothing Then
                                ed.WriteMessage(vbLf & "У полилинии нет данных кадастрового объекта.")
                                Continue Do
                            End If
                            Dim hole = data.TablePS = "CADASTRAL_OSTROV"
                            If Not hole AndAlso (data.TypeGeometry <> settings.typeGeometry OrElse
                                    Not String.Equals(data.Description, settings.deskObjectStyle, StringComparison.OrdinalIgnoreCase)) Then
                                ed.WriteMessage(vbLf & "Выберите объект типа " & settings.deskObjectStyle)
                                Continue Do
                            End If
                            Dim position = GetNearestVertexPoint(pl, picked.PickedPoint)
                            Dim pt As New Point(position.X, position.Y)
                            If CadastralTools.CadastralPoint.HasPoint(pt, points, "", settings.tolerance) Then
                                ed.WriteMessage(vbLf & "В этой вершине уже есть точка.")
                                Continue Do
                            End If
                            Dim insAttr As Double() = {}
                            If Not GetPointAttributePosition(pl, position, settings.offsetText * settings.scalePoint, insAttr) Then
                                ed.WriteMessage(vbLf & "Не удалось рассчитать положение номера.")
                                Continue Do
                            End If
                            Dim owner = If(hole, data.IdStructure, data.IdElement)
                            Dim block = WriteNumberedPoint(tr, settings, style, definition, owner, number, PointDelta(settings, data), position, insAttr)
                            Dim handle = block.Handle.ToString()
                            tr.Commit()
                            points.Add(handle, pt)
                            ed.WriteMessage(vbLf & "Вставлена точка " & settings.prefNumber & number)
                            number += 1
                        End Using
                        Application.UpdateScreen()
                    Loop
                    ed.WriteMessage(vbLf & "Вставлено точек: " & (number - first))
                End Using
            End Using
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Вставка точки отменена. " & ex.Message)
        End Try
    End Sub
    '===================================================================================================================
    'положение номера точки для ручной нумерации
    'Смещение отсчитывается от указанной точки (обычно это ближайшая вершина полилинии),
    'а всю геометрию считает CadastralTools.CadastralPoint.GetPositionAttributeByLine —
    'она не зависит от CAD и одинаково работает с замкнутыми и разомкнутыми линиями.
    'Возвращает массив: X, Y, ГорВыр(1-лево 2-право), ВертВыр(1-низ 2-верх)
    '===================================================================================================================
    Private Shared Function GetPointAttributePosition(ByVal Pline As Autodesk.AutoCAD.DatabaseServices.Polyline, ByVal insertPoint As Point3d, ByVal Dist As Double, ByRef insAttr As Double()) As Boolean
        GetPointAttributePosition = False
        If IsNothing(Pline) = True Then Return False
        Dim count As Integer = Pline.NumberOfVertices
        If count < 2 Then Return False

        'линия NTS из вершин полилинии.
        'У замкнутой полилинии AutoCAD последняя вершина НЕ дублирует первую, поэтому
        'замыкаем список координат сами — тогда NTS считает линию замкнутой и обход
        'вершин идёт по кругу, как и положено
        Dim pointCount As Integer = count
        If Pline.Closed = True Then pointCount = count + 1
        Dim userCoords(pointCount - 1) As NetTopologySuite.Geometries.Coordinate
        For i As Integer = 0 To count - 1
            Dim pt As Point2d = Pline.GetPoint2dAt(i)
            userCoords(i) = New NetTopologySuite.Geometries.Coordinate(pt.X, pt.Y)
        Next i
        If Pline.Closed = True Then
            userCoords(count) = New NetTopologySuite.Geometries.Coordinate(userCoords(0).X, userCoords(0).Y)
        End If

        Dim userLine As NetTopologySuite.Geometries.LineString = Nothing
        Try
            userLine = New NetTopologySuite.Geometries.GeometryFactory().CreateLineString(userCoords)
        Catch ex As System.Exception
            Return False
        End Try
        If IsNothing(userLine) = True Then Return False

        'смещение отсчитываем от указанной точки; замкнутость NTS определит по IsClosed
        Dim userPoint As NetTopologySuite.Geometries.Coordinate = New NetTopologySuite.Geometries.Coordinate(insertPoint.X, insertPoint.Y)
        GetPointAttributePosition = CadastralTools.CadastralPoint.GetPositionAttributeByLine(userLine, Dist, insAttr, userPoint, True, False)
        Return GetPointAttributePosition
    End Function
    '===================================================================================================================
    'индекс ближайшей к указанной точке вершины полилинии
    '===================================================================================================================
    Private Shared Function GetNearestVertexIndex(ByVal Pline As Autodesk.AutoCAD.DatabaseServices.Polyline, ByVal pickedPoint As Point3d) As Integer
        GetNearestVertexIndex = -1
        If IsNothing(Pline) = True Then Return -1
        Dim count As Integer = Pline.NumberOfVertices
        If count < 1 Then Return -1

        Dim userPoint As Point2d = New Point2d(pickedPoint.X, pickedPoint.Y)
        Dim minDistance As Double = Double.MaxValue
        For i As Integer = 0 To count - 1
            Dim distance As Double = Pline.GetPoint2dAt(i).GetDistanceTo(userPoint)
            If distance < minDistance Then
                minDistance = distance
                GetNearestVertexIndex = i
            End If
        Next i
        Return GetNearestVertexIndex
    End Function
    '===================================================================================================================
    'ближайшая к указанному месту вершина полилинии — в неё вставляется блок
    '===================================================================================================================
    Private Shared Function GetNearestVertexPoint(ByVal Pline As Autodesk.AutoCAD.DatabaseServices.Polyline, ByVal pickedPoint As Point3d) As Point3d
        Dim numberVertex As Integer = GetNearestVertexIndex(Pline, pickedPoint)
        If numberVertex < 0 Then Return pickedPoint
        Dim pt As Point2d = Pline.GetPoint2dAt(numberVertex)
        Return New Point3d(pt.X, pt.Y, 0) 'Z=0: атрибут номера CreateBlock ставит в эту же плоскость
    End Function
    '===================================================================================================================
    'ОБЩИЕ ПОМОЩНИКИ КОМАНД РАБОТЫ С КАДАСТРОВЫМИ ТОЧКАМИ
    '===================================================================================================================
    'сохраняем активный документ
    Private Shared Sub SaveActiveDocument(ByVal acDoc As Document)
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
    End Sub
    '===================================================================================================================
    'выбор блока-образца; Nothing — пользователь отказался или выбран не блок
    '===================================================================================================================
    Private Shared Function PickSampleBlock(ByVal tr As Transaction, ByVal ed As Editor) As BlockReference
        Dim per As PromptEntityResult = ed.GetEntity(vbLf & "Выберите один блок в качестве образца:")
        If per.Status <> PromptStatus.OK Then
            ed.WriteMessage(vbLf & "Блок не выбран.")
            Return Nothing
        End If
        Dim blk As BlockReference = TryCast(tr.GetObject(per.ObjectId, OpenMode.ForRead, False), BlockReference)
        If IsNothing(blk) = True Then ed.WriteMessage(vbLf & "Выбранный объект не является блоком.")
        Return blk
    End Function
    '===================================================================================================================
    'имена видимых атрибутов блока (без повторов)
    '===================================================================================================================
    Private Shared Function GetVisibleAttributeTags(ByVal tr As Transaction, ByVal blk As BlockReference) As List(Of String)
        Dim result As New List(Of String)
        If IsNothing(blk) = True Then Return result
        Dim attCol As AttributeCollection = blk.AttributeCollection
        For Each attId As ObjectId In attCol
            Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForRead), AttributeReference)
            If IsNothing(attRef) = True Then Continue For
            If attRef.Visible = False Then Continue For
            Dim tagName As String = attRef.Tag.Trim
            If tagName.Length = 0 Then Continue For
            If result.Contains(tagName) = False Then result.Add(tagName)
        Next
        Return result
    End Function
    '===================================================================================================================
    'выбор атрибута из списка видимых атрибутов образца;
    'если атрибут один — диалог не нужен, пустая строка — прервано
    '===================================================================================================================
    Private Shared Function GetAttributeName(ByVal ed As Editor, ByVal userKeywords As List(Of String), Optional ByVal message As String = "Выберите атрибут:") As String
        If userKeywords Is Nothing OrElse userKeywords.Count = 0 Then Return ""
        If userKeywords.Count = 1 Then
            ed.WriteMessage(vbLf & "Атрибут для работы: " & userKeywords(0))
            Return userKeywords(0)
        End If
        'имя атрибута становится ключевым словом, поэтому пробелы в нём недопустимы
        Dim listKeyword As New List(Of String)
        For i As Integer = 0 To userKeywords.Count - 1
            If userKeywords(i).Contains(" ") = True Then Continue For
            listKeyword.Add(userKeywords(i))
        Next
        If listKeyword.Count = 0 Then Return ""
        If listKeyword.Count = 1 Then
            ed.WriteMessage(vbLf & "Атрибут для работы: " & listKeyword(0))
            Return listKeyword(0)
        End If
        Return GetKeywordFromList(ed, message, listKeyword.ToArray(), listKeyword(0))
    End Function
    '===================================================================================================================
    'отбор блоков по образцу: имя блока берём у образца, значения атрибутов — в UserData точки
    '===================================================================================================================
    Private Shared Function GetSamplePointDictionary(ByVal db As Database, ByVal blkSample As BlockReference) As Dictionary(Of String, NetTopologySuite.Geometries.Point)
        Dim result As New Dictionary(Of String, NetTopologySuite.Geometries.Point)
        If IsNothing(blkSample) = True Then Return result
        Return SelectCadastralObject.getPointByListBlockReference(db, blkSample.Name)
    End Function
    '===================================================================================================================
    'ObjectId по хендлу; ObjectId.Null — если хендл пустой или объект не найден
    '===================================================================================================================
    Private Shared Function GetObjectIdByHandle(ByVal handle As String) As ObjectId
        If IsNothing(handle) = True Then Return ObjectId.Null
        If handle.Trim.Length = 0 Then Return ObjectId.Null
        If handle Like "0" Then Return ObjectId.Null
        Dim idPoint As ObjectId = AcadFunction.FuncReturnObjectID(handle)
        If idPoint.IsNull = True Then Return ObjectId.Null
        Return idPoint
    End Function
    '===================================================================================================================
    'хендл точки из списка по координатам; пустая строка — точки в узле нет
    '===================================================================================================================
    Private Shared Function GetHandleByPoint(ByVal listBlockReference As Dictionary(Of String, NetTopologySuite.Geometries.Point), ByVal pt As Point2d, ByVal tolerance As Double) As String
        If IsNothing(listBlockReference) = True Then Return ""
        If listBlockReference.Count = 0 Then Return ""
        Dim userPoint As NetTopologySuite.Geometries.Point = New NetTopologySuite.Geometries.Point(pt.X, pt.Y)
        Dim handlePoint As String = CadastralTools.CadastralPoint.getIDPointByCoordinates(userPoint, listBlockReference, "", tolerance)
        If IsNothing(handlePoint) = True Then Return ""
        If handlePoint Like "0" Then Return ""
        Return handlePoint
    End Function
    '===================================================================================================================
    'идентификаторы всех точек из списка
    '===================================================================================================================
    Private Shared Function GetIdsByDictionary(ByVal listBlockReference As Dictionary(Of String, NetTopologySuite.Geometries.Point)) As ObjectIdCollection
        Dim result As ObjectIdCollection = New ObjectIdCollection()
        If IsNothing(listBlockReference) = True Then Return result
        For Each kvp As KeyValuePair(Of String, NetTopologySuite.Geometries.Point) In listBlockReference
            Dim idPoint As ObjectId = GetObjectIdByHandle(kvp.Key)
            If idPoint.IsNull = False Then
                If result.Contains(idPoint) = False Then result.Add(idPoint)
            End If
        Next
        Return result
    End Function
    '===================================================================================================================
    'значение выбранного атрибута точки из списка; пустая строка — атрибута нет
    '===================================================================================================================
    Private Shared Function GetAttributeValue(ByVal userPoint As NetTopologySuite.Geometries.Point, ByVal nameAttribute As String) As String
        If IsNothing(userPoint) = True Then Return ""
        If TypeOf userPoint.UserData IsNot Dictionary(Of String, String) Then Return ""
        Dim dictAttributes As Dictionary(Of String, String) = userPoint.UserData
        If dictAttributes.ContainsKey(nameAttribute) = False Then Return ""
        Return dictAttributes.Item(nameAttribute)
    End Function
    '===================================================================================================================
    'подходит ли точка под статус: Новые — есть "н", Существующие — только цифры,
    'сТарые — есть "%"; "Все" и пустая строка — подходит любая точка
    '===================================================================================================================
    Private Shared Function IsPointByStatus(ByVal strNumber As String, ByVal status As String) As Boolean
        If IsNothing(strNumber) = True Then strNumber = ""
        Dim tempStr As String = strNumber.Trim
        If status.Trim.Length = 0 Then Return True
        If status Like "Все" Then Return True
        If status Like "Новые" Then
            If tempStr.IndexOf("н") <> -1 OrElse tempStr.IndexOf("Н") <> -1 Then Return True
            Return False
        End If
        If status Like "Существующие" Then Return IsNumeric(tempStr)
        If status Like "сТарые" Then
            If tempStr.IndexOf("%") <> -1 Then Return True
            Return False
        End If
        Return False
    End Function
    '===================================================================================================================
    'удаление точки; False — объект не найден или уже удалён
    '===================================================================================================================
    Private Shared Function EraseGeoPoint(ByVal tr As Transaction, ByVal idPoint As ObjectId) As Boolean
        If idPoint.IsNull = True Then Return False
        Dim entPoint As Entity = TryCast(tr.GetObject(idPoint, OpenMode.ForWrite, False), Entity)
        If IsNothing(entPoint) = True Then Return False
        If entPoint.IsErased = True Then Return False
        entPoint.Erase()
        Return True
    End Function
    '===================================================================================================================
    'показать блок точки: подсветить и наехать видом
    '===================================================================================================================
    Private Shared Sub ShowPointBlock(ByVal ed As Editor, ByVal blk As BlockReference)
        If IsNothing(blk) = True Then Return
        ed.SetImpliedSelection(New ObjectId() {blk.ObjectId})
        Dim centrePoint As Point3d = blk.Position
        SubZoom.Zoom(New Point3d(centrePoint.X - 10, centrePoint.Y - 10, 0),
                     New Point3d(centrePoint.X + 10, centrePoint.Y + 10, 0), New Point3d(), 1)
    End Sub
    '===================================================================================================================
    'выбор режима обработки по ключевому слову; пустая строка — пользователь прервал команду
    '===================================================================================================================
    Private Shared Function GetKeywordMode(ByVal ed As Editor, ByVal message As String, ByVal userKeywords As String(), ByVal defaultKeyword As String) As String
        Dim pIntOpts As PromptKeywordOptions = New PromptKeywordOptions("")
        pIntOpts.Message = vbCrLf & message
        For i As Integer = 0 To userKeywords.Length - 1
            pIntOpts.Keywords.Add(userKeywords(i))
        Next i
        pIntOpts.Keywords.Default = defaultKeyword
        pIntOpts.AllowNone = True
        Dim pIntRes As PromptResult = ed.GetKeywords(pIntOpts)
        If pIntRes.Status = PromptStatus.Cancel Or pIntRes.Status = PromptStatus.Error Then Return ""
        Return pIntRes.StringResult
    End Function
    '===================================================================================================================
    'имя блока-образца, выбранного пользователем
    '===================================================================================================================
    Private Shared Function GetPickedBlockName(ByVal tr As Transaction, ByVal ed As Editor) As String
        Dim per As PromptEntityResult = ed.GetEntity(vbLf & "Выберите один блок, для образца:")
        If per.Status <> PromptStatus.OK Then Return ""
        Dim blk As BlockReference = TryCast(tr.GetObject(per.ObjectId, OpenMode.ForRead, False), BlockReference)
        If IsNothing(blk) = True Then Return ""
        Return blk.Name
    End Function
    '===================================================================================================================
    'точки, стоящие в узлах полилинии (диапазон вершин включительно); без диапазона — все вершины
    'Точки ищутся в отобранном по образцу списке по координатам узлов
    '===================================================================================================================
    Private Shared Function GetGeoPointIdsInPolyline(ByVal Pline As Autodesk.AutoCAD.DatabaseServices.Polyline,
                                                     ByVal listBlockReference As Dictionary(Of String, NetTopologySuite.Geometries.Point),
                                                     Optional ByVal numberVertexStart As Integer = -1,
                                                     Optional ByVal numberVertexEnd As Integer = -1,
                                                     Optional ByVal tolerance As Double = 0.01) As ObjectIdCollection
        Dim result As ObjectIdCollection = New ObjectIdCollection()
        If IsNothing(Pline) = True Then Return result
        If IsNothing(listBlockReference) = True Then Return result
        If listBlockReference.Count = 0 Then Return result
        Dim count As Integer = Pline.NumberOfVertices
        If count < 1 Then Return result
        If numberVertexStart < 0 Then numberVertexStart = 0
        If numberVertexEnd < 0 OrElse numberVertexEnd > count - 1 Then numberVertexEnd = count - 1
        If numberVertexStart > numberVertexEnd Then Return result

        For i As Integer = numberVertexStart To numberVertexEnd
            Dim handlePoint As String = GetHandleByPoint(listBlockReference, Pline.GetPoint2dAt(i), tolerance)
            If handlePoint.Trim.Length = 0 Then Continue For
            Dim idPoint As ObjectId = GetObjectIdByHandle(handlePoint)
            If idPoint.IsNull = True Then Continue For
            If result.Contains(idPoint) = False Then result.Add(idPoint)
        Next i
        Return result
    End Function
    '===================================================================================================================
    'выбор диапазона вершин на одной полилинии (двумя щелчками)
    '===================================================================================================================
    Private Shared Function PickVertexRange(ByVal tr As Transaction,
                                            ByVal ed As Editor,
                                            ByRef Pline As Autodesk.AutoCAD.DatabaseServices.Polyline,
                                            ByRef numberVertexStart As Integer,
                                            ByRef numberVertexEnd As Integer) As Boolean
        PickVertexRange = False
        Pline = Nothing
        numberVertexStart = -1
        numberVertexEnd = -1

        Dim per As PromptEntityResult = ed.GetEntity(vbLf & "Выберите первую точку ближайшую к узлу полилинии:")
        If per.Status = PromptStatus.OK Then
            Dim entObj As Autodesk.AutoCAD.DatabaseServices.Polyline = TryCast(tr.GetObject(per.ObjectId, OpenMode.ForRead, False), Autodesk.AutoCAD.DatabaseServices.Polyline)
            If IsNothing(entObj) = False Then
                Pline = entObj
                numberVertexStart = GetNearestVertexIndex(Pline, per.PickedPoint)
            End If
        End If

        per = ed.GetEntity(vbLf & "Выберите последнюю точку ближайшую к узлу полилинии:")
        If per.Status = PromptStatus.OK Then
            Dim entObj As Autodesk.AutoCAD.DatabaseServices.Polyline = TryCast(tr.GetObject(per.ObjectId, OpenMode.ForRead, False), Autodesk.AutoCAD.DatabaseServices.Polyline)
            If IsNothing(entObj) = False Then
                If IsNothing(Pline) = False Then
                    If Pline.Id <> per.ObjectId Then
                        MsgBox("Обработать точки можно только если они находятся на одной и той же полилинии. Макро прервано!!!")
                        Return False
                    End If
                Else
                    Pline = entObj
                End If
                numberVertexEnd = GetNearestVertexIndex(Pline, per.PickedPoint)
            End If
        End If

        If IsNothing(Pline) = False Then
            If numberVertexStart = -1 Then numberVertexStart = 0
            If numberVertexEnd = -1 Then numberVertexEnd = Pline.NumberOfVertices - 1
            'если конец указан раньше начала — меняем местами
            If numberVertexStart > numberVertexEnd Then
                Dim tempVertex As Integer = numberVertexStart
                numberVertexStart = numberVertexEnd
                numberVertexEnd = tempVertex
            End If
            PickVertexRange = True
        End If
        Return PickVertexRange
    End Function
    '===================================================================================================================
    'сбор точек по режиму обработки:
    '  Все      — все отобранные по образцу точки,
    '  Полигон  — точки в узлах выбранных полилиний,
    '  Диапазон — точки в узлах диапазона вершин одной полилинии
    '===================================================================================================================
    Private Shared Function GetTargetGeoPointIds(ByVal tr As Transaction,
                                                 ByVal ed As Editor,
                                                 ByVal mode As String,
                                                 ByVal listBlockReference As Dictionary(Of String, NetTopologySuite.Geometries.Point)) As ObjectIdCollection
        Dim result As ObjectIdCollection = New ObjectIdCollection()
        Select Case mode
            Case "Все"
                result = GetIdsByDictionary(listBlockReference)
            Case "Полигон"
                Dim acSSPrompt As PromptSelectionResult = ed.GetSelection()
                If acSSPrompt.Status = PromptStatus.OK Then
                    For Each IDObj As ObjectId In acSSPrompt.Value.GetObjectIds
                        Dim Pline As Autodesk.AutoCAD.DatabaseServices.Polyline = TryCast(tr.GetObject(IDObj, OpenMode.ForRead, False), Autodesk.AutoCAD.DatabaseServices.Polyline)
                        If IsNothing(Pline) = False Then
                            Dim idsPoint As ObjectIdCollection = GetGeoPointIdsInPolyline(Pline, listBlockReference)
                            For Each idPoint As ObjectId In idsPoint
                                If result.Contains(idPoint) = False Then result.Add(idPoint)
                            Next
                        End If
                    Next
                End If
            Case "Диапазон"
                Dim Pline As Autodesk.AutoCAD.DatabaseServices.Polyline = Nothing
                Dim numberVertexStart As Integer = -1
                Dim numberVertexEnd As Integer = -1
                If PickVertexRange(tr, ed, Pline, numberVertexStart, numberVertexEnd) = True Then
                    result = GetGeoPointIdsInPolyline(Pline, listBlockReference, numberVertexStart, numberVertexEnd)
                End If
        End Select
        Return result
    End Function
    '===================================================================================================================
    'выбор одного значения из списка (например, имени атрибута); пустая строка — прервано
    '===================================================================================================================
    Private Shared Function GetKeywordFromList(ByVal ed As Editor, ByVal message As String, ByVal userKeywords As String(), ByVal defaultKeyword As String) As String
        GetKeywordFromList = ""
        If userKeywords Is Nothing OrElse userKeywords.Length = 0 Then Return ""
        Dim pIntOpts As PromptKeywordOptions = New PromptKeywordOptions("")
        pIntOpts.Message = vbCrLf & message
        For i As Integer = 0 To userKeywords.Length - 1
            pIntOpts.Keywords.Add(userKeywords(i))
        Next i
        pIntOpts.Keywords.Default = defaultKeyword
        pIntOpts.AllowNone = False
        Dim pIntRes As PromptResult = ed.GetKeywords(pIntOpts)
        If pIntRes.Status = PromptStatus.Cancel Or pIntRes.Status = PromptStatus.Error Then Return ""
        If pIntRes.Status = PromptStatus.None Then Return defaultKeyword
        If pIntRes.StringResult.Trim.Length = 0 Then Return defaultKeyword
        Return pIntRes.StringResult
    End Function
    '===================================================================================================================
    'найти точку с наибольшим номером
    'Пользователь выбирает блок-образец, затем атрибут, из которого читается номер,
    'после чего по чертежу отбираются блоки того же имени и показывается блок
    'с наибольшим номером
    '===================================================================================================================
    <CommandMethod("FindGeopointToLargNumber")>
    Public Sub FindGeopointToLargNumber()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim db As Database = acDoc.Database
        Dim ed As Editor = acDoc.Editor
        SaveActiveDocument(acDoc)
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Try
                '1. блок-образец
                Dim per As PromptEntityResult = ed.GetEntity(vbLf & "Выберите один блок в качестве образца:")
                If per.Status <> PromptStatus.OK Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Блок не выбран.")
                    Exit Sub
                End If
                Dim blkSample As BlockReference = TryCast(tr.GetObject(per.ObjectId, OpenMode.ForRead, False), BlockReference)
                If IsNothing(blkSample) = True Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Выбранный объект не является блоком.")
                    Exit Sub
                End If

                '2. видимые атрибуты образца — из них собираем список для выбора
                Dim userKeywords As New List(Of String)
                Dim countSkipTag As Integer = 0
                Dim attCol As AttributeCollection = blkSample.AttributeCollection
                For Each attId As ObjectId In attCol
                    Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForRead), AttributeReference)
                    If IsNothing(attRef) = True Then Continue For
                    If attRef.Visible = False Then Continue For
                    Dim tagName As String = attRef.Tag.Trim
                    If tagName.Length = 0 Then Continue For
                    'имя атрибута становится ключевым словом, поэтому пробелы в нём недопустимы
                    If tagName.Contains(" ") = True Then
                        countSkipTag += 1
                        Continue For
                    End If
                    If userKeywords.Contains(tagName) = False Then userKeywords.Add(tagName)
                Next
                If userKeywords.Count = 0 Then
                    tr.Commit()
                    MsgBox("У выбранного блока нет видимых атрибутов, пригодных для выбора.")
                    Exit Sub
                End If
                If countSkipTag > 0 Then
                    ed.WriteMessage(vbLf & "Атрибутов с пробелом в имени пропущено: " & countSkipTag)
                End If

                '3. выбор атрибута, из которого читаем номер
                Dim nameAttribute As String = GetKeywordFromList(ed, "Выберите атрибут, из которого читать номер:", userKeywords.ToArray(), userKeywords(0))
                If nameAttribute.Trim.Length = 0 Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Атрибут не выбран.")
                    Exit Sub
                End If

                '4. отбираем блоки того же имени (в словаре - точка с атрибутами в UserData)
                Dim listBlockReference As Dictionary(Of String, NetTopologySuite.Geometries.Point) = SelectCadastralObject.getPointByListBlockReference(db, blkSample.Name)
                If listBlockReference.Count = 0 Then
                    tr.Commit()
                    MsgBox("Блоки с именем """ & blkSample.Name & """ не найдены.")
                    Exit Sub
                End If

                '5. ищем блок с наибольшим номером
                Dim handleRez As String = ""
                Dim strNumberRez As String = ""
                Dim largNumber As Integer = Integer.MinValue
                For Each kvp As KeyValuePair(Of String, NetTopologySuite.Geometries.Point) In listBlockReference
                    Dim userPoint As NetTopologySuite.Geometries.Point = kvp.Value
                    If IsNothing(userPoint) = True Then Continue For
                    If TypeOf userPoint.UserData IsNot Dictionary(Of String, String) Then Continue For
                    Dim dictAttributes As Dictionary(Of String, String) = userPoint.UserData
                    If dictAttributes.ContainsKey(nameAttribute) = False Then Continue For
                    Dim strNumber As String = dictAttributes.Item(nameAttribute)
                    Dim numberPoint As Integer = CInt(CadastralTools.MathFunction.ExtractNumber(strNumber))
                    If numberPoint > largNumber Then
                        largNumber = numberPoint
                        strNumberRez = strNumber
                        handleRez = kvp.Key
                    End If
                Next
                If handleRez.Trim.Length = 0 Then
                    tr.Commit()
                    MsgBox("Не удалось прочитать номер из атрибута " & nameAttribute & " ни из одного блока.")
                    Exit Sub
                End If

                'показываем найденный блок
                Dim idRez As ObjectId = AcadFunction.FuncReturnObjectID(handleRez)
                Dim blkRez As BlockReference = Nothing
                If idRez.IsNull = False Then blkRez = TryCast(tr.GetObject(idRez, OpenMode.ForRead, False), BlockReference)
                If IsNothing(blkRez) = False Then
                    ed.SetImpliedSelection(New ObjectId() {idRez})
                    Dim centrePoint As Point3d = blkRez.Position
                    Dim minPoint As Point3d = New Point3d(centrePoint.X - 10, centrePoint.Y - 10, 0)
                    Dim maxPoint As Point3d = New Point3d(centrePoint.X + 10, centrePoint.Y + 10, 0)
                    SubZoom.Zoom(minPoint, maxPoint, New Point3d(), 1)
                    ed.WriteMessage(vbLf & "Наибольший номер: " & strNumberRez & " (атрибут " & nameAttribute & ", хендл " & handleRez & ").")
                Else
                    MsgBox("Блок с наибольшим номером не найден в чертеже.")
                End If
            Catch ex As System.Exception
                MsgBox(ex.ToString & vbLf & "Не удалось найти точку с наибольшим номером.")
                tr.Abort()
                Exit Sub
            End Try
            tr.Commit()
        End Using
    End Sub
    '===================================================================================================================
    'удалить кадастровые точки
    'Образец блока задаёт имя блока, выбранный атрибут — по нему определяется номер и статус точки
    '===================================================================================================================
    <CommandMethod("DeleteCadastralPoint")>
    Public Sub DeleteCadastralPoint()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim db As Database = acDoc.Database
        Dim ed As Editor = acDoc.Editor
        SaveActiveDocument(acDoc)
        Dim countDeletePoint As Integer = 0
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Try
                '1. блок-образец
                Dim blkSample As BlockReference = PickSampleBlock(tr, ed)
                If IsNothing(blkSample) = True Then
                    tr.Commit()
                    Exit Sub
                End If

                '2. атрибут, из которого читается номер точки
                Dim nameAttribute As String = GetAttributeName(ed, GetVisibleAttributeTags(tr, blkSample), "Выберите атрибут, из которого читать номер:")
                If nameAttribute.Trim.Length = 0 Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Атрибут не выбран.")
                    Exit Sub
                End If

                '3. отбираем блоки этого имени
                Dim listBlockReference As Dictionary(Of String, NetTopologySuite.Geometries.Point) = GetSamplePointDictionary(db, blkSample)
                If listBlockReference.Count = 0 Then
                    tr.Commit()
                    MsgBox("Блоки с именем """ & blkSample.Name & """ не найдены.")
                    Exit Sub
                End If

                '4. режим удаления
                Dim mode As String = GetKeywordMode(ed, "Удалить точки?", New String() {"Все", "Новые", "Существующие", "сТарые", "Полигон", "Диапазон"}, "Полигон")
                If mode.Trim.Length = 0 Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Прервано пользователем.")
                    Exit Sub
                End If

                '5. удаляем
                If mode Like "Полигон" OrElse mode Like "Диапазон" Then
                    'точки в узлах выбранных полилиний или диапазона вершин
                    Dim pointIDColl As ObjectIdCollection = GetTargetGeoPointIds(tr, ed, mode, listBlockReference)
                    For Each idPoint As ObjectId In pointIDColl
                        If EraseGeoPoint(tr, idPoint) = True Then countDeletePoint += 1
                    Next
                Else
                    'по статусу, который читается из выбранного атрибута
                    For Each kvp As KeyValuePair(Of String, NetTopologySuite.Geometries.Point) In listBlockReference
                        Dim strNumber As String = GetAttributeValue(kvp.Value, nameAttribute)
                        If IsPointByStatus(strNumber, mode) = False Then Continue For
                        Dim idPoint As ObjectId = GetObjectIdByHandle(kvp.Key)
                        If EraseGeoPoint(tr, idPoint) = True Then countDeletePoint += 1
                    Next
                End If
            Catch ex As System.Exception
                MsgBox(ex.ToString & vbLf & "Не удалось удалить все точки.")
                tr.Abort()
                Exit Sub
            End Try
            tr.Commit()
        End Using
        MsgBox("Всего удалено " & countDeletePoint & " точек.")
    End Sub
    '===================================================================================================================
    'найти точку по номеру
    'Образец блока задаёт имя блока, выбранный атрибут — из него читается номер
    '===================================================================================================================
    <CommandMethod("FindCadactralPointByNumber")>
    Public Sub FindCadactralPointByNumber()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim db As Database = acDoc.Database
        Dim ed As Editor = acDoc.Editor
        SaveActiveDocument(acDoc)
        Dim boolFindNumber As Boolean = False
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Try
                '1. блок-образец
                Dim blkSample As BlockReference = PickSampleBlock(tr, ed)
                If IsNothing(blkSample) = True Then
                    tr.Commit()
                    Exit Sub
                End If

                '2. атрибут, из которого читается номер
                Dim nameAttribute As String = GetAttributeName(ed, GetVisibleAttributeTags(tr, blkSample), "Выберите атрибут, из которого читать номер:")
                If nameAttribute.Trim.Length = 0 Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Атрибут не выбран.")
                    Exit Sub
                End If

                '3. отбираем блоки этого имени
                Dim listBlockReference As Dictionary(Of String, NetTopologySuite.Geometries.Point) = GetSamplePointDictionary(db, blkSample)
                If listBlockReference.Count = 0 Then
                    tr.Commit()
                    MsgBox("Блоки с именем """ & blkSample.Name & """ не найдены.")
                    Exit Sub
                End If

                '4. номер для поиска
                Dim pIntOpts As PromptIntegerOptions = New PromptIntegerOptions(vbLf & "Введите номер точки: ")
                pIntOpts.AllowNegative = False
                pIntOpts.AllowZero = False
                pIntOpts.AllowNone = False
                pIntOpts.DefaultValue = 1
                Dim pIntRes As PromptIntegerResult = ed.GetInteger(pIntOpts)
                If pIntRes.Status <> PromptStatus.OK Then
                    tr.Commit()
                    Exit Sub
                End If
                Dim numFindPoint As Integer = pIntRes.Value

                '5. ищем точки с таким номером и показываем их
                For Each kvp As KeyValuePair(Of String, NetTopologySuite.Geometries.Point) In listBlockReference
                    Dim strNumber As String = GetAttributeValue(kvp.Value, nameAttribute)
                    If CInt(CadastralTools.MathFunction.ExtractNumber(strNumber)) <> numFindPoint Then Continue For
                    Dim idPoint As ObjectId = GetObjectIdByHandle(kvp.Key)
                    If idPoint.IsNull = True Then Continue For
                    Dim blk As BlockReference = TryCast(tr.GetObject(idPoint, OpenMode.ForRead, False), BlockReference)
                    If IsNothing(blk) = True Then Continue For
                    ShowPointBlock(ed, blk)
                    boolFindNumber = True
                    If GetKeywordMode(ed, "Искать еще точки с таким номером?", New String() {"Да", "Нет"}, "Да") Like "нет" Then Exit For
                Next
            Catch ex As System.Exception
                MsgBox(ex.ToString & vbLf & "Ошибка. Макро прервано")
                tr.Abort()
                Exit Sub
            End Try
            tr.Commit()
        End Using
        If boolFindNumber = False Then MsgBox("Точки с таким номером нет на чертеже!!!")
    End Sub
    '===================================================================================================================
    'изменить масштаб кадастровых точек
    'Образец блока задаёт имя блока; выбранный атрибут должен быть заполнен у точки
    '===================================================================================================================
    <CommandMethod("ScaleCadastralPoint")>
    Public Sub ScaleCadastralPoint()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim db As Database = acDoc.Database
        Dim ed As Editor = acDoc.Editor
        SaveActiveDocument(acDoc)
        Dim CountPoint As Integer = 0
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Try
                '1. блок-образец
                Dim blkSample As BlockReference = PickSampleBlock(tr, ed)
                If IsNothing(blkSample) = True Then
                    tr.Commit()
                    Exit Sub
                End If

                '2. атрибут, по которому отбираются точки
                Dim nameAttribute As String = GetAttributeName(ed, GetVisibleAttributeTags(tr, blkSample), "Выберите атрибут, по которому отбирать точки:")
                If nameAttribute.Trim.Length = 0 Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Атрибут не выбран.")
                    Exit Sub
                End If

                '3. отбираем блоки этого имени
                Dim listBlockReference As Dictionary(Of String, NetTopologySuite.Geometries.Point) = GetSamplePointDictionary(db, blkSample)
                If listBlockReference.Count = 0 Then
                    tr.Commit()
                    MsgBox("Блоки с именем """ & blkSample.Name & """ не найдены.")
                    Exit Sub
                End If

                '4. режим обработки
                Dim mode As String = GetKeywordMode(ed, "Изменить масштаб точкам?", New String() {"Все", "Полигон", "Диапазон"}, "Полигон")
                If mode.Trim.Length = 0 Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Прервано пользователем.")
                    Exit Sub
                End If

                '5. новый масштаб
                Dim pStrOpts As PromptDoubleOptions = New PromptDoubleOptions(vbLf & "Введите новый масштаб блока (точки): ")
                pStrOpts.AllowNegative = False
                pStrOpts.AllowZero = False
                pStrOpts.AllowNone = False
                pStrOpts.DefaultValue = 1
                Dim pStrRes As PromptDoubleResult = ed.GetDouble(pStrOpts)
                If pStrRes.Status <> PromptStatus.OK Then
                    tr.Commit()
                    Exit Sub
                End If
                If pStrRes.Value <= 0 Then
                    tr.Commit()
                    Exit Sub
                End If
                Dim MBlk As Double = pStrRes.Value

                '6. масштабируем отобранные точки
                Dim pointIDColl As ObjectIdCollection = GetTargetGeoPointIds(tr, ed, mode, listBlockReference)
                For Each idBlk As ObjectId In pointIDColl
                    'точку берём, только если выбранный атрибут заполнен
                    Dim handlePoint As String = idBlk.Handle.ToString
                    If listBlockReference.ContainsKey(handlePoint) = False Then Continue For
                    Dim strValue As String = GetAttributeValue(listBlockReference.Item(handlePoint), nameAttribute)
                    If strValue.Trim.Length = 0 Then Continue For
                    Dim blk As BlockReference = TryCast(tr.GetObject(idBlk, OpenMode.ForWrite), BlockReference)
                    If IsNothing(blk) = True Then Continue For
                    If blk.ScaleFactors.X = 0 Then Continue For
                    Dim newScale As Double = MBlk / blk.ScaleFactors.X
                    blk.TransformBy(Matrix3d.Scaling(newScale, blk.Position))
                    CountPoint += 1
                Next
            Catch ex As System.Exception
                MsgBox(ex.ToString & vbLf & "Не удалось изменить масштаб точкам! Макро прервано")
                tr.Abort()
                Exit Sub
            End Try
            tr.Commit()
        End Using
        MsgBox("Всего преобразовано " & CountPoint & " точек.")
    End Sub
    '===================================================================================================================
    'изменить высоту одного видимого атрибута блока
    '===================================================================================================================
    Private Shared Function SetAttributeHeight(ByVal tr As Transaction, ByVal idBlk As ObjectId, ByVal nameAttribute As String, ByVal heightBlk As Double) As Boolean
        SetAttributeHeight = False
        Dim blk As BlockReference = TryCast(tr.GetObject(idBlk, OpenMode.ForWrite), BlockReference)
        If IsNothing(blk) = True Then Return False
        Dim attCol As AttributeCollection = blk.AttributeCollection
        For Each attId As ObjectId In attCol
            Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForWrite), AttributeReference)
            If IsNothing(attRef) = True Then Continue For
            If attRef.Visible = False Then Continue For
            If attRef.Tag Like nameAttribute = False Then Continue For
            attRef.Height = heightBlk
            SetAttributeHeight = True
        Next
        Return SetAttributeHeight
    End Function
    '===================================================================================================================
    'изменить размер атрибута кадастровых точек
    'Образец блока задаёт имя блока, выбранный атрибут — тот, у которого меняется размер
    '===================================================================================================================
    <CommandMethod("heightAttributeCadastralPoint")>
    Public Sub HeightAttributeCadastralPoint()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim db As Database = acDoc.Database
        Dim ed As Editor = acDoc.Editor
        SaveActiveDocument(acDoc)
        Dim CountPoint As Integer = 0
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Try
                '1. блок-образец
                Dim blkSample As BlockReference = PickSampleBlock(tr, ed)
                If IsNothing(blkSample) = True Then
                    tr.Commit()
                    Exit Sub
                End If

                '2. атрибут, у которого меняется размер
                Dim nameAttribute As String = GetAttributeName(ed, GetVisibleAttributeTags(tr, blkSample), "Выберите атрибут, размер которого изменить:")
                If nameAttribute.Trim.Length = 0 Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Атрибут не выбран.")
                    Exit Sub
                End If

                '3. отбираем блоки этого имени
                Dim listBlockReference As Dictionary(Of String, NetTopologySuite.Geometries.Point) = GetSamplePointDictionary(db, blkSample)
                If listBlockReference.Count = 0 Then
                    tr.Commit()
                    MsgBox("Блоки с именем """ & blkSample.Name & """ не найдены.")
                    Exit Sub
                End If

                '4. режим обработки
                Dim mode As String = GetKeywordMode(ed, "Изменить размер атрибута для блоков: ", New String() {"Все", "Полигон", "Диапазон"}, "Полигон")
                If mode.Trim.Length = 0 Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Прервано пользователем.")
                    Exit Sub
                End If

                '5. новый размер атрибута
                Dim pStrOpts As PromptDoubleOptions = New PromptDoubleOptions(vbLf & "Введите новый размер атрибута: ")
                pStrOpts.AllowNegative = False
                pStrOpts.AllowZero = False
                pStrOpts.AllowNone = False
                pStrOpts.DefaultValue = 1
                Dim pStrRes As PromptDoubleResult = ed.GetDouble(pStrOpts)
                If pStrRes.Status <> PromptStatus.OK Then
                    tr.Commit()
                    Exit Sub
                End If
                If pStrRes.Value <= 0 Then
                    tr.Commit()
                    Exit Sub
                End If
                Dim heightBlk As Double = pStrRes.Value

                '6. меняем размер выбранного атрибута у отобранных точек
                Dim pointIDColl As ObjectIdCollection = GetTargetGeoPointIds(tr, ed, mode, listBlockReference)
                For Each idBlk As ObjectId In pointIDColl
                    If SetAttributeHeight(tr, idBlk, nameAttribute, heightBlk) = True Then CountPoint += 1
                Next
            Catch ex As System.Exception
                MsgBox(ex.ToString & vbLf & "Не удалось изменить размер атрибута! Макро прервано")
                tr.Abort()
                Exit Sub
            End Try
            tr.Commit()
        End Using
        MsgBox("Всего преобразовано " & CountPoint & " точек.")
    End Sub
    '===================================================================================================================
    'изменить цвет видимых атрибутов кадастровых точек
    '===================================================================================================================
    <CommandMethod("colorAttributeCadastralPoint")>
    Public Sub ColorAttributeCadastralPoint()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim db As Database = acDoc.Database
        Dim ed As Editor = acDoc.Editor
        SaveActiveDocument(acDoc)
        Dim CountPoint As Integer = 0
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Try
                '1. блок-образец
                Dim blkSample As BlockReference = PickSampleBlock(tr, ed)
                If IsNothing(blkSample) = True Then
                    tr.Commit()
                    Exit Sub
                End If
                '2. отбираем блоки этого имени
                Dim listBlockReference As Dictionary(Of String, NetTopologySuite.Geometries.Point) = GetSamplePointDictionary(db, blkSample)
                If listBlockReference.Count = 0 Then
                    tr.Commit()
                    MsgBox("Блоки с именем """ & blkSample.Name & """ не найдены.")
                    Exit Sub
                End If
                'режим обработки
                Dim mode As String = GetKeywordMode(ed, "Изменить цвет атрибутов для блоков: ", New String() {"Все", "Полигон", "Диапазон"}, "Полигон")
                If mode.Trim.Length = 0 Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Прервано пользователем.")
                    Exit Sub
                End If
                'новый цвет: 1-255 — индекс цвета, 0 — ПоБлоку, 256 — ПоСлою,
                'ключевое слово "Диалог" — графический выбор цвета
                Dim pIntOptsColor As PromptIntegerOptions = New PromptIntegerOptions(vbLf & "Введите индекс цвета атрибутов (1-255, 0-ПоБлоку, 256-ПоСлою) или ""Диалог"": ")
                pIntOptsColor.AllowNegative = False
                pIntOptsColor.AllowZero = True
                pIntOptsColor.AllowNone = False
                pIntOptsColor.DefaultValue = 256
                pIntOptsColor.Keywords.Add("Диалог")
                Dim pIntResColor As PromptIntegerResult = ed.GetInteger(pIntOptsColor)
                Dim newColorIndex As Integer = 256
                Dim boolUseColorDialog As Boolean = False
                Dim colorDialog As Autodesk.AutoCAD.Windows.ColorDialog = Nothing
                If pIntResColor.Status = PromptStatus.Keyword Then
                    'графический выбор цвета
                    colorDialog = New Autodesk.AutoCAD.Windows.ColorDialog()
                    If colorDialog.ShowDialog() <> System.Windows.Forms.DialogResult.OK Then
                        tr.Commit()
                        ed.WriteMessage(vbLf & "Цвет не выбран.")
                        Exit Sub
                    End If
                    boolUseColorDialog = True
                ElseIf pIntResColor.Status = PromptStatus.OK Then
                    newColorIndex = pIntResColor.Value
                Else
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Цвет не выбран.")
                    Exit Sub
                End If
                Dim pointIDColl As ObjectIdCollection = GetTargetGeoPointIds(tr, ed, mode, listBlockReference)
                For Each idBlk As ObjectId In pointIDColl
                    Dim blk As BlockReference = TryCast(tr.GetObject(idBlk, OpenMode.ForWrite), BlockReference)
                    If IsNothing(blk) = True Then Continue For
                    'меняем цвет только у видимых атрибутов
                    Dim boolIzm As Boolean = False
                    Dim attCol As AttributeCollection = blk.AttributeCollection
                    For Each attId As ObjectId In attCol
                        Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForWrite), AttributeReference)
                        If IsNothing(attRef) = True Then Continue For
                        If attRef.Visible = True Then
                            'цвет из диалога ставим как есть (в том числе TrueColor), иначе — по индексу АЦИ
                            If boolUseColorDialog = True Then
                                attRef.Color = colorDialog.Color
                            Else
                                attRef.ColorIndex = newColorIndex
                            End If
                            boolIzm = True
                        End If
                    Next
                    If boolIzm = True Then CountPoint += 1
                Next
            Catch ex As System.Exception
                MsgBox(ex.ToString & vbLf & "Не удалось изменить цвет атрибутов! Макро прервано")
                tr.Abort()
                Exit Sub
            End Try
            tr.Commit()
        End Using
        MsgBox("Всего преобразовано " & CountPoint & " точек.")
    End Sub
    '===================================================================================================================
    'сдвинуть выбранный видимый атрибут блока на заданное смещение от точки вставки блока
    'Смещение передаётся числами: раньше оно шло через строковый массив и Val(), из-за чего
    'дробная часть терялась (Val("1,5") = 1)
    '===================================================================================================================
    Private Shared Function SetAttributeShift(ByVal tr As Transaction,
                                              ByVal idBlk As ObjectId,
                                              ByVal nameAttribute As String,
                                              ByVal shiftX As Double,
                                              ByVal shiftY As Double) As Boolean
        SetAttributeShift = False
        Dim blk As BlockReference = TryCast(tr.GetObject(idBlk, OpenMode.ForWrite), BlockReference)
        If IsNothing(blk) = True Then Return False
        Dim attCol As AttributeCollection = blk.AttributeCollection
        For Each attId As ObjectId In attCol
            Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForWrite), AttributeReference)
            If IsNothing(attRef) = True Then Continue For
            If attRef.Visible = False Then Continue For
            If attRef.Tag Like nameAttribute = False Then Continue For
            Dim tempPos As Point3d = attRef.Position
            attRef.Position = New Point3d(blk.Position.X + shiftX, blk.Position.Y + shiftY, tempPos.Z)
            SetAttributeShift = True
        Next
        Return SetAttributeShift
    End Function
    '===================================================================================================================
    'изменить местоположение атрибутов кадастровых точек
    'Образец задаёт имя блока и направление смещения атрибута, расстояние до атрибута задаёт пользователь
    '===================================================================================================================
    <CommandMethod("PositionAttributePoint")>
    Public Sub PositionAttributePoint()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim db As Database = acDoc.Database
        Dim ed As Editor = acDoc.Editor
        SaveActiveDocument(acDoc)
        Dim CountPoint As Integer = 0
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Try
                '1. блок-образец
                Dim blkSample As BlockReference = PickSampleBlock(tr, ed)
                If IsNothing(blkSample) = True Then
                    tr.Commit()
                    Exit Sub
                End If

                '2. атрибут, положение которого переносим
                Dim nameAttribute As String = GetAttributeName(ed, GetVisibleAttributeTags(tr, blkSample), "Выберите атрибут, положение которого изменить:")
                If nameAttribute.Trim.Length = 0 Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Атрибут не выбран.")
                    Exit Sub
                End If

                '3. отбираем блоки этого имени
                Dim listBlockReference As Dictionary(Of String, NetTopologySuite.Geometries.Point) = GetSamplePointDictionary(db, blkSample)
                If listBlockReference.Count = 0 Then
                    tr.Commit()
                    MsgBox("Блоки с именем """ & blkSample.Name & """ не найдены.")
                    Exit Sub
                End If

                '4. смещение выбранного атрибута у образца — из него берём направление
                'и расстояние по умолчанию
                Dim shiftX As Double = 0
                Dim shiftY As Double = 0
                Dim boolFindAttribute As Boolean = False
                Dim attCol As AttributeCollection = blkSample.AttributeCollection
                For Each attId As ObjectId In attCol
                    Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForRead), AttributeReference)
                    If IsNothing(attRef) = True Then Continue For
                    If attRef.Visible = False Then Continue For
                    If attRef.Tag Like nameAttribute = False Then Continue For
                    shiftX = attRef.Position.X - blkSample.Position.X
                    shiftY = attRef.Position.Y - blkSample.Position.Y
                    boolFindAttribute = True
                    Exit For
                Next
                If boolFindAttribute = False Then
                    tr.Commit()
                    MsgBox("У выбранного блока нет видимого атрибута " & nameAttribute & ".")
                    Exit Sub
                End If
                Dim distSample As Double = Math.Sqrt(shiftX * shiftX + shiftY * shiftY)

                '5. расстояние от точки до атрибута (по умолчанию — как у образца)
                Dim pDblOpts As PromptDoubleOptions = New PromptDoubleOptions(vbLf & "Введите расстояние от точки до атрибута: ")
                pDblOpts.AllowNegative = False
                pDblOpts.AllowZero = True
                pDblOpts.AllowNone = False
                pDblOpts.DefaultValue = distSample
                Dim pDblRes As PromptDoubleResult = ed.GetDouble(pDblOpts)
                If pDblRes.Status <> PromptStatus.OK Then
                    tr.Commit()
                    Exit Sub
                End If
                Dim distNew As Double = pDblRes.Value

                'новое смещение: направление — от образца, длина — введённая
                Dim shiftNewX As Double = 0
                Dim shiftNewY As Double = 0
                If distNew > 0 Then
                    If distSample <= 0 Then
                        tr.Commit()
                        MsgBox("У образца атрибут стоит в самой точке блока, направление смещения определить нельзя.")
                        Exit Sub
                    End If
                    shiftNewX = shiftX / distSample * distNew
                    shiftNewY = shiftY / distSample * distNew
                End If

                '6. режим обработки
                Dim mode As String = GetKeywordMode(ed, "Изменить положение атрибутов для блоков: ", New String() {"Все", "Диапазон"}, "Диапазон")
                If mode.Trim.Length = 0 Then
                    tr.Commit()
                    ed.WriteMessage(vbLf & "Прервано пользователем.")
                    Exit Sub
                End If

                '7. отбор блоков: Все — по образцу, Диапазон — выбор блоков на чертеже
                Dim pointIDColl As ObjectIdCollection = New ObjectIdCollection()
                If mode Like "Все" Then
                    pointIDColl = GetTargetGeoPointIds(tr, ed, mode, listBlockReference)
                Else
                    Dim acSSPrompt As PromptSelectionResult = ed.GetSelection()
                    If acSSPrompt.Status = PromptStatus.OK Then
                        For Each IDObj As ObjectId In acSSPrompt.Value.GetObjectIds
                            Dim blk As BlockReference = TryCast(tr.GetObject(IDObj, OpenMode.ForRead, False), BlockReference)
                            If IsNothing(blk) = False Then
                                If pointIDColl.Contains(blk.ObjectId) = False Then pointIDColl.Add(blk.ObjectId)
                            End If
                        Next
                    End If
                End If

                '8. отодвигаем атрибут от точки вставки блока
                For Each idBlk As ObjectId In pointIDColl
                    If SetAttributeShift(tr, idBlk, nameAttribute, shiftNewX, shiftNewY) = True Then CountPoint += 1
                Next
            Catch ex As System.Exception
                MsgBox(ex.ToString & vbLf & "Не удалось изменить положение атрибутов! Макро прервано")
                tr.Abort()
                Exit Sub
            End Try
            tr.Commit()
        End Using
        MsgBox("Всего преобразовано " & CountPoint & " точек.")
    End Sub
    '===================================================================================================================
    'нумерация полигонов с определенным шагом
    <CommandMethod("InsertBlocksToPolylineByStep")>
    Public Sub InsertBlocksToPolylineByStep()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim Db As Database = acDoc.Database
        Dim ed As Editor = acDoc.Editor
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
        Dim MAnno As Integer = AcadFunction.FuncReadCurrentAnnotativeScaleDWG
        Dim generalDidectory As String = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
        Dim listLayer As List(Of String) = StyleCadastralObject.getAllLayersDWG(Db)
        Dim formInsertBlock As CadastralTools.FormCreateCadastralPointByStep = New FormCreateCadastralPointByStep(1000, generalDidectory, listLayer)
        formInsertBlock.ShowDialog()
        If formInsertBlock.boolShow = False Then
            Exit Sub
        End If
        Dim categoryZN As String = formInsertBlock.categoryZN
        Dim tableZn As String = formInsertBlock.tableZN
        Dim typeObject As CadastralTools.StructureElement.typeGeometryObject = StructureElement.typeGeometryObject.block
        Dim arrayPropertiesObject As String(,) = formInsertBlock.propertyObject
        Dim arrayJSon As String(,) = formInsertBlock.arrayPSFied
        Dim acadNetTopology As New AcadNetTopologySuite(Db)
        Dim theDefaultFactory = NetTopologySuite.Geometries.GeometryFactory.Default
        Dim cadastralnetTopology As CadastralTools.FuncNetTopologySuite = New CadastralTools.FuncNetTopologySuite
        Dim locker As Autodesk.AutoCAD.ApplicationServices.DocumentLock = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument.LockDocument
        Using locker
            Using acTrans As Transaction = Db.TransactionManager.StartTransaction()
                Dim acBlkTbl As BlockTable = acTrans.GetObject(Db.BlockTableId, OpenMode.ForRead)
                Dim acBlkTblRec As BlockTableRecord = acTrans.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForWrite)
                'слой начальный
                Dim NameLayer As String = formInsertBlock.layerName
                If IsNothing(NameLayer) = True Then
                    NameLayer = "0"
                ElseIf NameLayer.Trim.Length = 0 Then
                    NameLayer = "0"
                End If
                'цвет по блоку
                Dim indColor As Integer = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesObject, "Color")
                If indColor < 0 Then
                    indColor = 7
                ElseIf indColor > 256 Then
                    indColor = 7
                End If
                'ьфсштаб блока
                Dim MScale As Double = formInsertBlock.scalePoint 'начальный масштаб
                If MScale <= 0 Then
                    MScale = 1
                End If
                'угол поворота блока
                Dim RotBlk As Double = 0
                'имя блока
                Dim NameBlk As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesObject, "Name")
                If IsNothing(NameBlk) = True Then
                    acTrans.Abort()
                    GoTo endprg
                End If
                If NameBlk.Trim.Length = 0 Then
                    acTrans.Abort()
                    GoTo endprg
                End If
                'смещение блока относительно линии
                Dim offset As Double = formInsertBlock.offsetInsBlk
                'описание блока
                Dim descrittionBlockStyle As String = formInsertBlock.deskObject
                'таблица свойств
                Dim tablePS As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesObject, "PS")
                If IsNothing(tablePS) = True Then
                    tablePS = "OBJECT"
                ElseIf tablePS.Trim.Length = 0 Then
                    tablePS = "OBJECT"
                End If
                Dim idTablePs As ObjectId = FuncPropertySet.FuncCreateTablePSByXML(formInsertBlock.PutchTemlateXML, tablePS)
                If IsNothing(idTablePs) = True Then
                    idTablePs = FuncPropertySet.FuncCreateTablePSByXML(formInsertBlock.PutchTemlateXML, "OBJECT")
                ElseIf idTablePs.IsNull = True Then
                    idTablePs = FuncPropertySet.FuncCreateTablePSByXML(formInsertBlock.PutchTemlateXML, "OBJECT")
                End If
                'номер по умолчанию
                Dim numberPoint As Integer = formInsertBlock.startNumber
                'атрибут для номера
                Dim nameAttrib As String = formInsertBlock.nameAttribyteNumber
                'шаг разбивки
                Dim distance As Double = formInsertBlock.distance
                'префикс номера
                Dim prefNumber As String = formInsertBlock.prefNumber
                Dim dictPropertiesPoint As Dictionary(Of String, String) = formInsertBlock.dictPropertiesPoint
                Dim handlePolyline As String = ""
                Try
                    If Not acBlkTbl.Has(NameBlk) Then
                        Dim putchDwg As String = formInsertBlock.PutchTemlateDwg
                        Dim boolCopyBlk As Boolean = StyleCadastralBlock.CopyBlockReferenceByDestDraw(putchDwg, NameBlk)
                    End If
                    If acBlkTbl.Has(NameBlk) = True Then
                        'создаем стиль для блоков
                        Dim styleBlockInsert As StyleCadastralBlock = New StyleCadastralBlock
                        styleBlockInsert.DBDrawing = Db
                        styleBlockInsert.TemplateDWG = formInsertBlock.PutchTemlateDwg
                        styleBlockInsert.TemplateXML = formInsertBlock.PutchTemlateXML
                        styleBlockInsert.NameBlock = NameBlk
                        styleBlockInsert.Color = indColor
                        styleBlockInsert.TypeLine = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesObject, "LineType")
                        styleBlockInsert.ScaleTypeLine = 1
                        styleBlockInsert.ScaleBlock = MScale
                        styleBlockInsert.WeightLine = Val(CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesObject, "LineWidth"))
                        styleBlockInsert.NameLayer = NameLayer
                        Dim boolCreateStyleBlock As Boolean = styleBlockInsert.createBlockStyle()
                        'выбираем полилинии для расстановки блоков
                        Dim acSSPrompt As PromptSelectionResult = acDoc.Editor.GetSelection()
                        If acSSPrompt.Status = PromptStatus.OK Then
                            Dim acSSet As SelectionSet = acSSPrompt.Value
                            For Each acSSObj As SelectedObject In acSSet
                                If Not IsDBNull(acSSObj) Then
                                    Dim acEnt As Autodesk.AutoCAD.DatabaseServices.Entity = acTrans.GetObject(acSSObj.ObjectId, OpenMode.ForWrite)
                                    If Not IsDBNull(acEnt) Then
                                        If TypeOf acEnt Is Autodesk.AutoCAD.DatabaseServices.Polyline Then
                                            Dim Pline As Autodesk.AutoCAD.DatabaseServices.Polyline = acEnt
                                            handlePolyline = Pline.Handle.ToString()
                                            Dim cadastralData As StructureElement = Nothing
                                            Dim boolReadData As Boolean = FuncXRecords.getXRecords(Pline, cadastralData)
                                            If IsNothing(cadastralData) = False Then
                                                Dim polyline As LineString = acadNetTopology.CreateLineString(Pline)
                                                'делаем смещение если есть
                                                If offset <> 0 Then
                                                    polyline = cadastralnetTopology.CreateOffsetLineString(polyline, offset)
                                                End If
                                                'начинаем перебор вершин полилинии
                                                Dim vn As Integer = polyline.Coordinates.Length
                                                ' --- Предварительная подготовка: получаем координаты линии ---
                                                Dim coords As Coordinate() = polyline.Coordinates
                                                Dim newCoords As New List(Of Coordinate)(coords) ' копия для возможной модификации
                                                ' Флаг, если геометрия была изменена (для пересоздания LineString)
                                                Dim geometryChanged As Boolean = False
                                                ' --- Приведение сегментов к длине, кратной шагу (boolTrim) ---
                                                ' Перед разбивкой сдвигаем каждую вершину вдоль сегмента так, чтобы длина
                                                ' каждого сегмента стала равной Round(L / distance) * distance.
                                                ' Каскадно: каждый следующий сегмент считается от уже сдвинутой вершины.
                                                If formInsertBlock.boolTrim = True AndAlso distance > 0 Then
                                                    For iTrim As Integer = 0 To newCoords.Count - 2
                                                        Dim prevC As Coordinate = newCoords(iTrim)
                                                        Dim nextC As Coordinate = newCoords(iTrim + 1)
                                                        Dim lenSeg As Double = prevC.Distance(nextC)
                                                        If lenSeg > 0 Then
                                                            Dim kSteps As Integer = CInt(Math.Round(lenSeg / distance))
                                                            If kSteps < 1 Then kSteps = 1
                                                            Dim factor As Double = (kSteps * distance) / lenSeg
                                                            newCoords(iTrim + 1) = New Coordinate(
                                                                prevC.X + (nextC.X - prevC.X) * factor,
                                                                prevC.Y + (nextC.Y - prevC.Y) * factor)
                                                        End If
                                                    Next
                                                    ' Пересоздаём LineString сразу, чтобы точки вставки и накопленные
                                                    ' расстояния (GetDistAtPoint/GetPointAtDist) считались по новой геометрии
                                                    polyline = polyline.Factory.CreateLineString(newCoords.ToArray())
                                                    polyline.UserData = cadastralData
                                                    geometryChanged = True
                                                End If
                                                Dim angleBlk As Double = 0
                                                For i As Integer = 0 To newCoords.Count - 2
                                                    ' Получаем точки из локального списка (а не из polyline, который может измениться)
                                                    Dim prevPoint As Coordinate = newCoords(i)
                                                    Dim nextPoint As Coordinate = newCoords(i + 1)
                                                    ' Расстояние между точками сегмента
                                                    Dim seg As LineString = polyline.Factory.CreateLineString(New Coordinate() {prevPoint, nextPoint})
                                                    Dim dist As Double = seg.Length
                                                    ' Накопленное расстояние от начала всей линии до prevPoint
                                                    ' (можно вычислить один раз вне цикла для оптимизации)
                                                    Dim tempDistPrevPoint As Double = cadastralnetTopology.GetDistAtPoint(polyline, prevPoint)
                                                    Dim pt1 As Point = New Point(prevPoint.X, prevPoint.Y)
                                                    Dim pt2 As Point = New Point(nextPoint.X, nextPoint.Y)
                                                    angleBlk = CadastralTools.FuncNetTopologySuite.GetDirectionPoints(pt1, pt2)
                                                    If dist > distance Then
                                                        ' Если сегмент длиннее шага — вставляем блоки с шагом distance
                                                        Dim j As Double = 0
                                                        ' Вставляем блоки с шагом distance; точку в самой вершине не
                                                        ' вставляем — её ставит следующий сегмент (j = 0) или финальный
                                                        ' блок в конце полилинии
                                                        While j < dist - 0.000001
                                                            Dim deltaL As Double = dist - j ' расстояние от точки вставки до конца сегмента
                                                            ' --- Обработка допуска: не ставим блок ближе допуска к вершине ---
                                                            If formInsertBlock.boolTolerance = True AndAlso deltaL <= formInsertBlock.dopusk Then
                                                                Exit While
                                                            End If
                                                            Dim tempDist As Double = tempDistPrevPoint + j
                                                            Dim tempPoint As Coordinate = cadastralnetTopology.GetPointAtDist(polyline, tempDist)
                                                            ' --- Вставка блока ---
                                                            Dim pt3D As Point3d = New Point3d(tempPoint.X, tempPoint.Y, 0)
                                                            Dim InsBlk As BlockReference = AcadFunction.FuncInsertDrawingBlk(pt3D, NameBlk)
                                                            If InsBlk Is Nothing Then Throw New InvalidOperationException("Не удалось вставить блок " & NameBlk)
                                                            ' Поворот задаём через стиль: setStyle в конце применяет RotationBlock
                                                            ' (по умолчанию 0) и перезаписывает InsBlk.Rotation
                                                            styleBlockInsert.RotationBlock = angleBlk
                                                            styleBlockInsert.setStyle(InsBlk)
                                                            Dim dictAttrib As New Dictionary(Of String, String)
                                                            If formInsertBlock.writeNumber = True Then
                                                                dictAttrib.Add(nameAttrib, prefNumber & numberPoint)
                                                                StyleCadastralAttributeBlock.UpdateAttributesInBlockReference(Db, InsBlk, dictAttrib)
                                                            End If
                                                            'записываем данные в блок
                                                            If IsNothing(dictPropertiesPoint) = False Then
                                                                Dim existingKey As String = Nothing
                                                                For Each k As String In dictPropertiesPoint.Keys
                                                                    If String.Equals(k, nameAttrib, StringComparison.OrdinalIgnoreCase) Then
                                                                        existingKey = k
                                                                        Exit For
                                                                    End If
                                                                Next
                                                                If existingKey IsNot Nothing Then
                                                                    dictPropertiesPoint.Item(existingKey) = numberPoint
                                                                End If
                                                                If dictPropertiesPoint.ContainsKey("IDRNG") Then
                                                                    dictPropertiesPoint.Item("IDRNG") = cadastralData.IdElement
                                                                End If
                                                                If dictPropertiesPoint.ContainsKey("LOCALID") Then
                                                                    dictPropertiesPoint.Item("LOCALID") = Guid.NewGuid.ToString
                                                                End If
                                                            End If
                                                            Dim dataPoint As CadastralTools.StructureElement = CadastralTools.CadastralPoint.createDataPoint(categoryZN, tableZn, descrittionBlockStyle, tablePS, cadastralData.IdElement, dictPropertiesPoint, InsBlk.Handle.ToString)
                                                            Dim recData As Boolean = FuncXRecords.setXRecords(InsBlk, dataPoint)
                                                            If Not idTablePs.IsNull Then
                                                                Dim boolADDPSTBL As Boolean = FuncPropertySet.FuncAddDataSetProperties(InsBlk, idTablePs)
                                                                If boolADDPSTBL = True Then
                                                                    Dim boolADDPSData As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(InsBlk, dataPoint)
                                                                End If
                                                            End If
                                                            numberPoint += 1
                                                            j += distance
                                                        End While
                                                    Else
                                                        ' Сегмент короче шага — вставляем блок в prevPoint
                                                        Dim pt3D As Point3d = New Point3d(prevPoint.X, prevPoint.Y, 0)
                                                        Dim InsBlk As BlockReference = AcadFunction.FuncInsertDrawingBlk(pt3D, NameBlk, NameLayer, indColor, MScale, 20, 0)
                                                        If InsBlk Is Nothing Then Throw New InvalidOperationException("Не удалось вставить блок " & NameBlk)
                                                        Dim dictAttrib As New Dictionary(Of String, String)
                                                        dictAttrib.Add(nameAttrib, prefNumber & numberPoint)
                                                        StyleCadastralAttributeBlock.UpdateAttributesInBlockReference(Db, InsBlk, dictAttrib)
                                                        'записываем данные в блок
                                                        If IsNothing(dictPropertiesPoint) = False Then
                                                            Dim existingKey As String = Nothing
                                                            For Each k As String In dictPropertiesPoint.Keys
                                                                If String.Equals(k, nameAttrib, StringComparison.OrdinalIgnoreCase) Then
                                                                    existingKey = k
                                                                    Exit For
                                                                End If
                                                            Next
                                                            If existingKey IsNot Nothing Then
                                                                dictPropertiesPoint.Item(existingKey) = numberPoint
                                                            End If
                                                            If dictPropertiesPoint.ContainsKey("IDRNG") Then
                                                                dictPropertiesPoint.Item("IDRNG") = cadastralData.IdElement
                                                            End If
                                                            If dictPropertiesPoint.ContainsKey("LOCALID") Then
                                                                dictPropertiesPoint.Item("LOCALID") = Guid.NewGuid.ToString
                                                            End If
                                                        End If
                                                        Dim dataPoint As CadastralTools.StructureElement = CadastralTools.CadastralPoint.createDataPoint(categoryZN, tableZn, descrittionBlockStyle, tablePS, cadastralData.IdElement, dictPropertiesPoint, InsBlk.Handle.ToString)
                                                        Dim recData As Boolean = FuncXRecords.setXRecords(InsBlk, dataPoint)
                                                        If Not idTablePs.IsNull Then
                                                            Dim boolADDPSTBL As Boolean = FuncPropertySet.FuncAddDataSetProperties(InsBlk, idTablePs)
                                                            If boolADDPSTBL = True Then
                                                                Dim boolADDPSData As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(InsBlk, dataPoint)
                                                            End If
                                                        End If
                                                        numberPoint += 1
                                                    End If
                                                Next i
                                                ' --- Если геометрия была изменена, создаём новую LineString ---
                                                If geometryChanged Then
                                                    Dim newPolyline As LineString = polyline.Factory.CreateLineString(newCoords.ToArray())
                                                    newPolyline.UserData = cadastralData
                                                    If Not acadNetTopology.UpdatePolylineFromLineString(newPolyline) Then
                                                        Throw New InvalidOperationException("Не удалось обновить вершины полилинии.")
                                                    End If
                                                End If
                                                Dim InsBlk2 As BlockReference = AcadFunction.FuncInsertDrawingBlk(Pline.EndPoint, NameBlk)
                                                If InsBlk2 Is Nothing Then Throw New InvalidOperationException("Не удалось вставить конечный блок " & NameBlk)
                                                InsBlk2.Rotation = angleBlk
                                                Dim dictAttrib2 As Dictionary(Of String, String) = New Dictionary(Of String, String)
                                                dictAttrib2.Add(nameAttrib, prefNumber & numberPoint)
                                                Dim boolRecAttrab2 As Boolean = StyleCadastralAttributeBlock.UpdateAttributesInBlockReference(Db, InsBlk2, dictAttrib2)
                                                'записываем данные в блок
                                                If IsNothing(dictPropertiesPoint) = False Then
                                                    Dim existingKey As String = Nothing
                                                    For Each k As String In dictPropertiesPoint.Keys
                                                        If String.Equals(k, nameAttrib, StringComparison.OrdinalIgnoreCase) Then
                                                            existingKey = k
                                                            Exit For
                                                        End If
                                                    Next
                                                    If existingKey IsNot Nothing Then
                                                        dictPropertiesPoint.Item(existingKey) = numberPoint
                                                    End If
                                                    If dictPropertiesPoint.ContainsKey("IDRNG") Then
                                                        dictPropertiesPoint.Item("IDRNG") = cadastralData.IdElement
                                                    End If
                                                    If dictPropertiesPoint.ContainsKey("LOCALID") Then
                                                        dictPropertiesPoint.Item("LOCALID") = Guid.NewGuid.ToString
                                                    End If
                                                End If
                                                Dim dataPoint2 As CadastralTools.StructureElement = CadastralTools.CadastralPoint.createDataPoint(categoryZN, tableZn, descrittionBlockStyle, tablePS, cadastralData.IdElement, dictPropertiesPoint, InsBlk2.Handle.ToString)
                                                Dim recData2 As Boolean = FuncXRecords.setXRecords(InsBlk2, dataPoint2)
                                                If Not idTablePs.IsNull Then
                                                    Dim boolADDPSTBL As Boolean = FuncPropertySet.FuncAddDataSetProperties(InsBlk2, idTablePs)
                                                    If boolADDPSTBL = True Then
                                                        Dim boolADDPSData As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(InsBlk2, dataPoint2)
                                                    End If
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                            Next
                        End If
                    End If
                    acTrans.Commit()
                Catch ex As System.Exception
                    ed.WriteMessage(vbLf & $"InsertBlocksToPolylineByStep (Handle={handlePolyline}, номер={numberPoint}) — {ex.Message}")
                End Try
endprg:
            End Using
        End Using
    End Sub
End Class
