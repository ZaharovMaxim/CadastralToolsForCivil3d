Imports Polyline = Autodesk.AutoCAD.DatabaseServices.Polyline
Imports CoreLeader = CadastralTools.CadastralLeader
Imports System.Text.RegularExpressions
Imports System.IO
Imports System.Linq
Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.GraphicsInterface
Imports Autodesk.AutoCAD.Runtime
Imports Autodesk.Civil.DatabaseServices.Styles.LabelStyleBase
Imports CadastralTools
Imports Microsoft.Office.Interop.Word
Imports NetTopologySuite
Imports NetTopologySuite.Geometries
Imports Application = Autodesk.AutoCAD.ApplicationServices.Application
Imports Document = Autodesk.AutoCAD.ApplicationServices.Document
Imports Editor = Autodesk.AutoCAD.EditorInput.Editor

Public Class CadastralLeader
    ''' <summary>
    ''' Обновляет текст мультивыноски, открытой на запись в транзакции вызывающего кода.
    ''' Принимает готовый текст или маску numerator=...; denominator=... с подставленными значениями.
    ''' Возвращает False, если текст не задан или изменить выноску нельзя.
    ''' </summary>
    Public Shared Function updateTextLeader(ByVal acMleader As MLeader, ByVal maskLeader As String) As Boolean
        If acMleader Is Nothing OrElse acMleader.IsDisposed OrElse maskLeader Is Nothing Then Return False

        Try
            If Not acMleader.IsWriteEnabled OrElse acMleader.IsErased OrElse
                acMleader.ContentType <> ContentType.MTextContent Then Return False

            Dim textLeader = CoreLeader.FormatLeaderText(maskLeader)

            ' MLeader.MText возвращает копию. После изменения её нужно присвоить выноске обратно.
            Dim position = acMleader.TextLocation
            Using leaderText As MText = acMleader.MText
                If leaderText Is Nothing Then Return False
                leaderText.Contents = textLeader
                acMleader.MText = leaderText
                ' При изменении числа строк AutoCAD может сместить текст относительно полки.
                If Not acMleader.TextLocation.IsEqualTo(position) Then acMleader.TextLocation = position
            End Using
            Return True
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            Return False
        End Try
    End Function

    ' Стили нужны при создании. Повторная обработка сохраняет оформление из чертежа.
    Friend Shared Function NewParcelLeaderStyle(db As Database, settings As FormCreateCadastralObject,
                                                contourStyle As StyleCadastralPolyline) As StyleCadastralMLeader
        Return LabelStyle(db, settings.fileTemlateXML, settings.labelMLeader, settings.nameStyleLeader,
                          "CADASTRAL_OBJECT", contourStyle.NameLayer & "_текст", 2)
    End Function

    Private Shared Function LabelStyle(db As Database, template As String, label As String, styleName As String,
                                       textStyle As String, layer As String, height As Double) As StyleCadastralMLeader
        Dim templateDwg = Path.ChangeExtension(template, ".dwg")
        Dim style As New StyleCadastralMLeader With {
            .DBDrawing = db, .TemplateXML = template, .TemplateDWG = templateDwg, .Label = label}
        Dim textId = StyleCadastralMLeader.getIDTextStyleByName(db, textStyle)
        If textId.IsNull Then
            Dim props As String(,) = {}
            If TemplateXML.FuncReadTextStylePropertiesInfoToXML(template, textStyle, props) AndAlso props.Length > 0 Then
                textId = StyleCadastralMLeader.createTextStyleByArrayProperties(db, props)
            End If
        End If
        style.TextStyleLeader = If(textId.IsNull, db.Textstyle, textId)
        Dim id = ObjectId.Null
        If Not String.IsNullOrWhiteSpace(styleName) Then
            id = StyleCadastralMLeader.getStyleId(db, styleName)
            If id.IsNull AndAlso File.Exists(templateDwg) Then
                StyleCadastralMLeader.copyStyleMLeaderDestDraw(templateDwg, styleName)
                id = StyleCadastralMLeader.getStyleId(db, styleName)
            End If
        End If
        style.IDLeaderStyle = If(id.IsNull, db.MLeaderstyle, id)
        If height > 0 Then style.HeightTextLeader = height
        If String.IsNullOrWhiteSpace(layer) Then layer = "0"
        style.NameLayer = If(style.createLayer(layer, 7, db.ContinuousLinetype).IsNull, "0", layer)
        Return style
    End Function

    ' Индекс выносок всего чертежа по LOCALID родителя. Сами выноски выделять не нужно.
    Friend Shared Function LeadersByParent(records As IEnumerable(Of StructureElement)) As Dictionary(Of String, StructureElement)
        Dim result As New Dictionary(Of String, StructureElement)(StringComparer.OrdinalIgnoreCase)
        For Each record In records
            If record Is Nothing OrElse record.TypeGeometry <> StructureElement.typeGeometryObject.leader Then Continue For
            Dim key = If(record.IdStructure, "").Trim()
            If key <> "" AndAlso key <> "-" AndAlso Not result.ContainsKey(key) Then result.Add(key, record)
        Next
        Return result
    End Function

    ' При добавлении контуров берём маску и оформление у выноски исходного контура.
    Friend Shared Function ReadParentStyle(tr As Transaction, db As Database, parentLeader As StructureElement,
                                          ByRef globalMaskLeader As String) As StyleCadastralMLeader
        Dim leaderId = AcadDataBase.getObjectIDByHandle(parentLeader.IdObject)
        Dim source = DirectCast(tr.GetObject(leaderId, OpenMode.ForRead), MLeader)
        Dim styleMleader = New StyleCadastralMLeader(source) With {.DBDrawing = db}
        globalMaskLeader = FuncPropertySet.FuncReadValueSetProperties(source, "MASK", "PROJECT_LABEL")
        If String.IsNullOrWhiteSpace(globalMaskLeader) OrElse globalMaskLeader = "-" Then
            globalMaskLeader = CadastralTools.JsonValidator.GetValueFromJson(parentLeader.KeyParameter, "MASK")
        End If
        If String.IsNullOrWhiteSpace(globalMaskLeader) Then globalMaskLeader = "<ConditionalNumber>"
        Return styleMleader
    End Function

    ' Создаём выноску только при отсутствии связи. При обновлении меняем только
    ' содержимое MText и семантику, оставляем исходные вершины, слой и стили.
    Friend Shared Sub SaveLabel(tr As Transaction, parent As StructureElement, shape As Geometries.Geometry,
                                values As Dictionary(Of String, String), previous As StructureElement,
                                style As StyleCadastralMLeader, label As String, mask As String,
                                template As String, definitionId As ObjectId)
        If String.IsNullOrWhiteSpace(parent.IdElement) OrElse parent.IdElement = "-" Then
            Throw New InvalidOperationException("У объекта " & parent.IdObject & " отсутствует LOCALID.")
        End If
        If TypeOf shape Is Polygon Then
            values("Area") = CadastralTools.MathFunction.getAreaPolygon(DirectCast(shape, Polygon)).ToString()
        Else
            values("Lenght") = Math.Round(shape.Length, 2).ToString()
            values("Length") = values("Lenght")
        End If
        Dim text = CoreLeader.LeaderText(mask, values)
        Dim leader As MLeader
        If previous IsNot Nothing Then
            Dim id = AcadDataBase.getObjectIDByHandle(previous.IdObject)
            If id.IsNull OrElse id.IsErased Then Throw New InvalidOperationException("Недоступна выноска " & previous.IdObject)
            leader = TryCast(tr.GetObject(id, OpenMode.ForWrite), MLeader)
            If Not updateTextLeader(leader, text) Then Throw New InvalidOperationException("Не удалось обновить выноску " & previous.IdObject)
        Else
            Dim points = CoreLeader.getPositionLeader(shape)
            If points.Count <> 2 Then Throw New InvalidOperationException("Не удалось определить положение выноски.")
            Dim first = New Point3d(points(0).X, points(0).Y, 0)
            Dim last = New Point3d(points(1).X, points(1).Y, 0)
            ' createLeader трактует нулевую последнюю точку как текст без стрелки.
            If last.IsEqualTo(Point3d.Origin) OrElse last.IsEqualTo(first) Then
                last = first + New Vector3d(style.HeightTextLeader, style.HeightTextLeader, 0)
            End If
            Dim draw As New CreateDWGObject(style.DBDrawing)
            Dim created = draw.createLeader(first, text, last, style.IDLeaderStyle)
            If created Is Nothing OrElse created.ObjectId.IsNull Then Throw New InvalidOperationException("Не удалось создать выноску.")
            leader = DirectCast(tr.GetObject(created.ObjectId, OpenMode.ForWrite), MLeader)
            style.setLeaderStyle(leader)
            Using mt As MText = leader.MText
                If mt Is Nothing Then Throw New InvalidOperationException("Стиль выноски не поддерживает текст.")
                If Not style.TextStyleLeader.IsNull Then mt.TextStyleId = style.TextStyleLeader
                If style.HeightTextLeader > 0 Then mt.TextHeight = style.HeightTextLeader
                leader.MText = mt
            End Using
        End If
        Dim data = CoreLeader.createLeaderXData(parent, label, mask, template)
        Dim fields = CoreLeader.LeaderProperties(parent, data, previous, mask)
        CreateCadastralObject.WriteManualProperties(tr, leader, "PROJECT_LABEL", definitionId, fields)
        If Not FuncXRecords.setXRecords(leader, data, tr) Then
            Throw New InvalidOperationException("Не удалось записать Xrecord выноски " & leader.Handle.ToString())
        End If
    End Sub

    ' Меняем только существующую выноску. В старых чертежах площадь может быть полем AutoCAD.
    Friend Shared Sub UpdateIslandAreaLabel(tr As Transaction, parent As Polyline,
                                             fields As Dictionary(Of String, String), holeIds As List(Of String))
        Dim record = SelectCadastralObject.GetCadastralLeaderByPolyline(parent)
        If record Is Nothing Then Return
        Dim id = AcadDataBase.getObjectIDByHandle(record.IdObject)
        If id.IsNull OrElse id.IsErased Then Return
        Dim leader = TryCast(tr.GetObject(id, OpenMode.ForRead), MLeader)
        If leader Is Nothing OrElse leader.ContentType <> ContentType.MTextContent Then Return
        If leader.HasFields Then
            Dim fieldId = leader.GetField()
            If fieldId.IsNull Then Return
            Dim field = DirectCast(tr.GetObject(fieldId, OpenMode.ForRead), Autodesk.AutoCAD.DatabaseServices.Field)
            Dim code = field.GetFieldCode()
            If code.IndexOf(".Area", StringComparison.OrdinalIgnoreCase) < 0 Then Return
            Dim matchArea = Regex.Match(code, "Площадь\s+.*?\s+кв", RegexOptions.IgnoreCase)
            If Not matchArea.Success Then Return
            Dim formula = CadastralTools.CadastralLeader.getAreaCadastralObject(parent.ObjectId.ToString(), holeIds)
            tr.GetObject(fieldId, OpenMode.ForWrite)
            field.SetFieldCode(code.Substring(0, matchArea.Index) & "Площадь " & formula & " кв" &
                               code.Substring(matchArea.Index + matchArea.Length))
            field.Evaluate()
            Return
        End If

        Dim mask = FuncPropertySet.FuncReadValueSetProperties(leader, "MASK", "PROJECT_LABEL")
        If String.IsNullOrWhiteSpace(mask) OrElse mask = "-" Then mask = JsonValidator.GetValueFromJson(record.KeyParameter, "MASK")
        Dim text As String
        Using mt = leader.MText
            If mt Is Nothing Then Return
            text = mt.Contents
        End Using
        Dim areaMatch = Regex.Match(text, "(?i)Площадь\s*[:=]?\s*(?<area>\d+(?:[.,]\d+)?)\s*(?:кв|м²|м2)")
        If areaMatch.Success Then
            Dim oldArea = areaMatch.Groups("area")
            text = text.Substring(0, oldArea.Index) & fields("Area") & text.Substring(oldArea.Index + oldArea.Length)
        Else
            If String.IsNullOrWhiteSpace(mask) OrElse mask.IndexOf("<Area>", StringComparison.OrdinalIgnoreCase) < 0 Then Return
            text = CoreLeader.LeaderText(mask, fields)
        End If
        leader = DirectCast(tr.GetObject(id, OpenMode.ForWrite), MLeader)
        If Not CadastralLeader.updateTextLeader(leader, text) Then Throw New InvalidOperationException("Не удалось обновить площадь в выноске.")
    End Sub

    ' Удаляет все мультивыноски объектов выбранного вида. Образец и остальные
    ' исходные объекты остаются в чертеже. Отказ и ошибка не меняют чертёж.
    <CommandMethod("DeleteCadastralLabels")>
    Public Sub DeleteCadastralLabels()
        Dim doc = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim ed = doc.Editor
        Dim db = doc.Database
        Try
            Dim pick = ed.GetEntity(vbLf & "Выберите объект, чтобы удалить выноски всех объектов этого вида: ")
            If pick.Status <> PromptStatus.OK Then Return

            Using tr = db.TransactionManager.StartTransaction()
                Dim description As String = Nothing
                Dim ids = FindLabelsByObjectType(tr, db, pick.ObjectId, description)
                If ids.Count = 0 Then
                    ed.WriteMessage(vbLf & "Для вида «" & description & "» связанных мультивыносок не найдено.")
                    Return
                End If

                Dim options As New PromptKeywordOptions(vbLf & "Удалить все мультивыноски вида «" &
                    description & "» в модели и на листах (" & ids.Count & " шт.)? ")
                options.Keywords.Add("Да")
                options.Keywords.Add("Нет")
                options.Keywords.Default = "Нет"
                options.AllowNone = True
                Dim answer = ed.GetKeywords(options)
                If answer.Status <> PromptStatus.OK OrElse answer.StringResult <> "Да" Then Return

                For Each id In ids
                    Dim leader = DirectCast(tr.GetObject(id, OpenMode.ForWrite), MLeader)
                    leader.Erase()
                Next
                tr.Commit()
                ed.WriteMessage(vbLf & "Удалено мультивыносок вида «" & description & "»: " & ids.Count & ".")
            End Using
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Не удалось удалить мультивыноски. " & ex.Message)
        End Try
    End Sub

    ' Description выноски описывает маску, поэтому вид определяем по родителю.
    ' Сначала собираем все связи, независимо от порядка примитивов в базе.
    Private Shared Function FindLabelsByObjectType(tr As Transaction, db As Database, sampleId As ObjectId,
                                                    ByRef description As String) As List(Of ObjectId)
        Dim sample = TryCast(tr.GetObject(sampleId, OpenMode.ForRead), Entity)
        Dim data As StructureElement = Nothing
        If sample Is Nothing OrElse TypeOf sample Is MLeader OrElse
           Not FuncXRecords.getXRecords(sample, data, db:=db) OrElse data Is Nothing OrElse
           data.TypeGeometry = StructureElement.typeGeometryObject.leader Then
            Throw New InvalidOperationException("Выберите исходный объект с данными StructureElement.")
        End If
        If CoreLeader.IsParcelIsland(data) Then Throw New InvalidOperationException("Внутренний островок выбирать нельзя.")
        description = If(data.Description, "").Trim()
        If description = "" OrElse description = "-" Then Throw New InvalidOperationException("У объекта не заполнено Description.")

        Dim parents As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim otherParents As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim links As New Dictionary(Of ObjectId, String)
        Dim layouts = DirectCast(tr.GetObject(db.LayoutDictionaryId, OpenMode.ForRead), DBDictionary)
        For Each entry As DBDictionaryEntry In layouts
            Dim layoutRecord = DirectCast(tr.GetObject(entry.Value, OpenMode.ForRead), Autodesk.AutoCAD.DatabaseServices.Layout)
            Dim space = DirectCast(tr.GetObject(layoutRecord.BlockTableRecordId, OpenMode.ForRead), BlockTableRecord)
            For Each id As ObjectId In space
                Dim entity = TryCast(tr.GetObject(id, OpenMode.ForRead), Entity)
                If entity Is Nothing OrElse entity.ExtensionDictionary.IsNull Then Continue For
                Dim record As StructureElement = Nothing
                FuncXRecords.getXRecords(entity, record, db:=db)
                If TypeOf entity Is MLeader Then
                    Dim ownerId = LabelParentId(tr, DirectCast(entity, MLeader), record)
                    If ownerId <> "" Then links.Add(id, ownerId)
                ElseIf record IsNot Nothing Then
                    Dim localId = If(record.IdElement, "").Trim()
                    If localId = "" OrElse localId = "-" OrElse localId = Guid.Empty.ToString() Then Continue For
                    If Not CoreLeader.IsParcelIsland(record) AndAlso
                       String.Equals(If(record.Description, "").Trim(), description, StringComparison.OrdinalIgnoreCase) Then
                        parents.Add(localId)
                    Else
                        otherParents.Add(localId)
                    End If
                End If
            Next
        Next

        ' При совпадении LOCALID у разных видов нельзя однозначно определить владельца.
        parents.ExceptWith(otherParents)
        Return links.Where(Function(pair) parents.Contains(pair.Value)).Select(Function(pair) pair.Key).ToList()
    End Function

    ' В старых таблицах PROJECT_LABEL связь могла храниться только в IDRNG.
    Private Shared Function LabelParentId(tr As Transaction, leader As MLeader, data As StructureElement) As String
        Dim key = If(data Is Nothing, "", If(data.IdStructure, "").Trim())
        If key <> "" AndAlso key <> "-" Then Return key
        Dim ps = FuncPropertySet.FindObjectPropertySet(tr, leader, "PROJECT_LABEL")
        If ps Is Nothing Then Return ""
        Dim legacy As String = ""
        For Each field As Autodesk.Aec.PropertyData.DatabaseServices.PropertySetData In ps.PropertySetData
            Dim name = ps.PropertyIdToName(field.Id)
            If Not String.Equals(name, "PARENTID", StringComparison.OrdinalIgnoreCase) AndAlso
               Not String.Equals(name, "IDRNG", StringComparison.OrdinalIgnoreCase) Then Continue For
            Dim value = Convert.ToString(field.GetData()).Trim()
            If value = "" OrElse value = "-" Then Continue For
            If String.Equals(name, "PARENTID", StringComparison.OrdinalIgnoreCase) Then Return value
            legacy = value
        Next
        Return legacy
    End Function

    <CommandMethod("CreateCadastralPolygonLabel")>
    Public Sub CreateCadastralPolygonLabel()
        LabelSelectedObjects(True)
    End Sub

    <CommandMethod("CreateCadastralPolylineLabel")>
    Public Sub CreateCadastralPolylineLabel()
        LabelSelectedObjects(False)
    End Sub

    ' Выбор определяет объекты для подписи. Остальные части линий, островки
    ' и уже созданные выноски читаем из модели независимо от выделения.
    Private Shared Sub LabelSelectedObjects(polygons As Boolean)
        Dim acDoc = Application.DocumentManager.MdiActiveDocument
        If acDoc Is Nothing Then Return
        Dim ed = acDoc.Editor
        Dim db = acDoc.Database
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
        Try
            Dim selection = ed.GetSelection()
            If selection.Status <> PromptStatus.OK Then Return
            Dim selected = SelectCadastralObject.getCadastralObject(db, selection.Value)
            Dim candidates = selected.Where(Function(item) If(polygons,
                item.TypeGeometry = StructureElement.typeGeometryObject.polygon AndAlso Not CoreLeader.IsParcelIsland(item),
                item.TypeGeometry = StructureElement.typeGeometryObject.polyline OrElse item.TypeGeometry = StructureElement.typeGeometryObject.line)).ToList()
            Dim byDescription = CadastralTools.SelectCadastralObject.getCadastralObjectByDesk(candidates)
            If byDescription.Count = 0 Then
                ed.WriteMessage(vbLf & "В выборке нет подходящих кадастровых объектов.")
                Return
            End If
            Dim root = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
            Using form As New FormCreateLabelParcels(root, StyleCadastralObject.getAllLayersDWG(db),
                                                      StyleCadastralObject.getAllTextStyleDwg(db), byDescription.Keys.ToList())
                Application.ShowModalDialog(form)
                If Not form.boolShow Then Return
                Dim targets As List(Of StructureElement) = Nothing
                If Not byDescription.TryGetValue(form.typeObject, targets) Then Throw New InvalidOperationException("Не выбран вид объекта.")
                Dim created As Integer = 0, updated As Integer = 0
                Using tr = db.TransactionManager.StartTransaction()
                    LabelExistingObjects(tr, db, targets, polygons, form, created, updated)
                    tr.Commit()
                End Using
                ed.WriteMessage(vbLf & "Создано выносок: " & created & ". Обновлено: " & updated & ".")
            End Using
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Не удалось подписать объекты. " & ex.Message)
        End Try
    End Sub

    Private Shared Sub LabelExistingObjects(tr As Transaction, db As Database, targets As List(Of StructureElement),
                                            polygons As Boolean, form As FormCreateLabelParcels,
                                            ByRef created As Integer, ByRef updated As Integer)
        Dim drawing = SelectCadastralObject.getCadastralObject(db)
        Dim leaders = LeadersByParent(drawing)
        Dim tableId = CreateCadastralObject.ManualTableId("PROJECT_LABEL", form.fileTemplateXML)
        Dim style As StyleCadastralMLeader = Nothing
        Dim converter As New AcadNetTopologySuite()
        Dim sets As List(Of List(Of StructureElement))
        Dim index As New NetTopologySuite.Index.Strtree.STRtree(Of StructureElement)()
        If polygons Then
            ' Внутренние контуры читаем один раз, в том числе за пределами текущего вида.
            For Each item In drawing
                If item.TypeGeometry <> StructureElement.typeGeometryObject.polygon Then Continue For
                If Not CoreLeader.IsParcelIsland(item) AndAlso Not String.Equals(item.Description, form.typeObject, StringComparison.OrdinalIgnoreCase) Then Continue For
                Dim pl = TryCast(tr.GetObject(AcadDataBase.getObjectIDByHandle(item.IdObject), OpenMode.ForRead), Polyline)
                If pl Is Nothing OrElse Not pl.Closed Then Continue For
                item._geometry = converter.CreatePolygon(pl)
                If item._geometry IsNot Nothing Then index.Insert(item._geometry.EnvelopeInternal, item)
            Next
            sets = targets.Select(Function(item) New List(Of StructureElement) From {item}).ToList()
        Else
            sets = CoreLeader.LineGroups(targets, drawing)
        End If

        For Each members In sets
            If members.Count = 0 Then Throw New InvalidOperationException("Не найдены части выбранной линии в модели.")
            Dim parent = members.First()
            Dim previous As StructureElement = Nothing
            Dim shape As Geometries.Geometry
            If polygons Then
                Dim pl = TryCast(tr.GetObject(AcadDataBase.getObjectIDByHandle(parent.IdObject), OpenMode.ForRead), Polyline)
                If pl Is Nothing OrElse Not pl.Closed Then Throw New InvalidOperationException("Нужен замкнутый контур " & parent.IdObject)
                Dim polygon = converter.CreatePolygon(pl)
                If polygon Is Nothing Then Throw New InvalidOperationException("Некорректный контур " & parent.IdObject)
                polygon.UserData = parent
                Dim inside = index.Query(polygon.EnvelopeInternal).Where(
                    Function(child) child.IdObject <> parent.IdObject AndAlso child._geometry.Area < polygon.Area AndAlso
                        polygon.Contains(child._geometry) AndAlso polygon.Boundary.Disjoint(child._geometry)).
                    OrderByDescending(Function(child) child._geometry.Area).ToList()
                Dim nested = CadastralTools.SelectCadastralObject.getCadastralObjectByDesk(inside)
                shape = CadastralTools.SelectCadastralObject.getCadastralCounter(polygon, nested)
                If Not shape.IsValid Then Throw New InvalidOperationException("Проверьте островки контура " & parent.IdObject)
                leaders.TryGetValue(If(parent.IdElement, ""), previous)
                If form.maskTextLeader.IndexOf("<Area>", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    UpdateContourArea(tr, pl, parent, DirectCast(shape, Polygon))
                End If
            Else
                For Each part In members
                    Dim ent = tr.GetObject(AcadDataBase.getObjectIDByHandle(part.IdObject), OpenMode.ForRead)
                    If TypeOf ent Is Polyline Then
                        part._geometry = converter.CreateLineString(DirectCast(ent, Polyline))
                    ElseIf TypeOf ent Is Autodesk.AutoCAD.DatabaseServices.Line Then
                        Dim segment = DirectCast(ent, Autodesk.AutoCAD.DatabaseServices.Line)
                        part._geometry = New LineString({New Coordinate(segment.StartPoint.X, segment.StartPoint.Y),
                                                        New Coordinate(segment.EndPoint.X, segment.EndPoint.Y)})
                    End If
                    If part._geometry Is Nothing OrElse part._geometry.Length <= 0 Then
                        Throw New InvalidOperationException("Не удалось получить геометрию части " & part.IdObject)
                    End If
                Next
                Dim multi = CadastralTools.SelectCadastralObject.createCadastralMPolyline(members)
                Dim topology As New CadastralTools.FuncNetTopologySuite()
                parent = DirectCast(topology.GetLongestLineString(multi).UserData, StructureElement)
                ' Сохраняем исходную связь, даже если длины частей изменились.
                For Each part In members
                    If leaders.TryGetValue(If(part.IdElement, ""), previous) Then
                        parent = part
                        Exit For
                    End If
                Next
                shape = multi
            End If
            If previous Is Nothing AndAlso style Is Nothing Then
                style = LabelStyle(db, form.fileTemplateXML, form.labelMLeader, form.nameStyleLeder,
                                   form.nameTextStyle, form.nameLayer, form.heightText)
            End If
            SaveLabel(tr, parent, shape, CoreLeader.LabelValues(parent), previous, style, form.labelMLeader,
                      form.maskTextLeader, form.fileTemplateXML, tableId)
            If previous Is Nothing Then
                created += 1
            Else
                updated += 1
            End If
        Next
    End Sub

    ' В существующем контуре обновляем только Area. Остальные поля могли измениться в палитре.
    Private Shared Sub UpdateContourArea(tr As Transaction, pl As Polyline, parent As StructureElement, polygon As Polygon)
        Dim area = CadastralTools.MathFunction.getAreaPolygon(polygon).ToString()
        If Not String.IsNullOrWhiteSpace(parent.TablePS) Then
            Dim ps = FuncPropertySet.FindObjectPropertySet(tr, pl, parent.TablePS)
            If ps IsNot Nothing Then
                For Each field As Autodesk.Aec.PropertyData.DatabaseServices.PropertySetData In ps.PropertySetData
                    Dim name = ps.PropertyIdToName(field.Id)
                    If Not String.Equals(name, "Area", StringComparison.OrdinalIgnoreCase) Then Continue For
                    If Convert.ToString(field.GetData()) <> area Then
                        FuncPropertySet.UpdatePropertyValues(tr, pl, parent.TablePS, New Dictionary(Of String, String) From {{name, area}})
                    End If
                    Exit For
                Next
            End If
        End If
        If Convert.ToString(JsonValidator.GetValueFromJson(parent.KeyParameter, "Area")) = area Then Return
        Dim json = Newtonsoft.Json.Linq.JObject.Parse(If(String.IsNullOrWhiteSpace(parent.KeyParameter), "{}", parent.KeyParameter))
        Dim prop = json.Properties().FirstOrDefault(Function(field) String.Equals(field.Name, "Area", StringComparison.OrdinalIgnoreCase))
        json(If(prop Is Nothing, "Area", prop.Name)) = area
        parent.KeyParameter = json.ToString(Newtonsoft.Json.Formatting.None)
        Dim writable = DirectCast(tr.GetObject(pl.ObjectId, OpenMode.ForWrite), Polyline)
        If Not FuncXRecords.setXRecords(writable, parent, tr) Then Throw New InvalidOperationException("Не записана площадь " & parent.IdObject)
    End Sub
End Class
