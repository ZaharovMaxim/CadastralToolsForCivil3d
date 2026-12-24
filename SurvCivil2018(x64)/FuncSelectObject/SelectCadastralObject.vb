Imports System.IO
Imports System.Xml
Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports CadastralTools
Imports Microsoft.Office.Interop.Excel
Imports NetTopologySuite
Imports NetTopologySuite.Geometries
Imports Application = Autodesk.AutoCAD.ApplicationServices.Application

Public Class SelectCadastralObject
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'фильтрация всех объектов чертежа (результат список StructureElement)
    Public Shared Function getCadastralObject(db As Database, Optional selectionObject As SelectionSet = Nothing, Optional updatePS As Boolean = False, Optional writeTopology As Boolean = False) As List(Of StructureElement)
        Dim result As New List(Of StructureElement)
        If db Is Nothing Then Return result
        ' 1. Определяем источник ObjectId:
        '    - selectionObject задан  -> берём его ObjectId
        '    - selectionObject Is Nothing -> все примитивы ModelSpace
        Dim ids As ObjectId()
        If selectionObject IsNot Nothing Then
            ids = selectionObject.GetObjectIds()
        Else
            ' собираем все ObjectId из пространства модели
            Dim modelIds As New List(Of ObjectId)()
            Using tr As Transaction = db.TransactionManager.StartTransaction()
                Dim bt As BlockTable = TryCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
                Dim ms As BlockTableRecord = TryCast(tr.GetObject(bt(BlockTableRecord.ModelSpace), OpenMode.ForRead), BlockTableRecord)
                If ms Is Nothing Then Return result
                For Each id As ObjectId In ms
                    modelIds.Add(id)
                Next
                tr.Commit()
            End Using
            ids = modelIds.ToArray()
        End If

        If ids Is Nothing OrElse ids.Length = 0 Then Return result
        ' 2. Одна read-only транзакция на разбор
        Dim acadTopologySuite As FuncNetTopologySuite = New FuncNetTopologySuite()
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim key As StructureElement.typeGeometryObject
            Dim list As List(Of StructureElement)
            Dim dataCadastralObject As StructureElement
            For Each id As ObjectId In ids
                Dim acEnt As Entity = TryCast(tr.GetObject(id, OpenMode.ForRead, False), Entity)
                If acEnt Is Nothing Then Continue For
                dataCadastralObject = Nothing
                If Not FuncXRecords.getXRecords(acEnt, dataCadastralObject) Then Continue For
                If dataCadastralObject Is Nothing Then Continue For
                If updatePS = True Then
                    Dim dictParam As New Dictionary(Of String, String)
                    'получаем таблицу PS и пытаемся обновить данные KeyParameter
                    Dim tablePS As String = dataCadastralObject.TablePS
                    If IsNothing(tablePS) = False Then
                        'читаем PropertySet
                        Dim setIds As ObjectIdCollection = Autodesk.AEC.PropertyData.DatabaseServices.PropertyDataServices.GetPropertySets(acEnt)
                        If IsNothing(setIds) = False Then
                            If setIds.Count > 0 Then
                                For Each psId As ObjectId In setIds
                                    If IsNothing(psId) Then Continue For
                                    If psId.IsNull = True Then Continue For
                                    Try
                                        Dim pset As Autodesk.AEC.PropertyData.DatabaseServices.PropertySet = tr.GetObject(psId, OpenMode.ForRead, False, False)
                                        If pset.PropertySetDefinitionName Like tablePS Then
                                            Dim psetDataColl As Autodesk.AEC.PropertyData.DatabaseServices.PropertySetDataCollection = pset.PropertySetData
                                            If IsNothing(psetDataColl) Then Continue For
                                            If psetDataColl.Count > 0 Then
                                                For i As Integer = 0 To psetDataColl.Count - 1
                                                    Try
                                                        Dim pTempData As Autodesk.AEC.PropertyData.DatabaseServices.PropertySetData = psetDataColl.Item(i)
                                                        Dim dataField As String = pset.PropertyIdToName(pTempData.Id) 'имя поля
                                                        If IsNothing(dataField) Then Continue For
                                                        If dataField.Trim.Length = 0 Then Continue For
                                                        Dim data As String = pTempData.GetData().ToString 'значение
                                                        If IsNothing(data) Then data = ""
                                                        If dataField Like "LABEL" Or dataField Like "Label" Then
                                                            If data.Trim.Length > 0 Then
                                                                dataCadastralObject.Description = data
                                                            End If
                                                        ElseIf dataField Like "LOCALID" Or dataField Like "LocalID" Then
                                                            If data.Trim.Length > 0 Then
                                                                dataCadastralObject.IdElement = data
                                                            End If
                                                        ElseIf dataField Like "GLOBALID" Or dataField Like "GlobalID" Then
                                                            If data.Trim.Length > 0 Then
                                                                dataCadastralObject.IdStructure = data
                                                            End If
                                                        ElseIf dataField Like "IDRNG" Then
                                                            If data.Trim.Length > 0 Then
                                                                dataCadastralObject.IdStructure = data
                                                            End If
                                                        ElseIf dataField Like "NOTE" Or dataField Like "Note" Then
                                                            If data.Trim.Length > 0 Then
                                                                dataCadastralObject.Note = data
                                                            End If
                                                        Else
                                                            If dictParam.ContainsKey(dataField) = False Then
                                                                dictParam.Add(dataField, data)
                                                            End If
                                                        End If
                                                    Catch ex As Autodesk.AutoCAD.Runtime.Exception
                                                    Catch ex As System.Exception
                                                    End Try
                                                Next i
                                            End If
                                            If dictParam.Count > 0 Then
                                                Dim keyParameter As String = CadastralTools.JsonValidator.convertDictionaryToJson(dictParam)
                                                dataCadastralObject.KeyParameter = keyParameter
                                            End If
                                            Dim boolRecData As Boolean = FuncXRecords.setXRecords(acEnt, dataCadastralObject)
                                        End If
                                    Catch ex1 As System.InvalidCastException
                                    Catch ex As System.Exception
                                    End Try
                                Next
                            End If
                        End If
                    End If
                End If
                '=======================================================================================================================
                'записываем геометрию объекта
                If writeTopology = True Then

                    If dataCadastralObject.TypeGeometry = StructureElement.typeGeometryObject.polygon Then
                        If TypeOf acEnt Is Polyline Then
                            Dim polyline As Polyline = acEnt
                            Dim polygon As NetTopologySuite.Geometries.Polygon = acadTopologySuite.CreatePolygon(polyline)
                            dataCadastralObject._geometry = polygon
                        End If
                    ElseIf dataCadastralObject.TypeGeometry = StructureElement.typeGeometryObject.line Then
                        If TypeOf acEnt Is Polyline Then
                            Dim polyline As Polyline = acEnt
                            Dim line As NetTopologySuite.Geometries.LineString = acadTopologySuite.CreateLineString(polyline)
                            dataCadastralObject._geometry = line
                        End If
                    ElseIf dataCadastralObject.TypeGeometry = StructureElement.typeGeometryObject.block Then
                        If TypeOf acEnt Is BlockReference Then
                            Dim blk As BlockReference = acEnt
                            Dim point As NetTopologySuite.Geometries.Point = New Geometries.Point(New Coordinate(blk.Position.X, blk.Position.Y))
                            dataCadastralObject._geometry = point
                        End If
                    End If
                End If
                result.Add(dataCadastralObject)
            Next
            tr.Commit()
        End Using
        Return result
    End Function
    'фильтрация всех объектов которые попадают внутрь другого контура
    Public Shared Function getCadastralObjectByOutCounter(ByVal polyline As Autodesk.AutoCAD.DatabaseServices.Polyline) As Dictionary(Of String, List(Of StructureElement))
        ' result(0) — островки, result(1) — участки
        Dim result As Dictionary(Of String, List(Of StructureElement))

        If polyline Is Nothing Then Return result
        If polyline.Area <= 0 Then Return result

        Dim acadTopologySuite As New FuncNetTopologySuite()
        Dim cadastralTopologySuite As New CadastralTools.FuncNetTopologySuite()

        ' --- Расширенные данные родительского контура ---
        Dim parentCadastralData As StructureElement = Nothing
        If Not FuncXRecords.getXRecords(polyline, parentCadastralData) Then Return result
        If parentCadastralData Is Nothing Then Return result

        ' --- Выбор объектов в габаритах контура ---
        Dim minPt As Point3d = polyline.GeometricExtents.MinPoint
        Dim maxPt As Point3d = polyline.GeometricExtents.MaxPoint
        Dim db As Database = polyline.Database
        Dim acDocEd As Editor = Application.DocumentManager.GetDocument(db).Editor
        Dim acSSPrompt As PromptSelectionResult = acDocEd.SelectCrossingWindow(minPt, maxPt)
        If acSSPrompt.Status = PromptStatus.OK Then
            Dim acSSet As SelectionSet = acSSPrompt.Value
            If IsNothing(acSSet) Then Return result
            If acSSet.Count > 0 Then
                Dim parentPolygon As NetTopologySuite.Geometries.Polygon = acadTopologySuite.CreatePolygon(polyline)
                If parentPolygon Is Nothing Then Return result
                Using acTrans As Transaction = db.TransactionManager.StartTransaction()
                    For Each acSSObj As SelectedObject In acSSet
                        Try
                            If acSSObj Is Nothing Then Continue For
                            Dim acEnt As Entity = TryCast(acTrans.GetObject(acSSObj.ObjectId, OpenMode.ForRead), Entity)
                            If acEnt Is Nothing Then Continue For
                            ' --- XData вложенного объекта ---
                            Dim userCadastralData As StructureElement = Nothing
                            If Not FuncXRecords.getXRecords(acEnt, userCadastralData) Then Continue For
                            If userCadastralData Is Nothing Then Continue For
                            Dim deskObject As String = userCadastralData.Description
                            Dim positionVertex As NetTopologySuite.Geometries.Geometry = Nothing
                            If TypeOf acEnt Is Polyline Then
                                Dim shildPline As Polyline = TryCast(acEnt, Polyline)
                                If shildPline Is Nothing Then Continue For
                                If shildPline.Area <= 0 Then Continue For
                                If shildPline.Area >= polyline.Area Then Continue For
                                ' --- Проверка вложенности ---
                                If userCadastralData.TypeGeometry = StructureElement.typeGeometryObject.polygon Then
                                    Dim shildPolygon As NetTopologySuite.Geometries.Polygon = acadTopologySuite.CreatePolygon(shildPline)
                                    If shildPolygon Is Nothing Then Continue For
                                    If Not cadastralTopologySuite.CanUnion(parentPolygon, shildPolygon) Then Continue For
                                    userCadastralData._geometry = shildPolygon
                                ElseIf userCadastralData.TypeGeometry = StructureElement.typeGeometryObject.polyline Then
                                    Dim shildLine As NetTopologySuite.Geometries.LineString = acadTopologySuite.CreateLineString(shildPline)
                                    If shildLine Is Nothing Then Continue For
                                    If Not cadastralTopologySuite.DoesLineIntersectPolygon(shildLine, parentPolygon) Then Continue For
                                    userCadastralData._geometry = shildLine
                                End If
                            ElseIf TypeOf acEnt Is BlockReference Then
                                Dim blk As BlockReference = acEnt
                                Dim pt As NetTopologySuite.Geometries.Point = New Geometries.Point(blk.Position.X, blk.Position.Y)
                                If Not cadastralTopologySuite.IsPointInsidePolygon(pt, parentPolygon) Then Continue For
                                userCadastralData._geometry = pt
                            ElseIf TypeOf acEnt Is Circle Then
                                Dim circ As Circle = acEnt
                                Dim pt As NetTopologySuite.Geometries.Point = New Geometries.Point(circ.Center.X, circ.Center.Y)
                                If Not cadastralTopologySuite.IsPointInsidePolygon(pt, parentPolygon) Then Continue For
                                userCadastralData._geometry = pt
                            ElseIf TypeOf acEnt Is MLeader Then
                                Dim mleader As MLeader = acEnt
                                Dim pt As NetTopologySuite.Geometries.Point = New Geometries.Point(mleader.GetFirstVertex(0).X, mleader.GetFirstVertex(0).Y)
                                If Not cadastralTopologySuite.IsPointInsidePolygon(pt, parentPolygon) Then Continue For
                                userCadastralData._geometry = pt
                            End If
                            If result.ContainsKey(deskObject) = True Then
                                Dim listObject As List(Of StructureElement) = result.Item(deskObject)
                                listObject.Add(userCadastralData)
                                result.Item(deskObject) = listObject
                            Else
                                result.Add(deskObject, New List(Of StructureElement) From {userCadastralData})
                            End If
                        Catch ex As Autodesk.AutoCAD.Runtime.Exception
                        End Try
                    Next
                End Using
            End If
        End If
        Return result
    End Function

    'фильтрация всех объектов которые попадают внутрь другого контура, возвращает два словаря (1-внутренние островки, 2-участки)
    Public Shared Function getCadastralPolygonByOutCounter(ByVal polyline As Autodesk.AutoCAD.DatabaseServices.Polyline) As List(Of Dictionary(Of Integer, StructureElement))
        ' result(0) — островки, result(1) — участки
        Dim result As New List(Of Dictionary(Of Integer, StructureElement))()
        Dim dictParcels As New Dictionary(Of Integer, StructureElement)()
        Dim dictOstrov As New Dictionary(Of Integer, StructureElement)()

        If polyline Is Nothing Then Return result
        If polyline.Area <= 0 Then Return result

        Dim classTopology As New FuncNetTopologySuite()
        Dim classNetTopology As New FuncNetTopologySuite()   ' оставлен, если методы разные;
        ' иначе можно использовать один экземпляр

        ' --- Расширенные данные родительского контура ---
        Dim parentCadastralData As StructureElement = Nothing
        If Not FuncXRecords.getXRecords(polyline, parentCadastralData) Then Return result
        If parentCadastralData Is Nothing Then Return result

        Dim tableParentObject As String = parentCadastralData.TableObject

        ' --- Выбор объектов в габаритах контура ---
        Dim minPt As Point3d = polyline.GeometricExtents.MinPoint
        Dim maxPt As Point3d = polyline.GeometricExtents.MaxPoint
        Dim db As Database = polyline.Database
        Dim acDocEd As Editor = Application.DocumentManager.GetDocument(db).Editor
        Dim acSSPrompt As PromptSelectionResult = acDocEd.SelectCrossingWindow(minPt, maxPt)

        If acSSPrompt.Status <> PromptStatus.OK Then
            Application.ShowAlertDialog("Number of objects selected: 0")
            result.Add(dictOstrov)
            result.Add(dictParcels)
            Return result
        End If

        Dim acSSet As SelectionSet = acSSPrompt.Value
        If acSSet Is Nothing OrElse acSSet.Count = 0 Then
            result.Add(dictOstrov)
            result.Add(dictParcels)
            Return result
        End If

        Dim polygon As NetTopologySuite.Geometries.Polygon = classTopology.CreatePolygon(polyline)
        If polygon Is Nothing Then
            result.Add(dictOstrov)
            result.Add(dictParcels)
            Return result
        End If

        ' --- Счётчик для «безымянных» ключей ---
        Dim errNumber As Integer = 1000000

        Using acTrans As Transaction = db.TransactionManager.StartTransaction()
            For Each acSSObj As SelectedObject In acSSet
                If acSSObj Is Nothing Then Continue For

                Dim acEnt As Entity = TryCast(acTrans.GetObject(acSSObj.ObjectId, OpenMode.ForRead), Entity)
                If acEnt Is Nothing Then Continue For

                Dim shildPline As Polyline = TryCast(acEnt, Polyline)
                If shildPline Is Nothing Then Continue For
                If shildPline.Area <= 0 Then Continue For
                If shildPline.Area >= polyline.Area Then Continue For

                ' --- XData дочернего контура ---
                Dim userCadastralData As StructureElement = Nothing
                If Not FuncXRecords.getXRecords(shildPline, userCadastralData) Then Continue For
                If userCadastralData Is Nothing Then Continue For

                ' --- Проверка вложенности ---
                Dim shildPolygon As NetTopologySuite.Geometries.Polygon =
                    classTopology.CreatePolygon(shildPline)
                If shildPolygon Is Nothing Then Continue For

                If Not classNetTopology.CanUnion(polygon, shildPolygon) Then Continue For

                ' --- Проверка типа таблицы ---
                Dim tableObject As String = userCadastralData.TableObject
                If Not (tableObject Like tableParentObject) Then Continue For

                ' --- Распределение: островок или участок ---
                If userCadastralData.Description Like "Внутренний островок" Then

                    ' Ключ островка — ConditionalNumber из JSON, иначе errNumber
                    Dim keyParam As String = userCadastralData.KeyParameter
                    Dim strNumber As String = JsonValidator.GetValueFromJson(keyParam, "ConditionalNumber")
                    Dim numberOstrov As Integer

                    If String.IsNullOrWhiteSpace(strNumber) OrElse Not Integer.TryParse(strNumber.Trim(), numberOstrov) Then
                        numberOstrov = errNumber
                        errNumber += 1
                    End If

                    ' Защита от коллизии ключей (без бесконечного цикла)
                    Do While dictOstrov.ContainsKey(numberOstrov)
                        numberOstrov = errNumber
                        errNumber += 1
                    Loop

                    dictOstrov.Add(numberOstrov, userCadastralData)

                Else
                    ' Участок — ключ errNumber
                    Do While dictParcels.ContainsKey(errNumber)
                        errNumber += 1
                    Loop
                    dictParcels.Add(errNumber, userCadastralData)
                    errNumber += 1
                End If
            Next
        End Using
        If dictOstrov.Count > 1 Then
            dictOstrov = dictOstrov.OrderBy(Function(pair) pair.Key).ToDictionary(Function(pair) pair.Key, Function(pair) pair.Value)
        End If
        result.Add(dictOstrov)
        result.Add(dictParcels)
        Return result
    End Function
    'функция создает участок с островками
    Public Shared Function getCadastralPolygonWithHoles(ByVal polyline As Autodesk.AutoCAD.DatabaseServices.Polyline) As Polygon
        Dim result As Polygon = Nothing

        If polyline Is Nothing Then Return result
        If polyline.Area <= 0 Then Return result

        Dim classTopology As New FuncNetTopologySuite()
        Dim classNetTopology As New CadastralTools.FuncNetTopologySuite   ' оставлен, если методы разные;
        ' иначе можно использовать один экземпляр

        ' --- Расширенные данные родительского контура ---
        Dim parentCadastralData As StructureElement = Nothing
        If Not FuncXRecords.getXRecords(polyline, parentCadastralData) Then Return result
        If parentCadastralData Is Nothing Then Return result

        'таблмца родительского объекта
        Dim tableParentObject As String = parentCadastralData.TableObject

        Dim polygon As NetTopologySuite.Geometries.Polygon = classTopology.CreatePolygon(polyline)
        If polygon Is Nothing Then
            Return result
        End If
        ' --- Выбор объектов в габаритах контура ---
        Dim minPt As Point3d = polyline.GeometricExtents.MinPoint
        Dim maxPt As Point3d = polyline.GeometricExtents.MaxPoint
        Dim db As Database = polyline.Database
        Dim acDocEd As Editor = Application.DocumentManager.GetDocument(db).Editor
        Dim acSSPrompt As PromptSelectionResult = acDocEd.SelectCrossingWindow(minPt, maxPt)

        If acSSPrompt.Status <> PromptStatus.OK Then
            Return result
        End If

        Dim acSSet As SelectionSet = acSSPrompt.Value
        If acSSet Is Nothing OrElse acSSet.Count = 0 Then
            Return result
        End If
        ' --- Счётчик для «безымянных» ключей ---
        Dim errNumber As Integer = 1000000

        Using acTrans As Transaction = db.TransactionManager.StartTransaction()
            For Each acSSObj As SelectedObject In acSSet
                If acSSObj Is Nothing Then Continue For

                Dim acEnt As Entity = TryCast(acTrans.GetObject(acSSObj.ObjectId, OpenMode.ForRead), Entity)
                If acEnt Is Nothing Then Continue For

                Dim shildPline As Polyline = TryCast(acEnt, Polyline)
                If shildPline Is Nothing Then Continue For
                If shildPline.Area <= 0 Then Continue For
                If shildPline.Area >= polyline.Area Then Continue For

                ' --- XData дочернего контура ---
                Dim userCadastralData As StructureElement = Nothing
                If Not FuncXRecords.getXRecords(shildPline, userCadastralData) Then Continue For
                If userCadastralData Is Nothing Then Continue For

                ' --- Проверка вложенности ---
                Dim shildPolygon As NetTopologySuite.Geometries.Polygon =
                    classTopology.CreatePolygon(shildPline)
                If shildPolygon Is Nothing Then Continue For

                If Not classNetTopology.CanUnion(polygon, shildPolygon) Then Continue For

                ' --- Проверка типа таблицы ---
                Dim tableObject As String = userCadastralData.TableObject
                If Not (tableObject Like tableParentObject) Then Continue For

                classNetTopology.AddPolygonAsHole(polygon, shildPolygon, userCadastralData)
            Next
        End Using

        Return polygon
    End Function
    ' Связь задаёт идентификатор родителя. Ось может быть разомкнутой, а выноска — вне экрана.
    Public Shared Function getCadastralLeaderByOutCounter(ByVal polyline As Polyline) As StructureElement
        If polyline Is Nothing Then Return Nothing
        Dim parent As StructureElement = Nothing
        If Not FuncXRecords.getXRecords(polyline, parent) OrElse parent Is Nothing OrElse
            String.IsNullOrWhiteSpace(parent.IdElement) Then Return Nothing

        Dim db As Database = polyline.Database
        For Each leader In GetMLeaderDwg(db).Values
            If String.Equals(leader.IdStructure, parent.IdElement, StringComparison.OrdinalIgnoreCase) AndAlso
                String.Equals(leader.TableObject, parent.TableObject, StringComparison.OrdinalIgnoreCase) Then Return leader
        Next
        Return Nothing
    End Function

    'функция фильтрует все объекты с чертежа и заносит их в словарь key=NameObject, value=list(of Geometry)
    Public Shared Function selectAllObject(ByRef Db As Database) As Dictionary(Of StructureElement.nameObject, List(Of Geometries.Geometry))
        Dim result As Dictionary(Of StructureElement.nameObject, List(Of Geometries.Geometry)) = New Dictionary(Of StructureElement.nameObject, List(Of Geometries.Geometry))
        If IsNothing(Db) = True Then Return result
        Dim acadTopoNet As FuncNetTopologySuite = New FuncNetTopologySuite
        Using acTrans As Transaction = Db.TransactionManager.StartTransaction()
            Dim acBlkTbl As BlockTable = acTrans.GetObject(Db.BlockTableId, OpenMode.ForRead)
            Dim btr As BlockTableRecord = acTrans.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForRead)
            For Each id As ObjectId In btr
                Dim selectEntity As Autodesk.AutoCAD.DatabaseServices.Entity = acTrans.GetObject(id, OpenMode.ForRead, False) 'открываем объект на чтение
                Dim dataStructuresObject As StructureElement = Nothing
                Dim boolRecData As Boolean = FuncXRecords.getXRecords(selectEntity, dataStructuresObject)
                If boolRecData = True Then
                    Dim nameObject As StructureElement.nameObject = dataStructuresObject.NameTypeObject
                    Dim typeGeometry As StructureElement.typeGeometryObject = dataStructuresObject.TypeGeometry
                    Dim objectGeometry As Geometries.Geometry = Nothing
                    If typeGeometry = StructureElement.typeGeometryObject.polygon Then
                        If TypeOf selectEntity Is Polyline Then
                            Dim polyline As Polyline = selectEntity
                            If polyline.Area > 0 Then
                                Dim polygon As NetTopologySuite.Geometries.Polygon = acadTopoNet.CreatePolygon(polyline)
                                If IsNothing(polygon) = False Then
                                    polygon.UserData = dataStructuresObject
                                    If result.ContainsKey(nameObject) = False Then
                                        result.Add(nameObject, New List(Of Geometries.Geometry) From {polygon})
                                    Else
                                        Dim listObject As List(Of Geometries.Geometry) = result.Item(nameObject)
                                        listObject.Add(polygon)
                                        result.Item(nameObject) = listObject
                                    End If
                                End If
                            End If
                        End If
                    ElseIf typeGeometry = StructureElement.typeGeometryObject.polyline Then
                        If TypeOf selectEntity Is Polyline Then
                            Dim polyline As Polyline = selectEntity
                            If polyline.Length > 0 Then
                                Dim line As NetTopologySuite.Geometries.LineString = acadTopoNet.CreateLineString(polyline)
                                If IsNothing(line) = False Then
                                    line.UserData = dataStructuresObject
                                    If result.ContainsKey(nameObject) = False Then
                                        result.Add(nameObject, New List(Of Geometries.Geometry) From {line})
                                    Else
                                        Dim listObject As List(Of Geometries.Geometry) = result.Item(nameObject)
                                        listObject.Add(line)
                                        result.Item(nameObject) = listObject
                                    End If
                                End If
                            End If
                        End If
                    Else
                        Dim insertPoint As Point3d = New Point3d()
                        If TypeOf selectEntity Is MLeader Then
                            Dim acLeader As MLeader = selectEntity
                            insertPoint = acLeader.GetFirstVertex(0)
                        ElseIf TypeOf selectEntity Is DBText Then
                            Dim acText As DBText = selectEntity
                            insertPoint = acText.Position
                        ElseIf TypeOf selectEntity Is Circle Then
                            Dim acCircle As Circle = selectEntity
                            insertPoint = acCircle.Center
                        ElseIf TypeOf selectEntity Is BlockReference Then
                            Dim acBlock As BlockReference = selectEntity
                            insertPoint = acBlock.Position
                        End If
                        Dim point As Geometries.Point = New Geometries.Point(insertPoint.X, insertPoint.Y, insertPoint.Z)
                        point.UserData = dataStructuresObject
                        If result.ContainsKey(nameObject) = False Then
                            result.Add(nameObject, New List(Of Geometries.Geometry) From {point})
                        Else
                            Dim listObject As List(Of Geometries.Geometry) = result.Item(nameObject)
                            listObject.Add(point)
                            result.Item(nameObject) = listObject
                        End If
                    End If
                End If
            Next
            acTrans.Commit()
        End Using
        Return result
    End Function
    'функция фильтрует все объекты с чертежа и заносит их в словарь key=Desk, value=list(of Geometry)
    Public Shared Function selectAllCadastralObjectByDesk(ByRef Db As Database) As Dictionary(Of String, List(Of Geometries.Geometry))
        Dim result As Dictionary(Of String, List(Of Geometries.Geometry)) = New Dictionary(Of String, List(Of Geometries.Geometry))
        If IsNothing(Db) = True Then Return result
        Dim acadTopoNet As FuncNetTopologySuite = New FuncNetTopologySuite
        Using acTrans As Transaction = Db.TransactionManager.StartTransaction()
            Dim acBlkTbl As BlockTable = acTrans.GetObject(Db.BlockTableId, OpenMode.ForRead)
            Dim btr As BlockTableRecord = acTrans.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForRead)
            For Each id As ObjectId In btr
                Dim selectEntity As Autodesk.AutoCAD.DatabaseServices.Entity = acTrans.GetObject(id, OpenMode.ForRead, False) 'открываем объект на чтение
                Dim dataStructuresObject As StructureElement = Nothing
                Dim boolRecData As Boolean = FuncXRecords.getXRecords(selectEntity, dataStructuresObject)
                If boolRecData = True Then
                    Dim deskObject As StructureElement.nameObject = dataStructuresObject.Description
                    Dim typeGeometry As StructureElement.typeGeometryObject = dataStructuresObject.TypeGeometry
                    Dim objectGeometry As Geometries.Geometry = Nothing
                    If typeGeometry = StructureElement.typeGeometryObject.polygon Then
                        If TypeOf selectEntity Is Polyline Then
                            Dim polyline As Polyline = selectEntity
                            If polyline.Area > 0 Then
                                Dim polygon As NetTopologySuite.Geometries.Polygon = acadTopoNet.CreatePolygon(polyline)
                                If IsNothing(polygon) = False Then
                                    polygon.UserData = dataStructuresObject
                                    If result.ContainsKey(deskObject) = False Then
                                        result.Add(deskObject, New List(Of Geometries.Geometry) From {polygon})
                                    Else
                                        Dim listObject As List(Of Geometries.Geometry) = result.Item(deskObject)
                                        listObject.Add(polygon)
                                        result.Item(deskObject) = listObject
                                    End If
                                End If
                            End If
                        End If
                    ElseIf typeGeometry = StructureElement.typeGeometryObject.polyline Then
                        If TypeOf selectEntity Is Polyline Then
                            Dim polyline As Polyline = selectEntity
                            If polyline.Length > 0 Then
                                Dim line As NetTopologySuite.Geometries.LineString = acadTopoNet.CreateLineString(polyline)
                                If IsNothing(line) = False Then
                                    line.UserData = dataStructuresObject
                                    If result.ContainsKey(deskObject) = False Then
                                        result.Add(deskObject, New List(Of Geometries.Geometry) From {line})
                                    Else
                                        Dim listObject As List(Of Geometries.Geometry) = result.Item(deskObject)
                                        listObject.Add(line)
                                        result.Item(deskObject) = listObject
                                    End If
                                End If
                            End If
                        End If
                    Else
                        Dim insertPoint As Point3d = New Point3d()
                        If TypeOf selectEntity Is MLeader Then
                            Dim acLeader As MLeader = selectEntity
                            insertPoint = acLeader.GetFirstVertex(0)
                        ElseIf TypeOf selectEntity Is DBText Then
                            Dim acText As DBText = selectEntity
                            insertPoint = acText.Position
                        ElseIf TypeOf selectEntity Is Circle Then
                            Dim acCircle As Circle = selectEntity
                            insertPoint = acCircle.Center
                        ElseIf TypeOf selectEntity Is BlockReference Then
                            Dim acBlock As BlockReference = selectEntity
                            insertPoint = acBlock.Position
                        End If
                        Dim point As Geometries.Point = New Geometries.Point(insertPoint.X, insertPoint.Y, insertPoint.Z)
                        point.UserData = dataStructuresObject
                        If result.ContainsKey(deskObject) = False Then
                            result.Add(deskObject, New List(Of Geometries.Geometry) From {point})
                        Else
                            Dim listObject As List(Of Geometries.Geometry) = result.Item(deskObject)
                            listObject.Add(point)
                            result.Item(deskObject) = listObject
                        End If
                    End If
                End If
            Next
            acTrans.Commit()
        End Using
        Return result
    End Function
    Public Shared Function selectPolygonObject(ByRef Db As Database) As Dictionary(Of String, List(Of Geometries.Geometry))
        Dim result As Dictionary(Of String, List(Of Geometries.Geometry)) = New Dictionary(Of String, List(Of Geometries.Geometry))
        If IsNothing(Db) = True Then Return result
        Dim acadTopoNet As FuncNetTopologySuite = New FuncNetTopologySuite
        Using acTrans As Transaction = Db.TransactionManager.StartTransaction()
            Dim acBlkTbl As BlockTable = acTrans.GetObject(Db.BlockTableId, OpenMode.ForRead)
            Dim btr As BlockTableRecord = acTrans.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForRead)
            For Each id As ObjectId In btr
                Dim selectEntity As Autodesk.AutoCAD.DatabaseServices.Entity = acTrans.GetObject(id, OpenMode.ForRead, False) 'открываем объект на чтение
                Dim dataStructuresObject As StructureElement = Nothing
                Dim boolRecData As Boolean = FuncXRecords.getXRecords(selectEntity, dataStructuresObject)
                If boolRecData = True Then
                    Dim deskObject As String = dataStructuresObject.Description
                    Dim dictionaryPs As Dictionary(Of String, Object) = FuncPropertySet.FuncReadDataToDictionary(selectEntity, dataStructuresObject.TablePS)
                    If dictionaryPs.ContainsKey("LABEL") = True Then
                        deskObject = dictionaryPs.Item("LABEL")
                    End If

                    Dim typeGeometry As StructureElement.typeGeometryObject = dataStructuresObject.TypeGeometry
                    Dim objectGeometry As Geometries.Geometry = Nothing
                    If typeGeometry = StructureElement.typeGeometryObject.polygon Then
                        If TypeOf selectEntity Is Polyline Then
                            Dim polyline As Polyline = selectEntity
                            If polyline.Area > 0 Then
                                Dim polygon As NetTopologySuite.Geometries.Polygon = acadTopoNet.CreatePolygon(polyline)
                                If IsNothing(polygon) = False Then
                                    polygon.UserData = dataStructuresObject
                                    If result.ContainsKey(deskObject) = False Then
                                        result.Add(deskObject, New List(Of Geometries.Geometry) From {polygon})
                                    Else
                                        Dim listObject As List(Of Geometries.Geometry) = result.Item(deskObject)
                                        listObject.Add(polygon)
                                        result.Item(deskObject) = listObject
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            Next
            acTrans.Commit()
        End Using
        Return result
    End Function
    '==========================================================================================================================================================
    'фильтрация объектов на основе таблицы PS
    Public Shared Function selectCadastralObject(ByRef Db As Database, Optional tablePS As String = "") As Dictionary(Of String, List(Of Geometries.Geometry))
        Dim result As Dictionary(Of String, List(Of Geometries.Geometry)) = New Dictionary(Of String, List(Of Geometries.Geometry))
        If IsNothing(Db) = True Then Return result
        Dim acadTopoNet As FuncNetTopologySuite = New FuncNetTopologySuite
        Using acTrans As Transaction = Db.TransactionManager.StartTransaction()
            Dim acBlkTbl As BlockTable = acTrans.GetObject(Db.BlockTableId, OpenMode.ForRead)
            Dim btr As BlockTableRecord = acTrans.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForRead)
            For Each id As ObjectId In btr
                If id.IsNull = False Then
                    Dim selectEntity As Autodesk.AutoCAD.DatabaseServices.Entity = acTrans.GetObject(id, OpenMode.ForRead, False) 'открываем объект на чтение
                    Dim dataStructuresObject As StructureElement = Nothing
                    Dim boolRecData As Boolean = FuncXRecords.getXRecords(selectEntity, dataStructuresObject)
                    If boolRecData = True Then
                        Dim tablePSData As String = dataStructuresObject.TablePS
                        Dim boolFindObject As Boolean = False
                        If tablePS.Trim.Length > 0 Then
                            If tablePS Like tablePSData Then
                                boolFindObject = True
                            End If
                        Else
                            boolFindObject = True
                        End If
                        If tablePSData Like "CADASTRAL_OSTROV" Then
                            boolFindObject = True
                        End If
                        If boolFindObject = True Then
                            If TypeOf selectEntity Is Polyline Then
                                Dim polyline As Polyline = selectEntity
                                If polyline.Area > 0 And dataStructuresObject.TypeGeometry = StructureElement.typeGeometryObject.polygon Then
                                    Dim polygon As NetTopologySuite.Geometries.Polygon = acadTopoNet.CreatePolygon(polyline)
                                    If IsNothing(polygon) = False Then
                                        polygon.UserData = dataStructuresObject
                                        If result.ContainsKey(tablePSData) = False Then
                                            result.Add(tablePSData, New List(Of Geometries.Geometry) From {polygon})
                                        Else
                                            Dim listObject As List(Of Geometries.Geometry) = result.Item(tablePSData)
                                            listObject.Add(polygon)
                                            result.Item(tablePSData) = listObject
                                        End If
                                    End If
                                ElseIf dataStructuresObject.TypeGeometry = StructureElement.typeGeometryObject.polyline Then
                                    If TypeOf selectEntity Is Polyline Then
                                        If polyline.Length > 0 Then
                                            Dim line As NetTopologySuite.Geometries.LineString = acadTopoNet.CreateLineString(polyline)
                                            If IsNothing(line) = False Then
                                                line.UserData = dataStructuresObject
                                                If result.ContainsKey(tablePSData) = False Then
                                                    result.Add(tablePSData, New List(Of Geometries.Geometry) From {line})
                                                Else
                                                    Dim listObject As List(Of Geometries.Geometry) = result.Item(tablePSData)
                                                    listObject.Add(line)
                                                    result.Item(tablePSData) = listObject
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            Next
            acTrans.Commit()
        End Using
        Return result
    End Function
    '==========================================================================================================================================================
    'быстрая фильтрация объектов по описанию
    Public Shared Function getCadastralObjectByDesk(ByRef db As Database, ByVal deskCadastralObject As String, ByVal typeGeometry As CadastralTools.StructureElement.typeGeometryObject) As Dictionary(Of String, Geometries.Geometry)
        ' словарь с участками
        Dim result As New Dictionary(Of String, Geometries.Geometry)
        If IsNothing(db) = True Then Return result
        If IsNothing(deskCadastralObject) = True Then Return result

        ' список островков
        Dim listOstrov As New List(Of Geometries.Polygon)

        If db Is Nothing Then Return result

        Dim classTopology As New FuncNetTopologySuite
        Dim filter As String = If(deskCadastralObject, "").Trim()

        Try
            Dim tr As Transaction = db.TransactionManager.StartTransaction()
            Using tr
                Dim btr As BlockTableRecord = TryCast(tr.GetObject(db.CurrentSpaceId, OpenMode.ForRead, False), BlockTableRecord)
                If btr Is Nothing Then Return result

                For Each id As ObjectId In btr
                    If id.IsNull OrElse id.IsErased Then Continue For

                    Dim acEnt As Entity = TryCast(tr.GetObject(id, OpenMode.ForRead), Entity)
                    If acEnt Is Nothing Then Continue For

                    ' читаем пользовательские свойства
                    Dim dataCadastralObject As StructureElement = Nothing
                    If Not FuncXRecords.getXRecords(acEnt, dataCadastralObject) Then Continue For
                    If dataCadastralObject Is Nothing Then Continue For

                    ' объект не площадной — пропускаем
                    If dataCadastralObject.TypeGeometry <> typeGeometry Then
                        Continue For
                    End If

                    Dim deskObject As String = If(dataCadastralObject.Description, "").Trim()

                    ' островки пропускаем
                    If deskObject Like "Внутренний островок*" Then
                        Continue For
                    End If

                    ' фильтр по типу
                    If filter.Length > 0 Then
                        If Not (deskObject Like filter) Then Continue For
                    End If

                    If typeGeometry = StructureElement.typeGeometryObject.polygon Then
                        Dim poly As Polyline = TryCast(acEnt, Polyline)
                        If poly Is Nothing Then Continue For
                        If poly.Area <= 0 Then Continue For
                        Dim polygon As NetTopologySuite.Geometries.Polygon = classTopology.CreatePolygon(poly)
                        If polygon Is Nothing Then Continue For
                        polygon.UserData = dataCadastralObject
                        result.Add(acEnt.Handle.ToString, polygon)
                    ElseIf typeGeometry = StructureElement.typeGeometryObject.polyline Then
                        Dim poly As Polyline = TryCast(acEnt, Polyline)
                        If poly Is Nothing Then Continue For
                        If poly.Length <= 0 Then Continue For
                        Dim lineString As NetTopologySuite.Geometries.LineString = classTopology.CreateLineString(poly)
                        If lineString Is Nothing Then Continue For
                        lineString.UserData = dataCadastralObject
                        result.Add(acEnt.Handle.ToString, lineString)
                    End If
                Next
            End Using
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("[getCadastralPolygon] " & ex.ToString())
        End Try
        Return result
    End Function

    'фильтрация объектов выбором (тип объекта, данные)
    Public Shared Function getCadastralObjectBySelectionSet(ByRef db As Database, ByVal selectionObject As SelectionSet) As Dictionary(Of String, List(Of Geometries.Geometry))
        ' словарь с участками
        Dim result As New Dictionary(Of String, List(Of Geometries.Geometry))
        If IsNothing(db) = True Then Return result
        If IsNothing(selectionObject) = True Then Return result
        Dim classTopology As New FuncNetTopologySuite
        If db Is Nothing Then Return result
        Try
            Dim tr As Transaction = db.TransactionManager.StartTransaction()
            Using tr
                Dim btr As BlockTableRecord = TryCast(tr.GetObject(db.CurrentSpaceId, OpenMode.ForRead, False), BlockTableRecord)
                If btr Is Nothing Then Return result
                For Each acSSObj As SelectedObject In selectionObject
                    If Not IsDBNull(acSSObj) Then
                        Dim acEnt As Entity = TryCast(tr.GetObject(acSSObj.ObjectId, OpenMode.ForRead), Entity)
                        If acEnt Is Nothing Then Continue For
                        ' читаем пользовательские свойства
                        Dim dataCadastralObject As StructureElement = Nothing
                        If Not FuncXRecords.getXRecords(acEnt, dataCadastralObject) Then Continue For
                        If dataCadastralObject Is Nothing Then Continue For
                        'описание объекта
                        Dim deskObject As String = If(dataCadastralObject.Description, "").Trim()
                        'заполняем словарь
                        If dataCadastralObject.TypeGeometry = StructureElement.typeGeometryObject.polygon Then
                            Dim poly As Polyline = TryCast(acEnt, Polyline)
                            If poly Is Nothing Then Continue For
                            If poly.Area <= 0 Then Continue For
                            dataCadastralObject.IdObject = acEnt.Handle.ToString()
                            Dim polygon As NetTopologySuite.Geometries.Polygon = classTopology.CreatePolygon(poly)
                            If polygon Is Nothing Then Continue For
                            polygon.UserData = dataCadastralObject
                            If result.ContainsKey(deskObject) = True Then
                                Dim listObject As List(Of Geometries.Geometry) = result.Item(deskObject)
                                listObject.Add(polygon)
                                result.Item(deskObject) = listObject
                            Else
                                result.Add(deskObject, New List(Of Geometries.Geometry) From {polygon})
                            End If
                        ElseIf dataCadastralObject.TypeGeometry = StructureElement.typeGeometryObject.polyline Then
                            Dim poly As Polyline = TryCast(acEnt, Polyline)
                            If poly Is Nothing Then Continue For
                            If poly.Length <= 0 Then Continue For
                            dataCadastralObject.IdObject = acEnt.Handle.ToString()
                            Dim lineString As NetTopologySuite.Geometries.LineString = classTopology.CreateLineString(poly)
                            If lineString Is Nothing Then Continue For
                            lineString.UserData = dataCadastralObject
                            If result.ContainsKey(deskObject) = True Then
                                Dim listObject As List(Of Geometries.Geometry) = result.Item(deskObject)
                                listObject.Add(lineString)
                                result.Item(deskObject) = listObject
                            Else
                                result.Add(deskObject, New List(Of Geometries.Geometry) From {lineString})
                            End If
                        End If
                    End If
                Next
            End Using
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("[getCadastralPolygon] " & ex.ToString())
        End Try
        Return result
    End Function
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'площадные объекты
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'фильтрация площадных объектов (новый вариант) с учетом внутренних островков
    Public Shared Function getCadastralPolygon(ByRef Db As Database, Optional deskCadastralObject As String = "") As Dictionary(Of String, List(Of Geometries.Geometry))
        ' словарь с участками
        Dim result As New Dictionary(Of String, List(Of Geometries.Geometry))
        ' список островков
        Dim listOstrov As New List(Of Geometries.Polygon)

        If Db Is Nothing Then Return result

        Dim classTopology As New FuncNetTopologySuite
        Dim filter As String = If(deskCadastralObject, "").Trim()

        Try
            Dim tr As Transaction = Db.TransactionManager.StartTransaction()
            Using tr
                Dim btr As BlockTableRecord = TryCast(tr.GetObject(Db.CurrentSpaceId, OpenMode.ForRead, False), BlockTableRecord)
                If btr Is Nothing Then Return result

                For Each id As ObjectId In btr
                    If id.IsNull OrElse id.IsErased Then Continue For

                    Dim acEnt As Entity = TryCast(tr.GetObject(id, OpenMode.ForRead), Entity)
                    If acEnt Is Nothing Then Continue For

                    ' читаем пользовательские свойства
                    Dim dataCadastralObject As StructureElement = Nothing
                    If Not FuncXRecords.getXRecords(acEnt, dataCadastralObject) Then Continue For
                    If dataCadastralObject Is Nothing Then Continue For

                    ' объект не площадной — пропускаем
                    If dataCadastralObject.TypeGeometry <> CadastralTools.StructureElement.typeGeometryObject.polygon Then Continue For

                    Dim deskObject As String = If(dataCadastralObject.Description, "").Trim()

                    ' островки обрабатываем отдельно
                    If deskObject Like "Внутренний островок*" Then
                        Dim polyOstrov As Polyline = TryCast(acEnt, Polyline)
                        If polyOstrov IsNot Nothing AndAlso polyOstrov.NumberOfVertices > 2 Then
                            Dim polygonOstrov As NetTopologySuite.Geometries.Polygon = classTopology.CreatePolygon(polyOstrov)
                            If polygonOstrov Is Nothing Then Continue For
                            polygonOstrov.UserData = dataCadastralObject
                            listOstrov.Add(polygonOstrov)
                        End If
                        Continue For
                    End If

                    ' фильтр по типу
                    If filter.Length > 0 Then
                        If Not (deskObject Like filter) Then Continue For
                    End If

                    Dim poly As Polyline = TryCast(acEnt, Polyline)
                    If poly Is Nothing Then Continue For
                    If poly.Area <= 0 Then Continue For

                    Dim polygon As NetTopologySuite.Geometries.Polygon = classTopology.CreatePolygon(poly)
                    If polygon Is Nothing Then Continue For
                    polygon.UserData = dataCadastralObject

                    Dim list As List(Of Geometries.Geometry) = Nothing
                    If Not result.TryGetValue(deskObject, list) Then
                        list = New List(Of Geometries.Geometry)
                        result.Add(deskObject, list)
                    End If
                    list.Add(polygon)
                Next

                If result.Count = 0 Then Return result

                Dim classNetTopo As New CadastralTools.FuncNetTopologySuite

                '--------------------------------------------------------------------------------
                ' 1) Вложенные полигоны одного типа → дырки
                '--------------------------------------------------------------------------------
                For Each kvp As KeyValuePair(Of String, List(Of Geometries.Geometry)) In result
                    Dim listSource As List(Of Geometries.Geometry) = kvp.Value
                    If listSource Is Nothing OrElse listSource.Count < 2 Then Continue For

                    For j As Integer = 0 To listSource.Count - 1
                        Dim sourcePolygon As NetTopologySuite.Geometries.Polygon = TryCast(listSource.Item(j), NetTopologySuite.Geometries.Polygon)
                        If sourcePolygon Is Nothing Then Continue For

                        Dim dataSourcePolygon As StructureElement = TryCast(sourcePolygon.UserData, StructureElement)
                        If dataSourcePolygon Is Nothing Then Continue For

                        Dim areaSourcePolygon As Double = sourcePolygon.Area
                        If areaSourcePolygon <= 0 Then Continue For

                        Dim sourceChanged As Boolean = False

                        For k As Integer = 0 To listSource.Count - 1
                            If k = j Then Continue For   ' не сравниваем сам с собой

                            Dim destPolygon As NetTopologySuite.Geometries.Polygon = TryCast(listSource.Item(k), NetTopologySuite.Geometries.Polygon)
                            If destPolygon Is Nothing Then Continue For

                            Dim dataDestPolygon As StructureElement = TryCast(destPolygon.UserData, StructureElement)
                            If dataDestPolygon Is Nothing Then Continue For

                            ' тип объектов должен совпадать
                            If Not String.Equals(dataDestPolygon.NameTypeObject, dataSourcePolygon.NameTypeObject, StringComparison.Ordinal) Then Continue For

                            Dim areaDestPolygon As Double = destPolygon.Area
                            If areaDestPolygon <= 0 OrElse areaDestPolygon >= areaSourcePolygon Then Continue For

                            If classNetTopo.IsPolygonInside(sourcePolygon, destPolygon) Then
                                Dim updated As NetTopologySuite.Geometries.Geometry = classNetTopo.AddPolygonAsHole(sourcePolygon, destPolygon, dataDestPolygon)
                                If updated IsNot Nothing Then
                                    sourcePolygon = TryCast(updated, NetTopologySuite.Geometries.Polygon)
                                    If sourcePolygon IsNot Nothing Then
                                        sourceChanged = True
                                    End If
                                End If
                            End If
                        Next k

                        If sourceChanged Then
                            listSource.Item(j) = sourcePolygon
                        End If
                    Next j
                Next

                '--------------------------------------------------------------------------------
                ' 2) Островки → дырки в родительских полигонах
                '--------------------------------------------------------------------------------
                If listOstrov.Count = 0 Then Return result

                For Each kvp As KeyValuePair(Of String, List(Of Geometries.Geometry)) In result
                    Dim listSource As List(Of Geometries.Geometry) = kvp.Value
                    If listSource Is Nothing OrElse listSource.Count = 0 Then Continue For

                    For j As Integer = 0 To listSource.Count - 1
                        Dim sourcePolygon As NetTopologySuite.Geometries.Polygon = TryCast(listSource.Item(j), NetTopologySuite.Geometries.Polygon)
                        If sourcePolygon Is Nothing Then Continue For

                        Dim userPolygon As StructureElement = TryCast(sourcePolygon.UserData, StructureElement)
                        If userPolygon Is Nothing Then Continue For

                        Dim areaSourcePolygon As Double = sourcePolygon.Area
                        If areaSourcePolygon <= 0 Then Continue For

                        Dim sourceChanged As Boolean = False

                        For k As Integer = 0 To listOstrov.Count - 1
                            Dim destPolygon As NetTopologySuite.Geometries.Polygon = listOstrov.Item(k)
                            If destPolygon Is Nothing Then Continue For

                            Dim userRing As StructureElement = TryCast(destPolygon.UserData, StructureElement)
                            If userRing Is Nothing Then Continue For

                            Dim parentType As String = CadastralTools.JsonValidator.GetValueFromJson(userRing.KeyParameter, "ParentNameType")
                            If String.IsNullOrEmpty(parentType) Then Continue For

                            ' сравнение без учёта регистра, точное
                            If Not String.Equals(parentType.Trim(), userPolygon.NameTypeObject, StringComparison.OrdinalIgnoreCase) Then Continue For

                            Dim areaDestPolygon As Double = destPolygon.Area
                            If areaDestPolygon <= 0 OrElse areaDestPolygon >= areaSourcePolygon Then Continue For

                            If classNetTopo.IsPolygonInside(sourcePolygon, destPolygon) Then
                                Dim updated As NetTopologySuite.Geometries.Geometry = classNetTopo.AddPolygonAsHole(sourcePolygon, destPolygon, userRing)
                                If updated IsNot Nothing Then
                                    sourcePolygon = TryCast(updated, NetTopologySuite.Geometries.Polygon)
                                    If sourcePolygon IsNot Nothing Then
                                        sourceChanged = True
                                    End If
                                End If
                            End If
                        Next k

                        If sourceChanged Then
                            listSource.Item(j) = sourcePolygon
                        End If
                    Next j
                Next
            End Using
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("[getCadastralPolygon] " & ex.ToString())
        End Try
        Return result
    End Function

    ''' <summary>
    ''' Запрашивает у пользователя замкнутую полилинию (из чертежа или внешней ссылки)
    ''' и возвращает соответствующий внешний полигон для обрезки.
    ''' </summary>
    ''' <param name="ed">Редактор документа (Editor).</param>
    ''' <param name="cancelled">True, если пользователь прервал выбор (Esc/Enter без выбора).</param>
    ''' <returns>Внешний полигон или Nothing, если его не удалось построить.</returns>
    Public Shared Function SelectOuterPolygon(ByVal ed As Editor, ByRef cancelled As Boolean) As NetTopologySuite.Geometries.Polygon
        Dim outerPolygon As NetTopologySuite.Geometries.Polygon = Nothing
        cancelled = False
        Dim acadTopologySuite As FuncNetTopologySuite = New FuncNetTopologySuite
        ' Выбираем замкнутую полилинию из чертежа или внешней ссылки,
        ' по которой будет производиться обрезка
        Dim selectOuterBoundary As PromptNestedEntityResult = ed.GetNestedEntity(vbLf & "Выберите внешний контур: ")

        If selectOuterBoundary.Status <> PromptStatus.OK Then
            cancelled = True
            Return Nothing
        End If

        Dim ids As New List(Of ObjectId)(selectOuterBoundary.GetContainers())
        ids.Reverse()
        ids.Add(selectOuterBoundary.ObjectId)

        For Each id As ObjectId In ids
            Dim idStr As String = id.ObjectClass.Name
            If idStr Like "AcDbPolyline" Then
                Dim putchSelectBoundares = id.Database.Filename
                Dim polyOuterBoundary As New Polyline()

                Using startPoly As Autodesk.AutoCAD.DatabaseServices.Polyline =
                    TryCast(id.Open(OpenMode.ForRead), Autodesk.AutoCAD.DatabaseServices.Polyline)

                    Dim dataOuterBoundary As StructureElement = Nothing
                    Dim boolReadData As Boolean = FuncXRecords.getXRecords(
                    startPoly,
                    dataOuterBoundary,
                    StructureElement.tableXRecords.PROJECT_STRUCTURES,
                    startPoly.Database)

                    If dataOuterBoundary IsNot Nothing Then
                        Dim deskObjectOuterObject As String = dataOuterBoundary.Description
                        Dim dictSelectObject As Dictionary(Of String, List(Of Geometry)) = getCadastralPolygon(startPoly.Database, deskObjectOuterObject)

                        If dictSelectObject.Count > 0 Then
                            Dim conditionatOuterBound As String =
                            CadastralTools.JsonValidator.GetValueFromJson(
                                dataOuterBoundary.KeyParameter, "ConditionalNumber")

                            If conditionatOuterBound IsNot Nothing AndAlso conditionatOuterBound.Trim.Length > 0 Then
                                Dim listCounter As List(Of Geometry) =
                                dictSelectObject.Item(deskObjectOuterObject)
                                outerPolygon = CadastralTools.CadastralPolygon.getCounterByNumber(
                                conditionatOuterBound, listCounter)
                            End If
                        End If
                    End If

                    If outerPolygon Is Nothing Then
                        outerPolygon = acadTopologySuite.CreatePolygon(startPoly)
                    End If
                End Using
            End If
        Next

        Return outerPolygon
    End Function

    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'линейные объекты
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'фильтрация линейных объектов (новый вариант)
    Public Shared Function getCadastralPolyline(ByRef Db As Database, Optional deskCadastralObject As String = "") As Dictionary(Of String, List(Of Geometries.Geometry))
        ' словарь с участками
        Dim result As New Dictionary(Of String, List(Of Geometries.Geometry))

        If Db Is Nothing Then Return result

        Dim classTopology As New FuncNetTopologySuite
        Dim filter As String = If(deskCadastralObject, "").Trim()

        Try
            Dim tr As Transaction = Db.TransactionManager.StartTransaction()
            Using tr
                Dim btr As BlockTableRecord = TryCast(tr.GetObject(Db.CurrentSpaceId, OpenMode.ForRead, False), BlockTableRecord)
                If btr Is Nothing Then Return result

                For Each id As ObjectId In btr
                    If id.IsNull OrElse id.IsErased Then Continue For

                    Dim acEnt As Entity = TryCast(tr.GetObject(id, OpenMode.ForRead), Entity)
                    If acEnt Is Nothing Then Continue For

                    ' читаем пользовательские свойства
                    Dim dataCadastralObject As StructureElement = Nothing
                    If Not FuncXRecords.getXRecords(acEnt, dataCadastralObject) Then Continue For
                    If dataCadastralObject Is Nothing Then Continue For

                    ' объект не линейный — пропускаем
                    If dataCadastralObject.TypeGeometry <> CadastralTools.StructureElement.typeGeometryObject.polyline Then Continue For

                    Dim deskObject As String = If(dataCadastralObject.Description, "").Trim()

                    ' фильтр по типу
                    If filter.Length > 0 Then
                        If Not (deskObject Like filter) Then Continue For
                    End If

                    Dim poly As Polyline = TryCast(acEnt, Polyline)
                    If poly Is Nothing Then Continue For
                    If poly.Length <= 0 Then Continue For

                    Dim lineString As NetTopologySuite.Geometries.LineString = classTopology.CreateLineString(poly)
                    If lineString Is Nothing Then Continue For
                    lineString.UserData = dataCadastralObject

                    Dim list As List(Of Geometries.Geometry) = Nothing
                    If Not result.TryGetValue(deskObject, list) Then
                        list = New List(Of Geometries.Geometry)
                        result.Add(deskObject, list)
                    End If
                    list.Add(lineString)
                Next
            End Using
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("[getCadastralPolyline] " & ex.ToString())
        End Try
        Return result
    End Function

    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'точечные объекты
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'функция возвращает блоки из чертежа по имени и видимости слоя
    Public Shared Function GetAllBlockName() As List(Of String)
        Dim result As New List(Of String)

        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return result

        Dim ed As Editor = doc.Editor
        Dim db As Database = doc.Database

        ' Фильтр по типу объекта и имени блока (имя слоя в фильтр не заложить — проверяем вручную)
        Dim filter As New SelectionFilter(New TypedValue() {
            New TypedValue(CInt(DxfCode.Start), "INSERT")
        })

        Dim selRes As PromptSelectionResult = ed.SelectAll(filter)
        If selRes.Status <> PromptStatus.OK Then Return result

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            For Each id As ObjectId In selRes.Value.GetObjectIds()
                Dim br As BlockReference = TryCast(tr.GetObject(id, OpenMode.ForRead), BlockReference)
                If br Is Nothing Then Continue For
                result.Add(br.Name)
            Next

            tr.Commit()
        End Using

        Return result
    End Function


    'функция возвращает блоки из чертежа по имени и видимости слоя
    Public Shared Function GetBlockReferencesOnVisibleLayers(ByVal blockName As String) As List(Of BlockReference)
        Dim result As New List(Of BlockReference)()

        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return result

        Dim ed As Editor = doc.Editor
        Dim db As Database = doc.Database

        ' Фильтр по типу объекта и имени блока (имя слоя в фильтр не заложить — проверяем вручную)
        Dim filter As New SelectionFilter(New TypedValue() {
            New TypedValue(CInt(DxfCode.Start), "INSERT"),
            New TypedValue(CInt(DxfCode.BlockName), blockName)
        })

        Dim selRes As PromptSelectionResult = ed.SelectAll(filter)
        If selRes.Status <> PromptStatus.OK Then Return result

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            ' Кэш состояний слоёв, чтобы не открывать один и тот же слой многократно
            Dim layerVisible As New Dictionary(Of ObjectId, Boolean)()

            For Each id As ObjectId In selRes.Value.GetObjectIds()
                Dim br As BlockReference = TryCast(tr.GetObject(id, OpenMode.ForRead), BlockReference)
                If br Is Nothing Then Continue For

                Dim layerId As ObjectId = br.LayerId
                Dim isVisible As Boolean

                If Not layerVisible.TryGetValue(layerId, isVisible) Then
                    Dim ltr As LayerTableRecord =
                        TryCast(tr.GetObject(layerId, OpenMode.ForRead), LayerTableRecord)
                    isVisible = (ltr IsNot Nothing) AndAlso (Not ltr.IsOff) AndAlso (Not ltr.IsFrozen)
                    layerVisible(layerId) = isVisible
                End If

                If isVisible Then
                    result.Add(br)
                End If
            Next

            tr.Commit()
        End Using

        Return result
    End Function
    'функция возвращает блоки из чертежа по имени и видимости слоя
    Public Shared Function GetMLeaderOnVisibleLayers() As Dictionary(Of String, StructureElement)
        Dim result As New Dictionary(Of String, StructureElement)

        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return result

        Dim ed As Editor = doc.Editor
        Dim db As Database = doc.Database

        ' Фильтр по типу объекта — MLeader
        Dim filter As New SelectionFilter(New TypedValue() {
        New TypedValue(CInt(DxfCode.Start), "MULTILEADER")
    })

        Dim selRes As PromptSelectionResult = ed.SelectAll(filter)
        If selRes.Status <> PromptStatus.OK Then Return result

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            ' Кэш состояний слоёв, чтобы не открывать один и тот же слой многократно
            Dim layerVisible As New Dictionary(Of ObjectId, Boolean)()

            For Each id As ObjectId In selRes.Value.GetObjectIds()
                Dim ml As MLeader = TryCast(tr.GetObject(id, OpenMode.ForRead), MLeader)
                If ml Is Nothing Then Continue For

                Dim layerId As ObjectId = ml.LayerId
                Dim isVisible As Boolean

                If Not layerVisible.TryGetValue(layerId, isVisible) Then
                    Dim ltr As LayerTableRecord =
                    TryCast(tr.GetObject(layerId, OpenMode.ForRead), LayerTableRecord)
                    isVisible = (ltr IsNot Nothing) AndAlso (Not ltr.IsOff) AndAlso (Not ltr.IsFrozen)
                    layerVisible(layerId) = isVisible
                End If

                If isVisible Then
                    Dim dataStructures As StructureElement = Nothing
                    Dim boolFindData As Boolean = FuncXRecords.getXRecords(ml, dataStructures)
                    If IsNothing(dataStructures) = False Then
                        result.Add(ml.Handle.ToString, dataStructures)
                    End If
                End If
            Next

            tr.Commit()
        End Using

        Return result
    End Function
    '===================================================================================================================
    'работа с точками фильтрация точек чертежа
    Public Shared Function getPointByListBlockReference(ByRef db As Database, Optional ByVal blockName As String = "") As Dictionary(Of String, NetTopologySuite.Geometries.Point)
        Dim result As New Dictionary(Of String, NetTopologySuite.Geometries.Point)
        Dim doc As Document = Application.DocumentManager.GetDocument(db)
        If doc Is Nothing Then Return result
        Dim ed As Editor = doc.Editor
        ' Фильтр по типу объекта и имени блока (имя слоя в фильтр не заложить — проверяем вручную)
        Dim filter As SelectionFilter = Nothing
        If blockName.Trim.Length > 0 Then
            filter = New SelectionFilter(New TypedValue() {
                        New TypedValue(CInt(DxfCode.Start), "INSERT"),
                        New TypedValue(CInt(DxfCode.BlockName), blockName)
                    })
        Else
            filter = New SelectionFilter(New TypedValue() {
                        New TypedValue(CInt(DxfCode.Start), "INSERT")
                    })
        End If

        Dim selRes As PromptSelectionResult = ed.SelectAll(filter)
        If selRes.Status <> PromptStatus.OK Then Return result
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            ' Кэш состояний слоёв, чтобы не открывать один и тот же слой многократно
            Dim layerVisible As New Dictionary(Of ObjectId, Boolean)()

            For Each id As ObjectId In selRes.Value.GetObjectIds()
                Dim br As BlockReference = TryCast(tr.GetObject(id, OpenMode.ForRead), BlockReference)
                If br Is Nothing Then Continue For

                Dim layerId As ObjectId = br.LayerId
                Dim isVisible As Boolean

                If Not layerVisible.TryGetValue(layerId, isVisible) Then
                    Dim ltr As LayerTableRecord =
                        TryCast(tr.GetObject(layerId, OpenMode.ForRead), LayerTableRecord)
                    isVisible = (ltr IsNot Nothing) AndAlso (Not ltr.IsOff) AndAlso (Not ltr.IsFrozen)
                    layerVisible(layerId) = isVisible
                End If

                If isVisible Then
                    Dim dataPoint As StructureElement = Nothing
                    Dim boolReadData As Boolean = FuncXRecords.getXRecords(br, dataPoint)
                    If IsNothing(dataPoint) = False Then
                        Dim userPoint As NetTopologySuite.Geometries.Point = New Geometries.Point(br.Position.X, br.Position.Y)
                        Dim dictAttrib As Dictionary(Of String, String) = AttributeCadastralBlock.readArrtibutes(db, br)
                        dictAttrib.Add("IDRNG", dataPoint.IdStructure)
                        dictAttrib.Add("IdObject", br.Handle.ToString)
                        userPoint.UserData = dictAttrib
                        result.Add(br.Handle.ToString, userPoint)
                    End If
                End If
            Next
            tr.Commit()
        End Using
        Return result
    End Function

    '===================================================================================================================
    'работа с точками фильтрация точек чертежа
    Public Shared Function getBlockReferenceByName(ByRef db As Database, ByVal blockName As String) As Dictionary(Of String, NetTopologySuite.Geometries.Point)
        Dim result As New Dictionary(Of String, NetTopologySuite.Geometries.Point)
        Dim doc As Document = Application.DocumentManager.GetDocument(db)
        If doc Is Nothing Then Return result
        Dim ed As Editor = doc.Editor
        ' Фильтр по типу объекта и имени блока (имя слоя в фильтр не заложить — проверяем вручную)
        Dim filter As SelectionFilter = Nothing
        If blockName.Trim.Length > 0 Then
            filter = New SelectionFilter(New TypedValue() {
                        New TypedValue(CInt(DxfCode.Start), "INSERT"),
                        New TypedValue(CInt(DxfCode.BlockName), blockName)
                    })
        Else
            filter = New SelectionFilter(New TypedValue() {
                        New TypedValue(CInt(DxfCode.Start), "INSERT")
                    })
        End If

        Dim selRes As PromptSelectionResult = ed.SelectAll(filter)
        If selRes.Status <> PromptStatus.OK Then Return result
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            ' Кэш состояний слоёв, чтобы не открывать один и тот же слой многократно
            Dim layerVisible As New Dictionary(Of ObjectId, Boolean)()

            For Each id As ObjectId In selRes.Value.GetObjectIds()
                Dim br As BlockReference = TryCast(tr.GetObject(id, OpenMode.ForRead), BlockReference)
                If br Is Nothing Then Continue For

                Dim layerId As ObjectId = br.LayerId
                Dim isVisible As Boolean

                If Not layerVisible.TryGetValue(layerId, isVisible) Then
                    Dim ltr As LayerTableRecord =
                        TryCast(tr.GetObject(layerId, OpenMode.ForRead), LayerTableRecord)
                    isVisible = (ltr IsNot Nothing) AndAlso (Not ltr.IsOff) AndAlso (Not ltr.IsFrozen)
                    layerVisible(layerId) = isVisible
                End If

                If isVisible Then
                    Dim dataPoint As StructureElement = Nothing
                    Dim boolReadData As Boolean = FuncXRecords.getXRecords(br, dataPoint)
                    If IsNothing(dataPoint) = False Then
                        Dim userPoint As NetTopologySuite.Geometries.Point = New Geometries.Point(br.Position.X, br.Position.Y)
                        Dim dictAttrib As Dictionary(Of String, String) = AttributeCadastralBlock.readArrtibutes(db, br)
                        dictAttrib.Add("IDRNG", dataPoint.IdStructure)
                        userPoint.UserData = dictAttrib
                        result.Add(br.Handle.ToString, userPoint)
                    End If
                End If
            Next
            tr.Commit()
        End Using
        Return result
    End Function

    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'выноски
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'функция возвращает блоки из чертежа по имени и видимости слоя
    Public Shared Function GetMLeaderDwg(ByRef db As Database) As Dictionary(Of String, StructureElement)
        Dim result As New Dictionary(Of String, StructureElement)()
        Dim leaderClass = RXObject.GetClass(GetType(MLeader))
        ' Фильтр по типу объекта и имени блока (имя слоя в фильтр не заложить — проверяем вручную)
        Using acTrans As Transaction = db.TransactionManager.StartTransaction()
            Dim acBlkTbl As BlockTable = acTrans.GetObject(db.BlockTableId, OpenMode.ForRead)
            Dim btr As BlockTableRecord = acTrans.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForRead)
            For Each id As ObjectId In btr
                If Not id.ObjectClass.IsDerivedFrom(leaderClass) Then Continue For
                Dim ent = DirectCast(acTrans.GetObject(id, OpenMode.ForRead), MLeader)
                Dim dataStructures As StructureElement = Nothing
                If FuncXRecords.getXRecords(ent, dataStructures) AndAlso dataStructures IsNot Nothing Then
                    result(ent.Handle.ToString()) = dataStructures
                End If
            Next
        End Using
        Return result
    End Function
End Class
