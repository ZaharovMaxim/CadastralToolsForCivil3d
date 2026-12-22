Imports System.IO
Imports AecPS = Autodesk.AEC.PropertyData.DatabaseServices
Imports System.Text.RegularExpressions
Imports Autodesk.Aec.ApplicationServices.Utility
Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports CadastralTools
Imports NetTopologySuite.Geometries
Imports NetTopologySuite.LinearReferencing
Imports CadastralTools.StructureElement
Imports Microsoft.Office.Interop.Excel
Imports Application = Autodesk.AutoCAD.ApplicationServices.Application

Public Class CreateCadastralObject
    'создать проектируемый участок (новая версия)
    <CommandMethod("ManualCreateCadastralObject")>
    Public Sub ManualCreateCadastralObject()
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        'создаем класс с новой формой
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument ' открываем базу данных чертежа
        Dim ed As Editor = acDoc.Editor
        Dim db As Database = acDoc.Database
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
        '1.\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        'вызываем диалоговое окно с первоначальными настройками
        Dim generalDidectory As String = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
        Dim formCreateParcels As CadastralTools.FormCreateCadastralObject = New CadastralTools.FormCreateCadastralObject(generalDidectory)
        formCreateParcels.ShowDialog()
        If formCreateParcels.boolShow = False Then
            Exit Sub
        End If
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        'читаем префикс участка
        Dim numberParcel As Integer = formCreateParcels.numberParcel
        Dim numberCounter As Integer = formCreateParcels.numberCounter
        Dim fileTemlateXML1 As String = formCreateParcels.fileTemlateXML
        Dim fileTemplateDWG As String = fileTemlateXML1.Replace(".xml", ".dwg")
        Dim formValues As Dictionary(Of String, String) = formCreateParcels.resultDictionary
        Dim arrayPropertyObject As String(,) = formCreateParcels.arrayPropertiesZn
        Dim nameObject As CadastralTools.StructureElement.nameObject = formCreateParcels.nameTypeObject
        Dim typeGeometryObject As StructureElement.typeGeometryObject = formCreateParcels.typeGeometry
        Dim deskObject As String = formCreateParcels.nameObject
        Dim deskLeader As String = formCreateParcels.deskLeader
        Dim globalMaskLeader As String = formCreateParcels.maskTextLeader
        Dim nameTableObject As String = formCreateParcels.nameTableZn
        Dim PS As String = formCreateParcels.PS
        Dim IDLabelPSTable As ObjectId = Nothing
        Dim globalID As String = formCreateParcels.globalId
        Dim boolCreateMleader As Boolean = formCreateParcels.boolCreateMleader
        Dim styleLeaderObject As CadastralLeaderStyle = New CadastralLeaderStyle()
        If formValues.Count > 0 Then
            If arrayPropertyObject.Length > 0 Then
                '=========================================================================================================================
                'назначаем стиль объекту
                Dim styleObject As CadastralPolylineStyle = New CadastralPolylineStyle()
                styleObject.DBDrawing = db
                styleObject.TemplateXML = fileTemlateXML1
                styleObject.TemplateDWG = fileTemplateDWG
                styleObject.createLineStyle(arrayPropertyObject)
                '=========================================================================================================================
                'PS
                Dim cadastralNetSuit As CadastralTools.FuncNetTopologySuite = New CadastralTools.FuncNetTopologySuite
                Dim localClassTopology As FuncNetTopologySuite = New FuncNetTopologySuite()
                Dim classDrawObject As CreateDWGObject = New CreateDWGObject(db)
                '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                'выбираем объекты
                Dim tr As Transaction = db.TransactionManager.StartTransaction()
                Using tr
                    Try
                        If typeGeometryObject = StructureElement.typeGeometryObject.polygon Or typeGeometryObject = StructureElement.typeGeometryObject.polyline Then
                            Dim acSSPrompt As PromptSelectionResult = ed.GetSelection() 'выбираем контура
                            Dim acSSet1 As SelectionSet = Nothing
                            If acSSPrompt.Status = Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then
                                acSSet1 = acSSPrompt.Value
                            Else
                                tr.Abort()
                                Exit Sub
                            End If
                            Dim IDPSTable As ObjectId = ManualTableId(PS, fileTemlateXML1)
                            If boolCreateMleader Then
                                'назначаем стиль выноске
                                styleLeaderObject.TemplateXML = fileTemlateXML1
                                styleLeaderObject.TemplateDWG = fileTemplateDWG
                                styleLeaderObject.DBDrawing = db
                                styleLeaderObject.Label = formCreateParcels.labelMLeader
                                Dim nameStyleLeader As String = formCreateParcels.nameStyleLeader
                                'PS
                                IDLabelPSTable = ManualTableId("PROJECT_LABEL", fileTemlateXML1)
                                '=======================================================================================================================
                                'создаем стиль текста выноски
                                Dim IdTextStyle As ObjectId = CadastralLeaderStyle.getIDTextStyleByName(db, "CADASTRAL_OBJECT")
                                If IdTextStyle.IsNull Then
                                    Dim arrayParameterTextStyle As String(,) = {}
                                    If CadastralTools.TemplateXML.FuncReadTextStylePropertiesInfoToXML(fileTemlateXML1, "CADASTRAL_OBJECT", arrayParameterTextStyle) AndAlso arrayParameterTextStyle.Length > 0 Then
                                        IdTextStyle = CadastralLeaderStyle.createTextStyleByArrayProperties(db, arrayParameterTextStyle)
                                    End If
                                End If
                                styleLeaderObject.TextStyleLeader = If(IdTextStyle.IsNull, db.Textstyle, IdTextStyle)
                                '=======================================================================================================================
                                'создаем стиль выноски
                                Dim idLeaderStyle As ObjectId = CadastralLeaderStyle.getStyleId(db, nameStyleLeader)
                                If idLeaderStyle.IsNull Then
                                    CadastralLeaderStyle.copyStyleMLeaderDestDraw(fileTemplateDWG, nameStyleLeader)
                                    idLeaderStyle = CadastralLeaderStyle.getStyleId(db, nameStyleLeader)
                                End If
                                styleLeaderObject.IDLeaderStyle = If(idLeaderStyle.IsNull, db.MLeaderstyle, idLeaderStyle)
                                '=======================================================================================================================
                                'создаем слой для текста выноски
                                Dim leaderLayer As String = styleObject.NameLayer & "_текст"
                                Dim idLayer As ObjectId = styleObject.createLayer(leaderLayer)
                                If idLayer.IsNull Then leaderLayer = "0"
                                styleLeaderObject.NameLayer = leaderLayer
                            End If
                            'список участков для сортировки
                            Dim listSelectParcels As New List(Of Geometry)
                            'перебираем выбранные элементы
                            For Each acSSObj As ObjectId In acSSet1.GetObjectIds()
                                If Not IsDBNull(acSSObj) Then
                                    Dim selectEntity As Autodesk.AutoCAD.DatabaseServices.Entity = tr.GetObject(acSSObj, OpenMode.ForRead)
                                    If Not IsDBNull(selectEntity) Then
                                        If TypeOf selectEntity Is Polyline Then
                                            Dim plineParcels As Polyline = selectEntity
                                            Dim dataStructureSelectCounter As StructureElement = Nothing
                                            Dim boolReadData As Boolean = FuncXRecords.getXRecords(plineParcels, dataStructureSelectCounter)
                                            If Not boolReadData OrElse dataStructureSelectCounter Is Nothing Then
                                                dataStructureSelectCounter = New StructureElement With {.IdElement = String.Empty}
                                            End If
                                            dataStructureSelectCounter.IdObject = plineParcels.Handle.ToString()
                                            'обрабатываем полигон
                                            If typeGeometryObject = StructureElement.typeGeometryObject.polygon Then
                                                If plineParcels.Area > 0 Then
                                                    Dim polygon As NetTopologySuite.Geometries.Polygon = localClassTopology.CreatePolygon(plineParcels)
                                                    If IsNothing(polygon) = False Then
                                                        polygon = CadastralTools.FuncNetTopologySuite.RemoveDuplicateVertices(polygon, 0.01)
                                                        If polygon.Coordinates.Length > 2 Then
                                                            polygon = CadastralTools.FuncNetTopologySuite.NorthWestVertexFirst(polygon)
                                                            polygon.UserData = dataStructureSelectCounter
                                                            listSelectParcels.Add(polygon)
                                                        End If
                                                    End If
                                                End If
                                                'создаем линию
                                            ElseIf typeGeometryObject = StructureElement.typeGeometryObject.polyline Then
                                                If plineParcels.NumberOfVertices > 1 Then
                                                    Dim cadastralLine As NetTopologySuite.Geometries.LineString = localClassTopology.CreateLineString(plineParcels)
                                                    If cadastralLine IsNot Nothing AndAlso Not cadastralLine.IsEmpty AndAlso cadastralLine.Length > 0 Then
                                                        ' Создаем полилинию (если нужно)
                                                        cadastralLine = CadastralTools.FuncNetTopologySuite.RemoveDuplicateVertices(cadastralLine, 0.01)
                                                        If cadastralLine.Coordinates.Length > 1 Then
                                                            cadastralLine.UserData = dataStructureSelectCounter
                                                            listSelectParcels.Add(cadastralLine)
                                                        End If
                                                    End If
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                            Next
                            '=======================================================================================================================
                            'упорядочиваем полигоны
                            If listSelectParcels.Count > 1 And formCreateParcels.boolSortElements = True Then
                                listSelectParcels = CadastralTools.FuncNetTopologySuite.SortByNearestNeighborFirstElement(listSelectParcels)
                            End If
                            '=======================================================================================================================
                            'делаем оформление
                            If listSelectParcels.Count > 0 Then
                                Dim processedIds As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                                Dim leadersByParent As New Dictionary(Of String, StructureElement)(StringComparer.OrdinalIgnoreCase)
                                If boolCreateMleader Then
                                    For Each leader In SelectCadastralObject.GetMLeaderDwg(db).Values
                                        If String.IsNullOrWhiteSpace(leader.IdStructure) OrElse leadersByParent.ContainsKey(leader.IdStructure) Then Continue For
                                        If String.Equals(leader.TableObject, nameTableObject, StringComparison.OrdinalIgnoreCase) Then
                                            leadersByParent.Add(leader.IdStructure, leader)
                                        End If
                                    Next
                                End If
                                For Each cadastralPoly As Geometry In listSelectParcels
                                    'тескт выноски
                                    Dim maskLeader As String = globalMaskLeader
                                    Dim dictionaryPropertiesObject As New Dictionary(Of String, String)(formValues, StringComparer.OrdinalIgnoreCase)
                                    'расширенные данные
                                    Dim userDataStructure As StructureElement = cadastralPoly.UserData
                                    'точка вставки мультивыноски
                                    Dim innerPoint As NetTopologySuite.Geometries.Point = Nothing
                                    'площадь
                                    Dim areaCounter As Double = 0
                                    'протяженность
                                    Dim lenghtCounter As Double = 0
                                    If IsNothing(userDataStructure) = False Then
                                        Dim handleStr As String = userDataStructure.IdObject
                                        Dim idPolyline As ObjectId = AcadDataBase.getObjectIDByHandle(handleStr)
                                        Dim polyline As Polyline = Nothing
                                        If IsNothing(idPolyline) = False Then
                                            If idPolyline.IsNull = False Then
                                                polyline = tr.GetObject(idPolyline, OpenMode.ForWrite)
                                            Else
                                                Continue For
                                            End If
                                        Else
                                            Continue For
                                        End If
                                        'продолжаем
                                        If IsNothing(polyline) = False Then
                                            'надо найти все вутренние контура и островки
                                            If TypeOf cadastralPoly Is Polygon Then
                                                Dim outPolygon As Polygon = cadastralPoly
                                                Dim listInnerCounter As List(Of Dictionary(Of Integer, StructureElement)) = SelectCadastralObject.getCadastralPolygonByOutCounter(polyline)
                                                'вычитаем островки
                                                If listInnerCounter.Count > 0 Then
                                                    Dim dictOstrov As Dictionary(Of Integer, StructureElement) = listInnerCounter(0)
                                                    If dictOstrov.Count > 0 Then
                                                        For i As Integer = 0 To dictOstrov.Count - 1
                                                            Dim tempDataOstrov As StructureElement = dictOstrov.ElementAt(i).Value
                                                            Dim hgObject As String = tempDataOstrov.IdObject
                                                            Dim idPolyLineRing As ObjectId = AcadDataBase.getObjectIDByHandle(hgObject)
                                                            'пропускаем кольца с устаревшим handle (объект стерт или чертеж пересохранен)
                                                            If idPolyLineRing.IsNull Then Continue For
                                                            Dim plineRing As Polyline = TryCast(tr.GetObject(idPolyLineRing, OpenMode.ForWrite), Polyline)
                                                            If IsNothing(plineRing) Then Continue For
                                                            styleObject.setStyle(plineRing)
                                                            Dim polyRing As NetTopologySuite.Geometries.Polygon = localClassTopology.CreatePolygon(plineRing)
                                                            If polyRing Is Nothing Then Continue For
                                                            polyRing.UserData = tempDataOstrov
                                                            outPolygon = cadastralNetSuit.AddPolygonAsHole(outPolygon, polyRing)
                                                        Next
                                                    End If
                                                End If
                                                'вычитаем внутренние контура
                                                If listInnerCounter.Count > 1 Then
                                                    Dim dictCounter As Dictionary(Of Integer, StructureElement) = listInnerCounter(1)
                                                    If dictCounter.Count > 0 Then
                                                        For i As Integer = 0 To dictCounter.Count - 1
                                                            Dim tempDataCounter As StructureElement = dictCounter.ElementAt(i).Value
                                                            Dim hgObject As String = tempDataCounter.IdObject
                                                            Dim idPolyLineRing As ObjectId = AcadDataBase.getObjectIDByHandle(hgObject)
                                                            'пропускаем кольца с устаревшим handle (объект стерт или чертеж пересохранен)
                                                            If idPolyLineRing.IsNull Then Continue For
                                                            Dim plineRing As Polyline = TryCast(tr.GetObject(idPolyLineRing, OpenMode.ForWrite), Polyline)
                                                            If IsNothing(plineRing) Then Continue For
                                                            Dim polyRing As NetTopologySuite.Geometries.Polygon = localClassTopology.CreatePolygon(plineRing)
                                                            If polyRing Is Nothing Then Continue For
                                                            polyRing.UserData = tempDataCounter
                                                            outPolygon = cadastralNetSuit.AddPolygonAsHole(outPolygon, polyRing)
                                                        Next
                                                    End If
                                                End If
                                                'ищем внутреннюю точку
                                                If boolCreateMleader = True Then
                                                    innerPoint = cadastralNetSuit.GetInteriorPoint(outPolygon)
                                                End If
                                                areaCounter = CadastralTools.MathFunction.getAreaPolygon(outPolygon)
                                                If dictionaryPropertiesObject.ContainsKey("Area") Then
                                                    dictionaryPropertiesObject.Item("Area") = areaCounter
                                                End If
                                            ElseIf TypeOf cadastralPoly Is LineString Then
                                                If boolCreateMleader = True Then
                                                    ' Ищем внутреннюю точку на ГРАНИЦЕ (используем cadastralLine, а не plineParcels)
                                                    Dim locationIndexedLine As New LocationIndexedLine(cadastralPoly)
                                                    ' Вычисляем половину длины от cadastralLine
                                                    Dim totalLength As Double = cadastralPoly.Length / 2.0
                                                    ' Создаем "карту" для преобразования расстояния в LinearLocation
                                                    Dim lengthLocationMap As New LengthLocationMap(cadastralPoly)
                                                    ' Преобразуем длину в LinearLocation
                                                    Dim targetLocation As LinearLocation = lengthLocationMap.GetLocation(totalLength)
                                                    ' Извлекаем координату
                                                    Dim midCoordinate As Coordinate = locationIndexedLine.ExtractPoint(targetLocation)
                                                    innerPoint = New NetTopologySuite.Geometries.Point(midCoordinate)
                                                End If
                                                lenghtCounter = Math.Round(cadastralPoly.Length, 2)
                                                If dictionaryPropertiesObject.ContainsKey("Lenght") = True Then
                                                    dictionaryPropertiesObject.Item("Lenght") = lenghtCounter
                                                End If
                                            End If
                                            '========================================================================================================
                                            'обновляем свойства
                                            Dim conditionalParcel As String = numberParcel
                                            If numberCounter > 0 Then
                                                conditionalParcel = numberParcel & "(" & numberCounter & ")"
                                                numberCounter += 1
                                            Else
                                                numberParcel += 1
                                            End If
                                            'обновляем условный номер и локальный ID
                                            If dictionaryPropertiesObject.ContainsKey("ConditionalNumber") = True Then
                                                dictionaryPropertiesObject.Item("ConditionalNumber") = conditionalParcel
                                            End If
                                            If dictionaryPropertiesObject.ContainsKey("GLOBALID") = True Then
                                                dictionaryPropertiesObject.Item("GLOBALID") = globalID
                                            End If
                                            'формируем свойства объекта
                                            Dim localId As String = userDataStructure.IdElement
                                            If String.IsNullOrWhiteSpace(localId) OrElse localId = "-" Then localId = ReadContourId(tr, polyline, PS)
                                            If Not processedIds.Add(localId) Then
                                                Throw New InvalidOperationException("У нескольких выбранных контуров одинаковый LOCALID " & localId)
                                            End If
                                            If dictionaryPropertiesObject.ContainsKey("LOCALID") Then dictionaryPropertiesObject("LOCALID") = localId
                                            If PS = "PROJECT_ZONA" AndAlso dictionaryPropertiesObject.ContainsKey("IDRNG") Then
                                                dictionaryPropertiesObject("IDRNG") = globalID
                                            End If
                                            Dim keyParamObject As String = CadastralTools.JsonValidator.convertDictionaryToJson(dictionaryPropertiesObject)
                                            Dim dataCadastralObject As CadastralTools.StructureElement = New CadastralTools.StructureElement()
                                            dataCadastralObject.Label = formCreateParcels.nameCategory
                                            dataCadastralObject.NameClassObject = CadastralTools.StructureElement.classObject.TERRITORIAL_PLANNING
                                            dataCadastralObject.TypeGeometry = formCreateParcels.typeGeometry
                                            dataCadastralObject.NameTypeObject = nameObject
                                            dataCadastralObject.TableObject = nameTableObject
                                            dataCadastralObject.Description = deskObject
                                            dataCadastralObject.KeyParameter = keyParamObject
                                            dataCadastralObject.TablePS = formCreateParcels.PS
                                            dataCadastralObject.IdStructure = globalID
                                            dataCadastralObject.IdElement = localId
                                            Dim properties As New Dictionary(Of String, String)(dictionaryPropertiesObject, StringComparer.OrdinalIgnoreCase)
                                            properties("LABEL") = dataCadastralObject.Description
                                            properties("GLOBALID") = globalID
                                            properties("LOCALID") = localId
                                            WriteManualProperties(tr, polyline, PS, IDPSTable, properties)
                                            If Not FuncPropertySet.FuncDeleteAllPSTables(polyline, {PS}) Then
                                                Throw New InvalidOperationException("Не удалось удалить лишние наборы свойств контура " & polyline.Handle.ToString())
                                            End If
                                            If Not FuncXRecords.setXRecords(polyline, dataCadastralObject, tr) Then
                                                Throw New InvalidOperationException("Не удалось записать Xrecord контура " & polyline.Handle.ToString())
                                            End If
                                            styleObject.setStyle(polyline)
                                            '========================================================================================================
                                            'находим мультивыноску
                                            If boolCreateMleader Then
                                                Dim parentLeader As StructureElement = Nothing
                                                leadersByParent.TryGetValue(dataCadastralObject.IdElement, parentLeader)
                                                Dim listParemetersMask As List(Of String) = CadastralTools.DataFormatting.ExtractNamesInAngleBrackets(maskLeader)
                                                If listParemetersMask.Count > 0 Then
                                                    For i As Integer = 0 To listParemetersMask.Count - 1
                                                        Dim nameField As String = listParemetersMask.Item(i)
                                                        If nameField Like "Area" Then
                                                            maskLeader = maskLeader.Replace("<Area>", areaCounter)
                                                        ElseIf nameField Like "Lenght" Then
                                                            maskLeader = maskLeader.Replace("<Lenght>", lenghtCounter)
                                                        ElseIf nameField Like "ConditionalNumber" Then
                                                            maskLeader = maskLeader.Replace("<ConditionalNumber>", conditionalParcel)
                                                        Else
                                                            If dictionaryPropertiesObject.ContainsKey(nameField) Then
                                                                maskLeader = maskLeader.Replace("<" & nameField & ">", dictionaryPropertiesObject.Item(nameField))
                                                            End If
                                                        End If
                                                    Next
                                                End If
                                                Dim parts = CadastralTools.CadastralLeader.ParseNumeratorDenominator(maskLeader)
                                                If parts IsNot Nothing Then
                                                    maskLeader = parts(0)
                                                    If parts.Length > 1 AndAlso Not String.IsNullOrWhiteSpace(parts(1)) Then maskLeader &= "\P" & parts(1)
                                                End If

                                                Dim acMleader As MLeader = Nothing
                                                If parentLeader Is Nothing Then
                                                    Dim pointBound As Extents3d = polyline.GeometricExtents
                                                    acMleader = classDrawObject.createLeader(New Point3d(innerPoint.X, innerPoint.Y, 0), maskLeader, pointBound.MaxPoint)
                                                    If acMleader Is Nothing OrElse acMleader.ObjectId.IsNull Then
                                                        Throw New InvalidOperationException("Не удалось создать выноску контура " & polyline.Handle.ToString())
                                                    End If
                                                    acMleader = DirectCast(tr.GetObject(acMleader.ObjectId, OpenMode.ForWrite), MLeader)
                                                Else
                                                    Dim idMLeader As ObjectId = AcadDataBase.getObjectIDByHandle(parentLeader.IdObject)
                                                    If Not idMLeader.IsNull AndAlso Not idMLeader.IsErased Then
                                                        acMleader = TryCast(tr.GetObject(idMLeader, OpenMode.ForWrite), MLeader)
                                                    End If
                                                    If Not CadastralLeader.updateTextLeader(acMleader, maskLeader) Then
                                                        Throw New InvalidOperationException("Не удалось обновить текст выноски " & parentLeader.IdObject)
                                                    End If
                                                End If
                                                styleLeaderObject.setLeaderStyle(acMleader)
                                                WriteManualLeader(tr, acMleader, dataCadastralObject, parentLeader, deskLeader, globalMaskLeader, fileTemlateXML1, IDLabelPSTable)

                                            End If
                                        End If
                                    End If
                                Next
                            End If
                        End If
                    Catch ex As System.Exception
                        MsgBox(ex.Message.ToString)
                        tr.Abort()
                        Return
                    End Try
                    tr.Commit()
                End Using
            End If
        End If
    End Sub

    ' Если на старом контуре остался только PropertySet, сохраняем его локальный идентификатор.
    Private Shared Function ReadContourId(tr As Transaction, polyline As Polyline, table As String) As String
        Dim ps = FuncPropertySet.FindObjectPropertySet(tr, polyline, table)
        If ps IsNot Nothing Then
            For Each field As AecPS.PropertySetData In ps.PropertySetData
                If String.Equals(ps.PropertyIdToName(field.Id), "LOCALID", StringComparison.OrdinalIgnoreCase) Then
                    Dim value = Convert.ToString(field.GetData()).Trim()
                    If value.Length > 0 AndAlso value <> "-" Then Return value
                End If
            Next
        End If
        Return Guid.NewGuid().ToString()
    End Function

    ' Используем определение текущего DWG. XML нужен только при первом создании таблицы.
    Private Shared Function ManualTableId(table As String, template As String) As ObjectId
        Dim id = FuncPropertySet.FuncReturnIDDictSetProperties(table)
        If Not id.IsNull Then Return id
        Dim fields As String(,) = {}
        If TemplateXML.FuncReadTablePSToXML(template, table, fields) AndAlso fields.Length > 0 Then
            id = FuncPropertySet.FuncCreatedSetProperties(table, fields)
        End If
        If id.IsNull Then Throw New InvalidOperationException("Не удалось получить таблицу " & table)
        Return id
    End Function

    ' Обновляем только поля, имеющиеся в прикреплённой версии таблицы.
    ' Ошибка записи прерывает общую транзакцию контура и выноски.
    Private Shared Sub WriteManualProperties(tr As Transaction, entity As Entity, table As String,
                                             definitionId As ObjectId, values As Dictionary(Of String, String))
        Dim ps = FuncPropertySet.FindObjectPropertySet(tr, entity, table)
        If ps Is Nothing Then
            AecPS.PropertyDataServices.AddPropertySet(entity, definitionId)
            ps = FuncPropertySet.FindObjectPropertySet(tr, entity, table)
        End If
        If ps Is Nothing Then Throw New InvalidOperationException("Не удалось добавить " & table & " к объекту " & entity.Handle.ToString())
        Dim edits As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        For Each field As AecPS.PropertySetData In ps.PropertySetData
            Dim name = ps.PropertyIdToName(field.Id)
            Dim value As String = Nothing
            If Not values.TryGetValue(name, value) Then Continue For
            If String.IsNullOrWhiteSpace(value) Then
                Select Case field.DataType
                    Case Autodesk.AEC.PropertyData.DataType.Real, Autodesk.AEC.PropertyData.DataType.Integer
                        value = "0"
                    Case Autodesk.AEC.PropertyData.DataType.TrueFalse
                        value = "False"
                End Select
            End If
            edits(name) = If(value, String.Empty)
        Next
        If edits.Count = 0 Then Throw New InvalidOperationException("Не найдены поля для записи в " & table)
        FuncPropertySet.UpdatePropertyValues(tr, entity, table, edits)
    End Sub

    ' В старых чертежах связь хранилась в IDRNG. В новых для неё предусмотрено поле PARENTID.
    Private Shared Sub WriteManualLeader(tr As Transaction, leader As MLeader, parent As StructureElement,
                                         previous As StructureElement, label As String, mask As String,
                                         template As String, definitionId As ObjectId)
        Dim data = CadastralTools.CadastralLeader.createLeaderXData(parent, label, mask, template)
        If previous IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(previous.IdElement) Then
            data.IdElement = previous.IdElement
            data.Note = previous.Note
        End If
        Dim values As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
            {"LABEL", label}, {"MASK", mask}, {"LOCALID", data.IdElement},
            {"ParentName", parent.Description}, {"IDRNG", parent.IdElement}, {"PARENTID", parent.IdElement}}
        If previous Is Nothing Then values("NOTE") = String.Empty
        WriteManualProperties(tr, leader, "PROJECT_LABEL", definitionId, values)
        If Not FuncXRecords.setXRecords(leader, data, tr) Then
            Throw New InvalidOperationException("Не удалось записать Xrecord выноски " & leader.Handle.ToString())
        End If
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'добавить островок
    <CommandMethod("AddCadastralObjectRing")>
    Public Sub CreateUserOstrov()
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim ed As Editor = acDoc.Editor
        Dim db As Database = acDoc.Database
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
        '1.\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        Dim generalDir As String = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
        Dim dictTemplates As Dictionary(Of String, String) = CadastralTools.TemplateXML.readTemplatesXML(generalDir)
        Dim putchTemplateXML As String = ""
        If dictTemplates.Count > 0 Then
            If dictTemplates.ContainsKey("Стандарт_ADSK") Then
                putchTemplateXML = dictTemplates.Item("Стандарт_ADSK")
            Else
                putchTemplateXML = dictTemplates.ElementAt(0).Value
            End If
        End If
        If File.Exists(putchTemplateXML) = False Then
            MsgBox("Шаблон xml не найден. Макро прервано")
            Exit Sub
        End If
        Dim options As New PromptEntityOptions(vbLf & "Выберите внешний контур: ")
        options.SetRejectMessage(vbLf & "Выберите замкнутую полилинию.")
        options.AddAllowedClass(GetType(Polyline), True)
        Dim per = ed.GetEntity(options)
        If per.Status <> Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then Return

        Try
            Using tr = db.TransactionManager.StartTransaction()
                Dim parent = DirectCast(tr.GetObject(per.ObjectId, OpenMode.ForRead), Polyline)
                Dim data As StructureElement = Nothing
                If Not parent.Closed OrElse Not FuncXRecords.getXRecords(parent, data) OrElse data Is Nothing OrElse
                    String.IsNullOrWhiteSpace(data.IdElement) OrElse data.IdElement = "-" OrElse data.TablePS = "CADASTRAL_OSTROV" Then
                    ed.WriteMessage(vbLf & "Выберите замкнутый внешний контур с кадастровыми данными.")
                    Return
                End If
                Dim opts As New PromptSelectionOptions With {.MessageForAdding = vbLf & "Выберите контуры островков: "}
                Dim selection = ed.GetSelection(opts, New SelectionFilter({New TypedValue(DxfCode.Start, "LWPOLYLINE")}))
                If selection.Status <> Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then Return
                Dim area = ApplyCadastralIslands(tr, parent, data, selection.Value.GetObjectIds(), putchTemplateXML)
                tr.Commit()
                ed.WriteMessage(vbLf & "Площадь контура с учётом островков: " & area.ToString() & " м².")
            End Using
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Островки не добавлены. " & ex.Message)
        End Try
    End Sub

    ' Собираем связанные островки во всём пространстве чертежа, в том числе за пределами экрана.
    ' Площадь всегда считаем заново по геометрии, чтобы повторный выбор не давал второго вычитания.
    Private Shared Function ApplyCadastralIslands(tr As Transaction, parent As Polyline, data As StructureElement,
                                                  selected As ObjectId(), template As String) As Double
        Const islandTable As String = "CADASTRAL_OSTROV"
        Dim converter As New FuncNetTopologySuite()
        Dim shell = converter.CreatePolygon(parent)
        If shell Is Nothing Then Throw New InvalidOperationException("Некорректная геометрия внешнего контура.")
        Dim rings As New List(Of Polygon)
        Dim known As New Dictionary(Of ObjectId, StructureElement)
        Dim space = DirectCast(tr.GetObject(parent.OwnerId, OpenMode.ForRead), BlockTableRecord)
        For Each id As ObjectId In space
            If id = parent.ObjectId OrElse id.ObjectClass.DxfName <> "LWPOLYLINE" Then Continue For
            Dim pl = DirectCast(tr.GetObject(id, OpenMode.ForRead), Polyline)
            If pl.ExtensionDictionary.IsNull Then Continue For
            Dim record As StructureElement = Nothing
            Dim ownerId As String = Nothing
            If FuncXRecords.getXRecords(pl, record) AndAlso record IsNot Nothing AndAlso
                (record.TablePS = islandTable OrElse record.NameTypeObject = nameObject.ProjectOstrov) Then
                ownerId = record.IdStructure
            End If
            If String.IsNullOrWhiteSpace(ownerId) OrElse ownerId = "-" Then
                Dim ps = FuncPropertySet.FindObjectPropertySet(tr, pl, islandTable)
                If ps Is Nothing Then Continue For
                For Each field As AecPS.PropertySetData In ps.PropertySetData
                    If ps.PropertyIdToName(field.Id) = "IDKOUNTER" Then ownerId = Convert.ToString(field.GetData())
                Next
            End If
            If Not String.Equals(ownerId, data.IdElement, StringComparison.OrdinalIgnoreCase) Then Continue For
            Dim ring = converter.CreatePolygon(pl)
            If ring Is Nothing Then Throw New InvalidOperationException("Повреждён существующий островок " & pl.Handle.ToString())
            ring.UserData = id
            known.Add(id, record)
            rings.Add(ring)
        Next

        For Each id In selected.Distinct()
            If id = parent.ObjectId OrElse known.ContainsKey(id) Then Continue For
            Dim pl = TryCast(tr.GetObject(id, OpenMode.ForRead), Polyline)
            If pl Is Nothing OrElse Not pl.Closed Then Throw New InvalidOperationException("Островок должен быть замкнутой полилинией.")
            Dim ring = converter.CreatePolygon(pl)
            If ring Is Nothing Then Throw New InvalidOperationException("Некорректный контур островка " & pl.Handle.ToString())
            If rings.Any(Function(other) other.EqualsTopologically(ring)) Then Continue For
            ring.UserData = ObjectId.Null
            rings.Add(ring)
        Next
        If rings.Count = 0 Then Throw New InvalidOperationException("Не выбраны внутренние контуры.")
        For Each ring In rings
            If Not shell.Contains(ring) OrElse shell.Boundary.Intersects(ring) Then
                Throw New InvalidOperationException("Островок должен находиться полностью внутри внешнего контура.")
            End If
        Next
        ' BuildZonePolygon проверяет и взаимные пересечения, и вложенность отверстий.
        Dim netPolygon = CadastralTools.FuncNetTopologySuite.BuildZonePolygon(
            shell.ExteriorRing, rings.Select(Function(ring) ring.ExteriorRing))
        Dim area As Double = CadastralTools.MathFunction.getAreaPolygon(netPolygon)
        Dim tableId = ManualTableId(islandTable, template)
        Dim style As New CadastralPolylineStyle(parent)
        Dim draw As New CreateDWGObject(parent.Database)
        Dim holeIds As New List(Of String)
        If rings.Count > 2 Then rings = CadastralTools.FuncNetTopologySuite.SortByNearestNeighbor(Of Polygon)(rings)
        For Each ring In rings
            Dim id = DirectCast(ring.UserData, ObjectId)
            Dim previous As StructureElement = Nothing
            If id.IsNull Then
                ' Как и раньше, исходную полилинию пользователя оставляем без изменений.
                Dim created = draw.createPolylineByPolygon(ring)
                If created Is Nothing OrElse created.ObjectId.IsNull Then Throw New InvalidOperationException("Не удалось создать островок.")
                id = created.ObjectId
            Else
                previous = known(id)
            End If
            Dim pl = DirectCast(tr.GetObject(id, OpenMode.ForWrite), Polyline)
            Dim number = (holeIds.Count + 1).ToString()
            Dim island = CadastralTools.CadastralOstrov.getProjectOstrovXData(data, number)
            If previous IsNot Nothing Then
                If Not String.IsNullOrWhiteSpace(previous.IdElement) Then island.IdElement = previous.IdElement
                island.Note = previous.Note
            ElseIf known.ContainsKey(id) Then
                island.IdElement = ReadContourId(tr, pl, islandTable)
            End If
            Dim values As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
                {"LABEL", island.Description}, {"ConditionalNumber", number}, {"LOCALID", island.IdElement},
                {"ParentDesk", data.Description}, {"ParentNameType", data.Description}, {"IDKOUNTER", data.IdElement}}
            WriteManualProperties(tr, pl, islandTable, tableId, values)
            If Not FuncXRecords.setXRecords(pl, island, tr) Then Throw New InvalidOperationException("Не удалось записать данные островка.")
            style.setStyle(pl)
            holeIds.Add(id.ToString())
        Next

        parent = DirectCast(tr.GetObject(parent.ObjectId, OpenMode.ForWrite), Polyline)
        Dim parameters = If(String.IsNullOrWhiteSpace(data.KeyParameter), New Newtonsoft.Json.Linq.JObject(),
                            Newtonsoft.Json.Linq.JObject.Parse(data.KeyParameter))
        Dim areaField = parameters.Properties().FirstOrDefault(Function(prop) String.Equals(prop.Name, "Area", StringComparison.OrdinalIgnoreCase))
        If areaField Is Nothing Then
            parameters("Area") = New Newtonsoft.Json.Linq.JValue(area)
        Else
            areaField.Value = New Newtonsoft.Json.Linq.JValue(area)
        End If
        data.KeyParameter = parameters.ToString(Newtonsoft.Json.Formatting.None)
        If Not FuncXRecords.setXRecords(parent, data, tr) Then Throw New InvalidOperationException("Не удалось записать площадь контура.")
        Dim fields As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        If Not String.IsNullOrWhiteSpace(data.TablePS) Then
            Dim ps = FuncPropertySet.FindObjectPropertySet(tr, parent, data.TablePS)
            If ps IsNot Nothing Then
                For Each field As AecPS.PropertySetData In ps.PropertySetData
                    fields(ps.PropertyIdToName(field.Id)) = Convert.ToString(field.GetData())
                Next
                If fields.ContainsKey("Area") Then
                    FuncPropertySet.UpdatePropertyValues(tr, parent, data.TablePS,
                        New Dictionary(Of String, String) From {{"Area", area.ToString()}})
                End If
            End If
        End If
        For Each prop In parameters.Properties()
            If Not fields.ContainsKey(prop.Name) Then fields(prop.Name) = prop.Value.ToString()
        Next
        fields("Area") = area.ToString()
        UpdateIslandAreaLabel(tr, parent, fields, holeIds)
        Return area
    End Function

    ' Меняем только существующую выноску. В старых чертежах площадь может быть полем AutoCAD.
    Private Shared Sub UpdateIslandAreaLabel(tr As Transaction, parent As Polyline,
                                             fields As Dictionary(Of String, String), holeIds As List(Of String))
        Dim record = SelectCadastralObject.getCadastralLeaderByOutCounter(parent)
        If record Is Nothing Then Return
        Dim id = AcadDataBase.getObjectIDByHandle(record.IdObject)
        If id.IsNull OrElse id.IsErased Then Return
        Dim leader = TryCast(tr.GetObject(id, OpenMode.ForRead), MLeader)
        If leader Is Nothing OrElse leader.ContentType <> ContentType.MTextContent Then Return
        If leader.HasFields Then
            Dim fieldId = leader.GetField()
            If fieldId.IsNull Then Return
            Dim field = DirectCast(tr.GetObject(fieldId, OpenMode.ForRead), Field)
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
            text = mask
            For Each key In DataFormatting.ExtractNamesInAngleBrackets(mask)
                If Not fields.ContainsKey(key) Then Throw New InvalidOperationException("Не найдено поле маски выноски " & key)
                text = text.Replace("<" & key & ">", fields(key))
            Next
        End If
        leader = DirectCast(tr.GetObject(id, OpenMode.ForWrite), MLeader)
        If Not CadastralLeader.updateTextLeader(leader, text) Then Throw New InvalidOperationException("Не удалось обновить площадь в выноске.")
    End Sub

    <CommandMethod("AddCadastralObjectCounter")>
    Public Sub AddUserKounterObject()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim ed As Editor = acDoc.Editor
        Dim db As Database = acDoc.Database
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
        '1.\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        Dim generalDir As String = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
        Dim dictTemplates As Dictionary(Of String, String) = CadastralTools.TemplateXML.readTemplatesXML(generalDir)
        Dim putchTemplateXML As String = ""
        If dictTemplates.Count > 0 Then
            If dictTemplates.ContainsKey("Стандарт_ADSK") Then
                putchTemplateXML = dictTemplates.Item("Стандарт_ADSK")
            Else
                putchTemplateXML = dictTemplates.ElementAt(0).Value
            End If
        End If
        If File.Exists(putchTemplateXML) = False Then
            MsgBox("Шаблон xml не найден. Макро прервано")
            Exit Sub
        End If
        Dim per = ed.GetEntity(vbLf & "Выберите объект, к которому необходимо добавить контур: ")
        If per.Status <> Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then Return

        Try
            Using tr = db.TransactionManager.StartTransaction()
                Dim parent = TryCast(tr.GetObject(per.ObjectId, OpenMode.ForRead), Polyline)
                Dim data As StructureElement = Nothing
                If parent Is Nothing OrElse Not FuncXRecords.getXRecords(parent, data) OrElse data Is Nothing OrElse
                    String.IsNullOrWhiteSpace(data.TablePS) Then
                    ed.WriteMessage(vbLf & "Выберите полилинию с кадастровыми данными.")
                    Return
                End If

                Dim fields = FuncPropertySet.FuncReadDataToDictionary(parent, data.TablePS)
                Dim number As String = Nothing
                If fields.ContainsKey("ConditionalNumber") Then number = Convert.ToString(fields("ConditionalNumber"))
                If String.IsNullOrWhiteSpace(number) OrElse number = "-" Then
                    number = CadastralTools.JsonValidator.GetValueFromJson(data.KeyParameter, "ConditionalNumber")
                    If fields.Count = 0 Then fields = CadastralTools.JsonValidator.DeserializeJsonToDictionary(data.KeyParameter)
                End If
                If String.IsNullOrWhiteSpace(number) OrElse DataFormatting.GetNumberBeforeParenthesis(number) <= 0 Then
                    ed.WriteMessage(vbLf & "У выбранного объекта нет корректного условного номера.")
                    Return
                End If

                Dim parcelNumber = DataFormatting.GetNumberBeforeParenthesis(number)
                Dim existing = FindExistingCounters(db, data, parcelNumber, DataFormatting.GetNumberInParenthesis(number))
                Dim reorder As Boolean = False
                If existing.Count > 1 Then
                    Dim opts As New PromptKeywordOptions(vbLf & "Упорядочить заново объекты? ")
                    opts.Keywords.Add("Да")
                    opts.Keywords.Add("Нет")
                    opts.Keywords.Default = "Да"
                    opts.AllowNone = True
                    Dim answer = ed.GetKeywords(opts)
                    If answer.Status <> Autodesk.AutoCAD.EditorInput.PromptStatus.OK AndAlso answer.Status <> Autodesk.AutoCAD.EditorInput.PromptStatus.None Then Return
                    reorder = answer.Status = Autodesk.AutoCAD.EditorInput.PromptStatus.None OrElse answer.StringResult = "Да"
                End If

                Dim selection = ed.GetSelection()
                If selection.Status <> Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then Return
                AddSelectedCounters(tr, parent, data, fields, parcelNumber, existing, reorder,
                                    selection.Value.GetObjectIds(), putchTemplateXML)
                tr.Commit()
            End Using
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Не удалось добавить контуры. Изменения отменены. " & ex.Message)
        End Try
    End Sub

    ' Номер из PropertySet выбранного контура имеет приоритет перед старым значением в Xrecord.
    Private Shared Function FindExistingCounters(db As Database, parent As StructureElement, parcelNumber As Integer,
                                                 parentNumber As Integer) As Dictionary(Of Integer, StructureElement)
        Dim result As New Dictionary(Of Integer, StructureElement) From {{parentNumber, parent}}
        If parentNumber = 0 Then Return result
        Dim noGroup = String.IsNullOrWhiteSpace(parent.IdStructure) OrElse parent.IdStructure = "-"
        Dim candidates = SelectCadastralObject.getCadastralObject(db).Where(
            Function(item) item.TypeGeometry = parent.TypeGeometry AndAlso item.TablePS = parent.TablePS AndAlso
                item.TableObject = parent.TableObject AndAlso item.IdObject <> parent.IdObject AndAlso
                If(noGroup, String.IsNullOrWhiteSpace(item.IdStructure) OrElse item.IdStructure = "-", item.IdStructure = parent.IdStructure)).ToList()
        For Each pair In CadastralTools.SelectCadastralObject.getCountersCadastralObjectByNumber(parcelNumber, parent.Description, candidates)
            If pair.Key <= 0 OrElse pair.Key >= 10000000 Then Continue For
            If result.ContainsKey(pair.Key) Then Throw New InvalidOperationException("Повторяется номер контура " & pair.Key)
            result.Add(pair.Key, pair.Value)
        Next
        Return result
    End Function

    Private Shared Function CounterGeometry(pl As Polyline, kind As typeGeometryObject, converter As FuncNetTopologySuite) As Geometry
        If kind = typeGeometryObject.polygon Then
            Dim polygon = converter.CreatePolygon(pl)
            If polygon Is Nothing Then Return Nothing
            polygon = CadastralTools.FuncNetTopologySuite.RemoveDuplicateVertices(polygon, 0.01)
            If polygon Is Nothing OrElse polygon.IsEmpty OrElse polygon.Area <= 0 Then Return Nothing
            polygon = CadastralTools.FuncNetTopologySuite.ReversePolygonPreserveOrientation(polygon)
            Return CadastralTools.FuncNetTopologySuite.NorthWestVertexFirst(polygon)
        ElseIf kind = typeGeometryObject.polyline OrElse kind = typeGeometryObject.line Then
            Dim line = converter.CreateLineString(pl)
            If line Is Nothing OrElse line.IsEmpty OrElse line.Length <= 0 Then Return Nothing
            line = CadastralTools.FuncNetTopologySuite.RemoveDuplicateVertices(line, 0.01)
            If line IsNot Nothing AndAlso line.Length > 0 Then Return line
        End If
        Return Nothing
    End Function

    ' Контуры и их выноски записываются в одной транзакции. При добавлении без пересортировки
    ' ранее пронумерованные контуры не изменяются.
    Private Shared Sub AddSelectedCounters(tr As Transaction, parentPolyline As Polyline, dataParentParcel As StructureElement,
                                           dictPropertyObject As Dictionary(Of String, Object), numberParentParcel As Integer,
                                           existing As Dictionary(Of Integer, StructureElement), reorder As Boolean,
                                           selectedIds As ObjectId(), putchTemplateXML As String)
        Dim db = parentPolyline.Database
        Dim acadNetTopoSuite As New FuncNetTopologySuite()
        Dim cadastralNetTopoSuite As New CadastralTools.FuncNetTopologySuite()
        Dim classDrawObject As New CreateDWGObject(db)
        Dim nameTablePS = dataParentParcel.TablePS
        Dim lineStyle As New CadastralPolylineStyle(parentPolyline)
        Dim newListCountersObject As New List(Of Geometry)()
        Dim seenHandles As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim preservedNumbers As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
        Dim localIds As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim numberCounter As Integer = If(reorder, 1, existing.Keys.Max() + 1)
        Dim idStructure = dataParentParcel.IdStructure
        If String.IsNullOrWhiteSpace(idStructure) OrElse idStructure = "-" Then idStructure = Guid.NewGuid().ToString()

        For Each pair In existing.OrderBy(Function(entry) entry.Key)
            Dim item = pair.Value
            If Not seenHandles.Add(item.IdObject) Then Continue For
            If Not String.IsNullOrWhiteSpace(item.IdElement) Then localIds.Add(item.IdElement)
            If Not reorder AndAlso pair.Key > 0 Then
                If item.IdStructure = idStructure Then Continue For
                ' У старой группы без GLOBALID нужно записать общую связь, сохранив номера.
                preservedNumbers.Add(item.IdObject, pair.Key)
            End If
            Dim pl = DirectCast(tr.GetObject(AcadDataBase.getObjectIDByHandle(item.IdObject), OpenMode.ForRead), Polyline)
            Dim shape = CounterGeometry(pl, dataParentParcel.TypeGeometry, acadNetTopoSuite)
            If shape Is Nothing Then Throw New InvalidOperationException("Некорректная геометрия контура " & item.IdObject)
            shape.UserData = item
            newListCountersObject.Add(shape)
        Next

        Dim existingCount = newListCountersObject.Count
        For Each id In selectedIds
            Dim pl = TryCast(tr.GetObject(id, OpenMode.ForRead), Polyline)
            If pl Is Nothing OrElse Not seenHandles.Add(pl.Handle.ToString()) Then Continue For
            Dim shape = CounterGeometry(pl, dataParentParcel.TypeGeometry, acadNetTopoSuite)
            If shape Is Nothing Then Continue For
            Dim item As StructureElement = Nothing
            If Not FuncXRecords.getXRecords(pl, item) OrElse item Is Nothing Then
                item = New StructureElement With {.IdElement = ReadContourId(tr, pl, nameTablePS)}
            End If
            ' Копия полилинии может унаследовать LOCALID и связь с выноской оригинала.
            If String.IsNullOrWhiteSpace(item.IdElement) OrElse item.IdElement = "-" OrElse Not localIds.Add(item.IdElement) Then
                item.IdElement = Guid.NewGuid().ToString()
                localIds.Add(item.IdElement)
            End If
            item.IdObject = pl.Handle.ToString()
            shape.UserData = item
            newListCountersObject.Add(shape)
        Next
        If newListCountersObject.Count = existingCount Then Throw New InvalidOperationException("Нет новых подходящих полилиний.")
        If reorder Then newListCountersObject = CadastralTools.FuncNetTopologySuite.SortByNearestNeighbor(newListCountersObject)

        Dim contourTableId = ManualTableId(nameTablePS, putchTemplateXML)
        Dim labelTableId As ObjectId = ObjectId.Null
        Dim leaders As New Dictionary(Of String, StructureElement)(StringComparer.OrdinalIgnoreCase)
        For Each record In SelectCadastralObject.GetMLeaderDwg(db).Values
            If record.TableObject = dataParentParcel.TableObject AndAlso Not String.IsNullOrWhiteSpace(record.IdStructure) AndAlso
                Not leaders.ContainsKey(record.IdStructure) Then leaders.Add(record.IdStructure, record)
        Next
        Dim parentLeader As StructureElement = Nothing
        Dim styleMleader As CadastralLeaderStyle = Nothing
        Dim globalMaskLeader As String = ""
        Dim boolCreateMleader = Not String.IsNullOrWhiteSpace(dataParentParcel.IdElement) AndAlso
            leaders.TryGetValue(dataParentParcel.IdElement, parentLeader)
        If boolCreateMleader Then
            Dim leaderId = AcadDataBase.getObjectIDByHandle(parentLeader.IdObject)
            Dim source = DirectCast(tr.GetObject(leaderId, OpenMode.ForRead), MLeader)
            styleMleader = New CadastralLeaderStyle(source) With {.DBDrawing = db}
            globalMaskLeader = FuncPropertySet.FuncReadValueSetProperties(source, "MASK", "PROJECT_LABEL")
            If String.IsNullOrWhiteSpace(globalMaskLeader) OrElse globalMaskLeader = "-" Then
                globalMaskLeader = CadastralTools.JsonValidator.GetValueFromJson(parentLeader.KeyParameter, "MASK")
            End If
            If String.IsNullOrWhiteSpace(globalMaskLeader) Then globalMaskLeader = "<ConditionalNumber>"
            labelTableId = ManualTableId("PROJECT_LABEL", putchTemplateXML)
        End If

        For Each cadastralPoly In newListCountersObject
            Dim dataCadastralObject = DirectCast(cadastralPoly.UserData, StructureElement)
            Dim idPolyline = AcadDataBase.getObjectIDByHandle(dataCadastralObject.IdObject)
            Dim polyline = DirectCast(tr.GetObject(idPolyline, OpenMode.ForWrite), Polyline)
            Dim dictionaryPropertiesObject = dictPropertyObject.ToDictionary(
                Function(entry) entry.Key, Function(entry) Convert.ToString(entry.Value), StringComparer.OrdinalIgnoreCase)
            Dim innerPoint As NetTopologySuite.Geometries.Point = Nothing
            Dim areaCounter As Double = 0
            Dim lenghtCounter As Double = 0

            If dataParentParcel.TypeGeometry = typeGeometryObject.polygon Then
                Dim outPolygon As Polygon = cadastralPoly
                Dim listInnerCounter As List(Of Dictionary(Of Integer, StructureElement)) = SelectCadastralObject.getCadastralPolygonByOutCounter(polyline)
                'вычитаем островки
                If listInnerCounter.Count > 0 Then
                    Dim dictOstrov As Dictionary(Of Integer, StructureElement) = listInnerCounter(0)
                    If dictOstrov.Count > 0 Then
                        For i As Integer = 0 To dictOstrov.Count - 1
                            Dim tempDataOstrov As StructureElement = dictOstrov.ElementAt(i).Value
                            Dim hgObject As String = tempDataOstrov.IdObject
                            Dim idPolyLineRing As ObjectId = AcadDataBase.getObjectIDByHandle(hgObject)
                            'пропускаем кольца с устаревшим handle (объект стерт или чертеж пересохранен)
                            If idPolyLineRing.IsNull Then Continue For
                            Dim plineRing As Polyline = TryCast(tr.GetObject(idPolyLineRing, OpenMode.ForWrite), Polyline)
                            If IsNothing(plineRing) Then Continue For
                            lineStyle.setStyle(plineRing)
                            Dim polyRing As NetTopologySuite.Geometries.Polygon = acadNetTopoSuite.CreatePolygon(plineRing)
                            If polyRing Is Nothing Then Continue For
                            polyRing.UserData = tempDataOstrov
                            outPolygon = cadastralNetTopoSuite.AddPolygonAsHole(outPolygon, polyRing)
                        Next
                    End If
                End If
                'вычитаем внутренние контура
                If listInnerCounter.Count > 1 Then
                    Dim dictCounter As Dictionary(Of Integer, StructureElement) = listInnerCounter(1)
                    If dictCounter.Count > 0 Then
                        For i As Integer = 0 To dictCounter.Count - 1
                            Dim tempDataCounter As StructureElement = dictCounter.ElementAt(i).Value
                            Dim hgObject As String = tempDataCounter.IdObject
                            Dim idPolyLineRing As ObjectId = AcadDataBase.getObjectIDByHandle(hgObject)
                            'пропускаем кольца с устаревшим handle (объект стерт или чертеж пересохранен)
                            If idPolyLineRing.IsNull Then Continue For
                            Dim plineRing As Polyline = TryCast(tr.GetObject(idPolyLineRing, OpenMode.ForWrite), Polyline)
                            If IsNothing(plineRing) Then Continue For
                            Dim polyRing As NetTopologySuite.Geometries.Polygon = acadNetTopoSuite.CreatePolygon(plineRing)
                            If polyRing Is Nothing Then Continue For
                            polyRing.UserData = tempDataCounter
                            outPolygon = cadastralNetTopoSuite.AddPolygonAsHole(outPolygon, polyRing)
                        Next
                    End If
                End If
                'ищем внутреннюю точку
                If boolCreateMleader = True Then
                    innerPoint = cadastralNetTopoSuite.GetInteriorPoint(outPolygon)
                End If
                areaCounter = CadastralTools.MathFunction.getAreaPolygon(outPolygon)
                If dictionaryPropertiesObject.ContainsKey("Area") Then
                    dictionaryPropertiesObject.Item("Area") = areaCounter
                End If
            Else
                If boolCreateMleader Then innerPoint = CadastralTools.FuncNetTopologySuite.GetMidPointLineString(DirectCast(cadastralPoly, LineString))
                lenghtCounter = Math.Round(cadastralPoly.Length, 2)
                If dictionaryPropertiesObject.ContainsKey("Lenght") Then dictionaryPropertiesObject("Lenght") = lenghtCounter.ToString()
            End If

            Dim assignedNumber As Integer
            If Not preservedNumbers.TryGetValue(dataCadastralObject.IdObject, assignedNumber) Then
                assignedNumber = numberCounter
                numberCounter += 1
            End If
            Dim conditionalParcel As String = numberParentParcel & "(" & assignedNumber & ")"
            dictionaryPropertiesObject("ConditionalNumber") = conditionalParcel
            If dictionaryPropertiesObject.ContainsKey("GLOBALID") Then dictionaryPropertiesObject("GLOBALID") = idStructure
            If nameTablePS = "PROJECT_ZONA" AndAlso dictionaryPropertiesObject.ContainsKey("IDRNG") Then
                dictionaryPropertiesObject("IDRNG") = idStructure
            End If
            If String.IsNullOrWhiteSpace(dataCadastralObject.IdElement) OrElse dataCadastralObject.IdElement = "-" Then
                dataCadastralObject.IdElement = ReadContourId(tr, polyline, nameTablePS)
            End If
            dictionaryPropertiesObject("LOCALID") = dataCadastralObject.IdElement
            Dim keyParamObject As String = CadastralTools.JsonValidator.convertDictionaryToJson(dictionaryPropertiesObject)
            dataCadastralObject.Label = dataParentParcel.Label
            dataCadastralObject.NameClassObject = CadastralTools.StructureElement.classObject.TERRITORIAL_PLANNING
            dataCadastralObject.TypeGeometry = dataParentParcel.TypeGeometry
            dataCadastralObject.NameTypeObject = dataParentParcel.NameTypeObject
            dataCadastralObject.TableObject = dataParentParcel.TableObject
            dataCadastralObject.Description = dataParentParcel.Description
            dataCadastralObject.KeyParameter = keyParamObject
            dataCadastralObject.TablePS = dataParentParcel.TablePS
            dataCadastralObject.IdStructure = idStructure
            Dim properties As New Dictionary(Of String, String)(dictionaryPropertiesObject, StringComparer.OrdinalIgnoreCase)
            properties("LABEL") = dataCadastralObject.Description
            properties("GLOBALID") = idStructure
            WriteManualProperties(tr, polyline, nameTablePS, contourTableId, properties)
            If Not FuncPropertySet.FuncDeleteAllPSTables(polyline, {dataParentParcel.TablePS}) Then
                Throw New InvalidOperationException("Не удалось удалить лишние наборы свойств контура " & polyline.Handle.ToString())
            End If
            If Not FuncXRecords.setXRecords(polyline, dataCadastralObject, tr) Then
                Throw New InvalidOperationException("Не удалось записать Xrecord контура " & polyline.Handle.ToString())
            End If
            lineStyle.setStyle(polyline)
            '========================================================================================================
            'находим мультивыноску
            If boolCreateMleader Then
                Dim maskLeader As String = globalMaskLeader
                Dim listParemetersMask As List(Of String) = CadastralTools.DataFormatting.ExtractNamesInAngleBrackets(maskLeader)
                If listParemetersMask.Count > 0 Then
                    For i As Integer = 0 To listParemetersMask.Count - 1
                        Dim nameField As String = listParemetersMask.Item(i)
                        If nameField Like "Area" Then
                            maskLeader = maskLeader.Replace("<Area>", areaCounter)
                        ElseIf nameField Like "Lenght" Then
                            maskLeader = maskLeader.Replace("<Lenght>", lenghtCounter)
                        ElseIf nameField Like "ConditionalNumber" Then
                            maskLeader = maskLeader.Replace("<ConditionalNumber>", conditionalParcel)
                        Else
                            If dictionaryPropertiesObject.ContainsKey(nameField) Then
                                maskLeader = maskLeader.Replace("<" & nameField & ">", dictionaryPropertiesObject.Item(nameField))
                            End If
                        End If
                    Next
                End If
                Dim parts = CadastralTools.CadastralLeader.ParseNumeratorDenominator(maskLeader)
                If parts IsNot Nothing Then
                    maskLeader = parts(0)
                    If parts.Length > 1 AndAlso Not String.IsNullOrWhiteSpace(parts(1)) Then maskLeader &= "\P" & parts(1)
                End If

                ' Наследуем оформление и маску образца, но сохраняем идентификатор только собственной выноски.
                Dim leaderLocalCounter As MLeader
                Dim leaderDataCounter As StructureElement = Nothing
                If leaders.TryGetValue(dataCadastralObject.IdElement, leaderDataCounter) Then
                    Dim idLeader = AcadDataBase.getObjectIDByHandle(leaderDataCounter.IdObject)
                    leaderLocalCounter = DirectCast(tr.GetObject(idLeader, OpenMode.ForWrite), MLeader)
                    If Not CadastralLeader.updateTextLeader(leaderLocalCounter, maskLeader) Then
                        Throw New InvalidOperationException("Не удалось обновить текст выноски " & leaderDataCounter.IdObject)
                    End If
                Else
                    Dim pointBound = polyline.GeometricExtents
                    leaderLocalCounter = classDrawObject.createLeader(New Point3d(innerPoint.X, innerPoint.Y, 0), maskLeader, pointBound.MaxPoint)
                    If leaderLocalCounter Is Nothing OrElse leaderLocalCounter.ObjectId.IsNull Then
                        Throw New InvalidOperationException("Не удалось создать выноску контура " & polyline.Handle.ToString())
                    End If
                    leaderLocalCounter = DirectCast(tr.GetObject(leaderLocalCounter.ObjectId, OpenMode.ForWrite), MLeader)
                End If
                styleMleader.setLeaderStyle(leaderLocalCounter)
                WriteManualLeader(tr, leaderLocalCounter, dataCadastralObject, leaderDataCounter,
                                  parentLeader.Description, globalMaskLeader, putchTemplateXML, labelTableId)
            End If
        Next
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'рисование объектов по аналогу
    <CommandMethod("ReplaceCadastralObject")>
    Public Sub ReplaceCadastralObject()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim acCurDb As Database = acDoc.Database
        Dim ed As Editor = acDoc.Editor
        Dim strDWGName As String = acDoc.Name
        Try
            Dim objBase As Object = Application.GetSystemVariable("DWGTITLED")
            If System.Convert.ToInt16(objBase) > 0 Then
                Dim obj1 As Object = Application.GetSystemVariable("DBMOD")
                If Not (System.Convert.ToInt16(obj1) = 0) Then
                    acDoc.Database.SaveAs(strDWGName, True, DwgVersion.Current, acDoc.Database.SecurityParameters)
                End If
            End If
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
        End Try
        Dim stylePolyline As CadastralPolylineStyle = Nothing
        Using acTrans As Transaction = acCurDb.TransactionManager.StartTransaction()
            Dim acBlkTbl As BlockTable = acTrans.GetObject(acCurDb.BlockTableId, OpenMode.ForWrite)
            Dim acBlkTblRec As BlockTableRecord = acTrans.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForWrite)
            'получаем доступ к объекту
            Dim parentObjectSelectResult As PromptEntityResult = ed.GetEntity(vbLf & "Выберите объект в качестве образца (Полилинию): ")
            If parentObjectSelectResult.Status = Autodesk.AutoCAD.EditorInput.PromptStatus.Cancel Then
                Exit Sub 'если нажали ESC то выходим из программы
            End If
            'ссылка на объект-аналог
            Dim parentObject As Autodesk.AutoCAD.DatabaseServices.Entity = acTrans.GetObject(parentObjectSelectResult.ObjectId, OpenMode.ForRead)
            Dim dataObject As StructureElement = Nothing
            Dim boolReadData As Boolean = FuncXRecords.getXRecords(parentObject, dataObject)
            Dim tablePS As String = ""
            If IsNothing(dataObject) = False Then
                tablePS = dataObject.TablePS
            End If
            '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
            'читаем расширенные данные
            Dim arrayDataPs As String(,) = {}
            Dim boolPSReadData As Boolean = FuncPropertySet.FuncReadAllDataSetProperties(parentObject, arrayDataPs)
            '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
            'считываем стиль
            stylePolyline = New CadastralPolylineStyle(parentObject)
            stylePolyline.DBDrawing = acCurDb
            '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
            'выбираем новый объект
            Dim SelectNewObject As PromptEntityResult = ed.GetEntity(vbLf & "Выберите Полилинию: ")
            If SelectNewObject.Status = Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then
                Dim entityObject As Autodesk.AutoCAD.DatabaseServices.Entity = acTrans.GetObject(SelectNewObject.ObjectId, OpenMode.ForWrite)
                If TypeOf entityObject Is Polyline Then
                    stylePolyline.setStyle(entityObject)
                    'удаляем все PS
                    Dim ArrayPSTableObj As String() = Nothing
                    Dim boolReadTablePS As Boolean = FuncPropertySet.FuncReadAllDataSetTables(entityObject, ArrayPSTableObj)
                    'удаляем лишние таблицы
                    If IsArray(ArrayPSTableObj) = True Then
                        For i As Integer = 0 To ArrayPSTableObj.Length - 1
                            Dim NameTlb As String = ArrayPSTableObj(i)
                            If IsNothing(NameTlb) Then
                                Dim boolDelPS As Boolean = FuncPropertySet.FuncDeleteDataSetTables(entityObject, NameTlb)
                            End If
                        Next
                    End If
                    Dim CreateTBLPSID As ObjectId = FuncPropertySet.FuncReturnIDDictSetProperties(tablePS)
                    If CreateTBLPSID.IsNull = False Then
                        Dim boolAddTLB As Boolean = FuncPropertySet.FuncAddDataSetProperties(entityObject, CreateTBLPSID)
                        Dim boolWriteData As Boolean = FuncPropertySet.FuncWriteAllDataSetProperties(entityObject, arrayDataPs)
                    End If
                    Dim boolXRec As Boolean = FuncXRecords.setXRecords(entityObject, dataObject)
                    If boolXRec = True Then
                        If parentObject.IsWriteEnabled = True Then
                            parentObject.Erase()
                        End If
                    End If
                Else
                    MsgBox("Необходимо выдрать примитив - Полилинию")
                End If
            End If
            acTrans.Commit()
        End Using
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    ' В автоматическом режиме образец определяет вид участков в выбранном чертеже.
    <CommandMethod("AutomaticCreateCadastralObject")>
    Public Sub AutomaticCreateCadastralObject()
        CreateClippedParcels(allMatching:=True)
    End Sub

    ' В полуавтоматическом режиме обрезается только указанный участок.
    <CommandMethod("SemiAutomaticCreateCadastralObject")>
    Public Sub SemiAutomaticCreateCadastralObject()
        CreateClippedParcels(allMatching:=False)
    End Sub

    Private Shared Sub CreateClippedParcels(allMatching As Boolean)
        Dim doc = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim ed = doc.Editor
        Dim db = doc.Database
        Try
            If Convert.ToInt16(Application.GetSystemVariable("DWGTITLED")) > 0 AndAlso
                Convert.ToInt32(Application.GetSystemVariable("DBMOD")) <> 0 Then
                db.SaveAs(doc.Name, True, DwgVersion.Current, db.SecurityParameters)
            End If
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            ed.WriteMessage(vbLf & "Не удалось предварительно сохранить чертёж. " & ex.Message)
        End Try

        Try
            Dim root = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
            Using settings As New CadastralTools.FormCreateCadastralObject(root)
                Application.ShowModalDialog(settings)
                If Not settings.boolShow Then Return
                If settings.typeGeometry <> StructureElement.typeGeometryObject.polygon Then
                    Throw New InvalidOperationException("Для создания участков выберите в форме полигональный объект.")
                End If
                Dim boundary = ed.GetNestedEntity(vbLf & "Выберите замкнутую полилинию для обрезки: ")
                If boundary.Status <> Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then Return
                Dim clip = ReadParcelPolygons(boundary.ObjectId, ParcelTransform(boundary), False, True).Single()
                Dim prompt = If(allMatching, "Выберите участок-образец для отбора участков того же вида: ",
                                             "Выберите исходный участок: ")
                Dim source = ed.GetNestedEntity(vbLf & prompt)
                If source.Status <> Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then Return
                Dim parcels = ReadParcelPolygons(source.ObjectId, ParcelTransform(source), allMatching, False)
                Dim parts = IntersectParcels(clip, parcels, settings.boolSortElements)
                If parts.Count = 0 Then
                    ed.WriteMessage(vbLf & "Нет пересечений площадью от 1 м².")
                    Return
                End If

                Using docLock = doc.LockDocument()
                    Using tr = db.TransactionManager.StartTransaction()
                        WriteClippedParcels(tr, db, parts, settings)
                        tr.Commit()
                    End Using
                End Using
                ed.WriteMessage(vbLf & "Создано контуров: " & parts.Count &
                                ". Выносок: " & If(settings.boolCreateMleader, parts.Count, 0) & ".")
            End Using
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Не удалось создать участки. " & ex.Message)
        End Try
    End Sub

    Private Shared Function ParcelTransform(picked As PromptNestedEntityResult) As Matrix3d
        Dim containers = picked.GetContainers()
        Return If(containers Is Nothing OrElse containers.Length = 0, Matrix3d.Identity, picked.Transform)
    End Function

    ' Читаем геометрию в базе выбранного примитива. Во внешней ссылке учитываем
    ' преобразование именно выбранного вхождения. К выноскам источника не обращаемся.
    Private Shared Function ReadParcelPolygons(selectedId As ObjectId, transform As Matrix3d,
                                                allMatching As Boolean, boundary As Boolean) As List(Of Polygon)
        Dim result As New List(Of Polygon)
        Dim converter As New FuncNetTopologySuite()
        Dim sourceDb = selectedId.Database
        Using tr = sourceDb.TransactionManager.StartTransaction()
            Dim selected = TryCast(tr.GetObject(selectedId, OpenMode.ForRead), Polyline)
            If selected Is Nothing OrElse Not selected.Closed Then Throw New ArgumentException("Выберите замкнутую полилинию.")
            Dim sample As StructureElement = Nothing
            Dim hasData = FuncXRecords.getXRecords(selected, sample, db:=sourceDb) AndAlso sample IsNot Nothing
            If Not boundary AndAlso (Not hasData OrElse String.IsNullOrWhiteSpace(sample.Description)) Then
                Throw New ArgumentException("У исходного участка отсутствуют кадастровые данные.")
            End If
            If hasData AndAlso IsParcelIsland(sample) Then Throw New ArgumentException("Выберите внешний контур, а не островок.")
            Dim first = converter.CreatePolygon(selected)
            If first Is Nothing Then Throw New ArgumentException("Некорректная геометрия выбранного контура.")
            first.UserData = sample
            result.Add(first)
            Dim rings As New Dictionary(Of String, List(Of Polygon))(StringComparer.OrdinalIgnoreCase)
            If hasData Then
                Dim space = DirectCast(tr.GetObject(selected.OwnerId, OpenMode.ForRead), BlockTableRecord)
                For Each id As ObjectId In space
                    If id = selectedId OrElse id.ObjectClass.DxfName <> "LWPOLYLINE" Then Continue For
                    Dim pl = DirectCast(tr.GetObject(id, OpenMode.ForRead), Polyline)
                    If pl.ExtensionDictionary.IsNull OrElse Not pl.Closed Then Continue For
                    Dim data As StructureElement = Nothing
                    If Not FuncXRecords.getXRecords(pl, data, db:=sourceDb) OrElse data Is Nothing Then Continue For
                    Dim island = IsParcelIsland(data)
                    If island Then
                        If String.IsNullOrWhiteSpace(data.IdStructure) Then Continue For
                    ElseIf data.TypeGeometry <> StructureElement.typeGeometryObject.polygon OrElse
                        Not String.Equals(sample.Description, data.Description, StringComparison.OrdinalIgnoreCase) Then
                        Continue For
                    End If
                    Dim shape = converter.CreatePolygon(pl)
                    If shape Is Nothing Then Continue For
                    shape.UserData = data
                    If island Then
                        If Not rings.ContainsKey(data.IdStructure) Then rings(data.IdStructure) = New List(Of Polygon)
                        rings(data.IdStructure).Add(shape)
                    Else
                        result.Add(shape)
                    End If
                Next
            End If
            tr.Commit()

            Dim topology As New CadastralTools.FuncNetTopologySuite()
            ' Индекс хранит исходные полигоны до преобразования координат внешней ссылки.
            Dim originals As New NetTopologySuite.Index.Strtree.STRtree(Of Polygon)()
            For Each item In result
                originals.Insert(item.EnvelopeInternal, item)
            Next
            Dim count = If(allMatching, result.Count, 1)
            For i As Integer = 0 To count - 1
                Dim outer = result(i)
                Dim data = TryCast(outer.UserData, StructureElement)
                Dim holes As New List(Of LineString)
                If data IsNot Nothing Then
                    Dim linked As List(Of Polygon) = Nothing
                    If Not String.IsNullOrWhiteSpace(data.IdElement) AndAlso rings.TryGetValue(data.IdElement, linked) Then
                        For Each ring In linked
                            holes.Add(ring.ExteriorRing)
                        Next
                    End If
                    ' Сохраняем правило кадастровой выборки для участков того же вида внутри участка.
                    Dim nested As New List(Of Polygon)
                    For Each other In originals.Query(outer.EnvelopeInternal)
                        If other Is outer OrElse other.Area >= outer.Area OrElse
                           Not outer.EnvelopeInternal.Contains(other.EnvelopeInternal) Then Continue For
                        Dim child = DirectCast(other.UserData, StructureElement)
                        If child.NameTypeObject = data.NameTypeObject AndAlso topology.IsPolygonInside(outer, other) AndAlso
                           outer.Boundary.Disjoint(other) Then nested.Add(other)
                    Next
                    For Each child In nested.OrderByDescending(Function(item) item.Area)
                        If holes.Any(Function(h) h.Factory.CreatePolygon(h.Coordinates).Covers(child)) Then Continue For
                        holes.Add(child.ExteriorRing)
                    Next
                End If
                If holes.Count > 0 Then outer = CadastralTools.FuncNetTopologySuite.BuildZonePolygon(outer.ExteriorRing, holes)
                If Not transform.IsEqualTo(Matrix3d.Identity) Then
                    Dim map As New NetTopologySuite.Geometries.Utilities.AffineTransformation(
                        transform(0, 0), transform(0, 1), transform(0, 3), transform(1, 0), transform(1, 1), transform(1, 3))
                    outer = DirectCast(map.Transform(outer), Polygon)
                End If
                outer.UserData = data
                result(i) = outer
            Next
            If Not allMatching Then result.RemoveRange(1, result.Count - 1)
        End Using
        Return result
    End Function

    Private Shared Function IsParcelIsland(data As StructureElement) As Boolean
        Return data.TablePS = "CADASTRAL_OSTROV" OrElse data.NameTypeObject = StructureElement.nameObject.ProjectOstrov OrElse
               If(data.Description, "").StartsWith("Внутренний островок", StringComparison.OrdinalIgnoreCase)
    End Function

    Private Shared Function IntersectParcels(clip As Polygon, sources As List(Of Polygon), sort As Boolean) As List(Of Polygon)
        Dim processor As New CadastralTools.PolygonIntersectionInnerProcessor()
        Dim parts As New List(Of Polygon)
        For Each source In sources
            If Not clip.EnvelopeInternal.Intersects(source.EnvelopeInternal) Then Continue For
            For Each part In processor.GetIntersectionPolygonsWithFilter(clip, source, 1.0)
                part.UserData = source.UserData
                parts.Add(part)
            Next
        Next
        If sort AndAlso parts.Count > 1 Then Return CadastralTools.FuncNetTopologySuite.SortByNearestNeighborFirstElement(Of Polygon)(parts)
        Return parts
    End Function

    ' Данные формы копируются для каждой части. Отсутствующее поле источника не должно
    ' подменяться значением из предыдущего участка.
    Private Shared Function ClippedParcelValues(settings As FormCreateCadastralObject, source As StructureElement,
                                                data As StructureElement, number As String, area As Double) As Dictionary(Of String, String)
        Dim values As New Dictionary(Of String, String)(settings.resultDictionary, StringComparer.OrdinalIgnoreCase)
        Dim cadNumber = JsonValidator.GetValueFromJson(source.KeyParameter, "Cad_number")
        Dim address = JsonValidator.GetValueFromJson(source.KeyParameter, "Address")
        If String.IsNullOrWhiteSpace(address) Then address = JsonValidator.GetValueFromJson(source.KeyParameter, "Adress")
        Dim category = JsonValidator.GetValueFromJson(source.KeyParameter, "Category")
        If Not String.IsNullOrWhiteSpace(cadNumber) Then values("Cad_number") = cadNumber
        If Not String.IsNullOrWhiteSpace(address) Then
            If values.ContainsKey("Address") Then values("Address") = address
            If values.ContainsKey("Adress") Then values("Adress") = address
        End If
        If category = "Земли населенных пунктов" AndAlso values.ContainsKey("Category") Then values("Category") = category
        values("LABEL") = data.Description
        values("Area") = area.ToString()
        values("ConditionalNumber") = number
        values("LOCALID") = data.IdElement
        If values.ContainsKey("GLOBALID") Then values("GLOBALID") = data.IdStructure
        If data.TablePS = "PROJECT_ZONA" AndAlso values.ContainsKey("IDRNG") Then values("IDRNG") = data.IdStructure
        Return values
    End Function

    Private Shared Function ClippedParcelText(mask As String, values As Dictionary(Of String, String)) As String
        Dim text = Regex.Replace(mask, "<([^<>]+)>",
            Function(token As Match) As String
                Dim key = token.Groups(1).Value
                Dim value As String = Nothing
                ' В PROJECT_PARCEL хранится полный номер. Краткий нужен только для текста выноски.
                If String.Equals(key, "Short_cad_number", StringComparison.OrdinalIgnoreCase) AndAlso
                   (Not values.TryGetValue(key, value) OrElse String.IsNullOrWhiteSpace(value)) AndAlso
                   values.TryGetValue("Cad_number", value) AndAlso Not String.IsNullOrWhiteSpace(value) Then
                    Dim pos = value.LastIndexOf(":"c)
                    Return If(pos < 0, value, value.Substring(pos))
                End If
                If values.TryGetValue(key, value) Then Return If(value, "")
                If key = "Address" AndAlso values.TryGetValue("Adress", value) Then Return If(value, "")
                If key = "Adress" AndAlso values.TryGetValue("Address", value) Then Return If(value, "")
                Throw New InvalidOperationException("В данных участка отсутствует поле маски <" & key & ">.")
            End Function)
        Dim parts = CadastralTools.CadastralLeader.ParseNumeratorDenominator(text)
        If parts IsNot Nothing Then
            text = parts(0)
            If parts.Length > 1 AndAlso Not String.IsNullOrWhiteSpace(parts(1)) Then text &= "\P" & parts(1)
        End If
        If String.IsNullOrWhiteSpace(text) Then Throw New InvalidOperationException("Маска дала пустой текст выноски.")
        Return text.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Replace(vbLf, "\P")
    End Function

    Private Shared Function NewParcelLeaderStyle(db As Database, settings As FormCreateCadastralObject,
                                                  contourStyle As CadastralPolylineStyle) As CadastralLeaderStyle
        Dim template = settings.fileTemlateXML
        Dim templateDwg = Path.ChangeExtension(template, ".dwg")
        Dim style As New CadastralLeaderStyle With {
            .DBDrawing = db, .TemplateXML = template, .TemplateDWG = templateDwg, .Label = settings.labelMLeader}
        Dim textId = CadastralLeaderStyle.getIDTextStyleByName(db, "CADASTRAL_OBJECT")
        If textId.IsNull Then
            Dim props As String(,) = {}
            If TemplateXML.FuncReadTextStylePropertiesInfoToXML(template, "CADASTRAL_OBJECT", props) AndAlso props.Length > 0 Then
                textId = CadastralLeaderStyle.createTextStyleByArrayProperties(db, props)
            End If
        End If
        style.TextStyleLeader = If(textId.IsNull, db.Textstyle, textId)
        Dim styleName = settings.nameStyleLeader
        Dim id = ObjectId.Null
        If Not String.IsNullOrWhiteSpace(styleName) Then
            id = CadastralLeaderStyle.getStyleId(db, styleName)
            If id.IsNull AndAlso File.Exists(templateDwg) Then
                CadastralLeaderStyle.copyStyleMLeaderDestDraw(templateDwg, styleName)
                id = CadastralLeaderStyle.getStyleId(db, styleName)
            End If
        End If
        style.IDLeaderStyle = If(id.IsNull, db.MLeaderstyle, id)
        Dim layer = contourStyle.NameLayer & "_текст"
        style.NameLayer = If(contourStyle.createLayer(layer).IsNull, "0", layer)
        Return style
    End Function

    ' Один результат пересечения — один новый объект. При выключенной выноске
    ' не загружаем её стиль и таблицу и не ищем выноски исходных участков.
    Private Shared Sub WriteClippedParcels(tr As Transaction, db As Database, parts As List(Of Polygon),
                                           settings As FormCreateCadastralObject)
        Dim template = settings.fileTemlateXML
        Dim contourStyle As New CadastralPolylineStyle With {
            .DBDrawing = db, .TemplateXML = template, .TemplateDWG = Path.ChangeExtension(template, ".dwg")}
        If Not contourStyle.createLineStyle(settings.arrayPropertiesZn) Then Throw New InvalidOperationException("Не удалось создать стиль контура.")
        Dim tableId = ManualTableId(settings.PS, template)
        Dim leaderStyle As CadastralLeaderStyle = Nothing
        Dim labelId As ObjectId = ObjectId.Null
        If settings.boolCreateMleader Then
            If String.IsNullOrWhiteSpace(settings.maskTextLeader) Then Throw New InvalidOperationException("Не выбрана маска выноски.")
            labelId = ManualTableId("PROJECT_LABEL", template)
            leaderStyle = NewParcelLeaderStyle(db, settings, contourStyle)
        End If

        Dim draw As New CreateDWGObject(db)
        Dim islandTableId = ObjectId.Null
        Dim groupId = If(settings.numberCounter > 0, settings.globalId, String.Empty)
        If settings.numberCounter > 0 AndAlso String.IsNullOrWhiteSpace(groupId) Then groupId = Guid.NewGuid().ToString()
        For index As Integer = 0 To parts.Count - 1
            Dim part = parts(index)
            Dim source = DirectCast(part.UserData, StructureElement)
            Dim number = If(settings.numberCounter > 0,
                            settings.numberParcel & "(" & (settings.numberCounter + index) & ")",
                            (settings.numberParcel + index).ToString())
            Dim area = CadastralTools.MathFunction.getAreaPolygon(part)
            Dim data As New StructureElement With {
                .Label = settings.nameCategory, .NameClassObject = StructureElement.classObject.TERRITORIAL_PLANNING,
                .TypeGeometry = StructureElement.typeGeometryObject.polygon, .NameTypeObject = settings.nameTypeObject,
                .TableObject = settings.nameTableZn, .Description = settings.nameObject,
                .TablePS = settings.PS, .IdStructure = groupId}
            Dim values = ClippedParcelValues(settings, source, data, number, area)
            data.KeyParameter = JsonValidator.convertDictionaryToJson(values)

            Dim islandIds As New List(Of ObjectId)
            Dim contour As Polyline = Nothing
            Dim created = draw.createPolylineByPolygon(part, contour, islandIds)
            If created Is Nothing OrElse created.ObjectId.IsNull OrElse islandIds.Count <> part.NumInteriorRings Then
                Throw New InvalidOperationException("Не удалось создать контур " & number)
            End If
            contour = DirectCast(tr.GetObject(created.ObjectId, OpenMode.ForWrite), Polyline)
            data.IdObject = contour.Handle.ToString()
            WriteManualProperties(tr, contour, data.TablePS, tableId, values)
            If Not FuncXRecords.setXRecords(contour, data, tr) Then Throw New InvalidOperationException("Не записан Xrecord контура " & number)
            contourStyle.setStyle(contour)

            For j As Integer = 0 To islandIds.Count - 1
                If islandTableId.IsNull Then islandTableId = ManualTableId("CADASTRAL_OSTROV", template)
                Dim ring = DirectCast(tr.GetObject(islandIds(j), OpenMode.ForWrite), Polyline)
                Dim ringNumber = (j + 1).ToString()
                Dim island = CadastralTools.CadastralOstrov.getProjectOstrovXData(data, ringNumber)
                Dim islandValues As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
                    {"LABEL", island.Description}, {"ConditionalNumber", ringNumber}, {"LOCALID", island.IdElement},
                    {"ParentDesk", data.Description}, {"ParentNameType", data.Description}, {"IDKOUNTER", data.IdElement}}
                WriteManualProperties(tr, ring, island.TablePS, islandTableId, islandValues)
                If Not FuncXRecords.setXRecords(ring, island, tr) Then Throw New InvalidOperationException("Не записан островок контура " & number)
                contourStyle.setStyle(ring)
            Next

            If Not settings.boolCreateMleader Then Continue For
            Dim text = ClippedParcelText(settings.maskTextLeader, values)
            Dim pt = part.InteriorPoint
            Dim leader = draw.createLeader(New Point3d(pt.X, pt.Y, 0), text, contour.GeometricExtents.MaxPoint,
                                           leaderStyle.IDLeaderStyle)
            If leader Is Nothing OrElse leader.ObjectId.IsNull Then Throw New InvalidOperationException("Не создана выноска контура " & number)
            leader = DirectCast(tr.GetObject(leader.ObjectId, OpenMode.ForWrite), MLeader)
            leaderStyle.setLeaderStyle(leader)
            WriteManualLeader(tr, leader, data, Nothing, settings.deskLeader, settings.maskTextLeader, template, labelId)
        Next
    End Sub
End Class
