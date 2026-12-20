Imports System.IO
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
        Dim dictionaryPropertiesObject As Dictionary(Of String, String) = formCreateParcels.resultDictionary
        Dim arrayPropertyObject As String(,) = formCreateParcels.arrayPropertiesZn
        Dim arrayPropertiesLeader As String(,) = formCreateParcels.arrayPropertiesLeader
        Dim nameObject As CadastralTools.StructureElement.nameObject = formCreateParcels.nameTypeObject
        Dim typeGeometryObject As StructureElement.typeGeometryObject = formCreateParcels.typeGeometry
        Dim deskObject As String = formCreateParcels.nameObject
        Dim deskLeader As String = formCreateParcels.deskLeader
        Dim maskLeader As String = formCreateParcels.maskTextLeader
        Dim nameTableObject As String = formCreateParcels.nameTableZn
        Dim PS As String = formCreateParcels.PS
        Dim globalID As String = ""
        If numberCounter > 0 Then
            globalID = Guid.NewGuid.ToString
        End If
        Dim boolCreateMleader As Boolean = formCreateParcels.boolCreateMleader
        If dictionaryPropertiesObject.Count > 0 Then
            If arrayPropertyObject.Length > 0 Then
                '=========================================================================================================================
                'назначаем стиль объекту
                Dim styleObject As CadastralPolylineStyle = New CadastralPolylineStyle()
                styleObject.DBDrawing = db
                styleObject.TemplateXML = fileTemlateXML1
                styleObject.TemplateDWG = fileTemplateDWG
                Dim arrayProperties As String(,) = {}
                styleObject.createLineStyle(arrayPropertyObject)
                '=========================================================================================================================
                'PS
                Dim arrayPropertiesPs As String(,) = {}
                Dim IDPSTable As ObjectId = FuncPropertySet.FuncReturnIDDictSetProperties(PS)
                If IsNothing(IDPSTable) = True Then
                    Dim boolFindPS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(fileTemlateXML1, PS, arrayPropertiesPs)
                    If arrayPropertiesPs.Length > 0 Then
                        IDPSTable = FuncPropertySet.FuncCreatedSetProperties(PS, arrayPropertiesPs)
                    End If
                ElseIf IDPSTable.IsNull = True Then
                    Dim boolFindPS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(fileTemlateXML1, PS, arrayPropertiesPs)
                    If arrayPropertiesPs.Length > 0 Then
                        IDPSTable = FuncPropertySet.FuncCreatedSetProperties(PS, arrayPropertiesPs)
                    End If
                End If
                '===========================================================================================================================
                Dim formatLeader As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesLeader, "NOTE")
                Dim cadastralNetSuit As CadastralTools.FuncNetTopologySuite = New CadastralTools.FuncNetTopologySuite
                Dim localClassTopology As FuncNetTopologySuite = New FuncNetTopologySuite()
                Dim classDrawObject As CreateDWGObject = New CreateDWGObject(db)
                '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                'выбираем объекты
                Dim tr As Transaction = db.TransactionManager.StartTransaction()
                Using tr
                    Try
                        If typeGeometryObject = StructureElement.typeGeometryObject.polygon Or typeGeometryObject = StructureElement.typeGeometryObject.polyline Then
                            Dim acSSPrompt As PromptSelectionResult
                            Dim acSSet1 As SelectionSet = Nothing
                            acSSPrompt = ed.GetSelection() 'выбираем контура
                            If acSSPrompt.Status = Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then
                                acSSet1 = acSSPrompt.Value
                            Else
                                Exit Sub
                            End If
                            Dim listSelectParcels As New List(Of Geometry)
                            'перебираем выбранные элементы
                            For Each acSSObj As ObjectId In acSSet1.GetObjectIds()
                                If Not IsDBNull(acSSObj) Then
                                    Dim selectEntity As Autodesk.AutoCAD.DatabaseServices.Entity = tr.GetObject(acSSObj, OpenMode.ForWrite)
                                    If Not IsDBNull(selectEntity) Then
                                        If TypeOf selectEntity Is Polyline Then
                                            Dim plineParcels As Polyline = selectEntity
                                            'обрабатываем полигон
                                            If typeGeometryObject = StructureElement.typeGeometryObject.polygon Then
                                                If plineParcels.NumberOfVertices > 2 Then
                                                    Dim polygon As NetTopologySuite.Geometries.Polygon = localClassTopology.CreatePolygon(plineParcels)
                                                    If IsNothing(polygon) = False Then
                                                        polygon = CadastralTools.FuncNetTopologySuite.RemoveDuplicateVertices(polygon, 0.01)
                                                        If polygon.Coordinates.Length > 2 Then
                                                            polygon.UserData = selectEntity.Handle.ToString
                                                            listSelectParcels.Add(polygon)
                                                        End If
                                                    End If
                                                End If
                                            ElseIf typeGeometryObject = StructureElement.typeGeometryObject.polyline Then
                                                If plineParcels IsNot Nothing AndAlso plineParcels.NumberOfVertices > 1 Then
                                                    Dim cadastralLine As NetTopologySuite.Geometries.LineString = localClassTopology.CreateLineString(plineParcels)
                                                    If cadastralLine IsNot Nothing AndAlso Not cadastralLine.IsEmpty AndAlso cadastralLine.Length > 0 Then
                                                        ' Создаем полилинию (если нужно)
                                                        cadastralLine = CadastralTools.FuncNetTopologySuite.RemoveDuplicateVertices(cadastralLine, 0.01)
                                                        If cadastralLine.Coordinates.Length > 1 Then
                                                            cadastralLine.UserData = selectEntity.Handle.ToString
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
                            If listSelectParcels.Count > 1 Then
                                listSelectParcels = cadastralNetSuit.SortByNearestNeighborFirstElement(listSelectParcels)
                            End If
                            '=======================================================================================================================
                            'делаем оформление
                            If listSelectParcels.Count > 0 Then
                                For Each cadastralPoly As Geometry In listSelectParcels
                                    Dim handleStr As String = cadastralPoly.UserData
                                    Dim idPolyline As ObjectId = AcadFunction.FuncReturnObjectID(handleStr)
                                    Dim polyline As Polyline = Nothing
                                    If IsNothing(idPolyline) = False Then
                                        If idPolyline.IsNull = False Then
                                            polyline = tr.GetObject(idPolyline, OpenMode.ForWrite)
                                        End If
                                    End If
                                    If IsNothing(polyline) = False Then
                                        'точка вставки мультивыноски
                                        Dim innerPoint As NetTopologySuite.Geometries.Point = Nothing
                                        If TypeOf cadastralPoly Is Polygon Then
                                            'ищем внутреннюю точку
                                            If boolCreateMleader = True Then
                                                innerPoint = cadastralNetSuit.GetInteriorPoint(cadastralPoly)
                                            End If
                                            If dictionaryPropertiesObject.ContainsKey("Area") = True Then
                                                dictionaryPropertiesObject.Item("Area") = Math.Round(polyline.Area, 0)
                                            ElseIf dictionaryPropertiesObject.ContainsKey("KeyParameter") = True Then
                                                dictionaryPropertiesObject.Item("KeyParameter") = Math.Round(cadastralPoly.Area, 0)
                                            End If
                                        ElseIf typeGeometryObject = StructureElement.typeGeometryObject.polyline Then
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
                                            If dictionaryPropertiesObject.ContainsKey("Lenght") = True Then
                                                dictionaryPropertiesObject.Item("Lenght") = Math.Round(cadastralPoly.Length, 2)
                                            ElseIf dictionaryPropertiesObject.ContainsKey("KeyParameter") = True Then
                                                dictionaryPropertiesObject.Item("KeyParameter") = Math.Round(cadastralPoly.Length, 2)
                                            End If
                                        End If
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
                                        If dictionaryPropertiesObject.ContainsKey("LOCALID") = True Then
                                            dictionaryPropertiesObject.Item("LOCALID") = Guid.NewGuid.ToString
                                        End If
                                        If dictionaryPropertiesObject.ContainsKey("GLOBALID") = True Then
                                            dictionaryPropertiesObject.Item("GLOBALID") = globalID
                                        End If
                                        'формируем свойства объекта
                                        Dim keyParamObject As String = CadastralTools.JsonValidator.convertDictionaryToJson(dictionaryPropertiesObject)
                                        Dim dataCadastralObject As CadastralTools.StructureElement = New CadastralTools.StructureElement
                                        dataCadastralObject.Label = formCreateParcels.nameCategory
                                        dataCadastralObject.NameClassObject = CadastralTools.StructureElement.classObject.TERRITORIAL_PLANNING
                                        dataCadastralObject.TypeGeometry = formCreateParcels.typeGeometry
                                        dataCadastralObject.NameTypeObject = nameObject
                                        dataCadastralObject.TableObject = nameTableObject
                                        dataCadastralObject.Description = deskObject
                                        dataCadastralObject.KeyParameter = keyParamObject
                                        dataCadastralObject.TablePS = formCreateParcels.PS
                                        dataCadastralObject.IdStructure = globalID
                                        dataCadastralObject.IdElement = Guid.NewGuid.ToString
                                        dataCadastralObject.IdObject = cadastralPoly.UserData
                                        'записываем кадастровые данные
                                        Dim boolWriteDataOstriv As Boolean = FuncXRecords.setXRecords(polyline, dataCadastralObject)
                                        If IsNothing(IDPSTable) = False Then
                                            If IDPSTable.IsNull = False Then
                                                Dim boolPSObject As Boolean = FuncPropertySet.FuncAddDataSetProperties(polyline, IDPSTable)
                                                If boolPSObject = True Then
                                                    Dim boolRec As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(polyline, dataCadastralObject)
                                                End If
                                            End If
                                        End If
                                        styleObject.setStyle(polyline)
                                    End If
                                Next
                                '=========================================================================================================================
                                'рисуем выноску
                                '=========================================================================================================================
                                If formCreateParcels.boolCreateMleader = True Then
                                    'назначаем стиль выноске
                                    Dim styleLeaderObject As CadastralLeaderStyle = New CadastralLeaderStyle()
                                    styleLeaderObject.TemplateXML = fileTemlateXML1
                                    styleLeaderObject.TemplateDWG = fileTemplateDWG
                                    styleLeaderObject.DBDrawing = db
                                    styleLeaderObject.Label = formCreateParcels.labelMLeader
                                    Dim nameStyleLeader As String = formCreateParcels.nameStyleLeader
                                    'PS
                                    Dim arrayPropertiesLabelPS As String(,) = {}
                                    Dim boolFindLabelPS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(fileTemlateXML1, "PROJECT_LABEL", arrayPropertiesLabelPS)
                                    Dim IDLabelPSTable As ObjectId = Nothing
                                    If arrayPropertiesLabelPS.Length > 0 Then
                                        IDLabelPSTable = FuncPropertySet.FuncCreatedSetProperties("PROJECT_LABEL", arrayPropertiesLabelPS)
                                    End If
                                    '=======================================================================================================================
                                    Dim boolCopyStyle As String = CadastralLeaderStyle.copyStyleMLeaderDestDraw(fileTemplateDWG, nameStyleLeader)
                                    '=======================================================================================================================
                                    Dim leaderLayer As String = styleObject.NameLayer & "_текст"
                                    Dim idLayer As ObjectId = styleObject.createLayer(leaderLayer)
                                    If IsNothing(idLayer) = True Then
                                        leaderLayer = "0"
                                    End If
                                    If idLayer.IsNull = True Then
                                        leaderLayer = "0"
                                    End If
                                    For Each cadastralPoly As Geometry In listSelectParcels

                                    Next

                                    '===============================================================
                                    'вторая точка
                                    'Dim pointBound As Extents3d = Polyline.Bounds
                                    'Dim maskLabel As String = ""
                                    'Dim strNoteLeader As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesLeader, "Note")
                                    'If strNoteLeader.Trim.Length > 0 Then
                                    '    conditionalParcel = CadastralTools.DataFormatting.getTextLeader(strNoteLeader, dictionaryPropertiesObject, maskLabel)
                                    '    If conditionalParcel.Trim.Length > 0 Then
                                    '        Dim leaderObject As MLeader = classDrawObject.createLeader(New Point3d(innerPoint.X, innerPoint.Y, 0), conditionalParcel, pointBound.MaxPoint)
                                    '        If IsNothing(leaderObject) = False Then
                                    '            styleLeaderObject.setLeaderStyle(leaderObject)
                                    '            Dim createXdata As StructureElement = CadastralTools.CadastralLeader.getLeaderXData(dataCadastralObject, deskLeader, maskLabel, fileTemlateXML1)
                                    '            Dim boolWriteDataLeader As Boolean = FuncXRecords.setXRecords(leaderObject, createXdata)
                                    '            If IsNothing(IDLabelPSTable) = False Then
                                    '                'формируем новый массив для Xrecords
                                    '                Dim ArrayDataObj As String(,) = Nothing
                                    '                ReDim ArrayDataObj(2, 4)
                                    '                'условный номер
                                    '                ArrayDataObj(0, 0) = "PROJECT_LABEL"
                                    '                ArrayDataObj(1, 0) = "LABEL"
                                    '                ArrayDataObj(2, 0) = deskLeader
                                    '                'условный номер
                                    '                ArrayDataObj(0, 1) = "PROJECT_LABEL"
                                    '                ArrayDataObj(1, 1) = "PARENTID"
                                    '                ArrayDataObj(2, 1) = dataCadastralObject.IdElement
                                    '                'id контура
                                    '                ArrayDataObj(0, 2) = "PROJECT_LABEL"
                                    '                ArrayDataObj(1, 2) = "MASK"
                                    '                ArrayDataObj(2, 2) = maskLabel
                                    '                'локальный id
                                    '                ArrayDataObj(0, 3) = "PROJECT_LABEL"
                                    '                ArrayDataObj(1, 3) = "LOCALID"
                                    '                ArrayDataObj(2, 3) = Guid.NewGuid.ToString
                                    '                'примечание
                                    '                ArrayDataObj(0, 4) = "PROJECT_LABEL"
                                    '                ArrayDataObj(1, 4) = "NOTE"
                                    '                ArrayDataObj(2, 4) = ""
                                    '                If IsNothing(IDLabelPSTable) = False Then
                                    '                    If IDLabelPSTable.IsNull = False Then
                                    '                        Dim boolADDPSTBL As Boolean = FuncPropertySet.FuncAddDataSetProperties(leaderObject, IDLabelPSTable)
                                    '                        If boolADDPSTBL = True Then
                                    '                            Dim boolADDPSData As Boolean = FuncPropertySet.FuncWriteAllDataSetProperties(leaderObject, ArrayDataObj)
                                    '                        End If
                                    '                    End If
                                    '                End If
                                    '            End If
                                    '        End If
                                    '    End If
                                    'End If
                                End If

                            End If
                        End If
                    Catch ex As System.Exception
                        MsgBox(ex.Message.ToString)
                        tr.Abort()
                    End Try
                    tr.Commit()
                End Using
            End If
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
        Dim putchTemplateDwg As String = IO.Path.ChangeExtension(putchTemplateXML, ".dwg")
        If File.Exists(putchTemplateDwg) = False Then
            MsgBox("Шаблон dwg не найден. Макро прервано")
            Exit Sub
        End If
        '=========================================================================================================================
        'PS
        Dim arrayPropertiesPs As String(,) = {}
        Dim PS As String = "CADASTRAL_OSTROV"
        Dim IDPSTable As ObjectId = FuncPropertySet.FuncReturnIDDictSetProperties(PS)
        If IsNothing(IDPSTable) = True Then
            Dim boolFindPS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(putchTemplateXML, PS, arrayPropertiesPs)
            If arrayPropertiesPs.Length > 0 Then
                IDPSTable = FuncPropertySet.FuncCreatedSetProperties(PS, arrayPropertiesPs)
            End If
        ElseIf IDPSTable.IsNull = True Then
            Dim boolFindPS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(putchTemplateXML, PS, arrayPropertiesPs)
            If arrayPropertiesPs.Length > 0 Then
                IDPSTable = FuncPropertySet.FuncCreatedSetProperties(PS, arrayPropertiesPs)
            End If
        End If
        If IsNothing(IDPSTable) = False Then
            If IDPSTable.IsNull = False Then
                Dim cadastralNetTopoSuite As CadastralTools.FuncNetTopologySuite = New CadastralTools.FuncNetTopologySuite
                Dim acadNetTopoSuite As FuncNetTopologySuite = New FuncNetTopologySuite()
                Dim classDrawObject As CreateDWGObject = New CreateDWGObject(db)
                Dim tr As Transaction = db.TransactionManager.StartTransaction()
                Using tr
                    Try
                        Dim acBlkTbl As BlockTable = tr.GetObject(db.BlockTableId, OpenMode.ForRead)
                        Dim acBlkTblRec As BlockTableRecord = tr.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForWrite)
                        Dim per As PromptEntityResult = ed.GetEntity("Выберите контур к которому будет добавлен островок: ")
                        If per.Status <> Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then
                            MsgBox("Прервано пользователем.")
                            Exit Sub
                        End If
                        'выбор полигона которому принадлежит этот островок
                        Dim selectParentObject As Autodesk.AutoCAD.DatabaseServices.Entity = tr.GetObject(per.ObjectId, OpenMode.ForWrite) 'ссылка на объект
                        If TypeOf selectParentObject Is Polyline Then
                            Dim parentPolyline As Polyline = selectParentObject
                            Dim dataParent As StructureElement = Nothing
                            Dim boolReadData As Boolean = FuncXRecords.getXRecords(parentPolyline, dataParent)
                            If IsNothing(dataParent) = True Then
                                MsgBox("Выберите объект с присвоенными кадастрвыми данными")
                                Exit Sub
                            End If
                            'стиль из выбраной родительской полилинии
                            Dim lineStyle As CadastralPolylineStyle = New CadastralPolylineStyle(parentPolyline)
                            lineStyle.DBDrawing = db
                            'ищем уже существующие островки
                            Dim listOutObject As List(Of Dictionary(Of Integer, StructureElement)) = SelectCadastralObject.getCadastralPolygonByOutCounter(parentPolyline)
                            Dim dictOstrov As Dictionary(Of Integer, StructureElement) = listOutObject(0)
                            Dim listPolygonRing As List(Of Polygon) = New List(Of Polygon)
                            If dictOstrov.Count > 0 Then
                                For i As Integer = 0 To dictOstrov.Count - 1
                                    Dim tempDataOstrov As StructureElement = dictOstrov.ElementAt(i).Value
                                    Dim hgObject As String = tempDataOstrov.IdObject
                                    Dim idPolyLineRing As ObjectId = AcadFunction.FuncReturnObjectID(hgObject)
                                    'пропускаем кольца с устаревшим handle (объект стерт или чертеж пересохранен)
                                    If idPolyLineRing.IsNull Then Continue For
                                    Dim plineRing As Polyline = TryCast(tr.GetObject(idPolyLineRing, OpenMode.ForRead), Polyline)
                                    If IsNothing(plineRing) Then Continue For
                                    Dim ringPolygon As NetTopologySuite.Geometries.Polygon = acadNetTopoSuite.CreatePolygon(plineRing)
                                    If IsNothing(ringPolygon) Then Continue For
                                    ringPolygon.UserData = tempDataOstrov
                                    listPolygonRing.Add(ringPolygon)
                                Next
                            End If
                            'еще одна проверка исходной выбранной полилинии
                            If IsNothing(dataParent) = False And IsNothing(parentPolyline) = False Then
                                Dim parentID As String = dataParent.IdElement
                                Dim deskParent As String = dataParent.Description
                                Dim tableZn As String = dataParent.TableObject
                                'преобразовываем полилинию в полигон
                                Dim parentPolygon As NetTopologySuite.Geometries.Polygon = acadNetTopoSuite.CreatePolygon(parentPolyline)
                                '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                                'выбираем островки
                                Dim acSSPrompt As PromptSelectionResult
                                Dim acSSet1 As SelectionSet = Nothing
                                acSSPrompt = ed.GetSelection() 'выбираем контура
                                If acSSPrompt.Status = Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then
                                    acSSet1 = acSSPrompt.Value
                                Else
                                    MsgBox("Прервано пользователем.")
                                    Exit Sub
                                End If
                                For Each acSSObj As ObjectId In acSSet1.GetObjectIds()
                                    If Not IsDBNull(acSSObj) Then
                                        Dim acEnt As Autodesk.AutoCAD.DatabaseServices.Entity = tr.GetObject(acSSObj, OpenMode.ForWrite)
                                        If TypeOf (acEnt) Is Polyline Then
                                            Dim plineOstrov As Polyline = acEnt
                                            If plineOstrov.NumberOfVertices > 2 Then
                                                If plineOstrov.Area > 0 Then
                                                    Dim ostrovPolygon As NetTopologySuite.Geometries.Polygon = acadNetTopoSuite.CreatePolygon(plineOstrov)
                                                    ostrovPolygon = cadastralNetTopoSuite.RemoveDuplicateVertices(ostrovPolygon, 0.01)
                                                    ostrovPolygon = cadastralNetTopoSuite.ReversePolygonPreserveOrientation(ostrovPolygon)
                                                    If ostrovPolygon.Coordinates.Count > 2 Then
                                                        If ostrovPolygon.Area > 0 Then
                                                            Dim boolUnionPolugon As Boolean = cadastralNetTopoSuite.CanUnion(parentPolygon, ostrovPolygon)
                                                            If boolUnionPolugon = True Then
                                                                listPolygonRing.Add(ostrovPolygon)
                                                            End If
                                                        End If
                                                    End If
                                                End If
                                            End If
                                        End If
                                    End If
                                Next
                                If listPolygonRing.Count > 2 Then
                                    'упорядочиваем полигоны
                                    listPolygonRing = cadastralNetTopoSuite.SortByNearestNeighbor(listPolygonRing)
                                End If
                                Dim numberOstrov As Integer = 1
                                Dim listIDRing As List(Of String) = New List(Of String)
                                For Each userPolygon As NetTopologySuite.Geometries.Polygon In listPolygonRing
                                    Dim dataStructureRing As StructureElement = userPolygon.UserData
                                    Dim plineRing As Polyline = Nothing
                                    If IsNothing(dataStructureRing) = False Then
                                        Dim hgObject As String = dataStructureRing.IdObject
                                        Dim idPolyLineRing As ObjectId = AcadFunction.FuncReturnObjectID(hgObject)
                                        'пропускаем кольца с устаревшим handle (объект стерт или чертеж пересохранен)
                                        If idPolyLineRing.IsNull Then Continue For
                                        plineRing = TryCast(tr.GetObject(idPolyLineRing, OpenMode.ForWrite), Polyline)
                                    Else
                                        plineRing = classDrawObject.createPolylineByPolygon(userPolygon)
                                    End If
                                    If IsNothing(plineRing) = False Then
                                        'формируем свойства объекта
                                        listIDRing.Add(plineRing.Id.ToString)
                                        Dim dataCadastralObject As CadastralTools.StructureElement = CadastralTools.CadastralOstrov.getProjectOstrovXData(dataParent, numberOstrov)
                                        Dim boolWriteDataOstriv As Boolean = FuncXRecords.setXRecords(plineRing, dataCadastralObject, CadastralTools.StructureElement.tableXRecords.PROJECT_STRUCTURES)
                                        lineStyle.setStyle(plineRing)
                                        parentPolygon = cadastralNetTopoSuite.AddPolygonAsHole(parentPolygon, userPolygon)
                                        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                                        'находим таблицу
                                        Dim boolPSTables As Boolean = FuncPropertySet.FuncFindPSetTable(plineRing, PS)
                                        If boolPSTables = True Then
                                            Dim boolADDDATA As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(plineRing, dataCadastralObject)
                                        Else
                                            Dim boolADDPSTBL As Boolean = FuncPropertySet.FuncAddDataSetProperties(plineRing, IDPSTable)
                                            Dim boolADDPSData As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(plineRing, dataCadastralObject)
                                        End If
                                        numberOstrov += 1
                                    End If
                                Next
                                Dim rezArea As Double = Math.Round(parentPolygon.Area, 0)
                                Dim keyParamCounter = CadastralTools.JsonValidator.SetJsonFieldValue(dataParent.KeyParameter, "Area", rezArea)
                                dataParent.KeyParameter = keyParamCounter
                                Dim boolNewData As Boolean = FuncXRecords.setXRecords(parentPolyline, dataParent, CadastralTools.StructureElement.tableXRecords.PROJECT_STRUCTURES)
                                'находим метку
                                Dim parentLeader As StructureElement = SelectCadastralObject.getCadastralLeaderByOutCounter(parentPolyline)
                                If IsNothing(parentLeader) = False Then
                                    Dim hgMLeader As String = parentLeader.IdObject
                                    Dim idMLeader As ObjectId = AcadFunction.FuncReturnObjectID(hgMLeader)
                                    If idMLeader.IsNull = False Then
                                        Dim acMleader As MLeader = TryCast(tr.GetObject(idMLeader, OpenMode.ForWrite), MLeader)
                                        'объект метки должен быть мультивыноской и содержать текст
                                        If IsNothing(acMleader) = False Then
                                            If IsNothing(acMleader.MText) = False Then
                                                Dim acMtext As String = acMleader.MText.Contents
                                                '============================================================================================
                                                'разбираем строку
                                                If acMleader.HasFields = True Then
                                                    Dim id As ObjectId = acMleader.GetField() 'смотрим старый атрибут
                                                    Dim fd As Field = tr.GetObject(id, OpenMode.ForWrite) 'читаем его
                                                    Dim CodStrFiled As String = fd.GetFieldCode 'получаем код поля
                                                    If CodStrFiled.IndexOf("Area") > -1 Then
                                                        Dim fstr As String = CadastralTools.CadastralLeader.getAreaCadastralObject(parentPolyline.Id.ToString, listIDRing)
                                                        'заменяем старое выражение площади между словами "Площадь" и "кв" на новое
                                                        Dim matchArea As Match = Regex.Match(CodStrFiled, "Площадь.*?кв")
                                                        If matchArea.Success Then
                                                            Dim newFieldCode As String = CodStrFiled.Substring(0, matchArea.Index) &
                                                                                        "Площадь " & fstr & " кв" &
                                                                                        CodStrFiled.Substring(matchArea.Index + matchArea.Length)
                                                            fd.SetFieldCode(newFieldCode)
                                                            fd.Evaluate()
                                                        End If
                                                    End If
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                            End If
                        End If
                        tr.Commit()
                    Catch ex As System.Exception
                        MsgBox("Ошибка при добавлении островка: " & ex.Message)
                    End Try
                End Using
            End If
        End If
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'добавить контур к участку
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
        Dim putchTemplateDwg As String = IO.Path.ChangeExtension(putchTemplateXML, ".dwg")
        If File.Exists(putchTemplateDwg) = False Then
            MsgBox("Шаблон dwg не найден. Макро прервано")
            Exit Sub
        End If
        'активируем topologyNET
        Dim cadastralNetTopoSuite As CadastralTools.FuncNetTopologySuite = New CadastralTools.FuncNetTopologySuite
        Dim acadNetTopoSuite As FuncNetTopologySuite = New FuncNetTopologySuite()
        Dim classDrawObject As CreateDWGObject = New CreateDWGObject(db)
        'получаем все объекты с активного чертежа
        Dim listCadastralObject As List(Of StructureElement) = SelectCadastralObject.getCadastralObject(db)
        'открываем транзакцию для выбора объектов
        Dim tr As Transaction = db.TransactionManager.StartTransaction()
        Using tr
            Dim acBlkTbl As BlockTable = tr.GetObject(db.BlockTableId, OpenMode.ForRead)
            Dim acBlkTblRec As BlockTableRecord = tr.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForWrite)
            Dim per As PromptEntityResult = ed.GetEntity("Выберите объект к которому необходимо добавить контур: ")
            If per.Status = Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then
                Dim selectParentObject As Autodesk.AutoCAD.DatabaseServices.Entity = tr.GetObject(per.ObjectId, OpenMode.ForWrite) 'ссылка на объект
                If TypeOf selectParentObject Is Polyline Then
                    Dim parentPolyline As Polyline = selectParentObject
                    Dim dataParentParcel As StructureElement = Nothing
                    Dim boolReadData As Boolean = FuncXRecords.getXRecords(parentPolyline, dataParentParcel)
                    If IsNothing(dataParentParcel) = True Then
                        tr.Abort()
                        MsgBox("Выберите объект с присвоенными кадастрвыми данными.")
                        Exit Sub
                    End If
                    'выбираем подобные объекты в чертеже
                    Dim deskSelectObject As String = dataParentParcel.Description 'описание объекта
                    Dim keyParamSelectObject As String = dataParentParcel.KeyParameter
                    Dim nameTablePS As String = dataParentParcel.TablePS
                    Dim idStructure As String = dataParentParcel.IdStructure
                    'читаем PS это приоритет
                    Dim IDLabelPSTable As ObjectId = FuncPropertySet.FuncReturnIDDictSetProperties(nameTablePS)
                    Dim conditionalParentParcel As String = FuncPropertySet.FuncReadValueSetProperties(parentPolyline, "ConditionalNumber", nameTablePS)
                    Dim numberParentParcel As Integer = 1
                    Dim startNumberCounter As Integer = 0
                    'номер объекта (участка) может быть пустым, тогда читаем его из StructureElement.KeyParameter
                    If conditionalParentParcel.Trim.Length = 0 Then
                        Dim dictionaryDataParent As Dictionary(Of String, Object) = CadastralTools.JsonValidator.DeserializeJsonToDictionary(keyParamSelectObject)
                        If IsNothing(dictionaryDataParent) = False Then
                            If dictionaryDataParent.Count > 0 Then
                                If dictionaryDataParent.ContainsKey("ConditionalNumber") = True Then
                                    conditionalParentParcel = dictionaryDataParent.Item("ConditionalNumber")
                                    numberParentParcel = CadastralTools.DataFormatting.GetNumberBeforeParenthesis(conditionalParentParcel)
                                End If
                            End If
                        End If
                    Else
                        'читаем номер объекта (участка)
                        numberParentParcel = CadastralTools.DataFormatting.GetNumberBeforeParenthesis(conditionalParentParcel)
                    End If
                    If numberParentParcel = 0 Then numberParentParcel = 1
                    'преобразуем полилинию в полигон
                    Dim counterParentPolygon As NetTopologySuite.Geometries.Polygon = acadNetTopoSuite.CreatePolygon(parentPolyline)
                    '===============================================================================================================
                    'копируем стиль родительской полилинии для оформления контуров
                    Dim lineStyle As CadastralPolylineStyle = New CadastralPolylineStyle(parentPolyline)
                    lineStyle.DBDrawing = db
                    '==========================================================================================================================
                    'находим метку контура
                    Dim leaderCounter As MLeader = Nothing
                    Dim styleMleader As CadastralLeaderStyle = Nothing
                    Dim maskLeader As String = ""
                    Dim parentLeader As StructureElement = SelectCadastralObject.getCadastralLeaderByOutCounter(parentPolyline)
                    If IsNothing(parentLeader) = False Then
                        Dim hgMLeader As String = parentLeader.IdObject
                        Dim idMLeader As ObjectId = AcadFunction.FuncReturnObjectID(hgMLeader)
                        If IsNothing(idMLeader) = False Then
                            If idMLeader.IsNull = False Then
                                leaderCounter = TryCast(tr.GetObject(idMLeader, OpenMode.ForWrite), MLeader)
                                styleMleader = New CadastralLeaderStyle(leaderCounter)
                                maskLeader = FuncPropertySet.FuncReadValueSetProperties(parentPolyline, "MASK")
                            End If
                        End If
                        If maskLeader.Trim.Length = 0 Then
                            maskLeader = CadastralTools.JsonValidator.GetValueFromJson(parentLeader.KeyParameter, "MASK")
                        End If
                    End If
                    Dim listParemetersMask As List(Of String) = CadastralTools.DataFormatting.ExtractNamesInAngleBrackets(maskLeader)
                    '===========================================================================================================================
                    'находим все входящие контура
                    Dim dictCountersObject As Dictionary(Of Integer, StructureElement) = CadastralTools.SelectCadastralObject.getCountersCadastralObjectByNumber(numberParentParcel, deskSelectObject, listCadastralObject)
                    'проверяем словарь с найденными контурами
                    Dim newListCountersObject As New List(Of Geometry)
                    If dictCountersObject.Count > 0 Then
                        Dim pIntOpts As PromptStringOptions = New PromptStringOptions("")
                        pIntOpts.Message = vbCrLf & "Упорядочить заново объекты? "
                        pIntOpts.AllowSpaces = False
                        pIntOpts.Keywords.Add("Да")
                        pIntOpts.Keywords.Add("Нет")
                        pIntOpts.Keywords.Default = "Да"
                        Dim pIntRes As PromptResult = acDoc.Editor.GetString(pIntOpts)
                        If pIntRes.StringResult Like "Да" Then
                            For i As Integer = 0 To dictCountersObject.Count - 1
                                Dim polygonCounter As Polygon = FuncNetTopologySuite.getTopologyObject(dictCountersObject.ElementAt(i).Value)
                                polygonCounter.UserData = dictCountersObject.ElementAt(i).Value
                                newListCountersObject.Add(polygonCounter)
                            Next i
                        Else
                            For i As Integer = 0 To dictCountersObject.Count - 1
                                Dim tempNumberCounter As Integer = dictCountersObject.ElementAt(i).Key
                                If tempNumberCounter >= 10000000 Then
                                    tempNumberCounter = startNumberCounter + 1
                                Else
                                    startNumberCounter = tempNumberCounter
                                End If
                            Next i
                            Dim polygonCounter As Polygon = FuncNetTopologySuite.getTopologyObject(dictCountersObject.ElementAt(0).Value)
                            polygonCounter.UserData = dictCountersObject.ElementAt(0).Value
                            newListCountersObject.Add(polygonCounter)
                        End If
                    End If
                    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                    'выбираем новые контура (дополнительные)
                    If dictCountersObject.Count > 0 Then
                        Dim acSSPrompt As PromptSelectionResult = ed.GetSelection() 'выбираем контура
                        Dim acSSet1 As SelectionSet = Nothing
                        If acSSPrompt.Status = Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then
                            acSSet1 = acSSPrompt.Value
                        Else
                            MsgBox("Прервано пользователем.")
                            tr.Abort()
                            Exit Sub
                        End If
                        Dim listCounter As New List(Of Geometry)
                        For Each acSSObj As ObjectId In acSSet1.GetObjectIds()
                            If Not IsDBNull(acSSObj) Then
                                Dim acEnt As Autodesk.AutoCAD.DatabaseServices.Entity = tr.GetObject(acSSObj, OpenMode.ForWrite)
                                If TypeOf (acEnt) Is Polyline Then
                                    Dim plineCounter As Polyline = acEnt
                                    If dataParentParcel.TypeGeometry = StructureElement.typeGeometryObject.polygon Then
                                        If plineCounter.NumberOfVertices > 2 Then
                                            If plineCounter.Area > 0 Then
                                                Dim counterPolygon As NetTopologySuite.Geometries.Polygon = acadNetTopoSuite.CreatePolygon(plineCounter)
                                                counterPolygon = cadastralNetTopoSuite.RemoveDuplicateVertices(counterPolygon, 0.01)
                                                counterPolygon = cadastralNetTopoSuite.ReversePolygonPreserveOrientation(counterPolygon)
                                                If counterPolygon.Coordinates.Count > 2 Then
                                                    If counterPolygon.Area > 0 Then
                                                        counterPolygon.UserData = plineCounter.ObjectId
                                                        newListCountersObject.Add(counterPolygon)
                                                    End If
                                                End If
                                            End If
                                        End If
                                    ElseIf dataParentParcel.TypeGeometry = StructureElement.typeGeometryObject.line Then
                                        Dim cadastralLine As NetTopologySuite.Geometries.LineString = acadNetTopoSuite.CreateLineString(plineCounter)
                                        If cadastralLine IsNot Nothing AndAlso Not cadastralLine.IsEmpty AndAlso cadastralLine.Length > 0 Then
                                            cadastralLine = cadastralNetTopoSuite.RemoveDuplicateVertices(cadastralLine, 0.01)
                                            If cadastralLine.Coordinates.Count > 2 Then
                                                If cadastralLine.Area > 0 Then
                                                    cadastralLine.UserData = plineCounter.ObjectId
                                                    newListCountersObject.Add(cadastralLine)
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                            End If
                        Next
                        'упорядочиваем полигоны
                        If listCounter.Count > 2 Then
                            'упорядочиваем полигоны
                            newListCountersObject = cadastralNetTopoSuite.SortByNearestNeighbor(newListCountersObject)
                        End If
                        '======================================================================================================================
                        'создаем контура
                        Dim numberCounter As Integer = 1
                        For Each topoObject As NetTopologySuite.Geometries.Geometry In newListCountersObject
                            Dim dataCounter As StructureElement = topoObject.UserData
                            Dim polylineCounter As Polyline = Nothing
                            If IsNothing(dataCounter) = False Then
                                Dim hgPline As String = dataCounter.IdObject
                                Dim idPline As ObjectId = AcadDataBase.getObjectIDByHandle(hgPline)
                                If IsNothing(idPline) = False Then
                                    If idPline.IsNull = False Then
                                        polylineCounter = tr.GetObject(idPline, OpenMode.ForWrite)
                                    End If
                                End If
                            Else
                                dataCounter = New StructureElement(dataParentParcel)
                            End If
                            If polylineCounter.Id.IsNull OrElse polylineCounter.Id.IsErased Then
                                polylineCounter = Nothing
                            End If
                            If IsNothing(polylineCounter) Then
                                Dim keyParamCounter As String = dataCounter.KeyParameter
                                If TypeOf topoObject Is NetTopologySuite.Geometries.Polygon Then
                                    'находим внутренние кольца
                                    Dim polygonCounter As NetTopologySuite.Geometries.Polygon = SelectCadastralObject.getCadastralPolygonWithHoles(polylineCounter)
                                    Dim areaCounter As Double = CadastralTools.MathFunction.getAreaPolygon(polygonCounter)
                                    If CadastralTools.JsonValidator.GetValueFromJson(keyParamSelectObject, "Area") = True Then
                                        keyParamCounter = CadastralTools.JsonValidator.SetJsonFieldValue(keyParamCounter, "Area", Math.Round(areaCounter, 0))
                                    End If
                                End If
                                If CadastralTools.JsonValidator.GetValueFromJson(keyParamSelectObject, "ConditionalNumber") = True Then
                                    keyParamCounter = CadastralTools.JsonValidator.SetJsonFieldValue(keyParamCounter, "ConditionalNumber", numberParentParcel & "(" & numberCounter & ")")
                                End If
                                If CadastralTools.JsonValidator.GetValueFromJson(keyParamSelectObject, "Lenght") = True Then
                                    keyParamCounter = CadastralTools.JsonValidator.SetJsonFieldValue(keyParamCounter, "Lenght", Math.Round(polylineCounter.Area, 0))
                                End If
                                dataCounter.KeyParameter = keyParamCounter
                                Dim boolWriteDataCounter As Boolean = FuncXRecords.setXRecords(polylineCounter, dataCounter, StructureElement.tableXRecords.PROJECT_STRUCTURES)
                                lineStyle.setStyle(polylineCounter)
                                If IsNothing(IDLabelPSTable) = False Then
                                    If IDLabelPSTable.IsNull = False Then
                                        Dim boolADDPSTBL As Boolean = FuncPropertySet.FuncAddDataSetProperties(polylineCounter, IDLabelPSTable)
                                        If boolADDPSTBL = True Then
                                            Dim boolADDPSData As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(polylineCounter, dataCounter)
                                        End If
                                    End If
                                End If
                                'делаем обновление метки
                                If IsNothing(styleMleader) = False Then
                                    'ищем существующую метку







                                End If
                                numberCounter += 1
                            End If
                        Next
                    End If
                End If
            End If
            tr.Commit()
        End Using
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        'меняем метку
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        'формируем строку подписи
        '===============================================================================================================
        'If boolDrawMLeader = True Then
        '                                    '===============================================================================================================
        '                                    'формируем строку подписы
        '                                    Dim ParcelNumerator As String = ""
        '                                    Dim ParcelDenumerator As String = ""
        '                                    If numerator.IndexOf("ConditionalNumber") > -1 Then
        '                                        ParcelNumerator = numerator.Replace("<ConditionalNumber>", oboznZU)
        '                                    End If
        '                                    If denumerator.IndexOf("ConditionalNumber") > -1 Then
        '                                        ParcelDenumerator = denumerator.Replace("<ConditionalNumber>", oboznZU)
        '                                    End If

        '                                    If numerator.IndexOf("Name") > -1 Then
        '                                        ParcelNumerator = numerator.Replace("<Description>", DeskDercel)
        '                                    End If
        '                                    If denumerator.IndexOf("Name") > -1 Then
        '                                        ParcelDenumerator = denumerator.Replace("<Description>", DeskDercel)
        '                                    End If

        '                                    If numerator.IndexOf("KeyParameter") > -1 Then
        '                                        ParcelNumerator = numerator.Replace("<KeyParameter>", keyParam)
        '                                    End If
        '                                    If denumerator.IndexOf("KeyParameter") > -1 Then
        '                                        ParcelDenumerator = denumerator.Replace("<KeyParameter>", keyParam)
        '                                    End If

        '                                    If numerator.IndexOf("TypeWork") > -1 Then
        '                                        ParcelNumerator = numerator.Replace("<TypeWork>", workType)
        '                                    End If
        '                                    If denumerator.IndexOf("TypeWork") > -1 Then
        '                                        ParcelDenumerator = denumerator.Replace("<TypeWork>", workType)
        '                                    End If

        '                                    If numerator.IndexOf("Area") > -1 Then
        '                                        Dim StrId As Long = PlineCounter.Id.OldIdPtr
        '                                        Dim AreaStr As String = "%<\AcObjProp Object(%<\_ObjId " & StrId & ">%).Area \f " & """" & "%lu2%pr0" & """" & ">%"
        '                                        ParcelNumerator = numerator.Replace("<Area>", AreaStr)
        '                                    End If
        '                                    If denumerator.IndexOf("Area") > -1 Then
        '                                        Dim StrId As Long = PlineCounter.Id.OldIdPtr
        '                                        Dim AreaStr As String = "%<\AcObjProp Object(%<\_ObjId " & StrId & ">%).Area \f " & """" & "%lu2%pr0" & """" & ">%"
        '                                        ParcelDenumerator = denumerator.Replace("<Area>", AreaStr)
        '                                    End If

        '                                    If numerator.IndexOf("Lenght") > -1 Then
        '                                        Dim StrId As Long = PlineCounter.Id.OldIdPtr
        '                                        Dim AreaStr As String = "%<\AcObjProp Object(%<\_ObjId " & StrId & ">%).Length \f " & """" & "%lu2%pr0" & """" & ">%"
        '                                        ParcelNumerator = numerator.Replace("<Lenght>", AreaStr)
        '                                    End If
        '                                    If denumerator.IndexOf("Lenght") > -1 Then
        '                                        Dim StrId As Long = PlineCounter.Id.OldIdPtr
        '                                        Dim AreaStr As String = "%<\AcObjProp Object(%<\_ObjId " & StrId & ">%).Length \f " & """" & "%lu2%pr0" & """" & ">%"
        '                                        ParcelDenumerator = denumerator.Replace("<Lenght>", AreaStr)
        '                                    End If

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
    'автоматическое создание земельных участков
    <CommandMethod("AutomaticCreateCadastralObject")>
    Public Sub AutomaticCreateCadastralObject()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim ed As Editor = acDoc.Editor
        Dim db As Database = acDoc.Database
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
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
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        Dim generalDidectory As String = "k:\Civil3DToolsUtility"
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
        Dim dictionaryPropertiesObject As Dictionary(Of String, String) = formCreateParcels.resultDictionary
        Dim arrayPropertyObject As String(,) = formCreateParcels.arrayPropertiesZn
        Dim arrayPropertiesLeader As String(,) = formCreateParcels.arrayPropertiesLeader
        Dim nameObject As CadastralTools.StructureElement.nameObject = formCreateParcels.nameTypeObject
        Dim typeGeometryObject As StructureElement.typeGeometryObject = formCreateParcels.typeGeometry
        Dim deskObject As String = formCreateParcels.nameObject
        Dim deskLeader As String = formCreateParcels.deskLeader
        Dim nameTableObject As String = formCreateParcels.nameTableZn
        Dim PS As String = formCreateParcels.PS
        Dim globalID As String = ""
        Dim boolCreateMleader As Boolean = formCreateParcels.boolCreateMleader
        If dictionaryPropertiesObject.ContainsKey("GLOBALID") = True Then
            globalID = dictionaryPropertiesObject.Item("GLOBALID")
        End If
        If dictionaryPropertiesObject.Count > 0 Then
            If arrayPropertyObject.Length > 0 Then
                Dim classTopologySuite As CadastralTools.FuncNetTopologySuite = New CadastralTools.FuncNetTopologySuite()
                Dim acadTopologySuite As FuncNetTopologySuite = New FuncNetTopologySuite
                Dim processor As New CadastralTools.PolygonIntersectionInnerProcessor
                Dim classDrawingObject As CreateDWGObject = New CreateDWGObject(db)
                'свойства линии
                '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                'блокируем чертеж
                Dim locker As Autodesk.AutoCAD.ApplicationServices.DocumentLock = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument.LockDocument
                Using locker
                    Dim tr As Transaction = db.TransactionManager.StartTransaction()
                    Using tr
                        '=========================================================================================================================
                        'назначаем стиль объекту
                        Dim styleObject As CadastralPolylineStyle = New CadastralPolylineStyle()
                        styleObject.DBDrawing = db
                        styleObject.TemplateXML = fileTemlateXML1
                        styleObject.TemplateDWG = fileTemplateDWG
                        Dim arrayProperties As String(,) = {}
                        styleObject.createLineStyle(arrayPropertyObject)
                        '=========================================================================================================================
                        'PS
                        Dim arrayPropertiesPs As String(,) = {}
                        Dim IDPSTable As ObjectId = FuncPropertySet.FuncReturnIDDictSetProperties(PS)
                        If IsNothing(IDPSTable) = True Then
                            Dim boolFindPS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(fileTemlateXML1, PS, arrayPropertiesPs)
                            If arrayPropertiesPs.Length > 0 Then
                                IDPSTable = FuncPropertySet.FuncCreatedSetProperties(PS, arrayPropertiesPs)
                            End If
                        ElseIf IDPSTable.IsNull = True Then
                            Dim boolFindPS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(fileTemlateXML1, PS, arrayPropertiesPs)
                            If arrayPropertiesPs.Length > 0 Then
                                IDPSTable = FuncPropertySet.FuncCreatedSetProperties(PS, arrayPropertiesPs)
                            End If
                        End If
                        '===========================================================================================================================
                        Dim formatLeader As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesLeader, "NOTE")
                        Dim classDrawObject As CreateDWGObject = New CreateDWGObject(db)
                        Dim outerPolygon As NetTopologySuite.Geometries.Polygon = Nothing
                        'выбираем замкнутую полилинию из чертежа или внешней ссылки по которой будет производится обрезка
                        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                        Dim selectOuterBoundary As PromptNestedEntityResult = ed.GetNestedEntity(vbLf & "Выберите полилинию по которой будет происходить обрезка: ")
                        If selectOuterBoundary.Status = Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then
                            Dim ids As List(Of ObjectId) = New List(Of ObjectId)(selectOuterBoundary.GetContainers())
                            ids.Reverse()
                            ids.Add(selectOuterBoundary.ObjectId)
                            For Each id As ObjectId In ids
                                Dim idStr As String = id.ObjectClass.Name
                                If idStr Like "AcDbPolyline" Then
                                    Dim putchSelectBoundares = id.Database.Filename
                                    Dim polyOuterBoundary As Polyline = New Polyline
                                    Using startPoly As Autodesk.AutoCAD.DatabaseServices.Polyline = TryCast(id.Open(OpenMode.ForRead), Autodesk.AutoCAD.DatabaseServices.Polyline)
                                        Dim dataOuterBoundary As StructureElement = Nothing
                                        Dim boolReadData As Boolean = FuncXRecords.getXRecords(startPoly, dataOuterBoundary, StructureElement.tableXRecords.PROJECT_STRUCTURES, startPoly.Database)
                                        If IsNothing(dataOuterBoundary) = False Then
                                            Dim deskObjectOuterObject As String = dataOuterBoundary.Description
                                            Dim dictSelectObject As Dictionary(Of String, List(Of Geometry)) = SelectCadastralObject.getCadastralPolygon(startPoly.Database, deskObjectOuterObject)
                                            If dictSelectObject.Count > 0 Then
                                                Dim conditionatOuterBound As String = CadastralTools.JsonValidator.GetValueFromJson(dataOuterBoundary.KeyParameter, "ConditionalNumber")
                                                If IsNothing(conditionatOuterBound) = False Then
                                                    If conditionatOuterBound.Trim.Length > 0 Then
                                                        Dim listCounter As List(Of Geometry) = dictSelectObject.Item(deskObjectOuterObject)
                                                        outerPolygon = CadastralTools.CadastralPolygon.getCounterByNumber(conditionatOuterBound, listCounter)
                                                    End If
                                                End If
                                            End If
                                        End If
                                        If IsNothing(outerPolygon) = True Then
                                            outerPolygon = acadTopologySuite.CreatePolygon(startPoly)
                                        End If
                                    End Using
                                End If
                            Next
                        Else
                            MsgBox("Прервано пользователем.")
                            tr.Abort()
                            locker.Dispose()
                            Exit Sub
                        End If
                        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                        'выбираем один объект, остальные будут аналогами
                        Dim listCadastralParcels As New List(Of Geometry)
                        Dim selectInnerBoundary As PromptNestedEntityResult = ed.GetNestedEntity(vbLf & "Выберите объект для образца на основе которого будет выведен отчет: ")
                        If selectInnerBoundary.Status = Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then
                            Dim ids As List(Of ObjectId) = New List(Of ObjectId)(selectInnerBoundary.GetContainers())
                            ids.Reverse()
                            ids.Add(selectInnerBoundary.ObjectId)
                            For Each id As ObjectId In ids
                                Dim idStr As String = id.ObjectClass.Name
                                If idStr Like "AcDbPolyline" Then
                                    Dim nameFileKPT As String = id.Database.Filename
                                    Using selectObject As Autodesk.AutoCAD.DatabaseServices.Entity = TryCast(id.Open(OpenMode.ForRead), Autodesk.AutoCAD.DatabaseServices.Entity)
                                        Dim dataInnerBoundary As StructureElement = Nothing
                                        Dim boolReadData As Boolean = FuncXRecords.getXRecords(selectObject, dataInnerBoundary, StructureElement.tableXRecords.PROJECT_STRUCTURES, selectObject.Database)
                                        If IsNothing(dataInnerBoundary) = False Then
                                            Dim deskObjectOuterObject As String = dataInnerBoundary.Description
                                            Dim dictSelectObject As Dictionary(Of String, List(Of Geometry)) = SelectCadastralObject.getCadastralPolygon(selectObject.Database, deskObjectOuterObject)
                                            If dictSelectObject.Count > 0 Then
                                                listCadastralParcels = dictSelectObject.Item(deskObjectOuterObject)
                                            End If
                                        End If
                                    End Using
                                End If
                                If listCadastralParcels.Count > 0 Then Continue For
                            Next
                        Else
                            MsgBox("Прервано пользователем.")
                            tr.Abort()
                            locker.Dispose()
                            Exit Sub
                        End If
                        If IsNothing(outerPolygon) = False Then
                            If listCadastralParcels.Count > 0 Then
                                For i As Integer = 0 To listCadastralParcels.Count - 1
                                    Try
                                        Dim innerPolygon As NetTopologySuite.Geometries.Polygon = listCadastralParcels.Item(i)
                                        If IsNothing(innerPolygon) = True Then Continue For
                                        Dim dataCadastralObject As StructureElement = innerPolygon.UserData
                                        If IsNothing(dataCadastralObject) = True Then Continue For
                                        Dim allPolygons As List(Of Polygon) = processor.GetIntersectionPolygonsWithCheck(outerPolygon, innerPolygon)
                                        If allPolygons.Count > 0 Then
                                            For j As Integer = 0 To allPolygons.Count - 1
                                                Dim workPolygon As Polygon = allPolygons.Item(j)
                                                If workPolygon.Area >= 1 Then
                                                    Dim newParcels As Polyline = classDrawObject.createPolylineByPolygon(workPolygon)
                                                    If IsNothing(dataCadastralObject) = False Then
                                                        Dim dictDataObject As Dictionary(Of String, Object) = CadastralTools.JsonValidator.DeserializeJsonToDictionary(dataCadastralObject.KeyParameter)
                                                        If IsNothing(dictDataObject) = False Then
                                                            For k As Integer = 0 To dictionaryPropertiesObject.Count - 1
                                                                Dim nameField As String = dictionaryPropertiesObject.ElementAt(k).Key
                                                                If nameField Like "Cad_number" Then
                                                                    If dictDataObject.ContainsKey(nameField) = True Then
                                                                        Dim value As String = dictDataObject.Item(nameField)
                                                                        dictionaryPropertiesObject.Item("Cad_number") = value
                                                                    End If
                                                                ElseIf nameField Like "Address" Then
                                                                    If dictDataObject.ContainsKey(nameField) = True Then
                                                                        Dim value As String = dictDataObject.Item(nameField)
                                                                        dictionaryPropertiesObject.Item("Address") = value
                                                                    End If
                                                                ElseIf nameField Like "Area" Then
                                                                    If dictDataObject.ContainsKey(nameField) = True Then
                                                                        dictionaryPropertiesObject.Item("Area") = Math.Round(innerPolygon.Area)
                                                                    End If
                                                                ElseIf nameField Like "Category" Then
                                                                    If dictDataObject.ContainsKey(nameField) = True Then
                                                                        Dim value As String = dictDataObject.Item(nameField)
                                                                        If value Like "Земли населенных пунктов" Then
                                                                            dictionaryPropertiesObject.Item("Category") = value
                                                                        End If
                                                                    End If
                                                                End If
                                                            Next
                                                        End If
                                                    End If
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
                                                    If dictionaryPropertiesObject.ContainsKey("LOCALID") = True Then
                                                        dictionaryPropertiesObject.Item("LOCALID") = Guid.NewGuid.ToString
                                                    End If
                                                    Dim keyParam As String = CadastralTools.JsonValidator.convertDictionaryToJson(dictionaryPropertiesObject)

                                                    Dim newDataCadastralObject As CadastralTools.StructureElement = New CadastralTools.StructureElement
                                                    newDataCadastralObject.Label = formCreateParcels.nameCategory
                                                    newDataCadastralObject.NameClassObject = CadastralTools.StructureElement.classObject.TERRITORIAL_PLANNING
                                                    newDataCadastralObject.TypeGeometry = formCreateParcels.typeGeometry
                                                    newDataCadastralObject.NameTypeObject = nameObject
                                                    newDataCadastralObject.TableObject = nameTableObject
                                                    newDataCadastralObject.Description = deskObject
                                                    newDataCadastralObject.KeyParameter = keyParam
                                                    newDataCadastralObject.TablePS = formCreateParcels.PS
                                                    newDataCadastralObject.IdStructure = globalID
                                                    newDataCadastralObject.IdElement = Guid.NewGuid.ToString
                                                    newDataCadastralObject.IdObject = newParcels.Handle.ToString
                                                    Dim boolWriteDataOstriv As Boolean = FuncXRecords.setXRecords(newParcels, newDataCadastralObject)
                                                    If IsNothing(IDPSTable) = False Then
                                                        If IDPSTable.IsNull = False Then
                                                            Dim boolPSObject As Boolean = FuncPropertySet.FuncAddDataSetProperties(newParcels, IDPSTable)
                                                            If boolPSObject = True Then
                                                                Dim boolRec As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(newParcels, newDataCadastralObject)
                                                            End If
                                                        End If
                                                    End If
                                                    styleObject.setStyle(newParcels)
                                                    '=========================================================================================================================
                                                    'рисуем выноску
                                                    '=========================================================================================================================
                                                    If arrayPropertiesLeader.Length > 0 Then
                                                        'назначаем стиль выноске
                                                        Dim innerPoint = classTopologySuite.GetInteriorPoint(workPolygon)
                                                        Dim styleLeaderObject As CadastralLeaderStyle = New CadastralLeaderStyle()
                                                        styleLeaderObject.TemplateXML = fileTemlateXML1
                                                        styleLeaderObject.TemplateDWG = fileTemplateDWG
                                                        styleLeaderObject.DBDrawing = db
                                                        'PS
                                                        Dim arrayPropertiesLabelPS As String(,) = {}
                                                        Dim boolFindLabelPS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(fileTemlateXML1, "PROJECT_LABEL", arrayPropertiesLabelPS)
                                                        Dim IDLabelPSTable As ObjectId = Nothing
                                                        If arrayPropertiesLabelPS.Length > 0 Then
                                                            IDLabelPSTable = FuncPropertySet.FuncCreatedSetProperties("PROJECT_LABEL", arrayPropertiesLabelPS)
                                                        End If
                                                        '=======================================================================================================================
                                                        Dim tempLayerLeader As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesLeader, "Layer")
                                                        If Mid(tempLayerLeader.Trim, 1, 1) Like "_" Then
                                                            Dim boolCreateLeaderStyle As Boolean = styleLeaderObject.createStyleLeader(arrayPropertiesLeader, newParcels.Layer)
                                                        Else
                                                            Dim boolCreateLeaderStyle As Boolean = styleLeaderObject.createStyleLeader(arrayPropertiesLeader)
                                                        End If
                                                        '===============================================================
                                                        'вторая точка
                                                        Dim pointBound As Extents3d = newParcels.Bounds
                                                        Dim maskLabel As String = ""
                                                        Dim strNoteLeader As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesLeader, "Note")
                                                        If strNoteLeader.Trim.Length > 0 Then
                                                            conditionalParcel = CadastralTools.DataFormatting.getTextLeader(strNoteLeader, dictionaryPropertiesObject, maskLabel)
                                                            If conditionalParcel.Trim.Length > 0 Then
                                                                Dim leaderObject As MLeader = classDrawObject.createLeader(New Point3d(innerPoint.X, innerPoint.Y, 0), conditionalParcel, pointBound.MaxPoint)
                                                                If IsNothing(leaderObject) = False Then
                                                                    styleLeaderObject.setLeaderStyle(leaderObject)
                                                                    Dim createXdata As StructureElement = CadastralTools.CadastralLeader.getLeaderXData(dataCadastralObject, deskLeader, maskLabel, fileTemlateXML1)
                                                                    If IsNothing(createXdata) = False Then
                                                                        Dim boolWriteDataLeader As Boolean = FuncXRecords.setXRecords(leaderObject, createXdata)
                                                                        If IsNothing(IDLabelPSTable) = False Then
                                                                            'формируем новый массив для Xrecords
                                                                            Dim ArrayDataObj As String(,) = Nothing
                                                                            ReDim ArrayDataObj(2, 4)
                                                                            'условный номер
                                                                            ArrayDataObj(0, 0) = "PROJECT_LABEL"
                                                                            ArrayDataObj(1, 0) = "LABEL"
                                                                            ArrayDataObj(2, 0) = deskLeader
                                                                            'условный номер
                                                                            ArrayDataObj(0, 1) = "PROJECT_LABEL"
                                                                            ArrayDataObj(1, 1) = "PARENTID"
                                                                            ArrayDataObj(2, 1) = dataCadastralObject.IdElement
                                                                            'id контура
                                                                            ArrayDataObj(0, 2) = "PROJECT_LABEL"
                                                                            ArrayDataObj(1, 2) = "MASK"
                                                                            ArrayDataObj(2, 2) = maskLabel
                                                                            'локальный id
                                                                            ArrayDataObj(0, 3) = "PROJECT_LABEL"
                                                                            ArrayDataObj(1, 3) = "LOCALID"
                                                                            ArrayDataObj(2, 3) = Guid.NewGuid.ToString
                                                                            'примечание
                                                                            ArrayDataObj(0, 4) = "PROJECT_LABEL"
                                                                            ArrayDataObj(1, 4) = "NOTE"
                                                                            ArrayDataObj(2, 4) = ""
                                                                            If IsNothing(IDLabelPSTable) = False Then
                                                                                If IDLabelPSTable.IsNull = False Then
                                                                                    Dim boolADDPSTBL As Boolean = FuncPropertySet.FuncAddDataSetProperties(leaderObject, IDLabelPSTable)
                                                                                    If boolADDPSTBL = True Then
                                                                                        Dim boolADDPSData As Boolean = FuncPropertySet.FuncWriteAllDataSetProperties(leaderObject, ArrayDataObj)
                                                                                    End If
                                                                                End If
                                                                            End If
                                                                        End If
                                                                    End If
                                                                End If
                                                            End If
                                                        End If
                                                    End If
                                                    numberParcel += 1
                                                End If
                                            Next j
                                        End If
                                    Catch ex As System.Exception
                                    End Try
                                Next i
                            End If
                        End If
                        tr.Commit()
                    End Using
                End Using
            End If
        End If
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'полуавтоматическое создание земельных участков
    <CommandMethod("SemiAutomaticCreateCadastralObject")>
    Public Sub SemiAutomaticCreateCadastralObject()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim ed As Editor = acDoc.Editor
        Dim db As Database = acDoc.Database
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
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
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        Dim generalDidectory As String = "k:\Civil3DToolsUtility"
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
        Dim dictionaryPropertiesObject As Dictionary(Of String, String) = formCreateParcels.resultDictionary
        Dim arrayPropertyObject As String(,) = formCreateParcels.arrayPropertiesZn
        Dim arrayPropertiesLeader As String(,) = formCreateParcels.arrayPropertiesLeader
        Dim nameObject As CadastralTools.StructureElement.nameObject = formCreateParcels.nameTypeObject
        Dim typeGeometryObject As StructureElement.typeGeometryObject = formCreateParcels.typeGeometry
        Dim deskObject As String = formCreateParcels.nameObject
        Dim deskLeader As String = formCreateParcels.deskLeader
        Dim nameTableObject As String = formCreateParcels.nameTableZn
        Dim PS As String = formCreateParcels.PS
        Dim globalID As String = ""
        Dim boolCreateMleader As Boolean = formCreateParcels.boolCreateMleader
        If dictionaryPropertiesObject.ContainsKey("GLOBALID") = True Then
            globalID = dictionaryPropertiesObject.Item("GLOBALID")
        End If
        If dictionaryPropertiesObject.Count > 0 Then
            If arrayPropertyObject.Length > 0 Then
                Dim classTopologySuite As CadastralTools.FuncNetTopologySuite = New CadastralTools.FuncNetTopologySuite()
                Dim acadTopologySuite As FuncNetTopologySuite = New FuncNetTopologySuite
                Dim processor As New CadastralTools.PolygonIntersectionInnerProcessor
                Dim classDrawingObject As CreateDWGObject = New CreateDWGObject(db)
                'свойства линии
                '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                'блокируем чертеж
                Dim locker As Autodesk.AutoCAD.ApplicationServices.DocumentLock = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument.LockDocument
                Using locker
                    Dim tr As Transaction = db.TransactionManager.StartTransaction()
                    Using tr
                        '=========================================================================================================================
                        'назначаем стиль объекту
                        Dim styleObject As CadastralPolylineStyle = New CadastralPolylineStyle()
                        styleObject.DBDrawing = db
                        styleObject.TemplateXML = fileTemlateXML1
                        styleObject.TemplateDWG = fileTemplateDWG
                        Dim arrayProperties As String(,) = {}
                        styleObject.createLineStyle(arrayPropertyObject)
                        '=========================================================================================================================
                        'PS
                        Dim arrayPropertiesPs As String(,) = {}
                        Dim IDPSTable As ObjectId = FuncPropertySet.FuncReturnIDDictSetProperties(PS)
                        If IsNothing(IDPSTable) = True Then
                            Dim boolFindPS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(fileTemlateXML1, PS, arrayPropertiesPs)
                            If arrayPropertiesPs.Length > 0 Then
                                IDPSTable = FuncPropertySet.FuncCreatedSetProperties(PS, arrayPropertiesPs)
                            End If
                        ElseIf IDPSTable.IsNull = True Then
                            Dim boolFindPS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(fileTemlateXML1, PS, arrayPropertiesPs)
                            If arrayPropertiesPs.Length > 0 Then
                                IDPSTable = FuncPropertySet.FuncCreatedSetProperties(PS, arrayPropertiesPs)
                            End If
                        End If
                        '===========================================================================================================================
                        Dim formatLeader As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesLeader, "NOTE")
                        Dim classDrawObject As CreateDWGObject = New CreateDWGObject(db)
                        Dim outerPolygon As NetTopologySuite.Geometries.Polygon = Nothing
                        'выбираем замкнутую полилинию из чертежа или внешней ссылки по которой будет производится обрезка
                        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                        Dim selectOuterBoundary As PromptNestedEntityResult = ed.GetNestedEntity(vbLf & "Выберите полилинию по которой будет происходить обрезка: ")
                        If selectOuterBoundary.Status = Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then
                            Dim ids As List(Of ObjectId) = New List(Of ObjectId)(selectOuterBoundary.GetContainers())
                            ids.Reverse()
                            ids.Add(selectOuterBoundary.ObjectId)
                            For Each id As ObjectId In ids
                                Dim idStr As String = id.ObjectClass.Name
                                If idStr Like "AcDbPolyline" Then
                                    Dim putchSelectBoundares = id.Database.Filename
                                    Dim polyOuterBoundary As Polyline = New Polyline
                                    Using startPoly As Autodesk.AutoCAD.DatabaseServices.Polyline = TryCast(id.Open(OpenMode.ForRead), Autodesk.AutoCAD.DatabaseServices.Polyline)
                                        Dim dataOuterBoundary As StructureElement = Nothing
                                        Dim boolReadData As Boolean = FuncXRecords.getXRecords(startPoly, dataOuterBoundary, StructureElement.tableXRecords.PROJECT_STRUCTURES, startPoly.Database)
                                        If IsNothing(dataOuterBoundary) = False Then
                                            Dim deskObjectOuterObject As String = dataOuterBoundary.Description
                                            Dim dictSelectObject As Dictionary(Of String, List(Of Geometry)) = SelectCadastralObject.getCadastralPolygon(startPoly.Database, deskObjectOuterObject)
                                            If dictSelectObject.Count > 0 Then
                                                Dim conditionatOuterBound As String = CadastralTools.JsonValidator.GetValueFromJson(dataOuterBoundary.KeyParameter, "ConditionalNumber")
                                                If IsNothing(conditionatOuterBound) = False Then
                                                    If conditionatOuterBound.Trim.Length > 0 Then
                                                        Dim listCounter As List(Of Geometry) = dictSelectObject.Item(deskObjectOuterObject)
                                                        outerPolygon = CadastralTools.CadastralPolygon.getCounterByNumber(conditionatOuterBound, listCounter)
                                                    End If
                                                End If
                                            End If
                                        End If
                                        If IsNothing(outerPolygon) = True Then
                                            outerPolygon = acadTopologySuite.CreatePolygon(startPoly)
                                        End If
                                    End Using
                                End If
                            Next
                        Else
                            MsgBox("Прервано пользователем.")
                            tr.Abort()
                            locker.Dispose()
                            Exit Sub
                        End If
                        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                        'выбираем полигоны которые необходимо загрузить
                        'выбираем один объект, остальные будут аналогами
                        Dim listCadastralParcels As New List(Of Geometry)
                        Dim selectInnerBoundary As PromptNestedEntityResult = ed.GetNestedEntity(vbLf & "Выберите объект на основе которого будут созданы новые участки: ")
                        If selectInnerBoundary.Status = Autodesk.AutoCAD.EditorInput.PromptStatus.OK Then
                            Dim ids As List(Of ObjectId) = New List(Of ObjectId)(selectInnerBoundary.GetContainers())
                            ids.Reverse()
                            ids.Add(selectInnerBoundary.ObjectId)
                            For Each id As ObjectId In ids
                                Dim idStr As String = id.ObjectClass.Name
                                If idStr Like "AcDbPolyline" Then
                                    Dim nameFileKPT As String = id.Database.Filename
                                    Using selectObject As Autodesk.AutoCAD.DatabaseServices.Polyline = TryCast(id.Open(OpenMode.ForRead), Autodesk.AutoCAD.DatabaseServices.Polyline)
                                        Dim dataInnerBoundary As StructureElement = Nothing
                                        Dim boolReadData As Boolean = FuncXRecords.getXRecords(selectObject, dataInnerBoundary, StructureElement.tableXRecords.PROJECT_STRUCTURES, selectObject.Database)
                                        If IsNothing(dataInnerBoundary) = False Then
                                            Dim innerPolygon As Polygon = acadTopologySuite.CreatePolygon(selectObject)
                                            If IsNothing(innerPolygon) = False Then
                                                innerPolygon.UserData = dataInnerBoundary
                                                listCadastralParcels.Add(innerPolygon)
                                            End If
                                        End If
                                    End Using
                                End If
                                If listCadastralParcels.Count > 0 Then Continue For
                            Next
                        Else
                            MsgBox("Прервано пользователем.")
                            tr.Abort()
                            locker.Dispose()
                            Exit Sub
                        End If
                        If IsNothing(outerPolygon) = False Then
                            If listCadastralParcels.Count > 0 Then
                                For i As Integer = 0 To listCadastralParcels.Count - 1
                                    Try
                                        Dim innerPolygon As NetTopologySuite.Geometries.Polygon = listCadastralParcels.Item(i)
                                        If IsNothing(innerPolygon) = True Then Continue For
                                        Dim dataCadastralObject As StructureElement = innerPolygon.UserData
                                        If IsNothing(dataCadastralObject) = True Then Continue For
                                        Dim allPolygons As List(Of Polygon) = processor.GetIntersectionPolygonsWithCheck(outerPolygon, innerPolygon)
                                        If allPolygons.Count > 0 Then
                                            For j As Integer = 0 To allPolygons.Count - 1
                                                Dim workPolygon As Polygon = allPolygons.Item(j)
                                                If workPolygon.Area >= 1 Then
                                                    Dim newParcels As Polyline = classDrawObject.createPolylineByPolygon(workPolygon)
                                                    If IsNothing(dataCadastralObject) = False Then
                                                        Dim dictDataObject As Dictionary(Of String, Object) = CadastralTools.JsonValidator.DeserializeJsonToDictionary(dataCadastralObject.KeyParameter)
                                                        If IsNothing(dictDataObject) = False Then
                                                            For k As Integer = 0 To dictionaryPropertiesObject.Count - 1
                                                                Dim nameField As String = dictionaryPropertiesObject.ElementAt(k).Key
                                                                If nameField Like "Cad_number" Then
                                                                    If dictDataObject.ContainsKey(nameField) = True Then
                                                                        Dim value As String = dictDataObject.Item(nameField)
                                                                        dictionaryPropertiesObject.Item("Cad_number") = value
                                                                    End If
                                                                ElseIf nameField Like "Address" Then
                                                                    If dictDataObject.ContainsKey(nameField) = True Then
                                                                        Dim value As String = dictDataObject.Item(nameField)
                                                                        dictionaryPropertiesObject.Item("Address") = value
                                                                    End If
                                                                ElseIf nameField Like "Area" Then
                                                                    If dictDataObject.ContainsKey(nameField) = True Then
                                                                        dictionaryPropertiesObject.Item("Area") = Math.Round(innerPolygon.Area)
                                                                    End If
                                                                ElseIf nameField Like "Category" Then
                                                                    If dictDataObject.ContainsKey(nameField) = True Then
                                                                        Dim value As String = dictDataObject.Item(nameField)
                                                                        If value Like "Земли населенных пунктов" Then
                                                                            dictionaryPropertiesObject.Item("Category") = value
                                                                        End If
                                                                    End If
                                                                End If
                                                            Next
                                                        End If
                                                    End If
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
                                                    If dictionaryPropertiesObject.ContainsKey("LOCALID") = True Then
                                                        dictionaryPropertiesObject.Item("LOCALID") = Guid.NewGuid.ToString
                                                    End If
                                                    Dim keyParam As String = CadastralTools.JsonValidator.convertDictionaryToJson(dictionaryPropertiesObject)

                                                    Dim newDataCadastralObject As CadastralTools.StructureElement = New CadastralTools.StructureElement
                                                    newDataCadastralObject.Label = formCreateParcels.nameCategory
                                                    newDataCadastralObject.NameClassObject = CadastralTools.StructureElement.classObject.TERRITORIAL_PLANNING
                                                    newDataCadastralObject.TypeGeometry = formCreateParcels.typeGeometry
                                                    newDataCadastralObject.NameTypeObject = nameObject
                                                    newDataCadastralObject.TableObject = nameTableObject
                                                    newDataCadastralObject.Description = deskObject
                                                    newDataCadastralObject.KeyParameter = keyParam
                                                    newDataCadastralObject.TablePS = formCreateParcels.PS
                                                    newDataCadastralObject.IdStructure = globalID
                                                    newDataCadastralObject.IdElement = Guid.NewGuid.ToString
                                                    newDataCadastralObject.IdObject = newParcels.Handle.ToString
                                                    Dim boolWriteDataOstriv As Boolean = FuncXRecords.setXRecords(newParcels, newDataCadastralObject)
                                                    If IsNothing(IDPSTable) = False Then
                                                        If IDPSTable.IsNull = False Then
                                                            Dim boolPSObject As Boolean = FuncPropertySet.FuncAddDataSetProperties(newParcels, IDPSTable)
                                                            If boolPSObject = True Then
                                                                Dim boolRec As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(newParcels, newDataCadastralObject)
                                                            End If
                                                        End If
                                                    End If
                                                    styleObject.setStyle(newParcels)
                                                    '=========================================================================================================================
                                                    'рисуем выноску
                                                    '=========================================================================================================================
                                                    If arrayPropertiesLeader.Length > 0 Then
                                                        'назначаем стиль выноске
                                                        Dim innerPoint = classTopologySuite.GetInteriorPoint(workPolygon)
                                                        Dim styleLeaderObject As CadastralLeaderStyle = New CadastralLeaderStyle()
                                                        styleLeaderObject.TemplateXML = fileTemlateXML1
                                                        styleLeaderObject.TemplateDWG = fileTemplateDWG
                                                        styleLeaderObject.DBDrawing = db
                                                        'PS
                                                        Dim arrayPropertiesLabelPS As String(,) = {}
                                                        Dim boolFindLabelPS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(fileTemlateXML1, "PROJECT_LABEL", arrayPropertiesLabelPS)
                                                        Dim IDLabelPSTable As ObjectId = Nothing
                                                        If arrayPropertiesLabelPS.Length > 0 Then
                                                            IDLabelPSTable = FuncPropertySet.FuncCreatedSetProperties("PROJECT_LABEL", arrayPropertiesLabelPS)
                                                        End If
                                                        '=======================================================================================================================
                                                        Dim tempLayerLeader As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesLeader, "Layer")
                                                        If Mid(tempLayerLeader.Trim, 1, 1) Like "_" Then
                                                            Dim boolCreateLeaderStyle As Boolean = styleLeaderObject.createStyleLeader(arrayPropertiesLeader, newParcels.Layer)
                                                        Else
                                                            Dim boolCreateLeaderStyle As Boolean = styleLeaderObject.createStyleLeader(arrayPropertiesLeader)
                                                        End If
                                                        '===============================================================
                                                        'вторая точка
                                                        Dim pointBound As Extents3d = newParcels.Bounds
                                                        Dim maskLabel As String = ""
                                                        Dim strNoteLeader As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesLeader, "Note")
                                                        If strNoteLeader.Trim.Length > 0 Then
                                                            conditionalParcel = CadastralTools.DataFormatting.getTextLeader(strNoteLeader, dictionaryPropertiesObject, maskLabel)
                                                            If conditionalParcel.Trim.Length > 0 Then
                                                                Dim leaderObject As MLeader = classDrawObject.createLeader(New Point3d(innerPoint.X, innerPoint.Y, 0), conditionalParcel, pointBound.MaxPoint)
                                                                If IsNothing(leaderObject) = False Then
                                                                    styleLeaderObject.setLeaderStyle(leaderObject)
                                                                    Dim createXdata As StructureElement = CadastralTools.CadastralLeader.getLeaderXData(dataCadastralObject, deskLeader, maskLabel, fileTemlateXML1)
                                                                    If IsNothing(createXdata) = False Then
                                                                        Dim boolWriteDataLeader As Boolean = FuncXRecords.setXRecords(leaderObject, createXdata)
                                                                        If IsNothing(IDLabelPSTable) = False Then
                                                                            'формируем новый массив для Xrecords
                                                                            Dim ArrayDataObj As String(,) = Nothing
                                                                            ReDim ArrayDataObj(2, 4)
                                                                            'условный номер
                                                                            ArrayDataObj(0, 0) = "PROJECT_LABEL"
                                                                            ArrayDataObj(1, 0) = "LABEL"
                                                                            ArrayDataObj(2, 0) = deskLeader
                                                                            'условный номер
                                                                            ArrayDataObj(0, 1) = "PROJECT_LABEL"
                                                                            ArrayDataObj(1, 1) = "PARENTID"
                                                                            ArrayDataObj(2, 1) = dataCadastralObject.IdElement
                                                                            'id контура
                                                                            ArrayDataObj(0, 2) = "PROJECT_LABEL"
                                                                            ArrayDataObj(1, 2) = "MASK"
                                                                            ArrayDataObj(2, 2) = maskLabel
                                                                            'локальный id
                                                                            ArrayDataObj(0, 3) = "PROJECT_LABEL"
                                                                            ArrayDataObj(1, 3) = "LOCALID"
                                                                            ArrayDataObj(2, 3) = Guid.NewGuid.ToString
                                                                            'примечание
                                                                            ArrayDataObj(0, 4) = "PROJECT_LABEL"
                                                                            ArrayDataObj(1, 4) = "NOTE"
                                                                            ArrayDataObj(2, 4) = ""
                                                                            If IsNothing(IDLabelPSTable) = False Then
                                                                                If IDLabelPSTable.IsNull = False Then
                                                                                    Dim boolADDPSTBL As Boolean = FuncPropertySet.FuncAddDataSetProperties(leaderObject, IDLabelPSTable)
                                                                                    If boolADDPSTBL = True Then
                                                                                        Dim boolADDPSData As Boolean = FuncPropertySet.FuncWriteAllDataSetProperties(leaderObject, ArrayDataObj)
                                                                                    End If
                                                                                End If
                                                                            End If
                                                                        End If
                                                                    End If
                                                                End If
                                                            End If
                                                        End If
                                                    End If
                                                    numberParcel += 1
                                                End If
                                            Next j
                                        End If
                                    Catch ex As System.Exception
                                    End Try
                                Next i
                            End If
                        End If
                        tr.Commit()
                    End Using
                End Using
            End If
        End If
    End Sub
End Class
