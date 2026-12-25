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

            Dim textLeader As String = maskLeader
            If maskLeader.TrimStart().StartsWith("numerator=", StringComparison.Ordinal) Then
                Dim parts As String() = CadastralTools.CadastralLeader.ParseNumeratorDenominator(maskLeader)
                textLeader = parts(0)
                If parts(1).Length > 0 Then textLeader &= vbLf & parts(1)
            End If

            ' MLeader.MText возвращает копию. После изменения её нужно присвоить выноске обратно.
            Using leaderText As MText = acMleader.MText
                If leaderText Is Nothing Then Return False
                leaderText.Contents = textLeader.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Replace(vbLf, "\P")
                acMleader.MText = leaderText
            End Using
            Return True
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            Return False
        End Try
    End Function
    '=============================================================================================
    'создать метки для полигональных объектов
    <CommandMethod("CreateCadastralPolygonLabel")>
    Public Sub CreateCadastralPolygonLabel()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim ed As Editor = acDoc.Editor
        Dim db As Database = acDoc.Database
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        'сохраняем документ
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
        'основная директория
        Dim generalDidectory As String = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
        'получаем все слои
        Dim listLayer As List(Of String) = StyleCadastralObject.getAllLayersDWG(db)
        'получаем все стили текста
        Dim listTextStyle As List(Of String) = StyleCadastralObject.getAllTextStyleDwg(db)
        'шаблон xml
        Dim putchTemplateXML As String = ""
        Dim putchTemplateDWG As String = ""
        Dim labetMleader As String = ""
        Dim nameTextStyle As String = ""
        Dim idTextStyle As ObjectId = Nothing
        'слой для выноски
        Dim layerMLeader As String = "0"
        Dim nameStyleMLeader As String = ""
        Dim idStyleMLeader As ObjectId = Nothing
        Dim hText As Double = 2
        Dim mask As String = ""
        Dim listMaskField As New List(Of String)
        'описание объекта для которого создаестя выноска
        Dim deskObject As String = ""
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        'список объектов общий
        Dim listAllCadastralObject As New List(Of StructureElement)
        'словарь всех выбранных объектов с распределением по описанию 
        Dim dictAllCadastralObject As New Dictionary(Of String, List(Of StructureElement))
        'делаем выбор объектов
        Dim SelectParcel As PromptSelectionResult = ed.GetSelection()
        'если выбор состоялся тогда формируем список
        If SelectParcel.Status = PromptStatus.OK Then
            Dim acSSetCadastralObject As SelectionSet = SelectParcel.Value
            listAllCadastralObject = SelectCadastralObject.getCadastralObject(db, acSSetCadastralObject)
            'сортируем объекты по описанию
            If listAllCadastralObject.Count > 0 Then
                dictAllCadastralObject = CadastralTools.SelectCadastralObject.getCadastralObjectByDesk(listAllCadastralObject, StructureElement.typeGeometryObject.polygon)
            End If
            If dictAllCadastralObject.Count > 0 Then
                Dim listTypeObject As List(Of String) = dictAllCadastralObject.Keys.ToList
                If listTypeObject.Contains("Внутренний островок") Then
                    listTypeObject.Remove("Внутренний островок")
                End If
                'вызываем форму
                Dim formCreateLabel As CadastralTools.FormCreateLabelParcels = New CadastralTools.FormCreateLabelParcels(generalDidectory, listLayer, listTextStyle, listTypeObject)
                formCreateLabel.ShowDialog()
                If formCreateLabel.boolShow = False Then
                    MsgBox("Прервано рользователем.")
                    Exit Sub
                Else
                    layerMLeader = formCreateLabel.nameLayer
                    nameStyleMLeader = formCreateLabel.nameStyleLeder
                    hText = formCreateLabel.Height
                    mask = formCreateLabel.maskTextLeader
                    listMaskField = CadastralTools.DataFormatting.ExtractNamesInAngleBrackets(mask)
                    putchTemplateXML = formCreateLabel.fileTemplateXML
                    putchTemplateDWG = putchTemplateXML.Replace(".xml", ".dwg")
                    nameTextStyle = formCreateLabel.nameTextStyle
                    deskObject = formCreateLabel.typeObject
                    labetMleader = formCreateLabel.labelMLeader
                End If
            End If
        End If
        '===============================================================================================================================
        'открываем транзакцию
        Dim tr As Transaction = db.TransactionManager.StartTransaction()
        Using tr
            Dim acBlkTbl As BlockTable = tr.GetObject(db.BlockTableId, OpenMode.ForRead)
            Dim acBlkTblRec As BlockTableRecord = tr.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForWrite)
            idTextStyle = StyleCadastralObject.getIDTextStyleByName(db, nameTextStyle)
            If IsNothing(idTextStyle) = True Then
                idTextStyle = db.Textstyle
            ElseIf idTextStyle.IsNull = True Then
                idTextStyle = db.Textstyle
            End If
            Dim styleMleader As CadastralLeaderStyle = New CadastralLeaderStyle()
            styleMleader.DBDrawing = db
            styleMleader.TemplateDWG = putchTemplateDWG
            styleMleader.TemplateXML = putchTemplateXML
            Dim idLayer As ObjectId = styleMleader.createLayer(layerMLeader)
            If IsNothing(idLayer) = False Then
                If idLayer.IsNull = False Then
                    styleMleader.NameLayer = layerMLeader
                End If
            End If
            idStyleMLeader = CadastralLeaderStyle.getStyleId(db, nameStyleMLeader)
            If IsNothing(idStyleMLeader) = True Then
                Dim boolCopyStyles As Boolean = CadastralLeaderStyle.copyStyleMLeaderDestDraw(putchTemplateDWG, nameStyleMLeader, False)
            ElseIf idStyleMLeader.IsNull = True Then
                Dim boolCopyStyles As Boolean = CadastralLeaderStyle.copyStyleMLeaderDestDraw(putchTemplateDWG, nameStyleMLeader, False)
            End If
            idStyleMLeader = CadastralLeaderStyle.getStyleId(db, nameStyleMLeader)
            If IsNothing(idStyleMLeader) = False Then
                If idStyleMLeader.IsNull = False Then
                    styleMleader.IDLeaderStyle = idStyleMLeader
                End If
            End If
            idTextStyle = StyleCadastralObject.getIDTextStyleByName(db, nameTextStyle)
            styleMleader.TextStyleLeader = idTextStyle
            styleMleader.Label = labetMleader
            'копируем таблицу PS из шаблона 
            Dim idMLeaderTablePs As ObjectId = FuncPropertySet.FuncReturnIDDictSetProperties("PROJECT_LABEL")
            If idMLeaderTablePs.IsNull = True Then
                idMLeaderTablePs = FuncPropertySet.FuncCreateTablePSByXML(putchTemplateXML, "PROJECT_LABEL")
            End If
            '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
            Dim acadTopologySuite As FuncNetTopologySuite = New FuncNetTopologySuite()
            Dim cadastralTopologySuite As CadastralTools.FuncNetTopologySuite = New CadastralTools.FuncNetTopologySuite
            Dim classDrawObject As CreateDWGObject = New CreateDWGObject(db)
            'смотрим тип объектов
            If dictAllCadastralObject.ContainsKey(deskObject) = True Then
                'получаем нужный тип объектов (если это полигоны, то еще с учетом дырок, если они там есть
                Dim dictCadastralObject As List(Of StructureElement) = dictAllCadastralObject.Item(deskObject)
                If dictCadastralObject.Count > 0 Then
                    'получаем номера объектов, чтобы найти счетчики
                    Dim listObjectNumber As Dictionary(Of Integer, List(Of StructureElement)) = CadastralTools.SelectCadastralObject.getCadastralObjectByProjectNumber(deskObject, listAllCadastralObject)
                    If listObjectNumber.Count > 0 Then
                        For i As Integer = 0 To listObjectNumber.Count - 1
                            Dim listCounters As List(Of StructureElement) = listObjectNumber.ElementAt(i).Value
                            'сортируем полученные контура по номеру
                            Dim dictCounters As Dictionary(Of Integer, StructureElement) = CadastralTools.SelectCadastralObject.sortingCountersCadastralObject(listCounters)
                            If dictCounters.Count > 0 Then
                                'перебираем полученные контура и присваиваем им метки
                                For j As Integer = 0 To dictCounters.Count - 1
                                    Dim userCounterData As StructureElement = dictCounters(j)
                                    If IsNothing(userCounterData) Then Continue For
                                    'начальные данные для выноски
                                    Dim dataMleader As StructureElement = Nothing
                                    Dim maskCounter As String = mask
                                    Dim acMleader As MLeader = Nothing
                                    'получаем доступ к контуру
                                    Dim hgCounter As String = userCounterData.IdObject
                                    Dim idCounter As ObjectId = AcadDataBase.getObjectIDByHandle(hgCounter)
                                    Dim entCounter As Entity = tr.GetObject(idCounter, OpenMode.ForRead)
                                    If IsNothing(entCounter) = True Then Continue For
                                    If entCounter.IsErased = True Then Continue For
                                    'читаем данные
                                    Dim keyParam As String = userCounterData.KeyParameter
                                    'геометрический центр объекта
                                    Dim innerPoint As Geometries.Point = New Geometries.Point(New Coordinate)
                                    'обрабатываем площадные объекты
                                    '1.всегда для каждого контура своя выноска (в случае если участок многоконтурный)
                                    '2. при подсчете площадей учитываются островки
                                    If userCounterData.TypeGeometry = StructureElement.typeGeometryObject.polygon Then
                                        If TypeOf entCounter Is Autodesk.AutoCAD.DatabaseServices.Polyline Then
                                            Dim polyCounter As Autodesk.AutoCAD.DatabaseServices.Polyline = entCounter
                                            'преобразовываем контур в полигон
                                            Dim parentCounter As Polygon = acadTopologySuite.CreatePolygon(polyCounter)
                                            parentCounter.UserData = userCounterData
                                            'геометрический центр
                                            innerPoint = cadastralTopologySuite.GetInteriorPoint(parentCounter)
                                            'проверяем наличие выноски у данного контура
                                            dataMleader = CadastralTools.SelectCadastralObject.getCadastralMLeader(userCounterData, listAllCadastralObject)
                                            If IsNothing(dataMleader) = False Then
                                                Dim hgLeader As String = dataMleader.IdObject
                                                Dim idLeader As ObjectId = AcadDataBase.getObjectIDByHandle(hgLeader)
                                                If IsNothing(idLeader) = False Then
                                                    If idLeader.IsNull = False Then
                                                        acMleader = tr.GetObject(idLeader, OpenMode.ForWrite)
                                                    End If
                                                End If
                                            End If
                                            'составляем новую метку, заменяем поля <....> значениями keyParameters за исключением поля Area - его считаем по факту
                                            If listMaskField.Count > 0 Then
                                                For k As Integer = 0 To listMaskField.Count - 1
                                                    Dim nameField As String = listMaskField(k)
                                                    If IsNothing(nameField) = True Then Continue For
                                                    If nameField.Trim.Length = 0 Then Continue For
                                                    If nameField Like "Area" Then
                                                        'считаем площадь, для этого выбираем все объекты в данном контуре и отфильтровываем островки и подбные контура
                                                        'получаем объекты внутри контура
                                                        Dim dictElementCounter As Dictionary(Of String, List(Of StructureElement)) = SelectCadastralObject.getCadastralObjectByOutCounter(polyCounter)
                                                        'вычитаем островки из внешнего контура
                                                        parentCounter = CadastralTools.SelectCadastralObject.getCadastralCounter(parentCounter, dictElementCounter)
                                                        'считаем кадастровую площадь
                                                        Dim areaCounter As Double = CadastralTools.MathFunction.getAreaPolygon(parentCounter)
                                                        'обновляем текст метки
                                                        maskCounter = maskCounter.Replace("<Area>", areaCounter.ToString)
                                                        Dim tempArea As String = CadastralTools.JsonValidator.GetValueFromJson(keyParam, "Area")
                                                        If Not tempArea Like areaCounter.ToString Then
                                                            'если в свойствах линии площадь не актуальная, то обновляем это поле
                                                            keyParam = CadastralTools.JsonValidator.SetJsonFieldValue(keyParam, "Area", areaCounter.ToString)
                                                            userCounterData.KeyParameter = keyParam
                                                            Dim boolWriteData As Boolean = FuncXRecords.setXRecords(polyCounter, userCounterData)
                                                            Dim boolWriteData1 As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(polyCounter, userCounterData)
                                                        End If
                                                    Else
                                                        'остальные поля не требуют обновления
                                                        If maskCounter.IndexOf(nameField) > -1 Then
                                                            Dim value As String = CadastralTools.JsonValidator.GetValueFromJson(keyParam, nameField)
                                                            maskCounter = maskCounter.Replace("<" & nameField & ">", value)
                                                        End If
                                                    End If
                                                Next k
                                            End If

                                            Dim boolUpdate As Boolean = False
                                            If IsNothing(acMleader) = False Then
                                                If acMleader.IsErased = False Then
                                                    'обновляем текст выноски
                                                    boolUpdate = updateTextLeader(acMleader, maskCounter)
                                                End If
                                            End If
                                            If boolUpdate = False Then
                                                'создаем новую выноску
                                                Dim pointBound As Extents3d = entCounter.GeometricExtents
                                                acMleader = classDrawObject.createLeader(New Point3d(innerPoint.X, innerPoint.Y, 0), maskCounter, pointBound.MaxPoint)
                                                'WriteManualLeader(tr, acMleader, dataCadastralObject, parentLeader, deskLeader, globalMaskLeader, fileTemlateXML1, IDLabelPSTable)
                                                styleMleader.setLeaderStyle(acMleader)
                                            End If
                                        End If
                                    End If
                                Next j
                            End If
                        Next i
                    End If
                End If
            End If
            tr.Commit()
        End Using
    End Sub

    '=============================================================================================
    'создать метки для линейных объектов
    <CommandMethod("CreateCadastralPolylineLabel")>
    Public Sub CreateCadastralPolylineLabel()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim ed As Editor = acDoc.Editor
        Dim db As Database = acDoc.Database
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        'сохраняем документ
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
        'основная директория
        Dim generalDidectory As String = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
        'получаем все слои
        Dim listLayer As List(Of String) = StyleCadastralObject.getAllLayersDWG(db)
        'получаем все стили текста
        Dim listTextStyle As List(Of String) = StyleCadastralObject.getAllTextStyleDwg(db)
        'шаблон xml
        Dim putchTemplateXML As String = ""
        Dim putchTemplateDWG As String = ""
        Dim labetMleader As String = ""
        Dim nameTextStyle As String = ""
        Dim idTextStyle As ObjectId = Nothing
        'слой для выноски
        Dim layerMLeader As String = "0"
        Dim nameStyleMLeader As String = ""
        Dim idStyleMLeader As ObjectId = Nothing
        Dim hText As Double = 2
        Dim mask As String = ""
        Dim listMaskField As New List(Of String)
        'описание объекта для которого создаестя выноска
        Dim deskObject As String = ""
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        'список объектов общий
        Dim listAllCadastralObject As New List(Of StructureElement)
        'словарь всех выбранных объектов с распределением по описанию 
        Dim dictAllCadastralObject As New Dictionary(Of String, List(Of StructureElement))
        'делаем выбор объектов
        Dim SelectParcel As PromptSelectionResult = ed.GetSelection()
        'если выбор состоялся тогда формируем список
        If SelectParcel.Status = PromptStatus.OK Then
            Dim acSSetCadastralObject As SelectionSet = SelectParcel.Value
            listAllCadastralObject = SelectCadastralObject.getCadastralObject(db, acSSetCadastralObject)
            'сортируем объекты по описанию
            If listAllCadastralObject.Count > 0 Then
                dictAllCadastralObject = CadastralTools.SelectCadastralObject.getCadastralObjectByDesk(listAllCadastralObject, StructureElement.typeGeometryObject.polyline)
            End If
            If dictAllCadastralObject.Count > 0 Then
                Dim listTypeObject As List(Of String) = dictAllCadastralObject.Keys.ToList
                'вызываем форму
                Dim formCreateLabel As CadastralTools.FormCreateLabelParcels = New CadastralTools.FormCreateLabelParcels(generalDidectory, listLayer, listTextStyle, listTypeObject)
                formCreateLabel.ShowDialog()
                If formCreateLabel.boolShow = False Then
                    MsgBox("Прервано рользователем.")
                    Exit Sub
                Else
                    layerMLeader = formCreateLabel.nameLayer
                    nameStyleMLeader = formCreateLabel.nameStyleLeder
                    hText = formCreateLabel.Height
                    mask = formCreateLabel.maskTextLeader
                    listMaskField = CadastralTools.DataFormatting.ExtractNamesInAngleBrackets(mask)
                    putchTemplateXML = formCreateLabel.fileTemplateXML
                    putchTemplateDWG = putchTemplateXML.Replace(".xml", ".dwg")
                    nameTextStyle = formCreateLabel.nameTextStyle
                    deskObject = formCreateLabel.typeObject
                    labetMleader = formCreateLabel.labelMLeader
                End If
            End If
        End If
        '===============================================================================================================================
        'открываем транзакцию
        Dim tr As Transaction = db.TransactionManager.StartTransaction()
        Using tr
            Dim acBlkTbl As BlockTable = tr.GetObject(db.BlockTableId, OpenMode.ForRead)
            Dim acBlkTblRec As BlockTableRecord = tr.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForWrite)
            idTextStyle = StyleCadastralObject.getIDTextStyleByName(db, nameTextStyle)
            If IsNothing(idTextStyle) = True Then
                idTextStyle = db.Textstyle
            ElseIf idTextStyle.IsNull = True Then
                idTextStyle = db.Textstyle
            End If
            Dim styleMleader As CadastralLeaderStyle = New CadastralLeaderStyle()
            styleMleader.DBDrawing = db
            styleMleader.TemplateDWG = putchTemplateDWG
            styleMleader.TemplateXML = putchTemplateXML
            Dim idLayer As ObjectId = styleMleader.createLayer(layerMLeader)
            If IsNothing(idLayer) = False Then
                If idLayer.IsNull = False Then
                    styleMleader.NameLayer = layerMLeader
                End If
            End If
            idStyleMLeader = CadastralLeaderStyle.getStyleId(db, nameStyleMLeader)
            If IsNothing(idStyleMLeader) = True Then
                Dim boolCopyStyles As Boolean = CadastralLeaderStyle.copyStyleMLeaderDestDraw(putchTemplateDWG, nameStyleMLeader, False)
            ElseIf idStyleMLeader.IsNull = True Then
                Dim boolCopyStyles As Boolean = CadastralLeaderStyle.copyStyleMLeaderDestDraw(putchTemplateDWG, nameStyleMLeader, False)
            End If
            idStyleMLeader = CadastralLeaderStyle.getStyleId(db, nameStyleMLeader)
            If IsNothing(idStyleMLeader) = False Then
                If idStyleMLeader.IsNull = False Then
                    styleMleader.IDLeaderStyle = idStyleMLeader
                End If
            End If
            idTextStyle = StyleCadastralObject.getIDTextStyleByName(db, nameTextStyle)
            styleMleader.TextStyleLeader = idTextStyle
            styleMleader.Label = labetMleader
            'копируем таблицу PS из шаблона 
            Dim idMLeaderTablePs As ObjectId = FuncPropertySet.FuncReturnIDDictSetProperties("PROJECT_LABEL")
            If idMLeaderTablePs.IsNull = True Then
                idMLeaderTablePs = FuncPropertySet.FuncCreateTablePSByXML(putchTemplateXML, "PROJECT_LABEL")
            End If
            '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
            Dim acadTopologySuite As FuncNetTopologySuite = New FuncNetTopologySuite()
            Dim cadastralTopologySuite As CadastralTools.FuncNetTopologySuite = New CadastralTools.FuncNetTopologySuite
            Dim classDrawObject As CreateDWGObject = New CreateDWGObject(db)
            'смотрим тип объектов
            If dictAllCadastralObject.ContainsKey(deskObject) = True Then
                'получаем нужный тип объектов
                Dim dictCadastralObject As List(Of StructureElement) = dictAllCadastralObject.Item(deskObject)
                If dictCadastralObject.Count > 0 Then
                    'получаем номера объектов, чтобы найти счетчики
                    Dim listObjectNumber As Dictionary(Of Integer, List(Of StructureElement)) = CadastralTools.SelectCadastralObject.getCadastralObjectByProjectNumber(deskObject, listAllCadastralObject)
                    If listObjectNumber.Count > 0 Then
                        For i As Integer = 0 To listObjectNumber.Count - 1
                            Dim maskCounter As String = mask
                            Dim acMLeader As MLeader = Nothing
                            'список линий входящих в мультиполигон
                            Dim listCounters As List(Of StructureElement) = listObjectNumber.ElementAt(i).Value
                            Dim dataFirstLine As StructureElement = listCounters.First
                            Dim keyParam As String = dataFirstLine.KeyParameter
                            Dim cadastralMPolyline As MultiLineString = CadastralTools.SelectCadastralObject.createCadastralMPolyline(listCounters)
                            'ищем мультивыноску
                            Dim dataMLeader As StructureElement = CadastralTools.SelectCadastralObject.GetCadastralMLeaderFromMultiLineString(cadastralMPolyline, listAllCadastralObject)
                            If IsNothing(dataMLeader) = False Then
                                Dim hgLeader As String = dataMLeader.IdObject
                                Dim idLeader As ObjectId = AcadDataBase.getObjectIDByHandle(hgLeader)
                                If IsNothing(idLeader) = False Then
                                    If idLeader.IsNull = False Then
                                        acMleader = tr.GetObject(idLeader, OpenMode.ForWrite)
                                    End If
                                End If
                            End If
                            'геометрический центр объекта
                            Dim innerPoint As Geometries.Point = New Geometries.Point(New Coordinate)
                            If IsNothing(dataMLeader) Then
                                'находим самую длинную LineString
                                Dim longLineString As LineString = cadastralTopologySuite.GetLongestLineString(cadastralMPolyline)
                                'находим середину LineString
                            End If
                            'составляем новую метку, заменяем поля <....> значениями keyParameters за исключением поля Lenght - его считаем по факту
                            If listMaskField.Count > 0 Then
                                For k As Integer = 0 To listMaskField.Count - 1
                                    Dim nameField As String = listMaskField(k)
                                    If IsNothing(nameField) = True Then Continue For
                                    If nameField.Trim.Length = 0 Then Continue For
                                    If nameField Like "Lenght" Then
                                        'обновляем текст метки
                                        maskCounter = maskCounter.Replace("<Lenght>", Math.Round(cadastralMPolyline.Length, 2))
                                    Else
                                        'остальные поля не требуют обновления
                                        If maskCounter.IndexOf(nameField) > -1 Then
                                            Dim value As String = CadastralTools.JsonValidator.GetValueFromJson(keyParam, nameField)
                                            maskCounter = maskCounter.Replace("<" & nameField & ">", value)
                                        End If
                                    End If
                                Next k
                            End If
                            Dim boolUpdate As Boolean = False
                            If IsNothing(acMLeader) = False Then
                                If acMLeader.IsErased = False Then
                                    'обновляем текст выноски
                                    boolUpdate = updateTextLeader(acMLeader, maskCounter)
                                End If
                            End If
                            If boolUpdate = False Then
                                'создаем новую выноску
                                'Dim pointBound As Extents3d = entCounter.GeometricExtents
                                'acMLeader = classDrawObject.createLeader(New Point3d(innerPoint.X, innerPoint.Y, 0), maskCounter, pointBound.MaxPoint)
                                'WriteManualLeader(tr, acMleader, dataCadastralObject, parentLeader, deskLeader, globalMaskLeader, fileTemlateXML1, IDLabelPSTable)
                                styleMleader.setLeaderStyle(acMLeader)
                            End If
                        Next i
                    End If
                End If
            End If
            tr.Commit()
        End Using
    End Sub





























    '=============================================================================================
    'восстановить метки для участков
    <CommandMethod("RestoreLabelCadastralObject")>
    Public Sub RestoreLabelCadastralObject()
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim ed As Editor = acDoc.Editor
        Dim db As Database = acDoc.Database
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        'сохраняем документ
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
        Dim generalDidectory As String = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
        Dim listLayer As List(Of String) = StyleCadastralObject.getAllLayersDWG(db)
        Dim listTextStyle As List(Of String) = StyleCadastralObject.getAllTextStyleDwg(db)
        '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
        'блокируем чертеж
        Dim locker As Autodesk.AutoCAD.ApplicationServices.DocumentLock = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument.LockDocument
        Using locker
            Dim tr As Transaction = db.TransactionManager.StartTransaction()
            Using tr
                Dim acBlkTbl As BlockTable = tr.GetObject(db.BlockTableId, OpenMode.ForRead)
                Dim acBlkTblRec As BlockTableRecord = tr.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForWrite)
                Dim SelectParcel As PromptSelectionResult = ed.GetSelection()
                If SelectParcel.Status = PromptStatus.OK Then 'если выбор состоялся тогда продолжаем
                    Dim acSSetCadastralObject As SelectionSet = SelectParcel.Value
                    'фильтуем объекты
                    Dim dictCadastralAllObject As Dictionary(Of String, List(Of NetTopologySuite.Geometries.Geometry)) = SelectCadastralObject.getCadastralObjectBySelectionSet(db, acSSetCadastralObject)
                    If dictCadastralAllObject.Count = 0 Then
                        tr.Abort()
                        locker.Dispose()
                        MsgBox("Не удалось найти кадастровые объекты в выбранных примитивах.")
                        Exit Sub
                    End If
                    Dim listTypeObject As List(Of String) = dictCadastralAllObject.Keys.ToList
                    'вызываем форму
                    Dim formRectoreLabel As CadastralTools.FormCreateLabelParcels = New CadastralTools.FormCreateLabelParcels(generalDidectory, listLayer, listTextStyle, listTypeObject)
                    formRectoreLabel.ShowDialog()
                    If formRectoreLabel.boolShow = False Then
                        tr.Abort()
                        locker.Dispose()
                        MsgBox("Прервано рользователем.")
                        Exit Sub
                    End If
                    Dim layerMLeader As String = formRectoreLabel.nameLayer
                    Dim nameStyleMLeader As String = formRectoreLabel.nameStyleLeder
                    Dim hText As Double = formRectoreLabel.Height
                    Dim mask As String = formRectoreLabel.maskTextLeader
                    Dim arrayMask As String() = CadastralTools.CadastralLeader.ParseNumeratorDenominator(mask)
                    If IsArray(arrayMask) = True Then
                        If arrayMask.Length > 0 Then
                            mask = arrayMask(0)
                        End If
                        If arrayMask.Length > 1 Then
                            mask = mask & vbLf & arrayMask(1)
                        End If
                    End If
                    Dim templateXML As String = formRectoreLabel.fileTemplateXML
                    Dim templateDWG As String = templateXML.Replace(".xml", ".dwg")
                    Dim nameTextStyle As String = formRectoreLabel.nameTextStyle
                    Dim idTextStyle As ObjectId = StyleCadastralObject.getIDTextStyleByName(db, nameTextStyle)
                    If IsNothing(idTextStyle) = True Then
                        idTextStyle = db.Textstyle
                    ElseIf idTextStyle.IsNull = True Then
                        idTextStyle = db.Textstyle
                    End If
                    Dim styleMleader As CadastralLeaderStyle = New CadastralLeaderStyle()
                    styleMleader.DBDrawing = db
                    styleMleader.TemplateDWG = templateDWG
                    styleMleader.TemplateXML = templateXML
                    Dim idStyleMleader As ObjectId = CadastralLeaderStyle.getStyleId(db, nameStyleMLeader)
                    If IsNothing(idStyleMleader) = True Then
                        Dim boolCopyStyles As Boolean = CadastralLeaderStyle.copyStyleMLeaderDestDraw(templateDWG, nameStyleMLeader, False)
                    ElseIf idStyleMleader.IsNull = True Then
                        Dim boolCopyStyles As Boolean = CadastralLeaderStyle.copyStyleMLeaderDestDraw(templateDWG, nameStyleMLeader, False)
                    End If
                    idStyleMleader = CadastralLeaderStyle.getStyleId(db, nameStyleMLeader)
                    If IsNothing(idStyleMleader) = True Then
                        MsgBox("Не удалось скопировать стиль из внешнего файла")
                        Exit Sub
                    ElseIf idStyleMleader.IsNull = True Then
                        MsgBox("Не удалось скопировать стиль из внешнего файла")
                        Exit Sub
                    End If
                    'копируем таблицу PS
                    Dim idTablePs As ObjectId = FuncPropertySet.FuncReturnIDDictSetProperties("PROJECT_LABEL")
                    If idTablePs.IsNull = True Then
                        idTablePs = FuncPropertySet.FuncCreateTablePSByXML(templateXML, "PROJECT_LABEL")
                    End If
                    Dim listLeader As Dictionary(Of String, CadastralTools.StructureElement) = SelectCadastralObject.GetMLeaderDwg(db)
                    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                    Dim acadNetTopologySuite As FuncNetTopologySuite = New FuncNetTopologySuite()
                    Dim cadastralNetTopologySuite As CadastralTools.FuncNetTopologySuite = New CadastralTools.FuncNetTopologySuite
                    'смотрим тип объектов
                    Dim deskObject As String = formRectoreLabel.typeObject
                    If dictCadastralAllObject.ContainsKey(deskObject) = True Then
                        'получаем нужный тип объектов (если это полигоны, то еще с учетом дырок, если они там есть
                        Dim dictCadastralObject As Dictionary(Of String, List(Of NetTopologySuite.Geometries.Geometry)) = CadastralTools.SelectCadastralObject.getCadastralObjectByDesk(dictCadastralAllObject, deskObject)
                        If dictCadastralObject.Count > 0 Then
                            Dim cadastralStyle As CadastralLeaderStyle = New CadastralLeaderStyle
                            cadastralStyle.TemplateDWG = templateDWG
                            cadastralStyle.TemplateXML = templateXML
                            cadastralStyle.DBDrawing = db
                            cadastralStyle.NameLayer = layerMLeader
                            cadastralStyle.IDLeaderStyle = idStyleMleader
                            cadastralStyle.Label = formRectoreLabel.labelMLeader
                            cadastralStyle.TextStyleLeader = idTextStyle
                            CreateCadastralLeaders(dictCadastralObject, cadastralStyle, mask, listLeader, idTablePs)
                        End If
                    End If
                End If
                tr.Commit()
            End Using
        End Using
    End Sub

    Public Sub CreateCadastralLeaders(ByVal dictCadastralObject As Dictionary(Of String, List(Of NetTopologySuite.Geometries.Geometry)), ByRef leaderCadastralStyle As CadastralLeaderStyle, ByVal mask As String, ByRef listLeader As Dictionary(Of String, CadastralTools.StructureElement), ByVal idPSTable As ObjectId)
        If IsNothing(leaderCadastralStyle) = True Then Exit Sub
        Dim db As Database = leaderCadastralStyle.DBDrawing
        If IsNothing(db) = True Then Exit Sub
        If IsNothing(dictCadastralObject) = False Then
            If dictCadastralObject.Count > 0 Then
                'обозначение участка
                Dim tr As Transaction = db.TransactionManager.StartTransaction()
                Using tr
                    Dim acBlkTbl As BlockTable = tr.GetObject(db.BlockTableId, OpenMode.ForRead)
                    Dim acBlkTblRec As BlockTableRecord = tr.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForWrite)
                    Dim acadNetTopologySuite As FuncNetTopologySuite = New FuncNetTopologySuite()
                    Dim cadastralNetTopologySuite As CadastralTools.FuncNetTopologySuite = New CadastralTools.FuncNetTopologySuite
                    For i As Integer = 0 To dictCadastralObject.Count - 1
                        Dim listCadastralObject As List(Of NetTopologySuite.Geometries.Geometry) = dictCadastralObject.ElementAt(i).Value
                        'последовательно достаем объекты
                        For Each cadastralObject As NetTopologySuite.Geometries.Geometry In listCadastralObject
                            If IsNothing(cadastralObject) = True Then Continue For
                            Dim cadastralData As CadastralTools.StructureElement = cadastralObject.UserData
                            'габариты (прямоугольник)
                            Dim bounds = cadastralNetTopologySuite.GetBounds(cadastralObject)
                            If IsNothing(cadastralData) = False Then
                                Dim keyParam As String = cadastralData.KeyParameter
                                If IsNothing(keyParam) = True Then Continue For
                                If keyParam.Trim.Length = 0 Then Continue For
                                Dim dictCadastralData As Dictionary(Of String, Object) = CadastralTools.JsonValidator.DeserializeJsonToDictionary(keyParam) 'FuncPropertySet.FuncReadDataIoDictionary(acEnt, namePs)
                                If IsNothing(dictCadastralData) = True Then Continue For
                                'составляем метку
                                If dictCadastralData.Count > 0 And mask.Trim.Length > 0 Then
                                    Dim textLeader As String = mask
                                    For j As Integer = 0 To dictCadastralData.Count - 1
                                        Dim nameField As String = dictCadastralData.ElementAt(j).Key
                                        If IsNothing(nameField) = True Then Continue For
                                        If nameField.Trim.Length = 0 Then Continue For
                                        Dim value As String = dictCadastralData.ElementAt(j).Value
                                        'поле Area и поле Lenght обраьатывает особым образом
                                        If nameField Like "Area" Or nameField Like "area" Then
                                            If TypeOf cadastralObject Is Geometries.Polygon Then
                                                Dim cadastralPolugon As NetTopologySuite.Geometries.Polygon = cadastralObject
                                                'id основного контура
                                                Dim idPline As ObjectId = AcadFunction.FuncReturnObjectID(cadastralData.IdObject)
                                                'забираем островки
                                                Dim arrayLineRing As Geometries.LinearRing() = cadastralPolugon.Holes
                                                Dim listRingId As New List(Of String)
                                                If IsArray(arrayLineRing) = True Then
                                                    For k As Integer = 0 To arrayLineRing.Length - 1
                                                        Dim lineR As Geometries.LinearRing = arrayLineRing(k)
                                                        Dim userData As StructureElement = lineR.UserData
                                                        If IsNothing(userData) = False Then
                                                            Dim hgObject As String = userData.IdObject
                                                            Dim idPlineRing As ObjectId = AcadFunction.FuncReturnObjectID(hgObject)
                                                            listRingId.Add(idPlineRing.ToString)
                                                        End If
                                                    Next k
                                                End If
                                                value = CadastralTools.CadastralLeader.getAreaCadastralObject(idPline.ToString, listRingId)
                                            End If
                                        End If
                                        Dim strNameField As String = "<" & nameField & ">"
                                        If textLeader.IndexOf(strNameField) > -1 Then
                                            textLeader = textLeader.Replace(strNameField, value)
                                        End If
                                    Next j
                                    'оформление метки
                                    Dim localId As String = cadastralData.IdElement
                                    Dim idTextStyle As ObjectId = leaderCadastralStyle.TextStyleLeader
                                    '==============================================================================================================
                                    'ищем существующую мультивыноску
                                    Dim dataMleader As CadastralTools.StructureElement = CadastralTools.CadastralLeader.getMleaderCadastralObject(localId, listLeader)
                                    Dim boolCurrentMLeader As Boolean = False
                                    If IsNothing(dataMleader) = False Then
                                        'мультивыноска существует
                                        Dim hgStr As String = dataMleader.IdObject
                                        If IsNothing(hgStr) = False Then
                                            If hgStr.Trim.Length > 0 Then
                                                Dim idMLeader As ObjectId = AcadFunction.FuncReturnObjectID(hgStr)
                                                If IsNothing(idMLeader) = False Then
                                                    If idMLeader.IsNull = False Then
                                                        Dim MLeader1 As MLeader = tr.GetObject(idMLeader, OpenMode.ForWrite)
                                                        If MLeader1.IsErased = False Then
                                                            If MLeader1.IsWriteEnabled = True Then
                                                                Dim acMText1 As MText = MLeader1.MText
                                                                acMText1.SetDatabaseDefaults()
                                                                acMText1.Contents = textLeader
                                                                MLeader1.MText = acMText1
                                                                If leaderCadastralStyle.HeightTextLeader > 0 Then
                                                                    acMText1.Height = leaderCadastralStyle.HeightTextLeader
                                                                End If
                                                                leaderCadastralStyle.setLeaderStyle(MLeader1)
                                                                'пишем служебную информацию
                                                                Dim dataNewMLeader As CadastralTools.StructureElement = CadastralTools.CadastralLeader.createLeaderXData(cadastralData, leaderCadastralStyle.Label, mask, leaderCadastralStyle.TemplateXML)
                                                                Dim boolWriteData As Boolean = FuncXRecords.setXRecords(MLeader1, dataNewMLeader)
                                                                If IsNothing(idPSTable) = False Then
                                                                    If idPSTable.IsNull = False Then
                                                                        Dim boolCreateTbl As Boolean = FuncPropertySet.FuncAddDataSetProperties(MLeader1, idPSTable)
                                                                        Dim boolWriteDAta1 As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(MLeader1, dataNewMLeader)
                                                                    End If
                                                                End If
                                                                boolCurrentMLeader = True
                                                            End If
                                                        End If
                                                    End If
                                                End If
                                            End If
                                        End If
                                    End If
                                    If boolCurrentMLeader = False Then
                                        Dim MLeader1 As MLeader = New MLeader
                                        MLeader1.SetDatabaseDefaults()
                                        'точка вставки
                                        Dim CoordText As Point3d = New Point3d
                                        Dim MaxPoint As Point3d = New Point3d(bounds.Value.MaxX, bounds.Value.MaxY, 0)
                                        If cadastralData.TypeGeometry = CadastralTools.StructureElement.typeGeometryObject.polygon Then
                                            Dim pt As NetTopologySuite.Geometries.Point = cadastralNetTopologySuite.GetInteriorPoint(cadastralObject)
                                            CoordText = New Point3d(pt.X, pt.Y, 0)
                                            Dim leaderIndex As Integer = MLeader1.AddLeader()
                                            Dim leaderLineIndex As Integer = MLeader1.AddLeaderLine(leaderIndex)
                                            MLeader1.AddFirstVertex(leaderLineIndex, CoordText)
                                            MLeader1.AddLastVertex(leaderLineIndex, MaxPoint)
                                            MLeader1.ContentType = ContentType.MTextContent
                                            Dim acMText1 As MText = New MText()
                                            acMText1.SetDatabaseDefaults()
                                            acMText1.Contents = textLeader
                                            MLeader1.MText = acMText1
                                            If leaderCadastralStyle.HeightTextLeader > 0 Then
                                                acMText1.Height = leaderCadastralStyle.HeightTextLeader
                                            End If
                                            leaderCadastralStyle.setLeaderStyle(MLeader1)
                                            acBlkTblRec.AppendEntity(MLeader1)
                                            tr.AddNewlyCreatedDBObject(MLeader1, True)
                                            Dim dataNewMLeader As CadastralTools.StructureElement = CadastralTools.CadastralLeader.createLeaderXData(cadastralData, leaderCadastralStyle.Label, mask, leaderCadastralStyle.TemplateXML)
                                            Dim boolWriteData As Boolean = FuncXRecords.setXRecords(MLeader1, dataNewMLeader)
                                            If IsNothing(idPSTable) = False Then
                                                If idPSTable.IsNull = False Then
                                                    Dim boolCreateTbl As Boolean = FuncPropertySet.FuncAddDataSetProperties(MLeader1, idPSTable)
                                                    Dim boolWriteDAta1 As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(MLeader1, dataNewMLeader)
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                            End If
                        Next
                    Next i
                    tr.Commit()
                End Using
            End If
        End If
    End Sub
    Public Sub CreateCadastralLeader(ByRef db As Database, ByVal cadastralObject As NetTopologySuite.Geometries.Geometry, ByRef leaderCadastralStyle As CadastralLeaderStyle, ByVal mask As String)
        If IsNothing(db) = True Then Exit Sub
        If IsNothing(cadastralObject) Then Exit Sub
        If IsNothing(leaderCadastralStyle) = True Then
            leaderCadastralStyle = New CadastralLeaderStyle()
            leaderCadastralStyle.DBDrawing = db
            'обозначение участка
            Dim acadNetTopologySuite As FuncNetTopologySuite = New FuncNetTopologySuite()
            Dim cadastralNetTopologySuite As CadastralTools.FuncNetTopologySuite = New CadastralTools.FuncNetTopologySuite
            'открываем транзакцию
            Dim tr As Transaction = db.TransactionManager.StartTransaction()
            Using tr
                Dim acBlkTbl As BlockTable = tr.GetObject(db.BlockTableId, OpenMode.ForRead)
                Dim acBlkTblRec As BlockTableRecord = tr.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForWrite)
                Dim cadastralData As CadastralTools.StructureElement = cadastralObject.UserData
                'габариты (прямоугольник)
                Dim bounds = cadastralNetTopologySuite.GetBounds(cadastralObject)
                If IsNothing(cadastralData) = False Then
                    Dim keyParam As String = cadastralData.KeyParameter
                    If IsNothing(keyParam) = True Then
                        tr.Abort()
                        Exit Sub
                    End If
                    If keyParam.Trim.Length = 0 Then
                        tr.Abort()
                        Exit Sub
                    End If
                    Dim dictCadastralData As Dictionary(Of String, Object) = CadastralTools.JsonValidator.DeserializeJsonToDictionary(keyParam) 'FuncPropertySet.FuncReadDataIoDictionary(acEnt, namePs)
                    If IsNothing(dictCadastralData) = True Then
                        tr.Abort()
                        Exit Sub
                    End If
                    'составляем метку
                    If dictCadastralData.Count > 0 And mask.Trim.Length > 0 Then
                        Dim textLeader As String = mask
                        For j As Integer = 0 To dictCadastralData.Count - 1
                            Dim nameField As String = dictCadastralData.ElementAt(j).Key
                            If IsNothing(nameField) = True Then Continue For
                            If nameField.Trim.Length = 0 Then Continue For
                            Dim value As String = dictCadastralData.ElementAt(j).Value
                            'поле Area и поле Lenght обраьатывает особым образом
                            If nameField Like "Area" Or nameField Like "area" Then
                                If TypeOf cadastralObject Is Geometries.Polygon Then
                                    Dim cadastralPolugon As NetTopologySuite.Geometries.Polygon = cadastralObject
                                    'id основного контура
                                    Dim idPline As ObjectId = AcadFunction.FuncReturnObjectID(cadastralData.IdObject)
                                    'забираем островки
                                    Dim arrayLineRing As Geometries.LinearRing() = cadastralPolugon.Holes
                                    Dim listRingId As New List(Of String)
                                    If IsArray(arrayLineRing) = True Then
                                        For k As Integer = 0 To arrayLineRing.Length - 1
                                            Dim lineR As Geometries.LinearRing = arrayLineRing(k)
                                            Dim userData As StructureElement = lineR.UserData
                                            If IsNothing(userData) = False Then
                                                Dim hgObject As String = userData.IdObject
                                                Dim idPlineRing As ObjectId = AcadFunction.FuncReturnObjectID(hgObject)
                                                listRingId.Add(idPlineRing.ToString)
                                            End If
                                        Next k
                                    End If
                                    value = CadastralTools.CadastralLeader.getAreaCadastralObject(idPline.ToString, listRingId)
                                End If
                            End If
                            Dim strNameField As String = "<" & nameField & ">"
                            If textLeader.IndexOf(strNameField) > -1 Then
                                textLeader = textLeader.Replace(strNameField, value)
                            End If
                        Next j
                        'оформление метки
                        Dim localId As String = cadastralData.IdElement
                        Dim idTextStyle As ObjectId = leaderCadastralStyle.TextStyleLeader
                        '==============================================================================================================
                        'ищем существующую мультивыноску
                        Dim dataMleader As CadastralTools.StructureElement = Nothing 'CadastralTools.CadastralLeader.getMleaderCadastralObject(localId, listLeader)
                        Dim boolCurrentMLeader As Boolean = False
                        If IsNothing(dataMleader) = False Then
                            'мультивыноска существует
                            Dim hgStr As String = dataMleader.IdObject
                            If IsNothing(hgStr) = False Then
                                If hgStr.Trim.Length > 0 Then
                                    Dim idMLeader As ObjectId = AcadFunction.FuncReturnObjectID(hgStr)
                                    If IsNothing(idMLeader) = False Then
                                        If idMLeader.IsNull = False Then
                                            Dim MLeader1 As MLeader = tr.GetObject(idMLeader, OpenMode.ForWrite)
                                            If MLeader1.IsErased = False Then
                                                If MLeader1.IsWriteEnabled = True Then
                                                    Dim acMText1 As MText = MLeader1.MText
                                                    acMText1.SetDatabaseDefaults()
                                                    acMText1.Contents = textLeader
                                                    MLeader1.MText = acMText1
                                                    If leaderCadastralStyle.HeightTextLeader > 0 Then
                                                        acMText1.Height = leaderCadastralStyle.HeightTextLeader
                                                    End If
                                                    leaderCadastralStyle.setLeaderStyle(MLeader1)
                                                    'пишем служебную информацию
                                                    Dim dataNewMLeader As CadastralTools.StructureElement = CadastralTools.CadastralLeader.createLeaderXData(cadastralData, leaderCadastralStyle.Label, mask, leaderCadastralStyle.TemplateXML)
                                                    Dim boolWriteData As Boolean = FuncXRecords.setXRecords(MLeader1, dataNewMLeader)
                                                    'If IsNothing(idPSTable) = False Then
                                                    '    If idPSTable.IsNull = False Then
                                                    '        Dim boolCreateTbl As Boolean = FuncPropertySet.FuncAddDataSetProperties(MLeader1, idPSTable)
                                                    '        Dim boolWriteDAta1 As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(MLeader1, dataNewMLeader)
                                                    '    End If
                                                    'End If
                                                    boolCurrentMLeader = True
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                            End If
                        End If
                        If boolCurrentMLeader = False Then
                            Dim MLeader1 As MLeader = New MLeader
                            MLeader1.SetDatabaseDefaults()
                            'точка вставки
                            Dim CoordText As Point3d = New Point3d
                            Dim MaxPoint As Point3d = New Point3d(bounds.Value.MaxX, bounds.Value.MaxY, 0)
                            If cadastralData.TypeGeometry = CadastralTools.StructureElement.typeGeometryObject.polygon Then
                                Dim pt As NetTopologySuite.Geometries.Point = cadastralNetTopologySuite.GetInteriorPoint(cadastralObject)
                                CoordText = New Point3d(pt.X, pt.Y, 0)
                                Dim leaderIndex As Integer = MLeader1.AddLeader()
                                Dim leaderLineIndex As Integer = MLeader1.AddLeaderLine(leaderIndex)
                                MLeader1.AddFirstVertex(leaderLineIndex, CoordText)
                                MLeader1.AddLastVertex(leaderLineIndex, MaxPoint)
                                MLeader1.ContentType = ContentType.MTextContent
                                Dim acMText1 As MText = New MText()
                                acMText1.SetDatabaseDefaults()
                                acMText1.Contents = textLeader
                                MLeader1.MText = acMText1
                                If leaderCadastralStyle.HeightTextLeader > 0 Then
                                    acMText1.Height = leaderCadastralStyle.HeightTextLeader
                                End If
                                leaderCadastralStyle.setLeaderStyle(MLeader1)
                                acBlkTblRec.AppendEntity(MLeader1)
                                tr.AddNewlyCreatedDBObject(MLeader1, True)
                                Dim dataNewMLeader As CadastralTools.StructureElement = CadastralTools.CadastralLeader.createLeaderXData(cadastralData, leaderCadastralStyle.Label, mask, leaderCadastralStyle.TemplateXML)
                                Dim boolWriteData As Boolean = FuncXRecords.setXRecords(MLeader1, dataNewMLeader)
                                'If IsNothing(idPSTable) = False Then
                                '    If idPSTable.IsNull = False Then
                                '        Dim boolCreateTbl As Boolean = FuncPropertySet.FuncAddDataSetProperties(MLeader1, idPSTable)
                                '        Dim boolWriteDAta1 As Boolean = FuncPropertySet.FuncWriteDataSetByStructureElement(MLeader1, dataNewMLeader)
                                '    End If
                                'End If
                            End If
                        End If
                    End If
                End If
                tr.Commit()
            End Using
        End If
    End Sub
End Class
