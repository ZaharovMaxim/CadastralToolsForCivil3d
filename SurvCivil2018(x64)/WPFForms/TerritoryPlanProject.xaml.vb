Imports System.Collections.ObjectModel
Imports System.IO
Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Input
Imports System.Windows.Media
Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Application = Autodesk.AutoCAD.ApplicationServices.Application
Imports System.Environment
Imports System.Xml
Imports System.ComponentModel
Imports NetTopologySuite.Geometries
Imports NetTopologySuite.IO
Imports NetTopologySuite.Operation.Buffer
Imports System.Windows.Forms
Imports CadastralTools
Imports Microsoft.Office.Interop.Word
Imports Document = Autodesk.AutoCAD.ApplicationServices.Document
Imports Editor = Autodesk.AutoCAD.EditorInput.Editor
Imports XmlNode = System.Xml.XmlNode

Public Class XRefHighlighter
    Public Shared Sub HighlightXRefEntity(xrefName As String, handleID As String)
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        Dim db As Database = doc.Database
        Dim ed As Editor = doc.Editor

        Using trans As Transaction = db.TransactionManager.StartTransaction()
            Try
                Dim bt As BlockTable = trans.GetObject(db.BlockTableId, OpenMode.ForRead)

                If bt.Has(xrefName) Then
                    Dim blockId As ObjectId = bt(xrefName)
                    Dim btr As BlockTableRecord = trans.GetObject(blockId, OpenMode.ForRead)

                    If btr.IsFromExternalReference Then
                        For Each id As ObjectId In btr
                            Dim acEnt As Entity = trans.GetObject(id, OpenMode.ForRead)
                            If acEnt.Id.IsNull = False AndAlso acEnt.Handle.ToString() = handleID Then
                                ' Временное выделение объекта
                                Dim objIds As ObjectId() = {id}
                                ed.SetImpliedSelection(objIds)
                                ed.WriteMessage(vbLf & "Объект выделен: " & acEnt.Handle.ToString())

                                ' Показ сообщения
                                ed.WriteMessage(vbLf & "Примитив во внешней ссылке подсвечен")
                                Exit For
                            End If
                        Next
                    End If
                End If

                trans.Commit()
            Catch ex As Exception
                ed.WriteMessage(vbLf & "Ошибка выделения: " & ex.Message)
                trans.Abort()
            End Try
        End Using
    End Sub
End Class

Public Class TerritoryPlanProject
    Public PutchFileTemplateDwg As String = ""
    Public PutchFileTemplateXml As String = ""
    Public PutchSemanticData As String = ""
    Public Shared custdata As ObservableCollection(Of Customer) = New ObservableCollection(Of Customer)

    Private WithEvents _editor As Autodesk.AutoCAD.EditorInput.Editor
    Private foundNodes As New List(Of TreeNode)()
    Private currentIndex As Integer = -1
    Public listCadastralObject As New List(Of StructureElement)

    Public Enum SearchFromEndMode
        EndsWith        ' Точное совпадение с конца
        ContainsFromEnd ' Содержит текст ближе к концу
        LastIndexOf     ' Последнее вхождение
    End Enum

    Public Class LandCategory
        Public Property Name As String
        Public Property Code As String

        Public Overrides Function ToString() As String
            Return $"{Name} ({Code})"
        End Function
    End Class
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'столбцы
    Public Class Customer
        Implements System.ComponentModel.INotifyPropertyChanged
        Public Event PropertyChanged As System.ComponentModel.PropertyChangedEventHandler Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
        Public Property name_Field As String
        Public Property Имя_свойства As String
        Public Property Значение As String
    End Class
    Structure CentrePolygon
        Dim x As Double
        Dim y As Double
    End Structure
    'возвращает корневой элемент дерева вида
    Public Function getRootTreeViewItem(currentItem As TreeViewItem) As TreeViewItem
        If currentItem Is Nothing Then Return Nothing
        Dim parent As DependencyObject = currentItem.Parent
        ' Поднимаемся вверх по иерархии пока не найдем корень
        While parent IsNot Nothing AndAlso TypeOf parent IsNot Controls.TreeView
            If TypeOf parent Is TreeViewItem Then
                currentItem = DirectCast(parent, TreeViewItem)
            End If
            parent = VisualTreeHelper.GetParent(parent)
        End While
        Return currentItem
    End Function
    ''' <summary>
    ''' Возвращает КОПИЮ сущности из внешнего DWG по её Handle.
    ''' Возвращённый объект НЕ привязан к БД-источнику (вызывающий обязан Dispose).
    ''' Если сущность не найдена — возвращает Nothing.
    ''' </summary>
    Public Shared Function getEntityXRef(ByVal putchDWG As String, ByVal handleID As String) As Autodesk.AutoCAD.DatabaseServices.Entity
        getEntityXRef = Nothing

        If String.IsNullOrEmpty(putchDWG) OrElse String.IsNullOrEmpty(handleID) Then
            Return Nothing
        End If
        If Not File.Exists(putchDWG) Then
            Return Nothing
        End If

        Dim ln As Long
        Try
            ln = Convert.ToInt64(handleID, 16)
        Catch ex As FormatException
            Return Nothing
        Catch ex As OverflowException
            Return Nothing
        End Try

        Dim hn As New Handle(ln)

        Try
            Using sourceDb As New Database(False, True)
                Try
                    sourceDb.ReadDwgFile(putchDWG, System.IO.FileShare.Read, True, String.Empty)
                Catch ex As Autodesk.AutoCAD.Runtime.Exception
                    Return Nothing
                End Try

                Using sourceTr As Transaction = sourceDb.TransactionManager.StartTransaction()
                    ' Ищем ObjectId по handle
                    Dim id As ObjectId = sourceDb.GetObjectId(False, hn, 0)
                    If id.IsNull OrElse id.IsErased Then
                        sourceTr.Abort()
                        Return Nothing
                    End If

                    ' Пробуем получить именно Entity
                    Dim acEnt As Entity = TryCast(sourceTr.GetObject(id, OpenMode.ForRead, False), Entity)
                    If acEnt Is Nothing Then
                        sourceTr.Abort()
                        Return Nothing
                    End If

                    ' Возвращаем КОПИЮ, отвязанную от sourceDb
                    Dim clone As Entity = TryCast(acEnt.Clone(), Entity)
                    sourceTr.Commit()
                    Return clone
                End Using
            End Using
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            Return Nothing
        Catch ex As System.Exception
            Return Nothing
        End Try
    End Function
    '===================================================================================================================
    'функция читает все подключенные ссылки к файлу dwg (первый элемент в списке - это исходный чертеж к которому подключены ссылки)
    Public Shared Function getXRefDwg(ByRef arrayXRef As String(,)) As Boolean
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then
            Return False
        End If

        Dim db As Database = doc.Database
        Dim putchDwg As String = doc.Name
        Dim countArrayXRef As Integer = 0

        If arrayXRef IsNot Nothing Then
            Erase arrayXRef
        End If

        ' массив внешних ссылок: строка 0 — имя, 1 — путь, 2 — статус
        ' первый элемент всегда активный чертёж
        ReDim Preserve arrayXRef(2, countArrayXRef)
        arrayXRef(0, countArrayXRef) = Path.GetFileNameWithoutExtension(putchDwg)
        arrayXRef(1, countArrayXRef) = putchDwg
        arrayXRef(2, countArrayXRef) = ""
        countArrayXRef += 1

        Dim dirPath As String = Path.GetDirectoryName(putchDwg)

        ' граф XRef строим один раз — это дорогостоящая операция
        Dim xrefInfo As XrefGraph = Nothing

        Using trans As Transaction = db.TransactionManager.StartTransaction()
            Try
                Dim bt As BlockTable = trans.GetObject(db.BlockTableId, OpenMode.ForRead)

                For Each blockId As ObjectId In bt
                    Dim btr As BlockTableRecord = trans.GetObject(blockId, OpenMode.ForRead)

                    If Not btr.IsFromExternalReference Then
                        Continue For
                    End If

                    putchDwg = btr.PathName

                    ' Разрешаем относительные пути (..\ , .\ , ../ и т.п.)
                    If Not Path.IsPathRooted(putchDwg) Then
                        putchDwg = Path.GetFullPath(Path.Combine(dirPath, putchDwg))
                    End If

                    If Not File.Exists(putchDwg) Then
                        Continue For
                    End If

                    ' Проверка на дубликат — точное сравнение путей без учёта регистра
                    Dim boolRecDWG As Boolean = False
                    For i As Integer = 0 To countArrayXRef - 1
                        If String.Equals(arrayXRef(1, i), putchDwg, StringComparison.OrdinalIgnoreCase) Then
                            boolRecDWG = True
                            Exit For
                        End If
                    Next

                    If boolRecDWG Then
                        Continue For
                    End If

                    ReDim Preserve arrayXRef(2, countArrayXRef)
                    arrayXRef(0, countArrayXRef) = btr.Name
                    arrayXRef(1, countArrayXRef) = putchDwg

                    ' Статус ищем в графе XRef (строим его один раз)
                    If xrefInfo Is Nothing Then
                        xrefInfo = db.GetHostDwgXrefGraph(True)
                    End If

                    For i As Integer = 0 To xrefInfo.NumNodes - 1
                        Dim node As XrefGraphNode = xrefInfo.GetXrefNode(i)
                        If String.Equals(node.Name, btr.Name, StringComparison.OrdinalIgnoreCase) Then
                            arrayXRef(2, countArrayXRef) = node.XrefStatus.ToString()
                            Exit For
                        End If
                    Next

                    countArrayXRef += 1
                Next

                trans.Commit()
            Catch ex As Autodesk.AutoCAD.Runtime.Exception
                trans.Abort()
                Return False
            Catch ex As System.Exception
                trans.Abort()
                Return False
            End Try
        End Using

        Return True
    End Function
    '===================================================================================================================
    'функция читает характеристики объектов из активного чертежа
    Public Shared Function getPropertySetEntity() As Dictionary(Of String, Dictionary(Of String, String(,)))
        Dim result As New Dictionary(Of String, Dictionary(Of String, String(,)))

        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        If acDoc Is Nothing Then
            Return result
        End If
        Dim acCurDb As Database = acDoc.Database

        Try
            Using acTrans As Transaction = acCurDb.TransactionManager.StartTransaction()
                Dim acBlkTbl As BlockTable =
                TryCast(acTrans.GetObject(acCurDb.BlockTableId, OpenMode.ForRead), BlockTable)
                If acBlkTbl Is Nothing Then
                    acTrans.Abort()
                    Return result
                End If

                Dim btr As BlockTableRecord =
                TryCast(acTrans.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForRead), BlockTableRecord)
                If btr Is Nothing Then
                    acTrans.Abort()
                    Return result
                End If

                For Each idObject As ObjectId In btr
                    If idObject.IsNull OrElse idObject.IsErased Then
                        Continue For
                    End If

                    Dim entObject As Entity = TryCast(acTrans.GetObject(idObject, OpenMode.ForRead), Entity)
                    If entObject Is Nothing Then
                        Continue For
                    End If

                    Dim setIds As ObjectIdCollection =
                    Autodesk.AEC.PropertyData.DatabaseServices.PropertyDataServices.GetPropertySets(entObject)
                    If setIds Is Nothing OrElse setIds.Count = 0 Then
                        Continue For
                    End If

                    Dim handleStr As String = entObject.Handle.ToString()

                    For Each psId As ObjectId In setIds
                        If psId.IsNull OrElse psId.IsErased Then
                            Continue For
                        End If

                        Dim pset As Autodesk.AEC.PropertyData.DatabaseServices.PropertySet =
                        TryCast(acTrans.GetObject(psId, OpenMode.ForRead, False, False),
                                Autodesk.AEC.PropertyData.DatabaseServices.PropertySet)
                        If pset Is Nothing Then
                            Continue For
                        End If

                        Dim nameTable As String = pset.PropertySetDefinitionName
                        If String.IsNullOrEmpty(nameTable) Then
                            Continue For
                        End If

                        Dim psetDataColl As Autodesk.AEC.PropertyData.DatabaseServices.PropertySetDataCollection =
                        pset.PropertySetData
                        If psetDataColl Is Nothing OrElse psetDataColl.Count = 0 Then
                            Continue For
                        End If

                        Dim arrayData(2, psetDataColl.Count - 1) As String
                        Dim countArrayData As Integer = 0
                        For j As Integer = 0 To psetDataColl.Count - 1
                            Try
                                Dim pTempData As Autodesk.AEC.PropertyData.DatabaseServices.PropertySetData =
                                psetDataColl.Item(j)
                                If pTempData Is Nothing Then
                                    Continue For
                                End If
                                Dim dataField As String = pset.PropertyIdToName(pTempData.Id)
                                If dataField IsNot Nothing Then
                                    Dim deskField As String = pset.Description
                                    If IsNothing(deskField) = True Then deskField = dataField
                                    If deskField.Trim.Length = 0 Then deskField = dataField
                                    Dim data As String = Convert.ToString(pTempData.GetData())
                                    arrayData(0, countArrayData) = dataField
                                    arrayData(1, countArrayData) = data
                                    arrayData(2, countArrayData) = deskField
                                    countArrayData += 1
                                End If
                            Catch ex As Autodesk.AutoCAD.Runtime.Exception
                                ' логирование при необходимости
                            Catch ex As System.Exception
                                ' логирование при необходимости
                            End Try
                        Next j
                        If result.ContainsKey(nameTable) Then
                            Dim subDict As Dictionary(Of String, String(,)) = result.Item(nameTable)
                            If Not subDict.ContainsKey(handleStr) Then
                                subDict.Add(handleStr, arrayData)
                            End If
                        Else
                            Dim subDict As New Dictionary(Of String, String(,))(StringComparer.OrdinalIgnoreCase)
                            subDict.Add(handleStr, arrayData)
                            result.Add(nameTable, subDict)
                        End If
                    Next
                Next
                acTrans.Commit()
            End Using
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
        Catch ex As System.Exception
        End Try
        Return result
    End Function

    '===================================================================================================================
    'функция читает характеристики объектов из внешних ссылок
    Public Shared Function getPropertySetEntityXRef(ByVal putchDWG As String) As Dictionary(Of String, Dictionary(Of String, String(,)))
        Dim result As New Dictionary(Of String, Dictionary(Of String, String(,)))
        If String.IsNullOrEmpty(putchDWG) OrElse Not File.Exists(putchDWG) Then
            Return result
        End If
        Try
            Using sourceDb As New Database(False, True)
                Try
                    sourceDb.ReadDwgFile(putchDWG, System.IO.FileShare.Read, True, String.Empty)
                Catch ex As Autodesk.AutoCAD.Runtime.Exception
                    Return result
                End Try

                Using sourceTr As Transaction = sourceDb.TransactionManager.StartTransaction()
                    Dim sourceBtr As BlockTableRecord = TryCast(sourceTr.GetObject(sourceDb.CurrentSpaceId, OpenMode.ForRead, False), BlockTableRecord)
                    If sourceBtr Is Nothing Then
                        sourceTr.Abort()
                        Return result
                    End If

                    For Each idObject As ObjectId In sourceBtr
                        If idObject.IsNull OrElse idObject.IsErased Then
                            Continue For
                        End If

                        Dim entObject As Entity = TryCast(sourceTr.GetObject(idObject, OpenMode.ForRead), Entity)
                        If entObject Is Nothing Then
                            Continue For
                        End If

                        Dim setIds As ObjectIdCollection = Autodesk.AEC.PropertyData.DatabaseServices.PropertyDataServices.GetPropertySets(entObject)
                        If setIds Is Nothing OrElse setIds.Count = 0 Then
                            Continue For
                        End If

                        Dim handleStr As String = entObject.Handle.ToString()

                        For Each psId As ObjectId In setIds
                            If psId.IsNull OrElse psId.IsErased Then
                                Continue For
                            End If

                            Dim pset As Autodesk.AEC.PropertyData.DatabaseServices.PropertySet =
                            TryCast(sourceTr.GetObject(psId, OpenMode.ForRead, False, False),
                                    Autodesk.AEC.PropertyData.DatabaseServices.PropertySet)
                            If pset Is Nothing Then
                                Continue For
                            End If

                            Dim nameTable As String = pset.PropertySetDefinitionName
                            Dim deskTable As String = pset.Description
                            If String.IsNullOrEmpty(nameTable) Then
                                Continue For
                            End If
                            If String.IsNullOrEmpty(deskTable) Then
                                deskTable = nameTable
                            End If
                            If deskTable.Trim.Length = 0 Then
                                deskTable = nameTable
                            End If

                            Dim psetDataColl As Autodesk.AEC.PropertyData.DatabaseServices.PropertySetDataCollection = pset.PropertySetData
                            If psetDataColl Is Nothing OrElse psetDataColl.Count = 0 Then
                                Continue For
                            End If

                            Dim arrayData(2, psetDataColl.Count - 1) As String
                            Dim countArrayData As Integer = 0
                            For j As Integer = 0 To psetDataColl.Count - 1
                                Try
                                    Dim pTempData As Autodesk.AEC.PropertyData.DatabaseServices.PropertySetData = psetDataColl.Item(j)
                                    If pTempData Is Nothing Then
                                        Continue For
                                    End If
                                    Dim dataField As String = pset.PropertyIdToName(pTempData.Id)
                                    If dataField IsNot Nothing Then
                                        Dim deskField As String = pset.Description
                                        If IsNothing(deskField) = True Then deskField = dataField
                                        If deskField.Trim.Length = 0 Then deskField = dataField
                                        Dim data As String = Convert.ToString(pTempData.GetData())
                                        arrayData(0, countArrayData) = dataField
                                        arrayData(1, countArrayData) = data
                                        arrayData(2, countArrayData) = deskField
                                        countArrayData += 1
                                    End If
                                Catch ex As Autodesk.AutoCAD.Runtime.Exception
                                    ' логирование при необходимости
                                Catch ex As System.Exception
                                    ' логирование при необходимости
                                End Try
                            Next j

                            If result.ContainsKey(nameTable) Then
                                Dim subDict As Dictionary(Of String, String(,)) = result.Item(nameTable)
                                If Not subDict.ContainsKey(handleStr) Then
                                    subDict.Add(handleStr, arrayData)
                                End If
                            Else
                                Dim subDict As New Dictionary(Of String, String(,))(StringComparer.OrdinalIgnoreCase)
                                subDict.Add(handleStr, arrayData)
                                result.Add(nameTable, subDict)
                            End If
                        Next
                    Next
                    sourceTr.Commit()
                End Using
            End Using
        Catch ex As Autodesk.AutoCAD.Runtime.Exception

        Catch ex As System.Exception

        End Try
        Return result
    End Function
    '===================================================================================================================
    'функция перезаписывает характеристики объекта
    Public Shared Function setPropertySetEntityXRef(ByVal xrefName As String, ByVal handleID As String, ByVal dictionaryPropertyPS As Dictionary(Of String, String(,))) As Boolean
        setPropertySetEntityXRef = False
        If String.IsNullOrEmpty(xrefName) OrElse String.IsNullOrEmpty(handleID) Then
            Return False
        End If
        If dictionaryPropertyPS Is Nothing OrElse dictionaryPropertyPS.Count = 0 Then
            Return False
        End If

        Dim boolWritten As Boolean = False

        Try
            Dim doc As Document = Application.DocumentManager.MdiActiveDocument
            If doc Is Nothing Then
                Return False
            End If
            Dim database As Database = doc.Database
            Dim mXRefTree As XrefGraph = database.GetHostDwgXrefGraph(False)
            If mXRefTree Is Nothing OrElse mXRefTree.HostDrawing Is Nothing Then
                Return False
            End If

            Dim xrefDatatbase As Database = Nothing
            For i As Integer = 0 To mXRefTree.HostDrawing.NumOut - 1
                Dim xgn As XrefGraphNode = TryCast(mXRefTree.HostDrawing.Out(i), XrefGraphNode)
                If xgn Is Nothing Then
                    Continue For
                End If
                If String.Equals(xgn.Name, xrefName, StringComparison.OrdinalIgnoreCase) Then
                    xrefDatatbase = xgn.Database
                    Exit For
                End If
            Next

            If xrefDatatbase Is Nothing Then
                Return False
            End If

            Dim fileLock As XrefFileLock = XrefFileLock.LockFile(xrefDatatbase.XrefBlockId)
            If fileLock Is Nothing Then
                Return False
            End If

            Using fileLock
                xrefDatatbase.RestoreOriginalXrefSymbols()
                Try
                    Using tr As Transaction = xrefDatatbase.TransactionManager.StartTransaction()
                        ' Ищем ObjectId по handle — O(1) вместо перебора модельного пространства
                        Dim ln As Long
                        Try
                            ln = Convert.ToInt64(handleID, 16)
                        Catch ex As FormatException
                            tr.Abort()
                            Return False
                        Catch ex As OverflowException
                            tr.Abort()
                            Return False
                        End Try

                        Dim hn As New Handle(ln)
                        Dim id As ObjectId = xrefDatatbase.GetObjectId(False, hn, 0)
                        If id.IsNull OrElse id.IsErased Then
                            tr.Abort()
                            Return False
                        End If

                        Dim acEnt As Entity = TryCast(tr.GetObject(id, OpenMode.ForRead, False), Entity)
                        If acEnt Is Nothing Then
                            tr.Abort()
                            Return False
                        End If

                        Dim setIds As ObjectIdCollection =
                        Autodesk.AEC.PropertyData.DatabaseServices.PropertyDataServices.GetPropertySets(acEnt)
                        If setIds Is Nothing OrElse setIds.Count = 0 Then
                            tr.Abort()
                            Return False
                        End If

                        For Each psId As ObjectId In setIds
                            If psId.IsNull OrElse psId.IsErased Then
                                Continue For
                            End If

                            Dim pset As Autodesk.AEC.PropertyData.DatabaseServices.PropertySet =
                            TryCast(tr.GetObject(psId, OpenMode.ForRead, False, False),
                                    Autodesk.AEC.PropertyData.DatabaseServices.PropertySet)
                            If pset Is Nothing Then
                                Continue For
                            End If

                            Dim nameTable As String = pset.PropertySetDefinitionName
                            If String.IsNullOrEmpty(nameTable) Then
                                Continue For
                            End If

                            ' Ищем запись для этого pset
                            Dim arrayDataRec As String(,) = Nothing
                            For Each kvp As KeyValuePair(Of String, String(,)) In dictionaryPropertyPS
                                If String.Equals(nameTable, kvp.Key, StringComparison.OrdinalIgnoreCase) Then
                                    arrayDataRec = kvp.Value
                                    Exit For
                                End If
                            Next

                            If arrayDataRec Is Nothing OrElse arrayDataRec.Length = 0 Then
                                Continue For
                            End If

                            ' Открываем pset на запись (только теперь, когда знаем, что будем писать)
                            pset.UpgradeOpen()

                            Dim psetDataColl As Autodesk.AEC.PropertyData.DatabaseServices.PropertySetDataCollection =
                            pset.PropertySetData
                            If psetDataColl Is Nothing OrElse psetDataColl.Count = 0 Then
                                Continue For
                            End If

                            For j As Integer = 0 To psetDataColl.Count - 1
                                Dim pTempData As Autodesk.AEC.PropertyData.DatabaseServices.PropertySetData =
                                psetDataColl.Item(j)
                                If pTempData Is Nothing Then
                                    Continue For
                                End If

                                Dim dataField As String = pset.PropertyIdToName(pTempData.Id)
                                If String.IsNullOrEmpty(dataField) Then
                                    Continue For
                                End If

                                Dim currentData As String = Convert.ToString(pTempData.GetData())

                                For k As Integer = 0 To arrayDataRec.GetUpperBound(1)
                                    Dim nameField As String = arrayDataRec(0, k)
                                    Dim value As String = arrayDataRec(1, k)

                                    If String.Equals(dataField, nameField, StringComparison.OrdinalIgnoreCase) Then
                                        Try
                                            Select Case pTempData.DataType
                                                Case Autodesk.AEC.PropertyData.DataType.Real
                                                    Dim realData As Double = 0
                                                    If Not String.IsNullOrWhiteSpace(value) Then
                                                        Double.TryParse(value, Globalization.NumberStyles.Any,
                                                                    Globalization.CultureInfo.InvariantCulture, realData)
                                                    End If
                                                    pTempData.SetData(realData)
                                                Case Autodesk.AEC.PropertyData.DataType.Integer
                                                    Dim intData As Integer = 0
                                                    If Not String.IsNullOrWhiteSpace(value) Then
                                                        Integer.TryParse(value, intData)
                                                    End If
                                                    pTempData.SetData(intData)
                                                Case Else
                                                    pTempData.SetData(If(value, ""))
                                            End Select
                                            boolWritten = True
                                        Catch ex As Autodesk.AutoCAD.Runtime.Exception
                                            ' логирование
                                        Catch ex As System.Exception
                                            ' логирование
                                        End Try
                                        Exit For
                                    End If
                                Next k
                            Next j
                        Next

                        If boolWritten Then
                            tr.Commit()
                        Else
                            tr.Abort()
                        End If
                    End Using
                Finally
                    xrefDatatbase.RestoreForwardingXrefSymbols()
                End Try
            End Using

            setPropertySetEntityXRef = boolWritten
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            setPropertySetEntityXRef = False
        Catch ex As System.Exception
            setPropertySetEntityXRef = False
        End Try

        Return setPropertySetEntityXRef
    End Function



    Private Function IsObjectInXRef(objId As ObjectId, tr As Transaction) As Boolean
        Dim blkRef As BlockReference = TryCast(tr.GetObject(objId, OpenMode.ForRead), BlockReference)

        If blkRef IsNot Nothing Then
            Dim btr As BlockTableRecord = tr.GetObject(blkRef.BlockTableRecord, OpenMode.ForRead)

            ' Проверяем, является ли блок внешней ссылкой
            Return btr.IsFromExternalReference
        End If

        Return False
    End Function

    Public Shared Function SelectXRefEntityByPoint(xrefName As String) As ObjectId
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        Dim db As Database = doc.Database
        Dim ed As Editor = doc.Editor

        ' Запрос точки выбора у пользователя
        Dim ppo As New PromptPointOptions(vbLf & "Выберите примитив во внешней ссылке: ")
        Dim ppr As PromptPointResult = ed.GetPoint(ppo)

        If ppr.Status <> PromptStatus.OK Then
            Return ObjectId.Null
        End If

        Using trans As Transaction = db.TransactionManager.StartTransaction()
            Try
                ' Используем выбор по точке
                'Dim psr As PromptSelectionResult = ed.SelectAtPoint(ppr.Value)

                'If psr.Status = PromptStatus.OK Then
                '    For Each selectedId As ObjectId In psr.Value.GetObjectIds()
                '        Dim ent As Entity = trans.GetObject(selectedId, OpenMode.ForRead)

                '        ' Проверяем, принадлежит ли объект нужной внешней ссылке
                '        If IsEntityInXRef(ent, xrefName, trans) Then
                '            trans.Commit()
                '            ed.WriteMessage(vbLf & "Выбран примитив: " & ent.Handle.ToString())
                '            Return selectedId
                '        End If
                '    Next
                'End If

                trans.Commit()
            Catch ex As Exception
                ed.WriteMessage(vbLf & "Ошибка выбора: " & ex.Message)
                trans.Abort()
            End Try
        End Using

        Return ObjectId.Null
    End Function

    Private Function IsEntityInXRef(ent As Entity, xrefName As String, trans As Transaction) As Boolean
        Try
            Dim ownerId As ObjectId = ent.OwnerId
            Dim owner As BlockTableRecord = trans.GetObject(ownerId, OpenMode.ForRead)

            Return owner.IsFromExternalReference AndAlso owner.Name = xrefName
        Catch
            Return False
        End Try
    End Function

    Public Function ParseLandCategories(xmlText As String) As List(Of LandCategory)
        Dim categories As New List(Of LandCategory)()

        Try
            Dim wrappedXml As String = "<root>" & xmlText & "</root>"
            Dim xDoc As XDocument = XDocument.Parse(wrappedXml)

            For Each element As XElement In xDoc.Root.Elements("Name")
                Dim category As New LandCategory() With {
                .Name = element.Attribute("Value")?.Value,
                .Code = element.Attribute("Code")?.Value
            }

                If category.Name IsNot Nothing AndAlso category.Code IsNot Nothing Then
                    categories.Add(category)
                End If
            Next

        Catch ex As Exception
            Console.WriteLine($"Ошибка при парсинге: {ex.Message}")
        End Try

        Return categories
    End Function

    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'запуск палитры
    Public Sub New()
        InitializeComponent()
        Dim arrayXRef As String(,) = {}
        'ветка чертежей
        Dim node0 As TreeViewItem = New TreeViewItem
        node0.Header = "Управление чертежами"
        node0.Name = "FileNameDWG"
        node0.FontSize = 16
        node0.Tag = {"FileNameDWG"}

        'ветка буферные зоны
        Dim node1 As TreeViewItem = New TreeViewItem
        node1.Header = "Буферные зоны"
        node1.Name = "BufferZone"
        node1.FontSize = 16
        node1.Tag = {"BufferZone"}

        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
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
        'находим папку с установленной программой она должна быть во вспомогательных файлах поддержки
        Dim generalDidectory As String = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
        Dim dictTemplates As Dictionary(Of String, String) = TemplateXML.readTemplatesXML(generalDidectory)
        If dictTemplates.Count > 0 Then
            PutchFileTemplateXml = dictTemplates.ElementAt(0).Value
            PutchFileTemplateDwg = PutchFileTemplateXml.Replace(".xml", ".dwg")
            PutchSemanticData = generalDidectory & "\FileResources\Sample\Semantic\FieldData.xml"
        Else
            MsgBox("Папка с установленной программой Civil3DToolsUtility, не найдена. Добавьте ее во вспомогательные файлы поддержки.")
            Exit Sub
        End If
        TreeViewDWG.Items.Add(node0)
        TreeViewDWG.Items.Add(node1)
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'изменение размера палитры
    Private Sub TerritoryPlanProject_SizeChanged(sender As Object, e As SizeChangedEventArgs) Handles Me.SizeChanged
        Try
            Dim s1 As Double = Me.Height 'ширина формы (палитры)
            Dim s2 As Double = Me.Width
            If s1 > 620 Then
                GridDWG.Height = s1 - 10
                TreeViewDWG.Height = s1 - 300
            End If
            If s2 > 350 Then
                GridDWG.Width = s2 - 10
                TreeViewDWG.Width = s2 - 20
                PropertyGridObject.Width = s2 - 20
            Else
                GridDWG.Width = 340
                TreeViewDWG.Width = 320
                PropertyGridObject.Width = 320
            End If
        Catch ex As Exception
        End Try
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'выбор узла дерева
    Private Sub TreeViewDWG_SelectedItemChanged(sender As Object, e As RoutedPropertyChangedEventArgs(Of Object)) Handles TreeViewDWG.SelectedItemChanged
        Dim TreeViewControl As System.Windows.Controls.TreeView = e.Source
        TreeViewControl.Focus()
        ButtonWritePS.Background = New SolidColorBrush(Color.FromRgb(221, 221, 221))
        Dim itemSelectObject As Object = TreeViewControl.SelectedValue
        If TypeOf itemSelectObject Is DockPanel Then

        Else
            Dim ItemSelect As TreeViewItem = itemSelectObject 'ссылка на выбранный элемент
            If IsNothing(ItemSelect) = False Then
                Dim typeItem As String = ItemSelect.Name 'тип выбранной ветки
                If typeItem Like "FileNameDWG" Then
                    Dim arrayXRef As String(,) = {}
                    Dim boolReadXRef As Boolean = getXRefDwg(arrayXRef)
                    If arrayXRef.Length > 0 Then
                        For i As Integer = 0 To arrayXRef.GetUpperBound(1)
                            Dim nameDrawing As String = arrayXRef(0, i)
                            Dim putchDrawing As String = arrayXRef(1, i)
                            Dim statusXRef As String = arrayXRef(2, i)
                            Dim Node0 As TreeViewItem = New TreeViewItem
                            Node0.Header = nameDrawing
                            Node0.Tag = {"xRefDwg", nameDrawing, putchDrawing, statusXRef}
                            Node0.Name = "xRefDwg"
                            Node0.FontSize = 14
                            ItemSelect.Items.Add(Node0)
                        Next i
                    End If
                ElseIf typeItem Like "BufferZone" Then
                    Dim arrayTagItemSelect As String() = ItemSelect.Tag 'считываем скрытые данные
                    Dim putchXML As String = arrayTagItemSelect(1)
                    If Directory.Exists(putchXML) = True Then
                        For Each fileXML As String In Directory.GetFiles(putchXML, "*.xml")
                            Dim reader As XmlReader = XmlReader.Create(fileXML)
                            Try
                                While reader.Read()
                                    If reader.NodeType = XmlNodeType.Element Then
                                        If reader.Name Like "TypeBuffer" Then
                                            If reader.HasAttributes = True Then
                                                While reader.MoveToNextAttribute()
                                                    Dim name As String = reader.Name
                                                    Dim value As String = reader.Value
                                                    If name Like "Desk" Then
                                                        If value.Trim.Length > 0 Then
                                                            Dim Node0 As TreeViewItem = New TreeViewItem
                                                            Node0.Header = value
                                                            Dim arrayRec As String() = {"TypeBuffer", name, value, fileXML}
                                                            Node0.Tag = arrayRec
                                                            Node0.Name = "TypeBuffer"
                                                            Node0.FontSize = 14
                                                            ItemSelect.Items.Add(Node0)
                                                        End If
                                                    End If
                                                End While
                                            End If
                                        End If
                                    End If
                                End While
                            Catch ex As System.Xml.XmlException
                            End Try
                            reader.Close()
                        Next
                    End If
                ElseIf typeItem Like "TypeBuffer" Then
                    Dim arrayTagItemSelect As String() = ItemSelect.Tag 'считываем скрытые данные
                    Dim nameType As String = arrayTagItemSelect(2)
                    Dim putchXML As String = arrayTagItemSelect(3)
                    If File.Exists(putchXML) = True Then
                        Dim reader As XmlReader = XmlReader.Create(putchXML)
                        Dim boolReadFile As Boolean = False
                        While reader.Read()
                            Try
                                If reader.NodeType = XmlNodeType.Element Then
                                    If reader.Name Like "TypeBuffer" Then
                                        If reader.HasAttributes = True Then
                                            While reader.MoveToNextAttribute()
                                                Dim name As String = reader.Name
                                                Dim value As String = reader.Value
                                                If name Like "Desk" Then
                                                    If value.Trim.Length > 0 Then
                                                        If value Like nameType Then
                                                            boolReadFile = True
                                                        Else
                                                            boolReadFile = False
                                                        End If
                                                    End If
                                                End If
                                            End While
                                        End If
                                    Else
                                        If boolReadFile = True Then
                                            If reader.Name Like "NamePipeLine" Then
                                                If reader.HasAttributes = True Then
                                                    Dim arrayRec As String() = {"NamePipeLine", "", "", putchXML}
                                                    Dim countArrayRec As Integer = 1
                                                    While reader.MoveToNextAttribute()
                                                        Dim name As String = reader.Name
                                                        Dim value As String = reader.Value
                                                        If name Like "Desk" Then
                                                            arrayRec(1) = reader.Value
                                                        ElseIf name Like "Document" Then
                                                            arrayRec(2) = reader.Value
                                                        End If
                                                    End While
                                                    If arrayRec(1).Trim.Length > 0 Then
                                                        Dim Node0 As TreeViewItem = New TreeViewItem
                                                        Node0.Header = arrayRec(1)
                                                        Node0.Tag = arrayRec
                                                        Node0.Name = arrayRec(0)
                                                        Node0.FontSize = 12
                                                        ItemSelect.Items.Add(Node0)
                                                    End If
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                            Catch ex As System.Xml.XmlException
                            End Try
                        End While
                        reader.Close()
                    End If
                ElseIf typeItem Like "NamePipeLine" Then
                    Dim arrayTagItemSelect As String() = ItemSelect.Tag 'считываем скрытые данные
                    Dim nameType As String = arrayTagItemSelect(1)
                    Dim putchXML As String = arrayTagItemSelect(3)
                    If File.Exists(putchXML) = True Then
                        Dim reader As XmlReader = XmlReader.Create(putchXML)
                        Dim boolReadFile As Boolean = False
                        While reader.Read()
                            Try
                                If reader.NodeType = XmlNodeType.Element Then
                                    If reader.Name Like "NamePipeLine" Then
                                        If reader.HasAttributes = True Then
                                            While reader.MoveToNextAttribute()
                                                Dim name As String = reader.Name
                                                Dim value As String = reader.Value
                                                If name Like "Desk" Then
                                                    If value.Trim.Length > 0 Then
                                                        If value Like nameType Then
                                                            boolReadFile = True
                                                        Else
                                                            boolReadFile = False
                                                        End If
                                                    End If
                                                End If
                                            End While
                                        End If
                                    Else
                                        If boolReadFile = True Then
                                            If reader.Name Like "PipeLine" Then
                                                If reader.HasAttributes = True Then
                                                    Dim arrayRec As String() = {"PipeLine", "", "", putchXML}
                                                    Dim countArrayRec As Integer = 1
                                                    While reader.MoveToNextAttribute()
                                                        Dim name As String = reader.Name
                                                        Dim value As String = reader.Value
                                                        If name Like "Desk" Then
                                                            arrayRec(1) = reader.Value
                                                        ElseIf name Like "Offset" Then
                                                            arrayRec(2) = reader.Value
                                                        End If
                                                    End While
                                                    If arrayRec(1).Trim.Length > 0 Then
                                                        Dim Node0 As TreeViewItem = New TreeViewItem
                                                        Node0.Header = arrayRec(1)
                                                        Node0.Tag = arrayRec
                                                        Node0.Name = arrayRec(0)
                                                        Node0.FontSize = 12
                                                        ItemSelect.Items.Add(Node0)
                                                    End If
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                            Catch ex As System.Xml.XmlException
                            End Try
                        End While
                        reader.Close()
                    End If
                ElseIf typeItem Like "PipeLine" Then
                    Dim arrayTagItemSelect As String() = ItemSelect.Tag 'считываем скрытые данные
                    Dim offst As Double = Val(arrayTagItemSelect(2))
                    custdata.Clear()
                    Dim Acustim As Customer = New Customer()
                    Acustim.Имя_свойства = "Размер зоны"
                    Acustim.Значение = offst
                    custdata.Add(Acustim)
                    PropertyGridObject.HeadersVisibility = False
                    PropertyGridObject.Tag = arrayTagItemSelect
                    PropertyGridObject.ItemsSource = custdata
                ElseIf typeItem Like "xRefDwg" Then
                    'считываем все объекты с чертежа
                    Dim arrayTagItemSelect As String() = ItemSelect.Tag 'считываем скрытые данные
                    If ItemSelect.Items.Count = 0 Then
                        Dim nameDrawing As String = arrayTagItemSelect(1)
                        Dim putchDrawing As String = arrayTagItemSelect(2)
                        Dim statusXRef As String = arrayTagItemSelect(3)
                        Dim dictCadastralObject As New Dictionary(Of String, List(Of StructureElement))
                        Dim listTag As List(Of Object) = New List(Of Object)
                        If statusXRef.Trim.Length > 0 Then
                            If File.Exists(putchDrawing) = True Then
                                Using sourceDb As New Database(False, True)
                                    Try
                                        sourceDb.ReadDwgFile(putchDrawing, System.IO.FileShare.Read, True, String.Empty)
                                        listCadastralObject = SelectCadastralObject.getCadastralObject(sourceDb)
                                        listTag.Add(sourceDb)
                                    Catch ex As Autodesk.AutoCAD.Runtime.Exception
                                    End Try
                                End Using
                            End If
                        Else
                            Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
                            Dim db As Database = acDoc.Database
                            listCadastralObject = SelectCadastralObject.getCadastralObject(db)
                            listTag.Add(db)
                        End If
                        If listCadastralObject.Count > 0 Then
                            dictCadastralObject = CadastralTools.SelectCadastralObject.getCadastralObjectByTablePS(listCadastralObject)
                        End If
                        If dictCadastralObject.Count > 0 Then
                            For i As Integer = 0 To dictCadastralObject.Count - 1
                                'получаем имя таблицы
                                Dim nameTable As String = dictCadastralObject.ElementAt(i).Key
                                'находим по имени таблицы ее описание на сусском
                                Dim deskTable As String = FuncPropertySet.getDeskriptionPSTable(nameTable)
                                If deskTable.Trim.Length = 0 Then deskTable = nameTable
                                Dim Node0 As TreeViewItem = New TreeViewItem
                                Node0.Header = deskTable
                                Node0.Name = "TablePS"
                                listTag.Add(nameTable)
                                listTag.Add(dictCadastralObject)
                                Node0.Tag = listTag
                                Node0.FontSize = 12
                                ItemSelect.Items.Add(Node0)
                            Next i
                        End If
                    End If
                ElseIf typeItem Like "TablePS" Then
                    Dim listTagSelect As List(Of Object) = ItemSelect.Tag 'считываем скрытые данные
                    If ItemSelect.Items.Count = 0 Then
                        Dim nameTablePS As String = listTagSelect(1)
                        Dim dictParentCadastralObject As Dictionary(Of String, List(Of StructureElement)) = listTagSelect(2)
                        Dim dictCadastralObject As New Dictionary(Of String, List(Of StructureElement))
                        dictCadastralObject = CadastralTools.SelectCadastralObject.getCadastralObjectByDesk(nameTablePS, dictParentCadastralObject)
                        If dictCadastralObject.Count > 0 Then
                            For i As Integer = 0 To dictCadastralObject.Count - 1
                                'получаем имя таблицы
                                Dim deskObject As String = dictCadastralObject.ElementAt(i).Key
                                Dim Node0 As TreeViewItem = New TreeViewItem
                                Node0.Header = deskObject
                                Node0.Name = "DeskObject"
                                Dim listTag As List(Of Object) = New List(Of Object) From {listTagSelect(0), deskObject, dictCadastralObject}
                                Node0.Tag = listTag
                                Node0.FontSize = 12
                                ItemSelect.Items.Add(Node0)
                            Next i
                        End If
                    End If
                ElseIf typeItem Like "DeskObject" Then
                    Dim listTagSelect As List(Of Object) = ItemSelect.Tag 'считываем скрытые данные
                    If ItemSelect.Items.Count = 0 Then
                        Dim deskObject As String = listTagSelect(1)
                        Dim dictParentCadastralObject As Dictionary(Of String, List(Of StructureElement)) = listTagSelect(2)
                        Dim dictCadastralObject As New Dictionary(Of String, List(Of StructureElement))
                        dictCadastralObject = CadastralTools.SelectCadastralObject.getCadastralObjectByNumber(deskObject, dictParentCadastralObject)
                        If dictCadastralObject.Count > 0 Then
                            For i As Integer = 0 To dictCadastralObject.Count - 1
                                'получаем имя таблицы
                                Dim nameObject As String = dictCadastralObject.ElementAt(i).Key
                                Dim listElement As List(Of StructureElement) = dictCadastralObject.ElementAt(i).Value
                                If listElement.Count = 1 Then
                                    Dim Node0 As TreeViewItem = New TreeViewItem
                                    Node0.Header = nameObject
                                    Node0.Name = "Object"
                                    Dim listTag As List(Of Object) = New List(Of Object) From {listTagSelect(0), nameObject, listElement(0)}
                                    Node0.Tag = listTag
                                    Node0.FontSize = 12
                                    ItemSelect.Items.Add(Node0)
                                ElseIf listElement.Count > 1 Then
                                    Dim Node0 As TreeViewItem = New TreeViewItem
                                    Node0.Header = nameObject
                                    Node0.Name = "NameObject"
                                    Dim listTag As List(Of Object) = New List(Of Object) From {listTagSelect(0), nameObject, listElement}
                                    Node0.Tag = listTag
                                    Node0.FontSize = 12
                                    ItemSelect.Items.Add(Node0)
                                End If
                            Next i
                        End If
                    End If
                ElseIf typeItem Like "NameObject" Then
                    Dim listTagSelect As List(Of Object) = ItemSelect.Tag 'считываем скрытые данные
                    If ItemSelect.Items.Count = 0 Then
                        Dim nameObject As String = listTagSelect(1)
                        Dim listObject As List(Of StructureElement) = listTagSelect(2)
                        If listObject.Count > 0 Then
                            For i As Integer = 0 To listObject.Count - 1
                                'получаем имя таблицы
                                Dim dataElement As StructureElement = listObject(i)
                                Dim keyParam As String = dataElement.KeyParameter

                                Dim Node0 As TreeViewItem = New TreeViewItem
                                Node0.Header = nameObject
                                Node0.Name = "Object"
                                Dim listTag As List(Of Object) = New List(Of Object) From {listTagSelect(0), nameObject, listObject(i)}
                                Node0.Tag = listTag
                                Node0.FontSize = 12
                                ItemSelect.Items.Add(Node0)
                            Next i
                        End If
                    End If
                ElseIf typeItem Like "Object" Then
                    'заполняем таблицу
                    Dim parentItem As TreeViewItem = ItemSelect.Parent
                    Dim listTagItemSelect As List(Of Object) = ItemSelect.Tag 'считываем скрытые данные
                    Dim dbDrawing As Database = listTagItemSelect(0)
                    Dim dataObject As StructureElement = listTagItemSelect(2)
                    Dim tablePS As String = dataObject.TablePS
                    Dim arrayFieldPS As String(,) = {}
                    Dim boolReadTablePS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(PutchFileTemplateXml, tablePS, arrayFieldPS)
                    Dim keyParam As String = dataObject.KeyParameter
                    Dim dictParam As Dictionary(Of String, Object) = CadastralTools.JsonValidator.DeserializeJsonToDictionary(keyParam)
                    Dim custdata As ObservableCollection(Of WPFDataGrid) = New ObservableCollection(Of WPFDataGrid)
                    custdata = CadastralTools.WPFDataGrid.createDataForCustomerDataGrid(arrayFieldPS, keyParam)
                    PropertyGridObject.ItemsSource = custdata
                    PropertyGridObject.HeadersVisibility = False
                    PropertyGridObject.Columns(0).Visibility = False
                    Dim pI As TreeViewItem = ItemSelect.Parent
                    'Dim arrayDataTag As String() = {pI.Header, handleID, nameDrawing, putchDrawing, statusXRef}
                    'PropertyGridObject.Tag = arrayDataTag
                End If
            End If
        End If
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'кнопка наити объект
    Private Sub ButtonZoom_Click(sender As Object, e As RoutedEventArgs) Handles ButtonZoom.Click
        Dim TreeViewControl As System.Windows.Controls.TreeView = TreeViewDWG
        If IsNothing(TreeViewControl) = False Then
            Dim itemSelectObject As Object = TreeViewControl.SelectedValue
            If IsNothing(itemSelectObject) = False Then
                If TypeOf itemSelectObject Is TreeViewItem Then
                    Dim ItemSelect As TreeViewItem = itemSelectObject
                    'Dim parentItem As TreeViewItem = FindRootTreeViewItem(ItemSelect)
                    Dim parentItem As TreeViewItem = ItemSelect.Parent
                    Dim arrayTagItemSelect As String() = parentItem.Tag 'считываем скрытые данные
                    Dim typeXRef As String = arrayTagItemSelect(3)
                    Dim putchDwg As String = arrayTagItemSelect(1)
                    Dim dictDataTag As Dictionary(Of String, String(,)) = ItemSelect.Tag
                    If dictDataTag.Count > 0 Then
                        Dim idHandle As String = dictDataTag.ElementAt(0).Key
                        If typeXRef.Trim.Length > 0 Then
                            If File.Exists(putchDwg) = True Then
                                Dim acEnt As Autodesk.AutoCAD.DatabaseServices.Entity = getEntityXRef(putchDwg, idHandle)
                                Dim bound As Extents3d = acEnt.Bounds
                                SubZoom.Zoom(bound.MinPoint, bound.MaxPoint, New Point3d(), 1)
                                'XRefHighlighter.HighlightXRefEntity(arrayTagItemSelect(1), idHandle)
                            End If
                        Else
                            Dim acDoc As Document = Application.DocumentManager.MdiActiveDocument
                            Dim db As Database = acDoc.Database
                            Dim ed As Editor = acDoc.Editor
                            Using tr As Transaction = db.TransactionManager.StartTransaction()
                                Dim idEnt As ObjectId = AcadFunction.FuncReturnObjectID(idHandle)
                                Dim acEnt As Autodesk.AutoCAD.DatabaseServices.Entity = tr.GetObject(idEnt, OpenMode.ForRead)
                                Dim bound As Extents3d = acEnt.Bounds
                                'Dim centerPoint As Point3d = New Point3d((bound.MaxPoint.X + bound.MinPoint.X) / 2, (bound.MaxPoint.Y + bound.MinPoint.Y) / 2, 0)
                                'Dim minPoint1 As Point3d = New Point3d(centerPoint.X - 10, centerPoint.Y - 10, 0)
                                'Dim maxPoint1 As Point3d = New Point3d(centerPoint.X + 10, centerPoint.Y + 10, 0)
                                SubZoom.Zoom(bound.MaxPoint, bound.MinPoint, New Point3d(), 1)
                                tr.Commit()
                                'SubZoom.Zoom(bound.MinPoint, bound.MaxPoint, New Point3d(), 1)
                            End Using
                        End If
                    End If
                End If
            End If
        End If
    End Sub

    'кнопка сформировать буферную зону для одиночного объекта
    Private Sub ButtonSelectObject_Click(sender As Object, e As RoutedEventArgs) Handles ButtonSelectObject.Click
        Dim collItem As ItemCollection = PropertyGridObject.Items
        If IsNothing(collItem) = False Then
            If collItem.Count > 0 Then
                Dim dimBufferZona As Double = 0
                For i As Integer = 0 To collItem.Count - 1
                    Dim userItem As Object = collItem.Item(i)
                    If TypeOf userItem Is Customer Then
                        Dim custData As Customer = userItem
                        If custData.Имя_свойства Like "Размер зоны" Then
                            dimBufferZona = Val(custData.Значение)
                            If dimBufferZona <= 0 Then
                                MsgBox("Размер буферной зоны задан не корректно!!!")
                                Exit Sub
                            End If
                        Else
                            MsgBox("Для задания объекту буферной зоны необходимо быть в контексте Буферные зоны!!!")
                            Exit Sub
                        End If

                    End If
                Next i
                Dim doc As Document = Application.DocumentManager.MdiActiveDocument
                If doc Is Nothing Then Return
                Dim ed As Editor = doc.Editor
                Dim db As Database = doc.Database
                Dim netTopo As FuncNetTopologySuite = New FuncNetTopologySuite
                Dim idsEnt As List(Of ObjectId) = New List(Of ObjectId)
                Do
                    Dim rs As PromptNestedEntityResult = ed.GetNestedEntity(vbLf & "Выберите полилинию: ")
                    If Not (rs.Status = PromptStatus.OK) Then
                        Exit Do
                    End If
                    If rs.Status = PromptStatus.OK Then
                        Dim ids As List(Of ObjectId) = New List(Of ObjectId)(rs.GetContainers())
                        ids.Reverse()
                        ids.Add(rs.ObjectId)
                        For Each id As ObjectId In ids
                            Dim idStr As String = id.ObjectClass.Name
                            If idStr Like "AcDbPolyline" Then
                                idsEnt.Add(id)
                            End If
                            'End If
                            'If Not (id.Database.OriginalFileName Like db.Filename) Then
                            'End If
                        Next
                    End If
                Loop
                Dim netBuffer As BufferZoneCreator = New BufferZoneCreator
                Dim arrayPolyNS As List(Of Polygon) = New List(Of Polygon)
                Autodesk.AutoCAD.Internal.Utils.SetFocusToDwgView()
                Dim docLock As DocumentLock = Application.DocumentManager.MdiActiveDocument.LockDocument()
                Using docLock
                    Try
                        For i As Integer = 0 To idsEnt.Count - 1
                            Using acEnt As Entity = TryCast(idsEnt.Item(i).Open(OpenMode.ForRead), Entity)
                                If Not IsDBNull(acEnt) Then
                                    '===================================================================================================
                                    'читаем расширенные данные
                                    If TypeOf acEnt Is Autodesk.AutoCAD.DatabaseServices.Polyline Then
                                        Dim acPolyLine As Polyline = acEnt
                                        If acPolyLine.Closed = True Then
                                            Dim lineNS As Polygon = netTopo.CreatePolygon(acPolyLine)
                                            Dim coordLine As List(Of Coordinate) = lineNS.Coordinates.ToList
                                            Dim polyNS As Polygon = netBuffer.CreatePolygonBuffer(coordLine, dimBufferZona)
                                            arrayPolyNS.Add(polyNS)
                                        Else
                                            Dim lineNS As LineString = netTopo.CreateLineString(acPolyLine)
                                            Dim coordLine As List(Of Coordinate) = lineNS.Coordinates.ToList
                                            Dim polyNS As Polygon = netBuffer.CreateLineBuffer(coordLine, dimBufferZona)
                                            arrayPolyNS.Add(polyNS)
                                        End If
                                    End If
                                End If
                            End Using            '   
                        Next
                        Dim tr As Transaction = db.TransactionManager.StartTransaction()
                        Using tr
                            If arrayPolyNS.Count > 0 Then
                                If arrayPolyNS.Count = 1 Then
                                    Dim polyGeo As Polygon = arrayPolyNS.Item(0)
                                    Dim numGeo As Integer = polyGeo.NumGeometries
                                    For i As Integer = 0 To numGeo - 1
                                        Dim tempGeo As NetTopologySuite.Geometries.Geometry = polyGeo.GetGeometryN(i)
                                        Dim coordPoly As List(Of Coordinate) = tempGeo.Coordinates.ToList
                                        Dim arrayCoord As Double(,) = {}
                                        Dim countArrayCoord As Integer = 0
                                        Dim startPoint As Point2d = New Point2d(-1, -1)
                                        For j As Integer = 0 To coordPoly.Count - 1
                                            Dim coordPoint As Coordinate = coordPoly.Item(j)
                                            ReDim Preserve arrayCoord(1, countArrayCoord)
                                            arrayCoord(0, countArrayCoord) = coordPoint.X
                                            arrayCoord(1, countArrayCoord) = coordPoint.Y
                                            If coordPoint.X = startPoint.X And coordPoint.Y = startPoint.Y Then
                                                If arrayCoord.GetUpperBound(1) > 0 Then
                                                    Dim polyID1 As ObjectId = AcadFunction.FuncDrawPolyline(arrayCoord)
                                                    arrayCoord = {}
                                                    countArrayCoord = 0
                                                    startPoint = New Point2d(-1, -1)
                                                End If
                                            End If
                                            countArrayCoord += 1
                                        Next j
                                        If arrayCoord.GetUpperBound(1) > 0 Then
                                            Dim polyID1 As ObjectId = AcadFunction.FuncDrawPolyline(arrayCoord)
                                            arrayCoord = {}
                                            countArrayCoord = 0
                                            startPoint = New Point2d(-1, -1)
                                        End If
                                    Next
                                End If
                            End If
                            tr.Commit()
                        End Using
                    Catch ex As System.Exception
                    End Try
                End Using
            End If
        End If
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'записать значение
    Private Sub ButtonWritePS_Click(sender As Object, e As RoutedEventArgs) Handles ButtonWritePS.Click
        Dim arrayProperty As Object = PropertyGridObject.Tag
        If IsArray(arrayProperty) = True Then
            Dim arrayPropertyTag As String() = arrayProperty
            If arrayPropertyTag.Length = 5 Then
                Dim nameTablePS As String = arrayPropertyTag(0)
                Dim handleId As String = arrayPropertyTag(1)
                Dim nameDrawing As String = arrayPropertyTag(2)
                Dim putchDrawing As String = arrayPropertyTag(3)
                Dim statusXRef As String = arrayPropertyTag(4)
                If nameTablePS.Trim.Length > 0 And handleId.Trim.Length > 0 Then
                    Dim itemColl As ItemCollection = PropertyGridObject.Items
                    If itemColl.Count > 0 Then
                        Dim arrayData As String(,) = {}
                        Dim countArrayData As Integer = 0
                        If statusXRef.Trim.Length > 0 Then
                            For Each userItem As Object In itemColl
                                If TypeOf userItem Is Customer Then
                                    Dim userCustData As Customer = userItem
                                    ReDim Preserve arrayData(1, countArrayData)
                                    arrayData(0, countArrayData) = userCustData.Имя_свойства
                                    arrayData(1, countArrayData) = userCustData.Значение
                                    countArrayData += 1
                                End If
                            Next
                            If arrayData.Length > 0 Then
                                Dim dictWriteData As Dictionary(Of String, String(,)) = New Dictionary(Of String, String(,))
                                dictWriteData.Add(nameTablePS, arrayData)
                                Dim boolRecData As Boolean = setPropertySetEntityXRef(nameDrawing, handleId, dictWriteData)
                                If boolRecData = True Then
                                    ButtonWritePS.Background = New SolidColorBrush(Color.FromRgb(144, 238, 144))
                                End If
                            End If
                        Else
                            For Each userItem As Object In itemColl
                                If TypeOf userItem Is Customer Then
                                    Dim userCustData As Customer = userItem
                                    ReDim Preserve arrayData(2, countArrayData)
                                    arrayData(0, countArrayData) = nameTablePS
                                    arrayData(1, countArrayData) = userCustData.Имя_свойства
                                    arrayData(2, countArrayData) = userCustData.Значение
                                    countArrayData += 1
                                End If
                            Next
                            If arrayData.Length > 0 Then
                                'находим таблицу
                                Dim acDoc As Document = Application.DocumentManager.MdiActiveDocument
                                Dim db As Database = acDoc.Database
                                Try
                                    Using docLock As DocumentLock = acDoc.LockDocument()
                                        Using tr As Transaction = db.TransactionManager.StartTransaction()
                                            Dim idEnt As ObjectId = AcadFunction.FuncReturnObjectID(handleId)
                                            Dim acEnt As Autodesk.AutoCAD.DatabaseServices.Entity = tr.GetObject(idEnt, OpenMode.ForWrite)
                                            If acEnt.Id.IsNull = False Then
                                                Dim boolPSTables As Boolean = FuncPropertySet.FuncFindPSetTable(acEnt, nameTablePS)
                                                If boolPSTables = True Then
                                                    Dim boolADDDATA As Boolean = FuncPropertySet.FuncWriteAllDataSetProperties(acEnt, arrayData)
                                                    If boolADDDATA = True Then
                                                        ButtonWritePS.Background = New SolidColorBrush(Color.FromRgb(144, 238, 144))
                                                    End If
                                                End If
                                            End If
                                            tr.Commit()
                                        End Using
                                    End Using
                                Catch ex As Autodesk.AutoCAD.Runtime.Exception
                                End Try
                            End If
                        End If
                    End If
                End If
            End If
        End If
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'выбор
    Private Sub PropertyGridObject_MouseRightButtonDown(sender As Object, e As MouseButtonEventArgs) Handles PropertyGridObject.MouseRightButtonDown
        Dim selectedItem As Object = PropertyGridObject.SelectedItem
        Dim newCustData As ObservableCollection(Of Customer) = New ObservableCollection(Of Customer)
        If IsNothing(selectedItem) = False Then
            Dim userCustomer As Customer = selectedItem
            Dim nameField As String = userCustomer.Имя_свойства
            If IsNothing(nameField) = False Then
                If nameField.Trim.Length > 0 Then
                    If File.Exists(PutchSemanticData) = True Then
                        Dim doc As XmlDocument = New XmlDocument()
                        doc.Load(PutchSemanticData)
                        Dim nodes As XmlNodeList = doc.GetElementsByTagName(nameField)
                        If nodes.Count > 0 Then
                            For Each node As XmlNode In nodes
                                Dim text As String = node.InnerXml
                                Dim categories As List(Of LandCategory) = ParseLandCategories(text)
                                Dim arraySelect As String() = {}
                                If categories.Count > 0 Then
                                    Dim countArraySelect As Integer = 0
                                    For i As Integer = 0 To categories.Count - 1
                                        ReDim Preserve arraySelect(countArraySelect)
                                        arraySelect(countArraySelect) = categories.Item(i).Name
                                        countArraySelect += 1
                                    Next
                                End If
                                If arraySelect.Length > 0 Then
                                    Dim selectForm As SelectTemplateFiles = New SelectTemplateFiles
                                    selectForm.ListBox1.DataSource = arraySelect
                                    selectForm.ShowDialog()
                                    If selectForm.boolShow = True Then
                                        Dim NewValue As String = selectForm.ListBox1.Text
                                        userCustomer.Значение = NewValue
                                        custdata.Clear()
                                        PropertyGridObject.SelectedItem = userCustomer
                                    End If
                                End If
                            Next
                        End If
                    End If
                End If
            End If
        End If
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'найти узел
    Private Sub Button_Click(sender As Object, e As RoutedEventArgs)
        Dim searchText As String = txtSearch.Text.Trim()
        If String.IsNullOrEmpty(searchText) Then Return
        FindAndSelectNode(searchText)
    End Sub
    Private Sub FindAndSelectNode(searchText As String)
        ' Снимаем предыдущее выделение
        ClearSelection()
        Dim foundItem As TreeViewItem = FindTreeViewItemAdvancedFromEnd(TreeViewDWG, searchText, SearchFromEndMode.EndsWith)
        If foundItem IsNot Nothing Then
            foundItem.IsSelected = True
            foundItem.BringIntoView()
            foundItem.Focus()
        Else
            MsgBox($"Узел с текстом '{searchText}' не найден", "Поиск")
        End If
    End Sub

    Private Shared Function FindTreeViewItemAdvancedFromEnd(parent As ItemsControl, searchText As String,
                                               mode As SearchFromEndMode,
                                               Optional comparisonType As StringComparison = StringComparison.OrdinalIgnoreCase) As TreeViewItem

        For i As Integer = 0 To parent.Items.Count - 1
            Dim treeViewItem As TreeViewItem = TryCast(parent.ItemContainerGenerator.ContainerFromIndex(i), TreeViewItem)

            If treeViewItem IsNot Nothing Then
                Dim headerText As String = treeViewItem.Header.ToString()
                Dim isMatch As Boolean = False

                Select Case mode
                    Case SearchFromEndMode.EndsWith
                        ' Точное совпадение с конца
                        isMatch = headerText.EndsWith(searchText, comparisonType)

                    Case SearchFromEndMode.ContainsFromEnd
                        ' Текст содержится ближе к концу строки (последняя треть)
                        Dim lastThirdStart As Integer = Math.Max(0, headerText.Length - headerText.Length \ 3)
                        isMatch = headerText.IndexOf(searchText, lastThirdStart, comparisonType) >= 0

                    Case SearchFromEndMode.LastIndexOf
                        ' Последнее вхождение текста
                        Dim lastIndex As Integer = headerText.LastIndexOf(searchText, comparisonType)
                        Dim threshold As Integer = headerText.Length \ 2 ' Во второй половине строки
                        isMatch = lastIndex >= threshold
                End Select

                If isMatch Then
                    Return treeViewItem
                End If

                ' Рекурсивный поиск в дочерних элементах
                treeViewItem.IsExpanded = True
                Dim foundChild As TreeViewItem = FindTreeViewItemAdvancedFromEnd(treeViewItem, searchText, mode, comparisonType)
                If foundChild IsNot Nothing Then
                    Return foundChild
                End If
            End If
        Next
        Return Nothing
    End Function

    Private Shared Function FindVisualChild(Of T As DependencyObject)(parent As DependencyObject) As T
        For i As Integer = 0 To VisualTreeHelper.GetChildrenCount(parent) - 1
            Dim child As DependencyObject = VisualTreeHelper.GetChild(parent, i)
            If child IsNot Nothing AndAlso TypeOf child Is T Then
                Return DirectCast(child, T)
            Else
                Dim childOfChild As T = FindVisualChild(Of T)(child)
                If childOfChild IsNot Nothing Then
                    Return childOfChild
                End If
            End If
        Next
        Return Nothing
    End Function

    Private Sub ClearSelection()
        For Each item As Object In TreeViewDWG.Items
            Dim treeViewItem As TreeViewItem = TreeViewDWG.ItemContainerGenerator.ContainerFromItem(item)
            If treeViewItem IsNot Nothing Then
                ClearChildSelection(treeViewItem)
            End If
        Next
    End Sub

    Private Sub ClearChildSelection(parent As TreeViewItem)
        parent.IsSelected = False
        For Each item As Object In parent.Items
            Dim treeViewItem As TreeViewItem = parent.ItemContainerGenerator.ContainerFromItem(item)
            If treeViewItem IsNot Nothing Then
                ClearChildSelection(treeViewItem)
            End If
        Next
    End Sub

    Private Sub BtnClear_Click(sender As Object, e As RoutedEventArgs)
        txtSearch.Clear()
        ClearSelection()
    End Sub

    Private Sub PropertyGridObject_SelectedCellsChanged(sender As Object, e As SelectedCellsChangedEventArgs) Handles PropertyGridObject.SelectedCellsChanged

    End Sub

    Private Sub PropertyGridObject_PreviewMouseDown(sender As Object, e As MouseButtonEventArgs) Handles PropertyGridObject.PreviewMouseDown
        ButtonWritePS.Background = New SolidColorBrush(Color.FromRgb(221, 221, 221))
    End Sub
End Class
