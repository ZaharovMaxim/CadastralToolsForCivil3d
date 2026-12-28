Imports AecPS = Autodesk.Aec.PropertyData.DatabaseServices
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
Imports System.ComponentModel
Imports NetTopologySuite.Geometries
Imports NetTopologySuite.IO
Imports NetTopologySuite.Operation.Buffer
Imports System.Windows.Forms
Imports CadastralTools
Imports Microsoft.Office.Interop.Word
Imports Document = Autodesk.AutoCAD.ApplicationServices.Document
Imports Editor = Autodesk.AutoCAD.EditorInput.Editor
Imports CadastralTools.StructureElement
Imports Autodesk.Civil.ApplicationServices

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
    Private WithEvents selectionDocument As Document
    Private WithEvents selectionDocuments As DocumentCollection
    Private ReadOnly pickOrder As New List(Of ObjectId)
    Private screenRows As ObservableCollection(Of WPFDataGrid)
    Private dictPropertyTablePs As Dictionary(Of String, String(,)) = New Dictionary(Of String, String(,))

    ' Два доступных только для чтения столбца для свойств из чертежа.
    Public Class ScreenProperty
        Public ReadOnly Property Свойство As String
        Public ReadOnly Property Значение As String

        Public Sub New(caption As String, value As String)
            Свойство = caption
            Значение = value
        End Sub
    End Class

    Private Sub StartSelectionTracking(sender As Object, e As RoutedEventArgs) Handles Me.Loaded
        selectionDocuments = Application.DocumentManager
        TrackSelectionIn(selectionDocuments.MdiActiveDocument)
    End Sub

    Private Sub StopSelectionTracking(sender As Object, e As RoutedEventArgs) Handles Me.Unloaded
        TrackSelectionIn(Nothing)
        selectionDocuments = Nothing
    End Sub

    Private Sub ActiveDrawingChanged(sender As Object, e As DocumentCollectionEventArgs) Handles selectionDocuments.DocumentActivated
        TrackSelectionIn(e.Document)
    End Sub

    Private Sub DrawingClosing(sender As Object, e As DocumentCollectionEventArgs) Handles selectionDocuments.DocumentToBeDestroyed
        If e.Document Is selectionDocument Then TrackSelectionIn(Nothing)
    End Sub

    Private Sub TrackSelectionIn(doc As Document)
        If selectionDocument IsNot doc Then
            selectionDocument = doc
            pickOrder.Clear()
            ClearScreenProperties()
        End If
        If doc IsNot Nothing Then ShowLastSelectedProperties()
    End Sub

    Private Sub ClearScreenProperties()
        If screenRows IsNot Nothing AndAlso PropertyGridObject.ItemsSource Is screenRows Then
            PropertyGridObject.ItemsSource = Nothing
            PropertyGridObject.Tag = Nothing
        End If
        screenRows = Nothing
    End Sub

    ''' <summary>Показывает в палитре наборы PropertySet последнего добавленного к выделению объекта.
    ''' При снятии его выделения показывает предыдущий объект, который ещё выделен.</summary>
    Private Sub ShowLastSelectedProperties() Handles selectionDocument.ImpliedSelectionChanged
        Dim doc = selectionDocument
        If doc Is Nothing OrElse doc IsNot Application.DocumentManager.MdiActiveDocument Then Return
        Try
            Dim selection = doc.Editor.SelectImplied()
            If selection.Status <> PromptStatus.OK OrElse selection.Value.Count = 0 Then
                pickOrder.Clear()
                ClearScreenProperties()
                Return
            End If

            Dim ids = selection.Value.GetObjectIds()
            Dim selected As New HashSet(Of ObjectId)(ids)
            pickOrder.RemoveAll(Function(id) Not selected.Contains(id))
            Dim known As New HashSet(Of ObjectId)(pickOrder)
            For Each id In ids
                If known.Add(id) Then pickOrder.Add(id)
            Next

            Using tr = doc.Database.TransactionManager.StartOpenCloseTransaction()
                Dim entity = DirectCast(tr.GetObject(pickOrder(pickOrder.Count - 1), OpenMode.ForRead), Entity)
                Dim dataObject As CadastralTools.StructureElement = Nothing
                Dim boolReadData As Boolean = FuncXRecords.getXRecords(entity, dataObject)
                If Not boolReadData OrElse dataObject Is Nothing Then
                    ClearScreenProperties()
                    Return
                End If
                Dim tablePS As String = dataObject.TablePS
                Dim arrayFieldPS As String(,) = {}
                Dim boolReadTablePS As Boolean = CadastralTools.TemplateXML.FuncReadTablePSToXML(PutchFileTemplateXml, tablePS, arrayFieldPS)
                Dim keyParam As String = dataObject.KeyParameter
                Dim dictParam As Dictionary(Of String, Object) = CadastralTools.JsonValidator.DeserializeJsonToDictionary(keyParam)
                Dim custdata As ObservableCollection(Of WPFDataGrid) = New ObservableCollection(Of WPFDataGrid)
                custdata = CadastralTools.WPFDataGrid.createDataForCustomerDataGrid(arrayFieldPS, keyParam)
                screenRows = custdata
                PropertyGridObject.Tag = Nothing
                DisplayEditableProperties(screenRows, entity.ObjectId, dataObject)
            End Using
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            ClearScreenProperties()
            doc.Editor.WriteMessage(vbLf & "Не удалось прочитать PropertySet выбранного объекта: " & ex.Message)
        End Try
    End Sub

    Private Sub ShowObjectPropertyRows(rows As ObservableCollection(Of WPFDataGrid))
        PropertyGridObject.ItemsSource = rows
        PropertyGridObject.HeadersVisibility = System.Windows.Controls.DataGridHeadersVisibility.None
    End Sub

    Private Sub ShowEmptyPropertySet(nameTablePS As String, group As TreeViewItem)
        PropertyGridObject.Tag = group
        Dim fields As String(,) = Nothing
        If Not String.IsNullOrWhiteSpace(nameTablePS) AndAlso Not dictPropertyTablePs.TryGetValue(nameTablePS, fields) Then
            If TemplateXML.FuncReadTablePSToXML(PutchFileTemplateXml, nameTablePS, fields) Then
                dictPropertyTablePs(nameTablePS) = fields
            End If
        End If

        Dim rows As New ObservableCollection(Of WPFDataGrid)
        If fields IsNot Nothing AndAlso fields.Length > 0 Then
            rows = WPFDataGrid.createDataForCustomerDataGrid(fields, "{}")
            For Each row In rows
                row.Значение = String.Empty
            Next
        End If
        ShowObjectPropertyRows(rows)
    End Sub

    Private lastSearchMatch As TreeViewItem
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
    ''' <summary>
    ''' Функция читает все подключенные внешние ссылки к файлу dwg
    ''' </summary>
    ''' <returns>
    ''' Массив состоит из 3 элементов. 0-имя чертежа, 1-полный путь, 2-статус (XrefStatus)
    ''' </returns>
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
    ''' <summary>
    ''' Функция перезаписывает характеристики объекта, StructureElement и PropertySet
    ''' </summary>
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
        AddHandler TreeViewDWG.PreviewMouseLeftButtonUp, AddressOf PaletteTree.ExpandClickedBranch
        Dim arrayXRef As String(,) = {}
        'ветка чертежей
        Dim node0 As TreeViewItem = New TreeViewItem
        node0.Header = "Управление чертежами"
        node0.Name = "FileNameDWG"
        node0.FontSize = 16
        node0.Tag = {"FileNameDWG"}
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
            dictPropertyTablePs.Clear()
            PutchFileTemplateDwg = PutchFileTemplateXml.Replace(".xml", ".dwg")
            PutchSemanticData = generalDidectory & "\FileResources\Sample\Semantic\FieldData.xml"
        Else
            MsgBox("Папка с установленной программой Civil3DToolsUtility, не найдена. Добавьте ее во вспомогательные файлы поддержки.")
            Exit Sub
        End If
        TreeViewDWG.Items.Add(node0)
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\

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
                    If ItemSelect.Items.Count = 0 Then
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
                                Node0.FontSize = 15
                                ItemSelect.Items.Add(Node0)
                            Next i
                        End If
                    End If
                ElseIf typeItem Like "xRefDwg" Then
                    'считываем все объекты с чертежа
                    Dim arrayTagItemSelect As String() = ItemSelect.Tag 'считываем скрытые данные
                    If ItemSelect.Items.Count = 0 Then
                        Dim nameDrawing As String = arrayTagItemSelect(1)
                        Dim putchDrawing As String = arrayTagItemSelect(2)
                        Dim statusXRef As String = arrayTagItemSelect(3)
                        Dim dictCadastralObject As New Dictionary(Of StructureElement.typeGeometryObject, List(Of StructureElement))
                        Dim host = Application.DocumentManager.MdiActiveDocument.Database
                        Dim drawing As Database = host
                        If Not String.IsNullOrEmpty(statusXRef) Then
                            drawing = Nothing
                            Dim graph = host.GetHostDwgXrefGraph(False)
                            For i = 1 To graph.NumNodes - 1
                                Dim node = graph.GetXrefNode(i)
                                If node.XrefStatus = XrefStatus.Resolved AndAlso String.Equals(node.Name, nameDrawing, StringComparison.OrdinalIgnoreCase) Then
                                    drawing = node.Database
                                    Exit For
                                End If
                            Next
                        End If
                        'считываем все объекты чертежа или внешней ссылки
                        If drawing IsNot Nothing Then
                            listCadastralObject = SelectCadastralObject.getCadastralObject(drawing)
                        ElseIf File.Exists(putchDrawing) Then
                            ' Для выгруженной ссылки доступен просмотр дерева, но приблизить её нельзя.
                            Using sourceDb As New Database(False, True)
                                sourceDb.ReadDwgFile(putchDrawing, IO.FileShare.Read, True, String.Empty)
                                listCadastralObject = SelectCadastralObject.getCadastralObject(sourceDb)
                            End Using
                        Else
                            Return
                        End If
                        'группируем объекты по типу геометрии
                        If listCadastralObject.Count > 0 Then
                            dictCadastralObject = CadastralTools.SelectCadastralObject.getCadastralObjectByTypeGeometry(listCadastralObject)
                        End If
                        If dictCadastralObject.Count > 0 Then
                            For i As Integer = 0 To dictCadastralObject.Count - 1
                                Dim nameKey As StructureElement.typeGeometryObject = dictCadastralObject.ElementAt(i).Key
                                Dim Node0 As TreeViewItem = New TreeViewItem
                                ' В заголовке показываем Description, в Tag сохраняем сам тип геометрии.
                                Node0.Header = StructureElement.GetDescriptionFromEnumValue(nameKey)
                                Node0.Name = "TypeGeometry"
                                Node0.Tag = New List(Of Object) From {drawing, nameKey, dictCadastralObject.ElementAt(i).Value}
                                Node0.FontSize = 12
                                ItemSelect.Items.Add(Node0)
                            Next i
                        End If
                    End If
                ElseIf typeItem Like "TypeGeometry" Then
                    Dim listTagSelect As List(Of Object) = ItemSelect.Tag 'считываем скрытые данные
                    If listTagSelect.Count > 2 Then
                        Dim typeGeom As String = listTagSelect(1)
                        ShowEmptyPropertySet(typeGeom, ItemSelect)
                        If ItemSelect.Items.Count = 0 Then
                            Dim dictParentCadastralObject As List(Of StructureElement) = listTagSelect(2)
                            Dim dictCadastralObject As New Dictionary(Of String, List(Of StructureElement))
                            dictCadastralObject = CadastralTools.SelectCadastralObject.getCadastralObjectByDesk(dictParentCadastralObject)
                            If dictCadastralObject.Count > 0 Then
                                For i As Integer = 0 To dictCadastralObject.Count - 1
                                    'получаем имя таблицы
                                    Dim deskObject As String = dictCadastralObject.ElementAt(i).Key
                                    Dim Node0 As TreeViewItem = New TreeViewItem
                                    Node0.Header = deskObject
                                    Node0.Name = "DeskObject"
                                    Dim listTag As List(Of Object) = New List(Of Object) From {listTagSelect(0), deskObject, dictCadastralObject.ElementAt(i).Value}
                                    Node0.Tag = listTag
                                    Node0.FontSize = 12
                                    ItemSelect.Items.Add(Node0)
                                Next i
                            End If
                        End If
                    End If
                ElseIf typeItem Like "DeskObject" Then
                    Dim listTagSelect As List(Of Object) = ItemSelect.Tag 'считываем скрытые данные
                    Dim deskObject As String = listTagSelect(1)
                    Dim dictParentCadastralObject As List(Of StructureElement) = listTagSelect(2)
                    ShowEmptyPropertySet(deskObject, ItemSelect)
                    If ItemSelect.Items.Count = 0 Then
                        Dim dictCadastralObject As New Dictionary(Of Integer, List(Of StructureElement))
                        dictCadastralObject = CadastralTools.SelectCadastralObject.getCadastralObjectByProjectNumber(deskObject, dictParentCadastralObject)
                        If dictCadastralObject.Count > 0 Then
                            For i As Integer = 0 To dictCadastralObject.Count - 1
                                'получаем имя таблицы
                                Dim numberObject As Integer = dictCadastralObject.ElementAt(i).Key
                                Dim listCounters As List(Of StructureElement) = dictCadastralObject.Item(numberObject)
                                If listCounters.Count = 1 Then
                                    Dim Node0 As TreeViewItem = New TreeViewItem
                                    Node0.Header = deskObject & " №" & numberObject
                                    Node0.Name = "Object"
                                    Dim listTag As List(Of Object) = New List(Of Object) From {listTagSelect(0), numberObject, listCounters.First}
                                    Node0.Tag = listTag
                                    Node0.FontSize = 12
                                    ItemSelect.Items.Add(Node0)
                                ElseIf listCounters.Count > 1 Then
                                    Dim Node0 As TreeViewItem = New TreeViewItem
                                    Node0.Header = deskObject & " №" & numberObject
                                    Node0.Name = "ProjectNumber"
                                    Dim listTag As List(Of Object) = New List(Of Object) From {listTagSelect(0), numberObject, dictCadastralObject.ElementAt(i).Value}
                                    Node0.Tag = listTag
                                    Node0.FontSize = 12
                                    ItemSelect.Items.Add(Node0)
                                End If
                            Next i
                        End If
                    End If
                ElseIf typeItem Like "ProjectNumber" Then
                    Dim listTagSelect As List(Of Object) = ItemSelect.Tag 'считываем скрытые данные
                    Dim numberObject As Integer = listTagSelect(1)
                    Dim dictParentCadastralObject As List(Of StructureElement) = listTagSelect(2)
                    ShowEmptyPropertySet(numberObject, ItemSelect)
                    If ItemSelect.Items.Count = 0 Then
                        If dictParentCadastralObject.Count > 0 Then
                            'ищем входящие контура
                            Dim dictCadastralObjectCounters As New Dictionary(Of Integer, List(Of StructureElement))
                            dictCadastralObjectCounters = CadastralTools.SelectCadastralObject.getCadastralObjectCountersByNumber(numberObject, dictParentCadastralObject)
                            If dictCadastralObjectCounters.Count > 0 Then
                                For i As Integer = 0 To dictCadastralObjectCounters.Count - 1
                                    Dim numberParcels As Integer = dictCadastralObjectCounters.ElementAt(i).Key
                                    Dim listCounters As List(Of StructureElement) = dictCadastralObjectCounters.ElementAt(i).Value
                                    Dim dictSortCounters As Dictionary(Of Integer, StructureElement) = CadastralTools.SelectCadastralObject.sortingCountersCadastralObject(listCounters)
                                    For j As Integer = 0 To dictSortCounters.Count - 1
                                        'получаем имя таблицы
                                        Dim Node0 As TreeViewItem = New TreeViewItem
                                        Node0.Header = "Контур №" & dictSortCounters.ElementAt(j).Key
                                        Node0.Name = "Object"
                                        Dim listTag As List(Of Object) = New List(Of Object) From {listTagSelect(0), dictSortCounters.ElementAt(j).Key, dictSortCounters.ElementAt(j).Value}
                                        Node0.Tag = listTag
                                        Node0.FontSize = 12
                                        ItemSelect.Items.Add(Node0)
                                    Next j
                                Next i
                            End If
                        End If
                    End If
                ElseIf typeItem Like "Object" Then
                    ShowTreeObject(ItemSelect)
                End If
            End If
        End If
    End Sub

    ''' <summary>Показывает свойства выбранного объекта. Для внешнего контура при первом выборе
    ''' добавляет дочерние узлы островков с их собственными Handle и StructureElement.</summary>
    Private Sub ShowTreeObject(item As TreeViewItem)
        Dim tag = TryCast(item.Tag, List(Of Object))
        If tag Is Nothing OrElse tag.Count < 3 Then Return
        Dim data = TryCast(tag(2), StructureElement)
        Dim doc = Application.DocumentManager.MdiActiveDocument
        If data Is Nothing OrElse doc Is Nothing Then Return

        Try
            Using docLock = doc.LockDocument()
                Dim source = ResolveTreeDatabase(doc.Database, TryCast(tag(0), Database), data.PathDataBase)
                tag(0) = source
                Try
                    ShowTreeObjectProperties(item)
                Catch ex As System.Exception
                    ' Ошибка таблицы свойств не должна скрывать островки или оставлять прежнюю цель записи.
                    PropertyGridObject.Tag = Nothing
                    PropertyGridObject.ItemsSource = Nothing
                    doc.Editor.WriteMessage(vbLf & "Не удалось прочитать свойства " & data.IdObject & ": " & ex.Message)
                End Try
                LoadTreeIslands(item, source, data)
            End Using
        Catch ex As System.Exception
            doc.Editor.WriteMessage(vbLf & "Не удалось прочитать объект " & data.IdObject & ": " & ex.Message)
        End Try
    End Sub

    ''' <summary>Загружает дочерние узлы один раз. Островок остаётся конечным узлом дерева.</summary>
    Private Shared Sub LoadTreeIslands(item As TreeViewItem, source As Database, data As StructureElement)
        If data.TypeGeometry <> typeGeometryObject.polygon OrElse
            CadastralTools.CadastralLeader.IsParcelIsland(data) OrElse item.HasItems Then Return

        Dim islands As Dictionary(Of Integer, StructureElement)
        If source IsNot Nothing Then
            islands = ReadTreeIslands(source, data.IdObject)
        Else
            ' Выгруженная ссылка доступна только для чтения. Не сохраняем временную базу в Tag.
            If Not File.Exists(data.PathDataBase) Then Throw New FileNotFoundException("Недоступен чертёж " & data.PathDataBase)
            Using sideDb As New Database(False, True)
                sideDb.ReadDwgFile(data.PathDataBase, FileOpenMode.OpenForReadAndAllShare, False, "")
                sideDb.CloseInput(True)
                islands = ReadTreeIslands(sideDb, data.IdObject)
            End Using
        End If

        For Each pair In islands.OrderBy(Function(entry) entry.Key)
            Dim island = pair.Value
            Dim number = TryCast(JsonValidator.GetValueFromJson(island.KeyParameter, "ConditionalNumber"), String)
            Dim suffix = If(String.IsNullOrWhiteSpace(number), " (Handle " & island.IdObject & ")", " №" & number)
            item.Items.Add(New TreeViewItem With {
                .Name = "Object", .Header = "Внутренний островок" & suffix, .FontSize = 12,
                .Tag = New List(Of Object) From {source, pair.Key, island}})
        Next
        If item.HasItems Then item.IsExpanded = True
    End Sub

    ''' <summary>Ищет исходную базу в активном DWG и его загруженных ссылках.
    ''' Если путь ведёт в другой файл, одноимённый Handle активного чертежа не используется.</summary>
    Private Shared Function ResolveTreeDatabase(host As Database, tagged As Database, sourcePath As String) As Database
        Dim noPath = String.IsNullOrWhiteSpace(sourcePath)
        If noPath Then
            If tagged Is Nothing OrElse Object.Equals(tagged, host) Then Return host
        ElseIf String.Equals(host.Filename, sourcePath, StringComparison.OrdinalIgnoreCase) Then
            Return host
        End If

        Dim graph = host.GetHostDwgXrefGraph(False)
        For i = 1 To graph.NumNodes - 1
            Dim node = graph.GetXrefNode(i)
            If node.XrefStatus <> XrefStatus.Resolved Then Continue For
            Dim drawing = node.Database
            If drawing Is Nothing OrElse drawing.IsDisposed Then Continue For
            If noPath Then
                If Object.Equals(tagged, drawing) Then Return drawing
            ElseIf String.Equals(drawing.Filename, sourcePath, StringComparison.OrdinalIgnoreCase) Then
                Return drawing
            End If
        Next
        Return Nothing
    End Function

    ''' <summary>Открывает полилинию по Handle в её базе и возвращает только первый словарь — островки.</summary>
    Private Shared Function ReadTreeIslands(source As Database, handleText As String) As Dictionary(Of Integer, StructureElement)
        Dim id = AcadDataBase.getObjectIDByHandle(handleText, db:=source)
        If id.IsNull Then Throw New InvalidOperationException("Контур не найден. Обновите дерево чертежей.")
        Using tr = source.TransactionManager.StartTransaction()
            Dim contour = TryCast(tr.GetObject(id, OpenMode.ForRead), Polyline)
            If contour Is Nothing Then Throw New InvalidOperationException("Объект не является полилинией.")
            Dim contours = SelectCadastralObject.getCadastralPolygonByOutCounter(contour, islandsOnly:=True)
            If contours.Count = 0 Then Return New Dictionary(Of Integer, StructureElement)
            Return contours(0)
        End Using
    End Function

    Private Sub ShowTreeObjectProperties(item As TreeViewItem)
        Dim tag = DirectCast(item.Tag, List(Of Object))
        Dim dbDrawing = TryCast(tag(0), Database)
        Dim dataObject = DirectCast(tag(2), StructureElement)
        Dim arrayFieldPS As String(,) = {}
        TemplateXML.FuncReadTablePSToXML(PutchFileTemplateXml, dataObject.TablePS, arrayFieldPS)
        Dim rows = WPFDataGrid.createDataForCustomerDataGrid(arrayFieldPS, dataObject.KeyParameter)
        Dim objectIdInTree = ObjectId.Null
        If dbDrawing IsNot Nothing AndAlso Not dbDrawing.IsDisposed Then
            objectIdInTree = AcadDataBase.getObjectIDByHandle(dataObject.IdObject, db:=dbDrawing)
        End If
        DisplayEditableProperties(rows, objectIdInTree, dataObject)
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'кнопка наити объект
    Private Sub ButtonZoom_Click(sender As Object, e As RoutedEventArgs) Handles ButtonZoom.Click
        Dim item = TryCast(TreeViewDWG.SelectedItem, TreeViewItem)
        If item Is Nothing OrElse item.Name <> "Object" Then Return
        Dim doc = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Try
            Dim tag = TryCast(item.Tag, List(Of Object))
            If tag Is Nothing OrElse tag.Count < 3 Then Throw New InvalidOperationException("Узел не содержит данных объекта.")
            Dim source = TryCast(tag(0), Database)
            Dim data = TryCast(tag(2), StructureElement)
            Dim number As Long
            If data Is Nothing OrElse Not Long.TryParse(data.IdObject, Globalization.NumberStyles.HexNumber,
                    Globalization.CultureInfo.InvariantCulture, number) OrElse number <= 0 Then
                Throw New InvalidOperationException("У объекта отсутствует корректный Handle.")
            End If

            Using docLock = doc.LockDocument()
                Dim host = doc.Database
                Dim bounds As Extents3d?
                If source Is Nothing OrElse source.IsDisposed Then Throw New InvalidOperationException("Внешняя ссылка не загружена.")
                If Object.Equals(source, host) Then
                    bounds = ReadZoomBounds(host, number)
                Else
                    ' Проверяем, что база по-прежнему принадлежит загруженной ссылке этого чертежа.
                    Dim graph = host.GetHostDwgXrefGraph(False)
                    Dim loaded = False
                    For i = 1 To graph.NumNodes - 1
                        Dim node = graph.GetXrefNode(i)
                        If source IsNot Nothing AndAlso node.XrefStatus = XrefStatus.Resolved AndAlso
                            Object.Equals(source, node.Database) Then
                            loaded = True
                            Exit For
                        End If
                    Next
                    If Not loaded Then Throw New InvalidOperationException("Исходный чертёж недоступен. Обновите дерево чертежей.")
                    Dim localBounds = ReadZoomBounds(source, number)
                    Using tr = host.TransactionManager.StartOpenCloseTransaction()
                        Dim table = DirectCast(tr.GetObject(host.BlockTableId, OpenMode.ForRead), BlockTable)
                        CollectZoomBounds(host, table(BlockTableRecord.ModelSpace), Matrix3d.Identity, source, localBounds,
                                          New HashSet(Of ObjectId), bounds)
                    End Using
                End If
                If Not bounds.HasValue Then Throw New InvalidOperationException("В модели не найдена вставка выбранной ссылки.")
                If Not host.TileMode AndAlso CInt(Application.GetSystemVariable("CVPORT")) = 1 Then host.TileMode = True
                SubZoom.Zoom(bounds.Value, 1.1)
            End Using
        Catch ex As System.Exception
            doc.Editor.WriteMessage(vbLf & "Не удалось приблизить объект: " & ex.Message)
        End Try
    End Sub

    Private Shared Function ReadZoomBounds(db As Database, handleValue As Long) As Extents3d
        Dim id = db.GetObjectId(False, New Handle(handleValue), 0)
        Using tr = db.TransactionManager.StartOpenCloseTransaction()
            Dim ent = TryCast(tr.GetObject(id, OpenMode.ForRead), Entity)
            If ent Is Nothing Then Throw New InvalidOperationException("По Handle не найден графический объект.")
            Return ent.GeometricExtents
        End Using
    End Function

    ' Один DWG может быть вставлен несколько раз, в том числе внутри другого блока.
    Private Shared Sub CollectZoomBounds(db As Database, owner As ObjectId, toWorld As Matrix3d, source As Database,
                                         local As Extents3d, path As HashSet(Of ObjectId), ByRef total As Extents3d?)
        If Not path.Add(owner) Then Return
        Try
            Using tr = db.TransactionManager.StartOpenCloseTransaction()
                Dim space = DirectCast(tr.GetObject(owner, OpenMode.ForRead), BlockTableRecord)
                Dim refClass = Autodesk.AutoCAD.Runtime.RXObject.GetClass(GetType(BlockReference))
                For Each id As ObjectId In space
                    If Not id.ObjectClass.IsDerivedFrom(refClass) Then Continue For
                    Dim inst = DirectCast(tr.GetObject(id, OpenMode.ForRead), BlockReference)
                    Dim def = DirectCast(tr.GetObject(inst.BlockTableRecord, OpenMode.ForRead), BlockTableRecord)
                    Dim transform = toWorld * inst.BlockTransform
                    If def.IsFromExternalReference Then
                        If def.IsUnloaded Then Continue For
                        Dim nested = def.GetXrefDatabase(False)
                        If nested Is Nothing Then Continue For
                        If Object.Equals(nested, source) Then
                            Dim box = local
                            box.TransformBy(transform)
                            If total.HasValue Then box.AddExtents(total.Value)
                            total = box
                        Else
                            CollectZoomBounds(nested, SymbolUtilityServices.GetBlockModelSpaceId(nested), transform, source, local, path, total)
                        End If
                    Else
                        CollectZoomBounds(db, def.ObjectId, transform, source, local, path, total)
                    End If
                Next
            End Using
        Finally
            path.Remove(owner)
        End Try
    End Sub

    'кнопка сформировать буферную зону для одиночного объекта
    ' Private Sub ButtonSelectObject_Click(sender As Object, e As RoutedEventArgs)
    '     If screenRows IsNot Nothing AndAlso PropertyGridObject.ItemsSource Is screenRows Then Return
    '     Dim collItem As ItemCollection = PropertyGridObject.Items
    '     If IsNothing(collItem) = False Then
    '         If collItem.Count > 0 Then
    '             Dim dimBufferZona As Double = 0
    '             For i As Integer = 0 To collItem.Count - 1
    '                 Dim userItem As Object = collItem.Item(i)
    '                 If TypeOf userItem Is Customer Then
    '                     Dim custData As Customer = userItem
    '                     If custData.Имя_свойства Like "Размер зоны" Then
    '                         dimBufferZona = Val(custData.Значение)
    '                         If dimBufferZona <= 0 Then
    '                             MsgBox("Размер буферной зоны задан не корректно!!!")
    '                             Exit Sub
    '                         End If
    '                     Else
    '                         MsgBox("Для задания объекту буферной зоны необходимо быть в контексте Буферные зоны!!!")
    '                         Exit Sub
    '                     End If

    '                 End If
    '             Next i
    '             Dim doc As Document = Application.DocumentManager.MdiActiveDocument
    '             If doc Is Nothing Then Return
    '             Dim ed As Editor = doc.Editor
    '             Dim db As Database = doc.Database
    '             Dim netTopo As AcadNetTopologySuite = New AcadNetTopologySuite
    '             Dim idsEnt As List(Of ObjectId) = New List(Of ObjectId)
    '             Do
    '                 Dim rs As PromptNestedEntityResult = ed.GetNestedEntity(vbLf & "Выберите полилинию: ")
    '                 If Not (rs.Status = PromptStatus.OK) Then
    '                     Exit Do
    '                 End If
    '                 If rs.Status = PromptStatus.OK Then
    '                     Dim ids As List(Of ObjectId) = New List(Of ObjectId)(rs.GetContainers())
    '                     ids.Reverse()
    '                     ids.Add(rs.ObjectId)
    '                     For Each id As ObjectId In ids
    '                         Dim idStr As String = id.ObjectClass.Name
    '                         If idStr Like "AcDbPolyline" Then
    '                             idsEnt.Add(id)
    '                         End If
    '                         'End If
    '                         'If Not (id.Database.OriginalFileName Like db.Filename) Then
    '                         'End If
    '                     Next
    '                 End If
    '             Loop
    '             Dim netBuffer As BufferZoneCreator = New BufferZoneCreator
    '             Dim arrayPolyNS As List(Of Polygon) = New List(Of Polygon)
    '             Autodesk.AutoCAD.Internal.Utils.SetFocusToDwgView()
    '             Dim docLock As DocumentLock = Application.DocumentManager.MdiActiveDocument.LockDocument()
    '             Using docLock
    '                 Try
    '                     For i As Integer = 0 To idsEnt.Count - 1
    '                         Using acEnt As Entity = TryCast(idsEnt.Item(i).Open(OpenMode.ForRead), Entity)
    '                             If Not IsDBNull(acEnt) Then
    '                                 '===================================================================================================
    '                                 'читаем расширенные данные
    '                                 If TypeOf acEnt Is Autodesk.AutoCAD.DatabaseServices.Polyline Then
    '                                     Dim acPolyLine As Polyline = acEnt
    '                                     If acPolyLine.Closed = True Then
    '                                         Dim lineNS As Polygon = netTopo.CreatePolygon(acPolyLine)
    '                                         Dim coordLine As List(Of Coordinate) = lineNS.Coordinates.ToList
    '                                         Dim polyNS As Polygon = netBuffer.CreatePolygonBuffer(coordLine, dimBufferZona)
    '                                         arrayPolyNS.Add(polyNS)
    '                                     Else
    '                                         Dim lineNS As LineString = netTopo.CreateLineString(acPolyLine)
    '                                         Dim coordLine As List(Of Coordinate) = lineNS.Coordinates.ToList
    '                                         Dim polyNS As Polygon = netBuffer.CreateLineBuffer(coordLine, dimBufferZona)
    '                                         arrayPolyNS.Add(polyNS)
    '                                     End If
    '                                 End If
    '                             End If
    '                         End Using            '
    '                     Next
    '                     Dim tr As Transaction = db.TransactionManager.StartTransaction()
    '                     Using tr
    '                         If arrayPolyNS.Count > 0 Then
    '                             If arrayPolyNS.Count = 1 Then
    '                                 Dim polyGeo As Polygon = arrayPolyNS.Item(0)
    '                                 Dim numGeo As Integer = polyGeo.NumGeometries
    '                                 For i As Integer = 0 To numGeo - 1
    '                                     Dim tempGeo As NetTopologySuite.Geometries.Geometry = polyGeo.GetGeometryN(i)
    '                                     Dim coordPoly As List(Of Coordinate) = tempGeo.Coordinates.ToList
    '                                     Dim arrayCoord As Double(,) = {}
    '                                     Dim countArrayCoord As Integer = 0
    '                                     Dim startPoint As Point2d = New Point2d(-1, -1)
    '                                     For j As Integer = 0 To coordPoly.Count - 1
    '                                         Dim coordPoint As Coordinate = coordPoly.Item(j)
    '                                         ReDim Preserve arrayCoord(1, countArrayCoord)
    '                                         arrayCoord(0, countArrayCoord) = coordPoint.X
    '                                         arrayCoord(1, countArrayCoord) = coordPoint.Y
    '                                         If coordPoint.X = startPoint.X And coordPoint.Y = startPoint.Y Then
    '                                             If arrayCoord.GetUpperBound(1) > 0 Then
    '                                                 Dim polyID1 As ObjectId = AcadFunction.FuncDrawPolyline(arrayCoord)
    '                                                 arrayCoord = {}
    '                                                 countArrayCoord = 0
    '                                                 startPoint = New Point2d(-1, -1)
    '                                             End If
    '                                         End If
    '                                         countArrayCoord += 1
    '                                     Next j
    '                                     If arrayCoord.GetUpperBound(1) > 0 Then
    '                                         Dim polyID1 As ObjectId = AcadFunction.FuncDrawPolyline(arrayCoord)
    '                                         arrayCoord = {}
    '                                         countArrayCoord = 0
    '                                         startPoint = New Point2d(-1, -1)
    '                                     End If
    '                                 Next
    '                             End If
    '                         End If
    '                         tr.Commit()
    '                     End Using
    '                 Catch ex As System.Exception
    '                 End Try
    '             End Using
    '         End If
    '     End If
    ' End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'записать значение
    Private Class PropertyEditTarget
        Public Id As ObjectId
        Public Data As StructureElement
        Public Original As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
    End Class

    ' Снимок значений нужен, чтобы при сохранении не затирать поля, отредактированные вне палитры.
    Private Sub DisplayEditableProperties(rows As ObservableCollection(Of WPFDataGrid), id As ObjectId, data As StructureElement)
        PropertyGridObject.Tag = Nothing
        ShowObjectPropertyRows(rows)
        If id.IsNull OrElse id.IsErased Then Return
        Dim target As New PropertyEditTarget With {.Id = id, .Data = data}
        Using tr = id.Database.TransactionManager.StartOpenCloseTransaction()
            Dim ent = DirectCast(tr.GetObject(id, OpenMode.ForRead), Entity)
            Dim ps = FuncPropertySet.FindObjectPropertySet(tr, ent, data.TablePS)
            If ps IsNot Nothing Then
                For Each field As AecPS.PropertySetData In ps.PropertySetData
                    target.Original(ps.PropertyIdToName(field.Id)) = Convert.ToString(field.GetData())
                Next
            End If
        End Using
        For Each row In rows
            Dim actual As String = Nothing
            If row.nameField IsNot Nothing AndAlso target.Original.TryGetValue(row.nameField, actual) Then row.Значение = actual
        Next
        PropertyGridObject.Items.Refresh()
        PropertyGridObject.Tag = target
    End Sub

    Private Shared Function GetGroupObjects(item As TreeViewItem) As List(Of StructureElement)
        ' Ветки создаются при раскрытии. В Tag уже есть все объекты, включая ещё не показанные.
        Dim tag = DirectCast(item.Tag, List(Of Object))
        Select Case item.Name
            Case "TablePS", "DeskObject"
                Dim groups = DirectCast(tag(2), Dictionary(Of String, List(Of StructureElement)))
                Return groups(CStr(tag(1)))
            Case "NameObject"
                Return DirectCast(tag(2), List(Of StructureElement))
            Case Else
                Throw New InvalidOperationException("Выберите группу объектов.")
        End Select
    End Function

    Private Shared Function GetPropertyEdits(rows As ObservableCollection(Of WPFDataGrid),
                                             target As PropertyEditTarget) As Dictionary(Of String, String)
        Dim edits As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        For Each row In rows
            If String.IsNullOrWhiteSpace(row.nameField) Then Continue For
            If target Is Nothing Then
                If String.IsNullOrWhiteSpace(row.Значение) Then Continue For
            Else
                Dim original As String = Nothing
                If Not target.Original.TryGetValue(row.nameField, original) Then
                    Throw New InvalidOperationException("В PropertySet отсутствует поле " & row.nameField)
                End If
                If String.Equals(original, row.Значение, StringComparison.Ordinal) Then Continue For
            End If
            edits.Add(row.nameField, If(row.Значение, ""))
        Next
        Return edits
    End Function

    Private Shared Function SaveProperties(doc As Document, db As Database, table As String,
                                           objects As List(Of StructureElement), edits As Dictionary(Of String, String),
                                           target As PropertyEditTarget) As Integer
        Dim results As New Dictionary(Of String, Dictionary(Of String, String))(StringComparer.OrdinalIgnoreCase)
        Dim originals = If(target Is Nothing, Nothing, target.Original)
        FuncPropertySet.EditDrawing(doc, db,
            Sub(tr As Transaction)
                For Each data As StructureElement In objects
                    If data Is Nothing OrElse String.IsNullOrWhiteSpace(data.IdObject) Then
                        Throw New InvalidOperationException("У объекта отсутствует Handle. Обновите дерево.")
                    End If
                    If results.ContainsKey(data.IdObject) Then Continue For
                    Try
                        Dim number As Long
                        Dim id = ObjectId.Null
                        If Not Long.TryParse(data.IdObject, Globalization.NumberStyles.HexNumber, Globalization.CultureInfo.InvariantCulture, number) OrElse
                            number <= 0 OrElse Not db.TryGetObjectId(New Handle(number), id) OrElse id.IsNull OrElse id.IsErased OrElse
                            (target IsNot Nothing AndAlso id <> target.Id) Then
                            Throw New InvalidOperationException("Объект не найден. Обновите дерево.")
                        End If
                        Dim ent = DirectCast(tr.GetObject(id, OpenMode.ForRead), Entity)
                        Dim written = FuncPropertySet.UpdatePropertyValues(tr, ent, table, edits, originals)
                        results.Add(data.IdObject, FuncXRecords.UpdateStructureProperties(tr, ent, table, written))
                    Catch ex As System.Exception
                        Throw New InvalidOperationException("Handle " & data.IdObject & ": " & ex.Message, ex)
                    End Try
                Next
            End Sub)

        For Each data As StructureElement In objects
            Dim fields = results(data.IdObject)
            data.KeyParameter = fields("KeyParameter")
            If fields.ContainsKey("Description") Then data.Description = fields("Description")
            If fields.ContainsKey("Note") Then data.Note = fields("Note")
            If fields.ContainsKey("IdElement") Then data.IdElement = fields("IdElement")
            If fields.ContainsKey("IdStructure") Then data.IdStructure = fields("IdStructure")
        Next
        Return results.Count
    End Function

    Private Sub ButtonWritePS_Click(sender As Object, e As RoutedEventArgs) Handles ButtonWritePS.Click
        Dim doc = Application.DocumentManager.MdiActiveDocument
        Dim rows = TryCast(PropertyGridObject.ItemsSource, ObservableCollection(Of WPFDataGrid))
        If doc Is Nothing OrElse rows Is Nothing Then Return
        ButtonWritePS.Background = New SolidColorBrush(Color.FromRgb(221, 221, 221))
        Try
            If Not PropertyGridObject.CommitEdit(DataGridEditingUnit.Cell, True) OrElse
                Not PropertyGridObject.CommitEdit(DataGridEditingUnit.Row, True) Then Return
            Dim target = TryCast(PropertyGridObject.Tag, PropertyEditTarget)
            Dim group = TryCast(PropertyGridObject.Tag, TreeViewItem)
            Dim db As Database
            Dim table As String
            Dim objects As List(Of StructureElement)
            If group IsNot Nothing AndAlso group Is TreeViewDWG.SelectedItem Then
                Dim tag = DirectCast(group.Tag, List(Of Object))
                db = TryCast(tag(0), Database)
                table = CStr(tag(If(group.Name = "TablePS", 1, 3)))
                objects = GetGroupObjects(group)
            ElseIf target IsNot Nothing AndAlso target.Id.IsValid AndAlso Not target.Id.IsErased Then
                db = target.Id.Database
                table = target.Data.TablePS
                objects = New List(Of StructureElement) From {target.Data}
            Else
                Throw New InvalidOperationException("Выберите доступный объект или группу. Для внешней ссылки загрузите её и обновите дерево.")
            End If
            If objects.Count = 0 Then Throw New InvalidOperationException("В группе нет объектов.")
            Dim edits = GetPropertyEdits(rows, target)
            If edits.Count = 0 Then
                doc.Editor.WriteMessage(vbLf & "Нет значений для записи.")
                Return
            End If
            Dim count = SaveProperties(doc, db, table, objects, edits, target)
            If target IsNot Nothing AndAlso PropertyGridObject.Tag Is target Then
                If Object.Equals(doc.Database, db) Then
                    DisplayEditableProperties(rows, target.Id, target.Data)
                Else
                    PropertyGridObject.Tag = Nothing
                End If
            End If
            ButtonWritePS.Background = New SolidColorBrush(Color.FromRgb(144, 238, 144))
            doc.Editor.WriteMessage(vbLf & "Обновлено объектов: " & count & ". Полей на объект: " & edits.Count & ".")
        Catch ex As System.Exception
            Dim message = "Запись свойств: " & ex.Message
            doc.Editor.WriteMessage(vbLf & message)
            Application.ShowAlertDialog(message)
        End Try
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'выбор
    Private Sub PropertyGridObject_MouseDoubleClick(sender As Object, e As MouseButtonEventArgs) Handles PropertyGridObject.PreviewMouseDoubleClick
        If e.ChangedButton = MouseButton.Left Then SelectPropertyValue(e)
    End Sub

    Private Sub PropertyGridObject_MouseRightButtonDown(sender As Object, e As MouseButtonEventArgs) Handles PropertyGridObject.PreviewMouseRightButtonDown
        If e.ClickCount = 1 Then SelectPropertyValue(e)
    End Sub

    ''' <summary>Открывает справочник значений поля. Выбор изменяет строку таблицы до сохранения кнопкой PS.</summary>
    Private Sub SelectPropertyValue(e As MouseButtonEventArgs)
        Dim rows = TryCast(PropertyGridObject.ItemsSource, ObservableCollection(Of WPFDataGrid))
        Dim source = TryCast(e.OriginalSource, DependencyObject)
        If rows Is Nothing OrElse source Is Nothing Then Return
        Dim container = TryCast(ItemsControl.ContainerFromElement(PropertyGridObject, source), DataGridRow)
        If container Is Nothing Then Return
        Dim row = TryCast(container.Item, WPFDataGrid)
        If row Is Nothing OrElse String.IsNullOrWhiteSpace(row.nameField) Then Return

        Dim values As String() = {}
        If Not TemplateXML.readFieldDataToXML(PutchSemanticData, row.nameField, values) OrElse values.Length = 0 Then Return
        e.Handled = True
        If Not PropertyGridObject.CommitEdit(DataGridEditingUnit.Cell, True) OrElse
            Not PropertyGridObject.CommitEdit(DataGridEditingUnit.Row, True) Then Return

        Using picker As New CadastralTools.FormSelectObject()
            picker.SetListBoxValue = values
            Application.ShowModalDialog(picker)
            If Not picker.boolShow OrElse String.IsNullOrWhiteSpace(picker.listBoxValue) Then Return
            If PropertyGridObject.ItemsSource IsNot rows Then Return
            Dim index = rows.IndexOf(row)
            If index < 0 OrElse String.Equals(row.Значение, picker.listBoxValue, StringComparison.Ordinal) Then Return

            ' WPFDataGrid не реализует INotifyPropertyChanged. Замена строки уведомляет таблицу через коллекцию.
            rows(index) = New WPFDataGrid With {
                .nameField = row.nameField, .Имя_свойства = row.Имя_свойства, .Значение = picker.listBoxValue}
            PropertyGridObject.SelectedItem = rows(index)
        End Using
    End Sub
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'найти узел
    Private Sub Button_Click(sender As Object, e As RoutedEventArgs)
        FindAndSelectNode()
    End Sub

    Private Sub SearchTextChanged(sender As Object, e As TextChangedEventArgs) Handles txtSearch.TextChanged
        lastSearchMatch = Nothing
    End Sub

    Private Sub SearchKeyDown(sender As Object, e As System.Windows.Input.KeyEventArgs) Handles txtSearch.PreviewKeyDown, TreeViewDWG.PreviewKeyDown
        If e.Key <> System.Windows.Input.Key.Enter OrElse Keyboard.Modifiers <> ModifierKeys.None Then Return
        If sender Is TreeViewDWG AndAlso (lastSearchMatch Is Nothing OrElse TreeViewDWG.SelectedItem IsNot lastSearchMatch) Then Return
        e.Handled = True
        If Not e.IsRepeat Then FindAndSelectNode()
    End Sub

    Private Sub FindAndSelectNode()
        Dim searchText = txtSearch.Text.Trim()
        If searchText.Length = 0 Then Return
        Dim matches As New List(Of TreeViewItem)
        CollectObjectMatches(TreeViewDWG, searchText, matches)
        If matches.Count = 0 Then
            lastSearchMatch = Nothing
            MsgBox($"Среди загруженных объектов не найдено «{searchText}».", MsgBoxStyle.Information, "Поиск")
            txtSearch.Focus()
            Return
        End If

        Dim nextIndex = (matches.IndexOf(lastSearchMatch) + 1) Mod matches.Count
        Dim foundItem = matches(nextIndex)
        Dim ancestor = TryCast(foundItem.Parent, TreeViewItem)
        While ancestor IsNot Nothing
            ancestor.IsExpanded = True
            ancestor = TryCast(ancestor.Parent, TreeViewItem)
        End While
        TreeViewDWG.UpdateLayout()
        If foundItem.IsSelected Then
            If PropertyGridObject.Tag Is Nothing OrElse PropertyGridObject.ItemsSource Is screenRows Then ShowTreeObjectProperties(foundItem)
        Else
            foundItem.IsSelected = True
        End If
        foundItem.BringIntoView()
        foundItem.Focus()
        lastSearchMatch = foundItem
    End Sub

    ' В Items уже находятся сами TreeViewItem, даже если ветка свёрнута и её строки не отрисованы.
    Private Shared Sub CollectObjectMatches(parent As ItemsControl, searchText As String, matches As List(Of TreeViewItem))
        For Each child In parent.Items
            Dim node = TryCast(child, TreeViewItem)
            If node Is Nothing Then Continue For
            If node.Name = "Object" AndAlso Convert.ToString(node.Header).IndexOf(searchText, StringComparison.OrdinalIgnoreCase) >= 0 Then
                matches.Add(node)
            End If
            If node.HasItems Then CollectObjectMatches(node, searchText, matches)
        Next
    End Sub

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
