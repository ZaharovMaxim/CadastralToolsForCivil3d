Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports Autodesk.Civil.ApplicationServices
Imports Newtonsoft.Json.Linq
Imports OSGeo.MapGuide
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Net
Imports System.Text
Imports System.Threading
Imports Application = Autodesk.AutoCAD.ApplicationServices.Application

Public Class SetZFromSRTM
    'максимум точек в одном пакете (ограничение бесплатных сервисов высот)
    Private Const BatchSize As Integer = 100
    'пауза между пакетами, мс (OpenTopoData — не чаще 1 вызова в секунду)
    Private Const PauseBetweenBatchesMs As Integer = 1100
    'таймаут HTTP-запроса, мс
    Private Const TimeoutMs As Integer = 20000
    'шаг разбиения дуговых сегментов (рад)
    Private Const ArcStep As Double = Math.PI / 36.0
    'минимальное расстояние между отправляемыми вершинами (единицы чертежа, обычно метры)
    Private Const MinVertexSpacing As Double = 15.0

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'присвоение высот по вершинам замкнутой полилинии (кадастрового участка).
    'Источник: SRTM 30м через OpenTopoData (api.opentopodata.org),
    'резерв — Copernicus DEM 90м через Open-Meteo (api.open-meteo.com).
    'Файлы матриц высот НЕ скачиваются: координаты вершин отправляются на сервис запросом.
    '
    'ВАЖНО: замкнутая полилиния (LWPOLYLINE) физически не хранит Z по вершинам,
    'поэтому объект преобразуется в 3D-полилинию с сохранением StructureElements (XData),
    'слоем и оформлением. Дуговые сегменты разбиваются (высоты вдоль дуги интерполируются).
    <CommandMethod("SetZFromSRTM")>
    Public Sub SetZFromSRTM()
        Dim acDoc As Document = Application.DocumentManager.MdiActiveDocument
        Dim ed As Editor = acDoc.Editor
        Dim db As Database = acDoc.Database
        Try
            'ШАГ 1. проверяем, что чертежу назначена система координат
            Dim coordSystemCode As String = CivilApplication.ActiveDocument.Settings.DrawingSettings.UnitZoneSettings.CoordinateSystemCode
            If String.IsNullOrWhiteSpace(coordSystemCode) Then
                ed.WriteMessage(vbLf & "Чертежу не назначена система координат — команду выполнить нельзя.")
                Exit Sub
            End If
            Dim drawToWgs As MgCoordinateSystemTransform = Nothing
            Try
                Dim coordSysFactory As New MgCoordinateSystemFactory()
                Dim csDict As MgCoordinateSystemDictionary = coordSysFactory.GetCatalog().GetCoordinateSystemDictionary()
                Dim drawingCs As MgCoordinateSystem = csDict.GetCoordinateSystem(coordSystemCode)
                Dim wgs84Cs As MgCoordinateSystem = csDict.GetCoordinateSystem("LL84")
                drawToWgs = coordSysFactory.GetTransform(drawingCs, wgs84Cs)
            Catch ex As OSGeo.MapGuide.MgException
                ed.WriteMessage(vbLf & "Не удалось определить систему координат чертежа: " & ex.Message)
                Exit Sub
            End Try

            'ШАГ 2. выбираем замкнутую полилинию (в т.ч. из внешней ссылки)
            Dim sourceId As ObjectId
            Dim listWcs As List(Of Point2d) = Nothing
            Dim listBulges As List(Of Double) = Nothing
            Dim boolCanWrite As Boolean = False
            Dim dataElement As CadastralTools.StructureElement = Nothing
            Dim props As New EntityProps()
            Using tr As Transaction = db.TransactionManager.StartTransaction()
                Dim xform As Matrix3d = Matrix3d.Identity
                Dim boolTransform As Boolean = False
                Dim sourcePoly As Polyline = SelectNestedPolyline(ed, tr, vbLf & "Выберите замкнутую полилинию (участок): ", xform, boolTransform)
                If sourcePoly Is Nothing Then
                    tr.Commit() : Exit Sub
                End If
                If sourcePoly.Closed = False Then
                    ed.WriteMessage(vbLf & "Полилиния не замкнута — высоты не присвоены.")
                    tr.Commit() : Exit Sub
                End If
                Dim countVertices As Integer = sourcePoly.NumberOfVertices
                If countVertices < 3 Then
                    ed.WriteMessage(vbLf & "У полилинии меньше трех вершин.")
                    tr.Commit() : Exit Sub
                End If
                'вершины и выпуклости сегментов в координатах текущего чертежа
                listWcs = New List(Of Point2d)(countVertices)
                listBulges = New List(Of Double)(countVertices)
                For i As Integer = 0 To countVertices - 1
                    Dim pt3 As Point3d = sourcePoly.GetPoint3dAt(i)
                    If boolTransform = True Then
                        pt3 = pt3.TransformBy(xform)
                    End If
                    listWcs.Add(New Point2d(pt3.X, pt3.Y))
                    listBulges.Add(sourcePoly.GetBulgeAt(i))
                Next
                'читаем StructureElements (XData)
                FuncXRecords.getXRecords(sourcePoly, dataElement)
                'свойства для переноса на новую полилинию
                props.LayerName = sourcePoly.Layer
                props.ColorIndex = sourcePoly.ColorIndex
                props.LinetypeName = sourcePoly.Linetype
                props.LinetypeScale = sourcePoly.LinetypeScale
                props.LineWeight = sourcePoly.LineWeight
                sourceId = sourcePoly.ObjectId
                boolCanWrite = IsPolylineEditable(tr, sourcePoly)
                tr.Commit()
            End Using

            'ШАГ 3. определяем, какие вершины отправляем на сервис высот.
            'Если вершин больше BatchSize — прореживаем: вершина отправляется,
            'только если она удалена от предыдущей принятой не менее чем на MinVertexSpacing
            '(в единицах чертежа). Высоты пропущенных вершин дозаполняются интерполяцией.
            Dim listToSend As List(Of Integer) = BuildSendIndexList(listWcs)
            'вершины из СК чертежа -> WGS84 (широта/долгота)
            Dim listLat As New List(Of Double)(listToSend.Count)
            Dim listLon As New List(Of Double)(listToSend.Count)
            For Each idx As Integer In listToSend
                Dim wgs As MgCoordinate = drawToWgs.Transform(listWcs(idx).X, listWcs(idx).Y)
                listLat.Add(wgs.Y)
                listLon.Add(wgs.X)
            Next

            'ШАГ 4. запрашиваем высоты пакетами по BatchSize точек
            ed.WriteMessage(vbLf & "Запрос высот на сервере (точек: " & listToSend.Count.ToString &
                            " из " & listWcs.Count.ToString &
                            If(listToSend.Count <> listWcs.Count, ", прореживание < " & MinVertexSpacing.ToString("F0") & " м", "") & ")...")
            Dim listElevSend As List(Of Double?) = QueryElevationsOpenTopoData(listLat, listLon)
            Dim nameDataset As String = "SRTM 30м (OpenTopoData)"
            If listElevSend Is Nothing OrElse listElevSend.All(Function(v) Not v.HasValue) Then
                ed.WriteMessage(vbLf & "OpenTopoData не дал результат, пробуем Open-Meteo (Copernicus DEM)...")
                listElevSend = QueryElevationsOpenMeteo(listLat, listLon)
                If listElevSend IsNot Nothing AndAlso listElevSend.Any(Function(v) v.HasValue) Then
                    nameDataset = "Copernicus DEM 90м (Open-Meteo)"
                End If
            End If
            If listElevSend Is Nothing OrElse listElevSend.All(Function(v) Not v.HasValue) Then
                ed.WriteMessage(vbLf & "Не удалось получить высоты (проверьте доступ в интернет; SRTM не покрывает севернее 60°).")
                Exit Sub
            End If
            'раскладываем высоты по всем вершинам (у пропущенных — Nothing)
            Dim listElev As New List(Of Double?)(listWcs.Count)
            For i As Integer = 0 To listWcs.Count - 1
                listElev.Add(Nothing)
            Next
            For k As Integer = 0 To Math.Min(listToSend.Count, listElevSend.Count) - 1
                listElev(listToSend(k)) = listElevSend(k)
            Next
            'дозаполняем пропуски (прореженные вершины и null с сервиса) интерполяцией
            Dim countInterpolated As Integer = FillMissingElevations(listElev)
            Dim countReceived As Integer = listElevSend.Where(Function(v) v.HasValue).Count()
            Dim hMin As Double = listElev.Min(Function(v) v.Value)
            Dim hMax As Double = listElev.Max(Function(v) v.Value)

            ed.WriteMessage(vbLf & "Источник высот: " & nameDataset)
            ed.WriteMessage(vbLf & "Вершин: " & listWcs.Count.ToString &
                            ", получено от сервиса: " & countReceived.ToString &
                            ", интерполировано: " & countInterpolated.ToString)
            ed.WriteMessage(vbLf & "Отметки: min " & hMin.ToString("F2") & ", max " & hMax.ToString("F2"))

            If boolCanWrite = False Then
                'полилиния из внешней ссылки не редактируется — только отчет
                ed.WriteMessage(vbLf & "Полилиния принадлежит внешней ссылке — изменения невозможны. Отметки вершин:")
                For i As Integer = 0 To listWcs.Count - 1
                    ed.WriteMessage(vbLf & "  " & (i + 1).ToString & ": X " & listWcs(i).X.ToString("F2") &
                                    ", Y " & listWcs(i).Y.ToString("F2") & ", H " & listElev(i).Value.ToString("F2"))
                Next
                Exit Sub
            End If

            'ШАГ 5. перестраиваем полилинию с высотами (LWPOLYLINE -> Polyline3d,
            'StructureElements и оформление переносим)
            Dim countArcPoints As Integer = 0
            Using tr As Transaction = db.TransactionManager.StartTransaction()
                Dim sourcePoly As Polyline = TryCast(tr.GetObject(sourceId, OpenMode.ForRead), Polyline)
                If sourcePoly Is Nothing OrElse sourcePoly.IsErased Then
                    tr.Commit() : Exit Sub
                End If
                Dim collPoints As Point3dCollection = TessellateVertices(listWcs, listBulges, listElev, countArcPoints)
                Dim poly3d As New Polyline3d(Poly3dType.SimplePoly, collPoints, True)
                Dim curSpace As BlockTableRecord = tr.GetObject(db.CurrentSpaceId, OpenMode.ForWrite)
                curSpace.AppendEntity(poly3d)
                tr.AddNewlyCreatedDBObject(poly3d, True)
                'перенос оформления
                Try
                    poly3d.Layer = props.LayerName
                Catch
                End Try
                Try
                    poly3d.ColorIndex = props.ColorIndex
                Catch
                End Try
                Try
                    poly3d.Linetype = props.LinetypeName
                Catch
                End Try
                Try
                    poly3d.LinetypeScale = props.LinetypeScale
                Catch
                End Try
                Try
                    poly3d.LineWeight = props.LineWeight
                Catch
                End Try
                'перенос StructureElements (XData)
                If dataElement IsNot Nothing Then
                    Dim entNew As Entity = poly3d
                    FuncXRecords.setXRecords(entNew, dataElement)
                End If
                'удаляем исходную плоскую полилинию
                sourcePoly.UpgradeOpen()
                sourcePoly.Erase()
                tr.Commit()
            End Using

            ed.WriteMessage(vbLf & "Готово. Создана 3D-полилиния из " & listWcs.Count.ToString & " вершин" &
                            If(countArcPoints > 0, " (дуговые сегменты разбиты на " & countArcPoints.ToString & " точек)", "") &
                            ", StructureElements сохранены.")
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Ошибка: " & ex.Message)
        End Try
    End Sub

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'высоты через OpenTopoData (SRTM 30м). Возвращает Nothing при сбое.
    Private Function QueryElevationsOpenTopoData(ByVal listLat As List(Of Double), ByVal listLon As List(Of Double)) As List(Of Double?)
        Try
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12
            Dim result As New List(Of Double?)
            Dim n As Integer = listLat.Count
            Dim index As Integer = 0
            Dim boolFirst As Boolean = True
            While index < n
                If boolFirst = False Then Thread.Sleep(PauseBetweenBatchesMs)
                boolFirst = False
                Dim cnt As Integer = Math.Min(BatchSize, n - index)
                Dim sb As New StringBuilder()
                For k As Integer = 0 To cnt - 1
                    If k > 0 Then sb.Append("|")
                    sb.Append(FormatCoord(listLat(index + k)))
                    sb.Append(",")
                    sb.Append(FormatCoord(listLon(index + k)))
                Next
                Dim url As String = "https://api.opentopodata.org/v1/srtm30m?locations=" & sb.ToString()
                Dim json As String = HttpGet(url)
                If String.IsNullOrEmpty(json) Then Return Nothing
                Dim jObj As JObject = JObject.Parse(json)
                If jObj("status") Is Nothing OrElse jObj("status").ToString() <> "OK" Then Return Nothing
                Dim arr As JArray = TryCast(jObj("results"), JArray)
                If arr Is Nothing OrElse arr.Count <> cnt Then Return Nothing
                For k As Integer = 0 To cnt - 1
                    Dim tok As JToken = arr(k)("elevation")
                    If tok Is Nothing OrElse tok.Type = JTokenType.Null Then
                        result.Add(Nothing)
                    Else
                        result.Add(tok.ToObject(Of Double)())
                    End If
                Next
                index += cnt
            End While
            Return result
        Catch
            Return Nothing
        End Try
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'высоты через Open-Meteo (Copernicus DEM GLO-90). Возвращает Nothing при сбое.
    Private Function QueryElevationsOpenMeteo(ByVal listLat As List(Of Double), ByVal listLon As List(Of Double)) As List(Of Double?)
        Try
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12
            Dim result As New List(Of Double?)
            Dim n As Integer = listLat.Count
            Dim index As Integer = 0
            Dim boolFirst As Boolean = True
            While index < n
                If boolFirst = False Then Thread.Sleep(PauseBetweenBatchesMs)
                boolFirst = False
                Dim cnt As Integer = Math.Min(BatchSize, n - index)
                Dim sbLat As New StringBuilder()
                Dim sbLon As New StringBuilder()
                For k As Integer = 0 To cnt - 1
                    If k > 0 Then
                        sbLat.Append(",")
                        sbLon.Append(",")
                    End If
                    sbLat.Append(FormatCoord(listLat(index + k)))
                    sbLon.Append(FormatCoord(listLon(index + k)))
                Next
                Dim url As String = "https://api.open-meteo.com/v1/elevation?latitude=" & sbLat.ToString() &
                                    "&longitude=" & sbLon.ToString()
                Dim json As String = HttpGet(url)
                If String.IsNullOrEmpty(json) Then Return Nothing
                Dim jObj As JObject = JObject.Parse(json)
                Dim arr As JArray = TryCast(jObj("elevation"), JArray)
                If arr Is Nothing OrElse arr.Count <> cnt Then Return Nothing
                For k As Integer = 0 To cnt - 1
                    If arr(k).Type = JTokenType.Null Then
                        result.Add(Nothing)
                    Else
                        result.Add(arr(k).ToObject(Of Double)())
                    End If
                Next
                index += cnt
            End While
            Return result
        Catch
            Return Nothing
        End Try
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'HTTP GET с таймаутом, вернет тело ответа или пустую строку
    Private Function HttpGet(ByVal url As String) As String
        Try
            Dim request As HttpWebRequest = CType(WebRequest.Create(url), HttpWebRequest)
            request.Method = "GET"
            request.Timeout = TimeoutMs
            request.UserAgent = "CadastralTools/1.0"
            Using response As HttpWebResponse = CType(request.GetResponse(), HttpWebResponse)
                If response.StatusCode <> HttpStatusCode.OK Then Return ""
                Using reader As New StreamReader(response.GetResponseStream(), Encoding.UTF8)
                    Return reader.ReadToEnd()
                End Using
            End Using
        Catch
            Return ""
        End Try
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'индексы вершин, отправляемых на сервис высот.
    'Если вершин не больше BatchSize — отправляем все.
    'Иначе прореживаем: вершина отправляется, только если ее расстояние
    'от предыдущей принятой вершины не меньше MinVertexSpacing.
    'Первая вершина всегда принимается.
    Private Function BuildSendIndexList(ByVal listWcs As List(Of Point2d)) As List(Of Integer)
        Dim result As New List(Of Integer)(listWcs.Count)
        If listWcs.Count <= BatchSize Then
            For i As Integer = 0 To listWcs.Count - 1
                result.Add(i)
            Next
            Return result
        End If
        result.Add(0)
        Dim lastAccepted As Point2d = listWcs(0)
        For i As Integer = 1 To listWcs.Count - 1
            If lastAccepted.GetDistanceTo(listWcs(i)) >= MinVertexSpacing Then
                result.Add(i)
                lastAccepted = listWcs(i)
            End If
        Next
        Return result
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'дозаполнение отсутствующих высот (null) интерполяцией между известными соседями
    '(контур замкнутый — поиск соседей идет по кругу). Возвращает число интерполированных точек.
    Private Function FillMissingElevations(ByVal listElev As List(Of Double?)) As Integer
        Dim countFill As Integer = 0
        Dim n As Integer = listElev.Count
        For i As Integer = 0 To n - 1
            If listElev(i).HasValue Then Continue For
            Dim prevIdx As Integer = -1
            Dim nextIdx As Integer = -1
            For st As Integer = 1 To n - 1
                If prevIdx = -1 Then
                    Dim idx As Integer = (i - st) Mod n
                    If idx < 0 Then idx += n
                    If listElev(idx).HasValue Then prevIdx = idx
                End If
                If nextIdx = -1 Then
                    Dim idx As Integer = (i + st) Mod n
                    If listElev(idx).HasValue Then nextIdx = idx
                End If
                If prevIdx <> -1 AndAlso nextIdx <> -1 Then Exit For
            Next
            If prevIdx <> -1 AndAlso nextIdx <> -1 Then
                Dim dTotal As Integer = (nextIdx - prevIdx + n) Mod n
                Dim dPrev As Integer = (i - prevIdx + n) Mod n
                Dim t As Double = If(dTotal > 0, CDbl(dPrev) / CDbl(dTotal), 0.0)
                listElev(i) = listElev(prevIdx).Value + (listElev(nextIdx).Value - listElev(prevIdx).Value) * t
            ElseIf prevIdx <> -1 Then
                listElev(i) = listElev(prevIdx).Value
            ElseIf nextIdx <> -1 Then
                listElev(i) = listElev(nextIdx).Value
            End If
            countFill += 1
        Next
        Return countFill
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'разбиение контура на набор 3D-точек: вершины с высотами + разбиение дуговых
    'сегментов (выпуклость <> 0), высоты вдоль дуги интерполируются между вершинами
    Private Function TessellateVertices(ByVal listWcs As List(Of Point2d), ByVal listBulges As List(Of Double),
                                        ByVal listElev As List(Of Double?), ByRef countArcPoints As Integer) As Point3dCollection
        Dim coll As New Point3dCollection()
        Dim n As Integer = listWcs.Count
        countArcPoints = 0
        For i As Integer = 0 To n - 1
            Dim p1 As Point2d = listWcs(i)
            Dim p2 As Point2d = listWcs((i + 1) Mod n)
            Dim b As Double = listBulges(i)
            Dim h1 As Double = listElev(i).Value
            'каждая вершина контура добавляется в результат
            coll.Add(New Point3d(p1.X, p1.Y, h1))
            If Math.Abs(b) < 0.0000000001 Then
                Continue For
            End If
            'дуговой сегмент p1->p2 с выпуклостью b
            Dim dx As Double = p2.X - p1.X
            Dim dy As Double = p2.Y - p1.Y
            Dim chord As Double = Math.Sqrt(dx * dx + dy * dy)
            If chord < 0.00000001 Then
                Continue For
            End If
            Dim theta As Double = 4.0 * Math.Atan(b)
            Dim steps As Integer = CInt(Math.Ceiling(Math.Abs(theta) / ArcStep))
            If steps < 4 Then steps = 4
            Dim radius As Double = chord * (1.0 + b * b) / (4.0 * Math.Abs(b))
            Dim sagitta As Double = Math.Abs(b) * chord / 2.0
            'центр дуги: от середины хорды по нормали, единая формула для minor/major дуг
            Dim mx As Double = (p1.X + p2.X) / 2.0
            Dim my As Double = (p1.Y + p2.Y) / 2.0
            Dim nx As Double = -dy / chord
            Dim ny As Double = dx / chord
            Dim dist As Double = (radius - sagitta) * Math.Sign(b)
            Dim cx As Double = mx - nx * dist
            Dim cy As Double = my - ny * dist
            Dim a1 As Double = Math.Atan2(p1.Y - cy, p1.X - cx)
            Dim h2 As Double = listElev((i + 1) Mod n).Value
            For k As Integer = 1 To steps - 1
                Dim ang As Double = a1 + theta * (CDbl(k) / CDbl(steps))
                Dim hx As Double = cx + radius * Math.Cos(ang)
                Dim hy As Double = cy + radius * Math.Sin(ang)
                Dim hz As Double = h1 + (h2 - h1) * (CDbl(k) / CDbl(steps))
                coll.Add(New Point3d(hx, hy, hz))
                countArcPoints += 1
            Next
        Next
        Return coll
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'выбор вложенной полилинии (в т.ч. из внешней ссылки) с трансформацией контейнеров.
    'Возвращает Nothing при отмене/если объект не полилиния.
    'xform/boolTransform — трансформация координат в WCS текущего чертежа
    Private Function SelectNestedPolyline(ByVal ed As Editor, ByVal tr As Transaction, ByVal message As String,
                                          ByRef xform As Matrix3d, ByRef boolTransform As Boolean) As Polyline
        xform = Matrix3d.Identity
        boolTransform = False
        Dim rs As PromptNestedEntityResult = ed.GetNestedEntity(message)
        If rs.Status <> PromptStatus.OK Then
            Return Nothing
        End If
        Dim listContainers As New List(Of ObjectId)(rs.GetContainers())
        listContainers.Reverse()
        For Each idContainer As ObjectId In listContainers
            Dim brefContainer As BlockReference = TryCast(tr.GetObject(idContainer, OpenMode.ForRead), BlockReference)
            If brefContainer IsNot Nothing Then
                xform = xform * brefContainer.BlockTransform
            End If
        Next
        boolTransform = (listContainers.Count > 0)
        Dim ent As Autodesk.AutoCAD.DatabaseServices.Entity = tr.GetObject(rs.ObjectId, OpenMode.ForRead)
        If TypeOf ent Is Polyline Then
            Return DirectCast(ent, Polyline)
        End If
        Return Nothing
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'проверка: полилиния редактируемая (не из внешней ссылки)
    Private Function IsPolylineEditable(ByVal tr As Transaction, ByVal pl As Polyline) As Boolean
        Try
            If pl.OwnerId.IsNull Then
                Return False
            End If
            Dim owner As Autodesk.AutoCAD.DatabaseServices.DBObject = tr.GetObject(pl.OwnerId, OpenMode.ForRead)
            Dim btr As BlockTableRecord = TryCast(owner, BlockTableRecord)
            If btr IsNot Nothing AndAlso btr.IsFromExternalReference Then
                Return False
            End If
            Return True
        Catch
            Return False
        End Try
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'форматирование координаты для URL (разделитель — точка, независимо от региональных настроек)
    Private Function FormatCoord(ByVal value As Double) As String
        Return value.ToString("F7", CultureInfo.InvariantCulture)
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'свойства исходной полилинии для переноса на 3D-полилинию
    Private Class EntityProps
        Public Property LayerName As String
        Public Property ColorIndex As Integer
        Public Property LinetypeName As String
        Public Property LinetypeScale As Double
        Public Property LineWeight As LineWeight
    End Class
End Class
