Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports Autodesk.Civil.ApplicationServices
Imports Autodesk.Civil.DatabaseServices
Imports NetTopologySuite.Geometries
Imports NetTopologySuite.LinearReferencing
Imports Entity = Autodesk.AutoCAD.DatabaseServices.Entity
Imports Point = NetTopologySuite.Geometries.Point

Public Class ProjectFence
    ''' <summary>
    ''' Создаёт 3D-тело путём сдвига профиля (например, окружности) вдоль траектории.
    ''' Аналог команды СДВИГ (SWEEP).
    ''' </summary>
    ''' <param name="profileId">ObjectId профиля (замкнутая кривая: Circle, Polyline, Region)</param>
    ''' <param name="trajectoryId">ObjectId траектории (Polyline, Line, Arc, Spline)</param>
    ''' <param name="db">База данных чертежа</param>
    ''' <returns>ObjectId созданного тела или ObjectId.Null при ошибке</returns>
    Public Shared Function CreateSweptSolid(profileId As ObjectId, trajectoryId As ObjectId, db As Database) As Solid3d
        ' Проверка входных данных
        Dim result As Solid3d = Nothing
        If profileId.IsNull OrElse trajectoryId.IsNull Then
            Return Nothing
        End If
        Dim trans As Transaction = db.TransactionManager.StartTransaction()
        Using trans
            ' Получаем профиль и траекторию
            Dim profile As Entity = TryCast(trans.GetObject(profileId, OpenMode.ForRead), Entity)
            Dim path As Curve = TryCast(trans.GetObject(trajectoryId, OpenMode.ForRead), Curve)

            If profile Is Nothing OrElse path Is Nothing Then
                Return Nothing
            End If
            ' Профиль должен быть замкнутой кривой (Circle, замкнутая Polyline, Region)
            ' Траектория должна быть кривой (Curve)
            ' Создаём тело
            Dim solid As New Solid3d()
            ' Настраиваем параметры сдвига
            Dim sweepOptions As New SweepOptionsBuilder()
            ' Выравнивать профиль по нормали к траектории (как в команде СДВИГ)
            sweepOptions.Align = SweepOptionsAlignOption.AlignSweepEntityToPath
            ' Отключаем "banking" (естественный поворот), чтобы избежать неожиданного вращения
            sweepOptions.Bank = False
            Try
                solid.CreateSweptSolid(profile, path, sweepOptions.ToSweepOptions())
            Catch ex As Exception
                ' Если не удалось создать тело (например, самопересечение), возвращаем Null
                solid.Dispose()
                Return Nothing
            End Try
            ' Добавляем тело в пространство модели
            Dim bt As BlockTable = TryCast(trans.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
            Dim ms As BlockTableRecord = TryCast(trans.GetObject(bt(BlockTableRecord.ModelSpace), OpenMode.ForWrite), BlockTableRecord)
            Dim solidId As ObjectId = ms.AppendEntity(solid)
            trans.AddNewlyCreatedDBObject(solid, True)
            trans.Commit()
            result = solid
        End Using
        Return result
    End Function
    'процедура трансформирует полилинию из вида сверху в вид СПЕРЕДИ
    Public Shared Sub TransformPolylineToFrontView(polylineId As ObjectId, db As Database)
        Using trans As Transaction = db.TransactionManager.StartTransaction()
            Dim polyline As Polyline = TryCast(trans.GetObject(polylineId, OpenMode.ForWrite), Polyline)
            If polyline Is Nothing Then Return
            ' 1. Перемещаем в точку (0,0,0) — за базовую точку берём первую вершину
            Dim firstPoint As Point3d = polyline.GetPoint3dAt(0)
            Dim moveVec As Vector3d = Point3d.Origin.GetVectorTo(firstPoint).Negate()
            polyline.TransformBy(Matrix3d.Displacement(moveVec))
            ' 2. Поворачиваем на 90° вокруг оси X (из XY в XZ)
            polyline.TransformBy(Matrix3d.Rotation(Math.PI / 2.0, Vector3d.XAxis, Point3d.Origin))
            trans.Commit()
        End Using
    End Sub
    'перемещение солида в нужную точку и его поворот в плоскости XY
    Public Shared Sub MoveAndRotateSolidByBasePoint(solidId As ObjectId, basePoint As Point3d, targetPoint As Point3d, angleDegrees As Double, db As Database)

        Using trans As Transaction = db.TransactionManager.StartTransaction()
            Dim solid As Solid3d = TryCast(trans.GetObject(solidId, OpenMode.ForWrite), Solid3d)
            If solid Is Nothing Then Return

            ' 1. Перемещение: basePoint → targetPoint
            Dim moveVec As Vector3d = targetPoint.GetVectorTo(basePoint).Negate()
            solid.TransformBy(Matrix3d.Displacement(moveVec))

            ' 2. Поворот в плоскости XY вокруг оси Z, базовая точка — targetPoint
            Dim angleRadians As Double = angleDegrees * Math.PI / 180.0
            solid.TransformBy(Matrix3d.Rotation(angleRadians, Vector3d.ZAxis, targetPoint))

            trans.Commit()
        End Using
    End Sub

    <CommandMethod("CreateProjectMeshFence")>
    Public Sub CreateProjectMeshFence()
        Dim docCol As Autodesk.AutoCAD.ApplicationServices.DocumentCollection = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager
        Dim acDoc As Document = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument
        Dim Db As Database = acDoc.Database
        Dim ed As Editor = docCol.MdiActiveDocument.Editor
        Dim CivilDoc As CivilDocument = Autodesk.Civil.ApplicationServices.CivilApplication.ActiveDocument()
        'забираем элементы (имена панелей) из шаблона
        Dim generalDidectory As String = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
        Dim putchProfileFence As String = generalDidectory & "FileResources\Sample\Блоки\Сетчатое ограждение.dwg"
        Dim idCollsurface As ObjectIdCollection = CivilDoc.GetSurfaceIds()
        Dim arrayEgSurface As New List(Of String)
        Dim arrayProjectSurface As New List(Of String)
        If idCollsurface.Count > 0 Then
            Using acTrans As Transaction = Db.TransactionManager.StartTransaction()
                For i As Integer = 0 To idCollsurface.Count - 1
                    Dim idSurf As ObjectId = idCollsurface.Item(i)
                    If IsNothing(idSurf) = False Then
                        If idSurf.IsNull = False Then
                            Dim userSurf As TinSurface = acTrans.GetObject(idSurf, OpenMode.ForRead)
                            arrayEgSurface.Add(userSurf.Name)
                            arrayProjectSurface.Add(userSurf.Name)
                        End If
                    End If
                Next
            End Using
        End If
        Dim listBlockName As List(Of String) = SelectCadastralObject.GetAllBlockName()
        Dim formFence3D As CadastralTools.FormProjectFence = New CadastralTools.FormProjectFence(listBlockName, arrayEgSurface, arrayProjectSurface)
        formFence3D.ShowDialog()
        If formFence3D.boolShow = False Then Exit Sub
        Dim locker As Autodesk.AutoCAD.ApplicationServices.DocumentLock = Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument.LockDocument
        Using locker
            Using acTrans As Transaction = Db.TransactionManager.StartTransaction()
                Dim acBlkTbl As BlockTable = acTrans.GetObject(Db.BlockTableId, OpenMode.ForRead)
                Dim acBlkTblRec As BlockTableRecord = acTrans.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForWrite)
                'копируем определение блока панели сетки в чертеж, если его нет
                Dim nameBlkProfile As String = formFence3D.namePanel
                If acBlkTbl.Has(nameBlkProfile) = True Then
                    'блок уже есть в чертеже, продолжаем
                Else
                    If System.IO.File.Exists(putchProfileFence) = False Then
                        MsgBox("Не найден файл с блоком панели: " & putchProfileFence)
                        GoTo lineEnd
                    End If
                    Dim dbExternal As Database = New Database(False, True)
                    Try
                        dbExternal.ReadDwgFile(putchProfileFence, IO.FileShare.Read, True, "")
                        Using acTransExt As Transaction = dbExternal.TransactionManager.StartTransaction()
                            Dim acBlkTblExt As BlockTable = acTransExt.GetObject(dbExternal.BlockTableId, OpenMode.ForRead)
                            If acBlkTblExt.Has(nameBlkProfile) = False Then
                                MsgBox("В файле " & putchProfileFence & " не найден блок " & nameBlkProfile)
                                acTransExt.Commit()
                                GoTo lineEnd
                            End If
                            Dim collectionId As ObjectIdCollection = New ObjectIdCollection()
                            collectionId.Add(acBlkTblExt(nameBlkProfile))
                            Dim idMap As IdMapping = New IdMapping()
                            acBlkTbl.UpgradeOpen()
                            Db.WblockCloneObjects(collectionId, acBlkTbl.Id, idMap, DuplicateRecordCloning.Replace, False)
                            acTransExt.Commit()
                        End Using
                    Catch ex As System.Exception
                        MsgBox("Ошибка копирования блока: " & ex.Message)
                        Exit Sub
                    Finally
                        dbExternal.Dispose()
                    End Try
                End If
                ' --- 1. Вставка блока траектории профиля ---
                Dim acBlockRef As BlockReference = New BlockReference(Point3d.Origin, acBlkTbl(nameBlkProfile))
                acBlockRef.SetDatabaseDefaults()
                acBlkTblRec.AppendEntity(acBlockRef)
                acTrans.AddNewlyCreatedDBObject(acBlockRef, True)
                'ищем в блоке полилинию максимальной длины
                Dim plMax As Polyline = Nothing
                Dim maxLength As Double = 0.0
                Dim dScale As Double = acBlockRef.ScaleFactors.X
                Dim acBlkTblRecRef As BlockTableRecord = acTrans.GetObject(acBlockRef.BlockTableRecord, OpenMode.ForRead)
                For Each idEnt As ObjectId In acBlkTblRecRef
                    Dim pl As Polyline = TryCast(acTrans.GetObject(idEnt, OpenMode.ForRead), Polyline)
                    If pl IsNot Nothing Then
                        If pl.Length * dScale > maxLength Then
                            maxLength = pl.Length * dScale
                            plMax = pl
                        End If
                    End If
                Next
                If plMax Is Nothing Then
                    MsgBox("В блоке не найдено полилиний. Макро прервано.")
                    Exit Sub
                End If
                'клонируем полилинию максимальной длины и переводим в МСК блока
                Dim acPoly As Polyline = DirectCast(plMax.Clone(), Polyline)
                acPoly.TransformBy(acBlockRef.BlockTransform)
                ' --- 2. Работаем с КОПИЕЙ полилинии ---
                Dim profilePoly As Polyline = DirectCast(acPoly.Clone(), Polyline)
                acBlkTblRec.AppendEntity(profilePoly)
                acTrans.AddNewlyCreatedDBObject(profilePoly, True)
                ' Трансформируем копию: перемещаем в (0,0,0) и поворачиваем в плоскость XZ
                TransformPolylineToFrontView(profilePoly.ObjectId, Db)
                ' --- 3. Создаём окружность профиля в начале копии ---
                Dim startPt As Point3d = profilePoly.GetPoint3dAt(0)
                Dim centerPoint As New Point3d(startPt.X, startPt.Y, startPt.Z)
                Dim radius As Double = formFence3D.diameterPr / 2
                Dim acCircle As New Circle(centerPoint, Vector3d.ZAxis, radius)
                acBlkTblRec.AppendEntity(acCircle)
                acTrans.AddNewlyCreatedDBObject(acCircle, True)
                ' --- 4. Создаём тело сдвигом вдоль копии ---
                Dim userSolid As Solid3d = CreateSweptSolid(acCircle.ObjectId, profilePoly.ObjectId, Db)
                If userSolid Is Nothing Then
                    MsgBox("Не удалось создать тело. Проверьте профиль и траекторию.")
                    Exit Sub
                End If
                ' --- 4. Копируем PS ---
                Dim idPSPanel As ObjectId = Nothing
                Dim boolInsertTablePSPanel As Boolean = AcadFunction.FuncCopyTablePSDestDraw(putchProfileFence, "FENCE_PANEL")
                If boolInsertTablePSPanel = True Then
                    idPSPanel = FuncPropertySet.FuncReturnIDDictSetProperties("FENCE_PANEL")
                End If
                Dim idPSFound As ObjectId = Nothing
                Dim boolInsertTablePSFound As Boolean = AcadFunction.FuncCopyTablePSDestDraw(putchProfileFence, "FENCE_PILLAR_FOUNDATION")
                If boolInsertTablePSFound = True Then
                    idPSFound = FuncPropertySet.FuncReturnIDDictSetProperties("FENCE_PILLAR_FOUNDATION")
                End If
                Dim idPSPillar As ObjectId = Nothing
                Dim boolInsertTablePSPillar As Boolean = AcadFunction.FuncCopyTablePSDestDraw(putchProfileFence, "FENCE_PILLAR")
                If boolInsertTablePSPillar = True Then
                    idPSPillar = FuncPropertySet.FuncReturnIDDictSetProperties("FENCE_PILLAR")
                End If

                Dim styleCadastralObject As StyleCadastralObject = New StyleCadastralObject
                Dim createLayerFound = styleCadastralObject.createLayer("Сетчатое ограждение 3D-Фундаменты")
                Dim createLayerPd = styleCadastralObject.createLayer("Сетчатое ограждение 3D-Подготовка фундаментов")
                Dim createLayerPr = styleCadastralObject.createLayer("Сетчатое ограждение 3D-Сетка")
                Dim createLayerPillar = styleCadastralObject.createLayer("Сетчатое ограждение 3D-Стойки")
                '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
                ' --- 5. Выбор направления построения ограждения ---
                Dim acSSPr0 As PromptEntityResult = ed.GetEntity(vbLf & "Выберите полилинию - ограждение: ")
                If acSSPr0.Status <> PromptStatus.OK Then Exit Sub
                Dim entPolyTr As Entity = acTrans.GetObject(acSSPr0.ObjectId, OpenMode.ForRead)
                If Not (TypeOf entPolyTr Is Polyline) Then
                    MsgBox("Выбранный примитив не является Полилинией. Макро прервано.")
                    Exit Sub
                End If
                Dim traectoryPoly As Polyline = DirectCast(entPolyTr, Polyline)
                Dim acadNetTopologySuite As FuncNetTopologySuite = New FuncNetTopologySuite()
                Dim theDefaultFactory = NetTopologySuite.Geometries.GeometryFactory.Default
                Dim userLineString As LineString = acadNetTopologySuite.CreateLineString(traectoryPoly)
                'фильтруем блоки
                Dim listBlockReference As Dictionary(Of String, NetTopologySuite.Geometries.Point) = SelectCadastralObject.getPointByListBlockReference(Db, "A-Стойка металлическая сетчатого ограждения")
                Dim listPoint As List(Of Point) = listBlockReference.Values.ToList
                listPoint = CadastralTools.FuncNetTopologySuite.OrderPointsAlongLine(userLineString, listPoint)
                Dim SurfProject As TinSurface = Nothing
                Dim SurfEg As TinSurface = Nothing
                Dim SurfCool As ObjectIdCollection = CivilDoc.GetSurfaceIds
                If SurfCool.Count > 0 Then
                    For Each idSurf As ObjectId In SurfCool
                        Dim Surf As Autodesk.Civil.DatabaseServices.TinSurface = idSurf.GetObject(OpenMode.ForRead)
                        If Surf.Name Like formFence3D.nameProjectSurface Then
                            SurfProject = Surf
                        ElseIf Surf.Name Like formFence3D.nameEgSurface Then
                            SurfEg = Surf
                        End If
                    Next
                End If
                'Dim currentDist As Double = 0.0
                '=========================================================================================================
                'фундаменты
                Dim radiusF As Double = formFence3D.diametrFund / 2 'радиус фундамента стойки
                Dim lenghtF As Double = formFence3D.heightFund 'глубина заложения фундаменты
                Dim podgotovkaL As Double = formFence3D.heightPg 'высота подготовки
                Dim ltr As Double = formFence3D.diameterPillar 'длина стороны стойки
                Dim wtr As Double = formFence3D.widthPillar 'ширина стороны стойки
                Dim th As Double = formFence3D.tichnessPillar  'толщина стенки
                Dim hPipe As Double = formFence3D.heightPillar + formFence3D.heightFund 'полная высота стойки
                Dim createAcadObject As CreateDWGObject = New CreateDWGObject(Db)
                ' Базовая точка тела — начало выдавливания (центр профиля)
                Dim basePoint As Point3d = New Point3d(centerPoint.X, centerPoint.Y, centerPoint.Z - formFence3D.heightPillar)
                If listPoint.Count > 1 Then
                    For i As Integer = 0 To listPoint.Count - 2
                        Dim firstPoint As Point = listPoint.Item(i)
                        Dim dictProperties1 As Dictionary(Of String, String) = firstPoint.UserData
                        If IsNothing(dictProperties1) = False Then
                            If dictProperties1.ContainsKey("IdObject") = True Then
                                Dim hgBlk As String = dictProperties1.Item("IdObject")
                                Dim idBlk As ObjectId = AcadFunction.FuncReturnObjectID(hgBlk)
                                Dim blk As BlockReference = acTrans.GetObject(idBlk, OpenMode.ForWrite)
                                Dim numberPoint As String = AttributeCadastralBlock.readTextStringByAttribute(Db, blk, "NUMBER")
                                Dim idRNG As String = ""
                                If dictProperties1.ContainsKey("IDRNG") = True Then
                                    idRNG = dictProperties1.Item("IDRNG")
                                End If
                                Dim elevPoint1 As Double = -1
                                Try
                                    elevPoint1 = SurfProject.FindElevationAtXY(firstPoint.X, firstPoint.Y)
                                Catch ex As Autodesk.Civil.CivilException
                                End Try
                                If elevPoint1 = -1 Then
                                    Try
                                        elevPoint1 = SurfEg.FindElevationAtXY(firstPoint.X, firstPoint.Y)
                                    Catch ex As Autodesk.Civil.CivilException
                                    End Try
                                End If
                                If elevPoint1 = -1 Then
                                    Continue For
                                End If
                                'вторая точка
                                Dim secondPoint As Point = listPoint.Item(i + 1)
                                Dim dictProperties2 As Dictionary(Of String, String) = secondPoint.UserData
                                If IsNothing(dictProperties2) = False Then
                                    If dictProperties2.ContainsKey("IdObject") = True Then
                                        Dim hgBlk2 As String = dictProperties2.Item("IdObject")
                                        Dim idBlk2 As ObjectId = AcadFunction.FuncReturnObjectID(hgBlk2)
                                        Dim blk2 As BlockReference = acTrans.GetObject(idBlk2, OpenMode.ForWrite)
                                        Dim numberPoint2 As String = AttributeCadastralBlock.readTextStringByAttribute(Db, blk2, "NUMBER")
                                        Dim idRNG2 As String = ""
                                        If dictProperties2.ContainsKey("IDRNG") = True Then
                                            idRNG2 = dictProperties2.Item("IDRNG")
                                        End If
                                        Dim elevPoint2 As Double = -1
                                        Try
                                            elevPoint2 = SurfProject.FindElevationAtXY(secondPoint.X, secondPoint.Y)
                                        Catch ex As Autodesk.Civil.CivilException
                                        End Try
                                        If elevPoint2 = -1 Then
                                            Try
                                                elevPoint2 = SurfEg.FindElevationAtXY(secondPoint.X, secondPoint.Y)
                                            Catch ex As Autodesk.Civil.CivilException
                                            End Try
                                        End If
                                        If elevPoint2 = -1 Then
                                            Continue For
                                        End If

                                        Dim tempPoly As Polyline = New Polyline()
                                        tempPoly.AddVertexAt(0, New Point2d(firstPoint.X, firstPoint.Y), 0, 0, 0)
                                        tempPoly.AddVertexAt(1, New Point2d(secondPoint.X, secondPoint.Y), 0, 0, 0)
                                        tempPoly.SetDatabaseDefaults()
                                        acBlkTblRec.AppendEntity(tempPoly)
                                        acTrans.AddNewlyCreatedDBObject(tempPoly, True)
                                        'строим фундамент
                                        Dim solidFoundation As Solid3d = AcadFunction.CreateCylindr3dTop(lenghtF, radiusF, radiusF, New Point3d(firstPoint.X, firstPoint.Y, elevPoint1), True)
                                        If createLayerFound.IsNull = False Then
                                            solidFoundation.LayerId = createLayerFound
                                        End If
                                        Dim ArrayOBJ1 As String(,) = Nothing
                                        ReDim Preserve ArrayOBJ1(2, 5)
                                        ArrayOBJ1(0, 0) = "FENCE_PILLAR_FOUNDATION"
                                        ArrayOBJ1(1, 0) = "NumberPillar"
                                        ArrayOBJ1(2, 0) = numberPoint

                                        ArrayOBJ1(0, 1) = "FENCE_PILLAR_FOUNDATION"
                                        ArrayOBJ1(1, 1) = "Height"
                                        ArrayOBJ1(2, 1) = lenghtF

                                        ArrayOBJ1(0, 2) = "FENCE_PILLAR_FOUNDATION"
                                        ArrayOBJ1(1, 2) = "Size"
                                        ArrayOBJ1(2, 2) = formFence3D.diametrFund

                                        ArrayOBJ1(0, 3) = "FENCE_PILLAR_FOUNDATION"
                                        ArrayOBJ1(1, 3) = "Material"
                                        ArrayOBJ1(2, 3) = formFence3D.materialFund

                                        ArrayOBJ1(0, 4) = "FENCE_PILLAR_FOUNDATION"
                                        ArrayOBJ1(1, 4) = "IDRNG"
                                        ArrayOBJ1(2, 4) = idRNG

                                        ArrayOBJ1(0, 5) = "FENCE_PILLAR_FOUNDATION"
                                        ArrayOBJ1(1, 5) = "LOCALID"
                                        ArrayOBJ1(2, 5) = Guid.NewGuid.ToString
                                        If IsNothing(idPSFound) = False Then
                                            If idPSFound.IsNull = False Then
                                                Dim boolCreateTbl As Boolean = FuncPropertySet.FuncAddDataSetProperties(solidFoundation, idPSFound)
                                                Dim boolWriteDAta As Boolean = FuncPropertySet.FuncWriteAllDataSetProperties(solidFoundation, ArrayOBJ1)
                                            End If
                                        End If
                                        'подготовка
                                        Dim solidPreparation As Solid3d = AcadFunction.CreateCylindr3dTop(podgotovkaL, radiusF, radiusF, New Point3d(firstPoint.X, firstPoint.Y, elevPoint1 - lenghtF), True)
                                        If createLayerPd.IsNull = False Then
                                            solidPreparation.LayerId = createLayerPd
                                        End If
                                        Erase ArrayOBJ1
                                        ReDim Preserve ArrayOBJ1(2, 5)
                                        ArrayOBJ1(0, 0) = "FENCE_PILLAR_ FOUNDATION"
                                        ArrayOBJ1(1, 0) = "NumberPillar"
                                        ArrayOBJ1(2, 0) = numberPoint2

                                        ArrayOBJ1(0, 1) = "FENCE_PILLAR_ FOUNDATION"
                                        ArrayOBJ1(1, 1) = "Height"
                                        ArrayOBJ1(2, 1) = podgotovkaL

                                        ArrayOBJ1(0, 2) = "FENCE_PILLAR_ FOUNDATION"
                                        ArrayOBJ1(1, 2) = "Size"
                                        ArrayOBJ1(2, 2) = formFence3D.diametrFund

                                        ArrayOBJ1(0, 3) = "FENCE_PILLAR_ FOUNDATION"
                                        ArrayOBJ1(1, 3) = "Material"
                                        ArrayOBJ1(2, 3) = formFence3D.materialPg

                                        ArrayOBJ1(0, 4) = "FENCE_PILLAR_ FOUNDATION"
                                        ArrayOBJ1(1, 4) = "IDRNG"
                                        ArrayOBJ1(2, 4) = idRNG2

                                        ArrayOBJ1(0, 5) = "FENCE_PILLAR_ FOUNDATION"
                                        ArrayOBJ1(1, 5) = "LOCALID"
                                        ArrayOBJ1(2, 5) = Guid.NewGuid.ToString

                                        If IsNothing(idPSFound) = False Then
                                            If idPSFound.IsNull = False Then
                                                Dim boolCreateTbl As Boolean = FuncPropertySet.FuncAddDataSetProperties(solidPreparation, idPSFound)
                                                Dim boolWriteDAta As Boolean = FuncPropertySet.FuncWriteAllDataSetProperties(solidPreparation, ArrayOBJ1)
                                            End If
                                        End If
                                        'стойка опоры
                                        Dim solidPillar As Solid3d = AcadFunction.CreateBoxed3d(hPipe, ltr, wtr, th, New Point3d(firstPoint.X, firstPoint.Y, elevPoint1 - lenghtF), False)
                                        If createLayerPillar.IsNull = False Then
                                            solidPillar.LayerId = createLayerPillar
                                        End If
                                        Erase ArrayOBJ1
                                        ReDim Preserve ArrayOBJ1(2, 6)
                                        ArrayOBJ1(0, 0) = "FENCE_PILLAR"
                                        ArrayOBJ1(1, 0) = "NumberPillar"
                                        ArrayOBJ1(2, 0) = numberPoint

                                        ArrayOBJ1(0, 1) = "FENCE_PILLAR"
                                        ArrayOBJ1(1, 1) = "Height"
                                        ArrayOBJ1(2, 1) = formFence3D.heightPillar

                                        ArrayOBJ1(0, 2) = "FENCE_PILLAR"
                                        ArrayOBJ1(1, 2) = "Size"
                                        If wtr = 0 Then
                                            ArrayOBJ1(2, 2) = formFence3D.diameterPillar
                                        Else
                                            ArrayOBJ1(2, 2) = formFence3D.diameterPillar & "x" & formFence3D.widthPillar
                                        End If

                                        ArrayOBJ1(0, 3) = "FENCE_PILLAR"
                                        ArrayOBJ1(1, 3) = "Material"
                                        ArrayOBJ1(2, 3) = formFence3D.materialPg

                                        ArrayOBJ1(0, 4) = "FENCE_PILLAR"
                                        ArrayOBJ1(1, 4) = "Material"
                                        ArrayOBJ1(2, 4) = formFence3D.tichnessPillar

                                        ArrayOBJ1(0, 5) = "FENCE_PILLAR"
                                        ArrayOBJ1(1, 5) = "IDRNG"
                                        ArrayOBJ1(2, 5) = idRNG

                                        ArrayOBJ1(0, 6) = "FENCE_PILLAR"
                                        ArrayOBJ1(1, 6) = "LOCALID"
                                        ArrayOBJ1(2, 6) = Guid.NewGuid.ToString
                                        If IsNothing(idPSPillar) = False Then
                                            If idPSPillar.IsNull = False Then
                                                Dim boolCreateTbl As Boolean = FuncPropertySet.FuncAddDataSetProperties(solidPillar, idPSPillar)
                                                Dim boolWriteDAta As Boolean = FuncPropertySet.FuncWriteAllDataSetProperties(solidPillar, ArrayOBJ1)
                                            End If
                                        End If

                                        Dim dist As Double = CadastralTools.MathFunction.GetDistanceRoundedToMillimeter(firstPoint, secondPoint)
                                        Dim startElevation As Double = elevPoint1 + formFence3D.heightPillar
                                        If elevPoint2 < elevPoint1 Then
                                            startElevation = elevPoint2 + formFence3D.heightPillar
                                        End If
                                        'единое тело из всех клонов
                                        Dim unitedSolid As Solid3d = Nothing
                                        'вычисляем начало раскладки
                                        Dim startR As Double = dist - formFence3D.widthPanel
                                        If startR > 0 Then
                                            startR = startR / 2
                                        Else
                                            startR = 0
                                        End If
                                        For j As Double = startR To dist Step formFence3D.sizeBox
                                            Try
                                                ' Точка на траектории
                                                Dim point As Point = CadastralTools.MathFunction.GetPointAtDistance(firstPoint, secondPoint, j)
                                                If IsNothing(point) = False Then
                                                    Dim pointOnCurve As Point3d = New Point3d(point.X, point.Y, startElevation - formFence3D.heightPillar)
                                                    ' Клон тела
                                                    Dim cloneSolid As Solid3d = DirectCast(userSolid.Clone(), Solid3d)
                                                    acBlkTblRec.AppendEntity(cloneSolid)
                                                    acTrans.AddNewlyCreatedDBObject(cloneSolid, True)

                                                    ' Перемещение: basePoint → pointOnCurve
                                                    Dim moveVec As Vector3d = pointOnCurve.GetVectorTo(basePoint).Negate()
                                                    cloneSolid.TransformBy(Matrix3d.Displacement(moveVec))

                                                    ' Разворот СТРОГО ПЕРПЕНДИКУЛЯРНО направлению траектории
                                                    Dim dir As Vector3d = traectoryPoly.GetFirstDerivative(pointOnCurve).GetNormal()
                                                    Dim angleAlong As Double = Math.Atan2(dir.Y, dir.X)
                                                    Dim anglePerp As Double = angleAlong + Math.PI / 2.0
                                                    cloneSolid.TransformBy(Matrix3d.Rotation(anglePerp, Vector3d.ZAxis, pointOnCurve))

                                                    'объединяем клоны в единое тело
                                                    '(второй операнд BooleanOperation поглощается)
                                                    If unitedSolid Is Nothing Then
                                                        unitedSolid = cloneSolid
                                                    Else
                                                        unitedSolid.BooleanOperation(Autodesk.AutoCAD.DatabaseServices.BooleanOperationType.BoolUnite, cloneSolid)
                                                    End If
                                                End If
                                            Catch ex As Autodesk.AutoCAD.Runtime.Exception
                                                MsgBox("Ошибка при создании тела на расстоянии")
                                            End Try
                                        Next j
                                        'рисуем горизонтальные направляющие
                                        For j As Integer = 0 To acPoly.NumberOfVertices - 1
                                            ' Сначала проверяем тип сегмента, чтобы не вызывать неподходящий метод
                                            Dim dy As Double = 0
                                            Dim dx As Double = 0
                                            Dim segType As SegmentType = acPoly.GetSegmentType(j)
                                            If segType = SegmentType.Line Then
                                                Dim segLine As LineSegment2d = acPoly.GetLineSegment2dAt(j)
                                                If segLine.Length < 0.02 Then
                                                    Continue For
                                                Else
                                                    dy = acPoly.StartPoint.Y - segLine.EndPoint.Y
                                                End If
                                            ElseIf segType = SegmentType.Arc Then
                                                Dim segArc As CircularArc2d = acPoly.GetArcSegment2dAt(j)
                                                If Math.Abs(acPoly.StartPoint.X - segArc.Center.X) > 0.01 Then
                                                    dx = acPoly.StartPoint.X - segArc.Center.X
                                                    dy = acPoly.StartPoint.Y - segArc.Center.Y
                                                Else
                                                    Continue For
                                                End If
                                            End If
                                            Dim newElew As Double = startElevation - dy
                                            Dim listPoly As List(Of Polyline) = createAcadObject.CreateOffsetPolylinesWithElevation(tempPoly, dx, newElew)
                                            If listPoly.Count > 0 Then
                                                For k As Integer = 0 To listPoly.Count - 1
                                                    Dim trPoint As Polyline = listPoly.Item(k)
                                                    Dim newSol As Solid3d = createAcadObject.CreateSweptSolidAlongPolyline(trPoint, radius)
                                                    If IsNothing(newSol) = False Then
                                                        acBlkTblRec.AppendEntity(newSol)
                                                        acTrans.AddNewlyCreatedDBObject(newSol, True)
                                                        If unitedSolid Is Nothing Then
                                                            unitedSolid = newSol
                                                        Else
                                                            unitedSolid.BooleanOperation(Autodesk.AutoCAD.DatabaseServices.BooleanOperationType.BoolUnite, newSol)
                                                        End If
                                                    End If
                                                Next k
                                            End If
                                        Next j
                                        If IsNothing(unitedSolid) = False Then
                                            If createLayerPr.IsNull = False Then
                                                unitedSolid.LayerId = createLayerPr
                                            End If
                                            Erase ArrayOBJ1
                                            ReDim Preserve ArrayOBJ1(2, 8)
                                            ArrayOBJ1(0, 0) = "FENCE_PANEL"
                                            ArrayOBJ1(1, 0) = "NumberPillar1"
                                            ArrayOBJ1(2, 0) = numberPoint

                                            ArrayOBJ1(0, 1) = "FENCE_PANEL"
                                            ArrayOBJ1(1, 1) = "NumberPillar2"
                                            ArrayOBJ1(2, 1) = numberPoint2

                                            ArrayOBJ1(0, 2) = "FENCE_PANEL"
                                            ArrayOBJ1(1, 2) = "OffsetUpPillar"
                                            ArrayOBJ1(2, 2) = podgotovkaL

                                            ArrayOBJ1(0, 3) = "FENCE_PANEL"
                                            ArrayOBJ1(1, 3) = "Height"
                                            ArrayOBJ1(2, 3) = formFence3D.diametrFund

                                            ArrayOBJ1(0, 4) = "FENCE_PANEL"
                                            ArrayOBJ1(1, 4) = "Width"
                                            ArrayOBJ1(2, 4) = formFence3D.diametrFund

                                            ArrayOBJ1(0, 5) = "FENCE_PANEL"
                                            ArrayOBJ1(1, 5) = "Size"
                                            ArrayOBJ1(2, 5) = formFence3D.diametrFund

                                            ArrayOBJ1(0, 6) = "FENCE_PANEL"
                                            ArrayOBJ1(1, 6) = "Material"
                                            ArrayOBJ1(2, 6) = formFence3D.materialPg

                                            ArrayOBJ1(0, 7) = "FENCE_PANEL"
                                            ArrayOBJ1(1, 7) = "IDRNG"
                                            ArrayOBJ1(2, 7) = idRNG2

                                            ArrayOBJ1(0, 8) = "FENCE_PANEL"
                                            ArrayOBJ1(1, 8) = "LOCALID"
                                            ArrayOBJ1(2, 8) = Guid.NewGuid.ToString

                                            If IsNothing(idPSPanel) = False Then
                                                If idPSPanel.IsNull = False Then
                                                    Dim boolCreateTbl As Boolean = FuncPropertySet.FuncAddDataSetProperties(unitedSolid, idPSPanel)
                                                    Dim boolWriteDAta As Boolean = FuncPropertySet.FuncWriteAllDataSetProperties(unitedSolid, ArrayOBJ1)
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    Next i
                End If
                ' --- 7. Удаление вспомогательных объектов ---
                ' Копия полилинии
                If profilePoly IsNot Nothing AndAlso Not profilePoly.IsErased Then
                    profilePoly.Erase()
                End If

                ' Окружность профиля
                If acCircle IsNot Nothing AndAlso Not acCircle.IsErased Then
                    acCircle.Erase()
                End If

                ' Исходное тело (шаблон для клонирования)
                If userSolid IsNot Nothing AndAlso Not userSolid.IsErased Then
                    userSolid.Erase()
                End If

                acTrans.Commit()
lineEnd:
            End Using
        End Using
    End Sub

End Class
