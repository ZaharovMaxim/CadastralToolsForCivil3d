Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports Autodesk.Civil.ApplicationServices
Imports Autodesk.Civil.DatabaseServices
Imports CadastralTools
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
    ''' <returns>Созданный объект Solid3d или Nothing, если профиль, траектория или операция сдвига некорректны.</returns>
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
            SetFenceXData(trans, solid, "3D-тело сетчатого ограждения (сдвиг)", "", New Dictionary(Of String, String))
            trans.Commit()
            result = solid
        End Using
        Return result
    End Function
    'процедура трансформирует полилинию из вида сверху в вид СПЕРЕДИ
    ''' <summary>Переносит вершину полилинии к началу координат и поворачивает её из плана в вертикальную плоскость XZ; изменения сохраняются транзакцией чертежа.</summary>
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
    ''' <summary>Перемещает 3D-тело заданной базовой точкой в целевую точку, затем поворачивает вокруг вертикальной оси; результат изменяет выбранный объект чертежа.</summary>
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
    '\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
    'автоматическое построение сетчатого ограждения по полилинии
    ''' <summary>Команда построения сетчатого ограждения по выбранной полилинии: показывает параметры, рассчитывает отметки и размеры пролётов, создаёт стойки, фундаменты, подготовку, панели, заглушки и крепёж, записывая PropertySet и XRecord.</summary>
    <CommandMethod("CreateProjectMeshFence")>
    Public Sub CreateProjectMeshFence()
        Dim doc = Application.DocumentManager.MdiActiveDocument
        Dim db = doc.Database
        Dim ed = doc.Editor
        Try
            Dim root = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
            Dim surfaceIds As New Dictionary(Of String, ObjectId)(StringComparer.OrdinalIgnoreCase)
            Using tr = db.TransactionManager.StartTransaction()
                For Each id As ObjectId In CivilApplication.ActiveDocument.GetSurfaceIds()
                    Dim surface = TryCast(tr.GetObject(id, OpenMode.ForRead), TinSurface)
                    If surface IsNot Nothing Then surfaceIds(surface.Name) = id
                Next
            End Using
            If surfaceIds.Count = 0 Then Throw New InvalidOperationException("В чертеже нет поверхностей TIN.")
            Dim options As New PromptEntityOptions(vbLf & "Выберите полилинию ограждения: ")
            options.SetRejectMessage(vbLf & "Требуется полилиния.")
            options.AddAllowedClass(GetType(Polyline), True)
            Dim selected = ed.GetEntity(options)
            If selected.Status <> PromptStatus.OK Then Return
            Using settings As New CadastralTools.FormProjectFence(root, surfaceIds.Keys.ToList(), surfaceIds.Keys.ToList())
                Application.ShowModalDialog(settings)
                If Not settings.boolShow Then Return
                BuildMeshFence(db, ed, selected.ObjectId, surfaceIds, settings)
            End Using
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Ошибка построения ограждения: " & ex.Message)
        End Try
    End Sub
    'вставка стоек сетчатого ограждения вручную в выбранной точке
    ''' <summary>Команда установки одиночной стойки ограждения по выбранному блоку: получает отметку поверхности, использует параметры фундамента и стойки из формы и создаёт связанные 3D-тела и фурнитуру.</summary>
    <CommandMethod("CreateFencePostManual")>
    Public Sub CreateFencePostManual()
        Dim doc = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim db = doc.Database
        Dim ed = doc.Editor
        Try
            Dim root = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
            Dim surfaceIds = ReadFenceSurfaceIds(db)
            If surfaceIds.Count = 0 Then Throw New InvalidOperationException("В чертеже нет поверхностей TIN.")
            Using settings As New CadastralTools.FormProjectFence(root, surfaceIds.Keys.ToList(), surfaceIds.Keys.ToList())
                Application.ShowModalDialog(settings)
                If Not settings.boolShow Then Return
                Dim options As New PromptEntityOptions(vbLf & "Выберите блок в точке установки стойки: ")
                options.SetRejectMessage(vbLf & "Требуется блок.")
                options.AddAllowedClass(GetType(BlockReference), True)
                Dim selected = ed.GetEntity(options)
                If selected.Status <> PromptStatus.OK Then Return
                ValidateFenceTemplate(settings)

                Using tr = db.TransactionManager.StartTransaction(),
                      progress As New ProgressImportForm(1, "Сетчатое ограждение — ручная стойка")
                    progress.lbl.Text = "Построение фундамента и стойки…"
                    progress.Show()
                    progress.Refresh()
                    Dim reference = TryCast(tr.GetObject(selected.ObjectId, OpenMode.ForRead), BlockReference)
                    If reference Is Nothing Then Throw New InvalidOperationException("Выбранный объект не является блоком.")
                    Dim post = ReadSelectedFencePost(tr, db, reference, surfaceIds, settings)
                    post.Top = post.Ground + settings.heightPost
                    post.LowPanel = post.Ground
                    If settings.heightPost <= 0 Then Throw New InvalidOperationException("Высота стойки должна быть больше нуля.")

                    Dim templateDWG = IO.Path.ChangeExtension(settings.putchTemplateXML, ".dwg")
                    Dim cap = ReadFenceFitting(tr, db, settings.putchTemplateXML, templateDWG, settings.nameZg, StructureElement.typeGeometryObject.model)
                    Dim table = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
                    Dim model = DirectCast(tr.GetObject(table(BlockTableRecord.ModelSpace), OpenMode.ForWrite), BlockTableRecord)
                    Dim layers = DirectCast(tr.GetObject(db.LayerTableId, OpenMode.ForRead), LayerTable)
                    Dim postLayer = FenceLayer(tr, layers, "Сетчатое ограждение 3D-Стойки")
                    Dim foundationLayer = FenceLayer(tr, layers, "Сетчатое ограждение 3D-Фундаменты")
                    Dim bedLayer = FenceLayer(tr, layers, "Сетчатое ограждение 3D-Подготовка фундаментов")
                    Dim pillarPS = FuncPropertySet.FuncCreateTablePSByXML(settings.putchTemplateXML, "FENCE_PILLAR")
                    Dim foundationPS = FuncPropertySet.FuncCreateTablePSByXML(settings.putchTemplateXML, "FENCE_PILLAR_FOUNDATION")
                    BuildFencePost(tr, model, post, settings, post.Angle, postLayer, foundationLayer, bedLayer,
                                   cap, Nothing, post.Angle, pillarPS, foundationPS)
                    tr.Commit()
                    progress.StepProgress(1, 1)
                    ed.WriteMessage(vbLf & "Стойка построена. Высота над поверхностью: " & settings.heightPost.ToString("0.##") & " м.")
                End Using
            End Using
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Ошибка ручной вставки стойки: " & ex.Message)
        End Try
    End Sub
    'вставка секции сетчатого ограждения вручную между двумя выбранными стойками
    ''' <summary>Команда создания секции сетчатого ограждения между двумя выбранными стойками: рассчитывает направление и ширину пролёта, строит панель и присваивает ей данные семантики.</summary>
    <CommandMethod("CreateMeshFenceSection")>
    Public Sub CreateMeshFenceSection()
        Dim doc = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim db = doc.Database
        Dim ed = doc.Editor
        Try
            Dim root = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
            Dim surfaceIds = ReadFenceSurfaceIds(db)
            If surfaceIds.Count = 0 Then Throw New InvalidOperationException("В чертеже нет поверхностей TIN.")
            Using settings As New CadastralTools.FormProjectFence(root, surfaceIds.Keys.ToList(), surfaceIds.Keys.ToList())
                Application.ShowModalDialog(settings)
                If Not settings.boolShow Then Return
                Dim firstOptions As New PromptEntityOptions(vbLf & "Выберите первый блок стойки: ")
                firstOptions.SetRejectMessage(vbLf & "Требуется блок стойки.")
                firstOptions.AddAllowedClass(GetType(BlockReference), True)
                Dim firstSelection = ed.GetEntity(firstOptions)
                If firstSelection.Status <> PromptStatus.OK Then Return
                Dim secondOptions As New PromptEntityOptions(vbLf & "Выберите второй блок стойки: ")
                secondOptions.SetRejectMessage(vbLf & "Требуется блок стойки.")
                secondOptions.AddAllowedClass(GetType(BlockReference), True)
                Dim secondSelection = ed.GetEntity(secondOptions)
                If secondSelection.Status <> PromptStatus.OK Then Return
                If firstSelection.ObjectId = secondSelection.ObjectId Then Throw New InvalidOperationException("Нужно выбрать два разных блока стоек.")
                ValidateFenceTemplate(settings)

                Using tr = db.TransactionManager.StartTransaction(),
                      progress As New ProgressImportForm(1, "Сетчатое ограждение — секция")
                    progress.lbl.Text = "Расчёт просвета и построение секции…"
                    progress.Show()
                    progress.Refresh()
                    Dim a = ReadSelectedFencePost(tr, db, DirectCast(tr.GetObject(firstSelection.ObjectId, OpenMode.ForRead), BlockReference), surfaceIds, settings)
                    Dim b = ReadSelectedFencePost(tr, db, DirectCast(tr.GetObject(secondSelection.ObjectId, OpenMode.ForRead), BlockReference), surfaceIds, settings)
                    If settings.diameterPillar <= 0 OrElse settings.widthPillar < 0 OrElse settings.tichnessPillar <= 0 OrElse
                        (settings.widthPillar > 0 AndAlso settings.widthPillar <= 2 * settings.tichnessPillar) OrElse
                        settings.panelEdgeClearance < 0 Then
                        Throw New InvalidOperationException("Проверьте размеры стоек, толщину стенки и отступ панели.")
                    End If
                    Dim distance = a.Axis.DistanceTo(b.Axis)
                    If distance <= 0.000001 Then Throw New InvalidOperationException("Точки вставки выбранных стоек совпадают.")
                    Dim runAngle = Math.Atan2(b.Axis.Y - a.Axis.Y, b.Axis.X - a.Axis.X)
                    Dim opening = distance - DistanceToPostFace(settings, runAngle - a.Angle) -
                                  DistanceToPostFace(settings, runAngle - b.Angle)
                    Const standardWidth As Double = 2.4
                    Dim width = Math.Min(standardWidth, opening - 2 * settings.panelEdgeClearance)
                    If width <= settings.diameterPr Then
                        Throw New InvalidOperationException("Между стойками недостаточно места для панели с заданными отступами.")
                    End If
                    If settings.diameterPr <= 0 OrElse settings.sizeBox <= 0 Then
                        Throw New InvalidOperationException("Шаг ячейки и диаметр прутка должны быть больше нуля.")
                    End If

                    Dim templateDWG = IO.Path.ChangeExtension(settings.putchTemplateXML, ".dwg")
                    Dim profileData = ReadFenceBlockRow(settings.putchTemplateXML, settings.namePanel, StructureElement.typeGeometryObject.block)
                    Dim profileName = CadastralTools.MathFunction.findValueToArray2d(profileData, "Name")
                    Dim profileId = FenceBlock(tr, db, profileName, templateDWG)
                    Dim profile = LongestFenceProfile(tr, DirectCast(tr.GetObject(profileId, OpenMode.ForRead), BlockTableRecord))
                    If profile Is Nothing Then Throw New InvalidOperationException("В блоке профиля нет открытой полилинии.")
                    Dim height = profile.Length
                    Dim bottom = Math.Max(a.Ground, b.Ground)
                    Dim panelPS = FuncPropertySet.FuncCreateTablePSByXML(settings.putchTemplateXML, "FENCE_PANEL")
                    Dim table = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
                    Dim model = DirectCast(tr.GetObject(table(BlockTableRecord.ModelSpace), OpenMode.ForWrite), BlockTableRecord)
                    Dim layers = DirectCast(tr.GetObject(db.LayerTableId, OpenMode.ForRead), LayerTable)
                    Dim panelLayer = FenceLayer(tr, layers, "Сетчатое ограждение 3D-Сетка")
                    Dim startOffset = DistanceToPostFace(settings, runAngle - a.Angle) +
                                      (opening - width) / 2
                    Dim rails As New List(Of Point3d)
                    Using wire = CreateFenceWire(profile, settings.diameterPr / 2, rails)
                        Dim panel = BuildFencePanel(tr, model, wire, rails, a.Axis, b.Axis, startOffset, width,
                                                    bottom, settings.sizeBox, settings.diameterPr / 2)
                        panel.LayerId = panelLayer

                        Dim dictProjectPanel As New Dictionary(Of String, String) From {
                            {"NumberPillar1", a.Number}, {"NumberPillar2", b.Number}, {"Height", height}, {"Width", width},
                            {"OffsetUpPillar", settings.offsetUpPillar}, {"Size", settings.sizeBox},
                            {"Material", settings.materialPillar}, {"IDRNG", b.Rng}}
                        SetFenceProperties(tr, panel, panelPS, dictProjectPanel)
                        SetFenceXData(tr, panel, "Секция сетчатого ограждения", b.Rng, dictProjectPanel)
                    End Using
                    tr.Commit()
                    progress.StepProgress(1, 1)
                    ed.WriteMessage(vbLf & "Секция сетчатого ограждения построена. Ширина панели: " & width.ToString("0.###") & " м.")
                End Using
            End Using
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Ошибка построения секции: " & ex.Message)
        End Try
    End Sub
    'Вставка калитки между выбранными стойками с устройством двух новых стоек и фундаментов.
    ''' <summary>Команда вставки калитки по двум выбранным опорным блокам: определяет центр, отметку выбранной поверхности, ориентацию створки и при достаточном месте размещает стойки с фундаментами.</summary>
    <CommandMethod("CreateMeshFenceGate")>
    Public Sub CreateMeshFenceGate()
        Dim doc = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim db = doc.Database
        Dim ed = doc.Editor
        Try
            Dim root = FuncFiles.getSupportFolderPath("Civil3DToolsUtility")
            Dim surfaceIds = ReadFenceSurfaceIds(db)
            If surfaceIds.Count = 0 Then Throw New InvalidOperationException("В чертеже нет поверхностей TIN.")

            Using gateSettings As New CadastralTools.FormProjectGate(root, surfaceIds.Keys)
                Application.ShowModalDialog(gateSettings)
                If Not gateSettings.boolShow Then Return

                Dim firstOptions As New PromptEntityOptions(vbLf & "Выберите первый блок стойки калитки: ")
                firstOptions.SetRejectMessage(vbLf & "Требуется блок.")
                firstOptions.AddAllowedClass(GetType(BlockReference), True)
                Dim firstSelection = ed.GetEntity(firstOptions)
                If firstSelection.Status <> PromptStatus.OK Then Return

                Dim secondOptions As New PromptEntityOptions(vbLf & "Выберите второй блок стойки калитки: ")
                secondOptions.SetRejectMessage(vbLf & "Требуется блок.")
                secondOptions.AddAllowedClass(GetType(BlockReference), True)
                Dim secondSelection = ed.GetEntity(secondOptions)
                If secondSelection.Status <> PromptStatus.OK Then Return
                If firstSelection.ObjectId = secondSelection.ObjectId Then Throw New InvalidOperationException("Нужно выбрать два разных блока.")
                Dim arrayPropertiesGateFence As String(,) = {}
                Dim boolReadPropertiesGate As Boolean = CadastralTools.TemplateXML.FuncReadPropertiesObjectToXML(gateSettings.putchTemplateXML, "Благоустройство и озеленение территории", "Сетчатое ограждение автомобильной дороги", StructureElement.typeGeometryObject.model, gateSettings.nameGate, arrayPropertiesGateFence)
                If arrayPropertiesGateFence.Length > 0 Then
                    Dim nameBlkGate As String = CadastralTools.MathFunction.findValueToArray2d(arrayPropertiesGateFence, "Name")
                    Dim templateSettings As New CadastralTools.FormProjectFence(root, surfaceIds.Keys.ToList(), surfaceIds.Keys.ToList())
                    Using templateSettings
                        templateSettings.putchTemplateXML = gateSettings.putchTemplateXML
                        templateSettings.putshTemplateDWG = gateSettings.putshTemplateDWG
                        templateSettings.nameProjectSurface = gateSettings.nameSurface
                        templateSettings.nameEgSurface = ""
                        templateSettings.diametrFund = gateSettings.diametrFund
                        templateSettings.widthFund = gateSettings.widthFund
                        templateSettings.heightFund = gateSettings.heightFund
                        templateSettings.heightPg = gateSettings.heightPg
                        templateSettings.deltaUshPg = gateSettings.deltaUshPg
                        templateSettings.materialFund = gateSettings.materialFund
                        templateSettings.materialPg = gateSettings.materialPg
                        templateSettings.depthPillar = gateSettings.depthPillar
                        templateSettings.diameterPillar = gateSettings.diameterPillar
                        templateSettings.widthPillar = gateSettings.widthPillar
                        templateSettings.tichnessPillar = gateSettings.tichnessPillar
                        templateSettings.materialPillar = gateSettings.materialPillar
                        ValidateFenceTemplate(templateSettings)

                        Using tr = db.TransactionManager.StartTransaction(),
                              progress As New ProgressImportForm(1, "Сетчатое ограждение — калитка")
                            progress.lbl.Text = "Расчёт отметок и построение опор калитки…"
                            progress.Show()
                            progress.Refresh()

                            Dim firstRef = TryCast(tr.GetObject(firstSelection.ObjectId, OpenMode.ForRead), BlockReference)
                            Dim secondRef = TryCast(tr.GetObject(secondSelection.ObjectId, OpenMode.ForRead), BlockReference)
                            Dim a = ReadGateAnchor(tr, db, firstRef)
                            Dim b = ReadGateAnchor(tr, db, secondRef)
                            Dim distance = a.Axis.DistanceTo(b.Axis)
                            If distance < 0.000001 Then Throw New InvalidOperationException("Точки вставки выбранных блоков совпадают.")
                            Dim direction = a.Axis.GetVectorTo(b.Axis).GetNormal()
                            Dim runAngle = Math.Atan2(direction.Y, direction.X)


                            Dim gate = ReadFenceFitting(tr, db, gateSettings.putchTemplateXML, gateSettings.putshTemplateDWG,
                                                        gateSettings.nameGate, StructureElement.typeGeometryObject.model)
                            Dim gateDefinition = DirectCast(tr.GetObject(gate.BlockId, OpenMode.ForRead), BlockTableRecord)
                            Dim extents = GetBlockDefinitionExtents(tr, gateDefinition)
                            Dim unitScale = If(gateDefinition.Units = UnitsValue.Undefined, 1.0,
                                               UnitsConverter.GetConversionFactor(gateDefinition.Units, UnitsValue.Meters))
                            Const gateHeight As Double = 1.9 'Проектный габарит: 1900 мм; ширина 1000 мм задаётся без масштабирования блока.

                            Dim midpoint As New Point3d((a.Axis.X + b.Axis.X) / 2.0, (a.Axis.Y + b.Axis.Y) / 2.0, 0)
                            Dim groundAtCenter = FindFenceElevation(tr, surfaceIds, gateSettings.nameSurface, midpoint.X, midpoint.Y)
                            Dim gateBottom = groundAtCenter + gateSettings.distanceFromGround
                            Dim gateTop = gateBottom + gateHeight
                            Const gateWidth As Double = 1.0
                            Const maxGatePostClearance As Double = 0.01
                            Dim createSupports = distance >= gateWidth
                            'Ось стойки: полуширина створки + половина сечения стойки по пролёту + зазор до 10 мм.
                            Dim postOffsetFromCenter = gateWidth / 2.0 + gateSettings.diameterPillar / 2.0 + maxGatePostClearance
                            Dim gateNumber = a.Number & "-" & b.Number
                            Dim parentId = If(String.Equals(a.Rng, b.Rng, StringComparison.OrdinalIgnoreCase), a.Rng, "")

                            Dim table = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
                            Dim model = DirectCast(tr.GetObject(table(BlockTableRecord.ModelSpace), OpenMode.ForWrite), BlockTableRecord)
                            Dim layers = DirectCast(tr.GetObject(db.LayerTableId, OpenMode.ForRead), LayerTable)
                            Dim gateLayer = FenceLayer(tr, layers, "Сетчатое ограждение 3D-Калитки")
                            If createSupports Then
                                Dim postLayer = FenceLayer(tr, layers, "Сетчатое ограждение 3D-Стойки")
                                Dim foundationLayer = FenceLayer(tr, layers, "Сетчатое ограждение 3D-Фундаменты")
                                Dim bedLayer = FenceLayer(tr, layers, "Сетчатое ограждение 3D-Подготовка фундаментов")
                                Dim pillarPS = FuncPropertySet.FuncCreateTablePSByXML(gateSettings.putchTemplateXML, "FENCE_PILLAR")
                                Dim foundationPS = FuncPropertySet.FuncCreateTablePSByXML(gateSettings.putchTemplateXML, "FENCE_PILLAR_FOUNDATION")
                                Dim leftAxis = midpoint - direction * postOffsetFromCenter
                                Dim rightAxis = midpoint + direction * postOffsetFromCenter
                                Dim leftPost As New FencePost With {
                                    .Axis = leftAxis, .Ground = FindFenceElevation(tr, surfaceIds, gateSettings.nameSurface, leftAxis.X, leftAxis.Y),
                                    .Top = gateTop, .Number = gateNumber & "-1", .Rng = parentId}
                                Dim rightPost As New FencePost With {
                                    .Axis = rightAxis, .Ground = FindFenceElevation(tr, surfaceIds, gateSettings.nameSurface, rightAxis.X, rightAxis.Y),
                                    .Top = gateTop, .Number = gateNumber & "-2", .Rng = parentId}
                                BuildFencePost(tr, model, leftPost, templateSettings, runAngle, postLayer, foundationLayer, bedLayer,
                                               Nothing, Nothing, runAngle, pillarPS, foundationPS, gateSettings.foundationType)
                                BuildFencePost(tr, model, rightPost, templateSettings, runAngle, postLayer, foundationLayer, bedLayer,
                                               Nothing, Nothing, runAngle, pillarPS, foundationPS, gateSettings.foundationType)
                            End If

                            Dim gateOrigin As New Point3d(midpoint.X, midpoint.Y, gateBottom - extents.MinPoint.Z * unitScale)
                            Dim gateData As New Dictionary(Of String, String) From {
                                {"LABEL", "Калитка сетчатого ограждения"}, {"NUMBER", gateNumber},
                                {"HEIGHT", gateWidth}, {"WIDTH", gateHeight}, {"Foundation", gateSettings.foundationType},
                                {"IDGNG", parentId}, {"FirstBlock", a.Number}, {"SecondBlock", b.Number}}
                            InsertFenceGate(tr, model, gate, gateOrigin, runAngle, gateLayer, unitScale, parentId, gateData)

                            tr.Commit()
                            progress.StepProgress(1, 1)
                            ed.WriteMessage(vbLf & "Калитка размером 1,000 × 1,900 м вставлена по центру между блоками " & a.Number & " и " & b.Number &
                                            If(createSupports, ". Построены две отдельные стойки и фундаменты.", ". Расстояние между блоками меньше 1,000 м; стойки и фундаменты не создавались."))
                        End Using
                    End Using
                End If

            End Using
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Ошибка вставки калитки: " & ex.Message)
        End Try
    End Sub
    'Изменяет высоту надземной части металлической стойки, сохраняя её нижнюю отметку и заглубление.
    ''' <summary>Команда изменения высоты существующей металлической стойки: считывает её параметры, перестраивает 3D-геометрию и обновляет высоту в XRecord и PropertySet.</summary>
    <CommandMethod("ChangeFencePostHeight")>
    Public Sub ChangeFencePostHeight()
        Dim doc = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim db = doc.Database
        Dim ed = doc.Editor
        Try
            Dim options As New PromptEntityOptions(vbLf & "Выберите 3D-тело металлической стойки ограждения: ")
            options.SetRejectMessage(vbLf & "Требуется 3D-тело металлической стойки.")
            options.AddAllowedClass(GetType(Solid3d), True)
            Dim selected = ed.GetEntity(options)
            If selected.Status <> PromptStatus.OK Then Return

            Dim oldHeight As Double
            Dim depthGround As Double
            Using tr = db.TransactionManager.StartTransaction()
                Dim post = TryCast(tr.GetObject(selected.ObjectId, OpenMode.ForRead), Solid3d)
                If post Is Nothing Then Throw New InvalidOperationException("Выбранный объект не является 3D-телом стойки.")
                Dim structureData As CadastralTools.StructureElement = Nothing
                If Not FuncXRecords.getXRecords(post, structureData) OrElse structureData Is Nothing OrElse
                    Not String.Equals(structureData.Description, "Стойка сетчатого ограждения", StringComparison.OrdinalIgnoreCase) Then
                    Throw New InvalidOperationException("У выбранного 3D-тела нет XData металлической стойки ограждения.")
                End If
                oldHeight = ReadFencePostDimension(structureData, "Height")
                depthGround = ReadFencePostDimension(structureData, "DepthGround")
                If oldHeight <= 0 OrElse depthGround < 0 Then Throw New InvalidOperationException("В XData указаны некорректные Height или DepthGround.")
                If post.GeometricExtents.MaxPoint.Z <= post.GeometricExtents.MinPoint.Z Then
                    Throw New InvalidOperationException("У стойки некорректная вертикальная геометрия.")
                End If
            End Using

            Dim valueOptions As New PromptDoubleOptions(vbLf & "Введите новую высоту стойки над землёй, м <" &
                                                        oldHeight.ToString("0.###", Globalization.CultureInfo.CurrentCulture) & ">: ")
            valueOptions.AllowNegative = False
            valueOptions.AllowZero = False
            valueOptions.AllowNone = True
            valueOptions.UseDefaultValue = True
            valueOptions.DefaultValue = oldHeight
            Dim newHeightResult = ed.GetDouble(valueOptions)
            If newHeightResult.Status <> PromptStatus.OK Then Return
            Dim newHeight = newHeightResult.Value
            If newHeight <= 0 Then Throw New InvalidOperationException("Новая высота стойки должна быть больше нуля.")
            If Math.Abs(newHeight - oldHeight) < 0.000001 Then
                ed.WriteMessage(vbLf & "Высота стойки не изменилась.")
                Return
            End If

            Using tr = db.TransactionManager.StartTransaction()
                Dim post = TryCast(tr.GetObject(selected.ObjectId, OpenMode.ForWrite), Solid3d)
                If post Is Nothing Then Throw New InvalidOperationException("Не удалось открыть выбранную стойку для изменения.")
                Dim structureData As CadastralTools.StructureElement = Nothing
                If Not FuncXRecords.getXRecords(post, structureData) OrElse structureData Is Nothing OrElse
                    Not String.Equals(structureData.Description, "Стойка сетчатого ограждения", StringComparison.OrdinalIgnoreCase) Then
                    Throw New InvalidOperationException("XData стойки изменились или отсутствуют.")
                End If
                Dim currentHeight = ReadFencePostDimension(structureData, "Height")
                Dim currentDepth = ReadFencePostDimension(structureData, "DepthGround")
                If Math.Abs(currentHeight - oldHeight) > 0.000001 OrElse Math.Abs(currentDepth - depthGround) > 0.000001 Then
                    Throw New InvalidOperationException("Параметры стойки изменились во время ввода новой высоты. Повторите команду.")
                End If

                Dim extents = post.GeometricExtents
                Dim currentGeometryHeight = extents.MaxPoint.Z - extents.MinPoint.Z
                Dim targetGeometryHeight = newHeight + depthGround
                If currentGeometryHeight <= 0 OrElse targetGeometryHeight <= 0 Then
                    Throw New InvalidOperationException("Не удалось рассчитать новую длину стойки.")
                End If
                Dim originalBaseZ = extents.MinPoint.Z
                Dim heightDifference = targetGeometryHeight - currentGeometryHeight
                If heightDifference > 0.000001 Then
                    'Увеличиваем стойку копиями исходного тела с перекрытием, чтобы сохранить её сечение и ориентацию.
                    Dim maximumSegmentOffset = currentGeometryHeight * 0.8
                    If maximumSegmentOffset <= 0 Then Throw New InvalidOperationException("Некорректная длина исходной стойки.")
                    Using sourcePost As Solid3d = DirectCast(post.Clone(), Solid3d)
                        Dim segmentOffset As Double = 0
                        While segmentOffset < heightDifference
                            segmentOffset = Math.Min(segmentOffset + maximumSegmentOffset, heightDifference)
                            Using extension As Solid3d = DirectCast(sourcePost.Clone(), Solid3d)
                                extension.TransformBy(Matrix3d.Displacement(Vector3d.ZAxis * segmentOffset))
                                post.BooleanOperation(BooleanOperationType.BoolUnite, extension)
                            End Using
                        End While
                    End Using
                ElseIf heightDifference < -0.000001 Then
                    'Для укорачивания оставляем пересечение стойки с копией, смещённой вниз на снимаемую длину.
                    Using cutter As Solid3d = DirectCast(post.Clone(), Solid3d)
                        cutter.TransformBy(Matrix3d.Displacement(Vector3d.ZAxis * heightDifference))
                        post.BooleanOperation(BooleanOperationType.BoolIntersect, cutter)
                    End Using
                End If
                Dim rebuiltExtents = post.GeometricExtents
                Dim rebuiltHeight = rebuiltExtents.MaxPoint.Z - rebuiltExtents.MinPoint.Z
                If Math.Abs(rebuiltHeight - targetGeometryHeight) > 0.001 OrElse
                    Math.Abs(rebuiltExtents.MinPoint.Z - originalBaseZ) > 0.001 Then
                    Throw New InvalidOperationException("После перестроения не совпали высота или нижняя отметка стойки.")
                End If

                structureData.KeyParameter = CadastralTools.JsonValidator.SetJsonFieldValue(
                    structureData.KeyParameter, "Height", newHeight)
                If Not CadastralTools.JsonValidator.IsValidJson(structureData.KeyParameter) Then
                    Throw New InvalidOperationException("Не удалось обновить Height в XData стойки.")
                End If
                UpdateFencePostHeightProperty(tr, post, newHeight)
                Dim target As Entity = post
                If Not FuncXRecords.setXRecords(target, structureData, tr) Then
                    Throw New InvalidOperationException("Не удалось сохранить обновлённые XData стойки.")
                End If
                tr.Commit()
            End Using

            ed.WriteMessage(vbLf & "Высота стойки изменена с " & oldHeight.ToString("0.###") & " м на " &
                            newHeight.ToString("0.###") & " м. Заглубление " & depthGround.ToString("0.###") & " м сохранено.")
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Ошибка изменения высоты стойки: " & ex.Message)
        End Try
    End Sub
    ''' <summary>Команда удаления элементов ограждения, связанных с выбранной полилинией: читает её локальный идентификатор и удаляет объекты, у которых IDStructures указывает на этот идентификатор.</summary>
    <CommandMethod("DeleteProjectMeshFence")>
    Public Sub DeleteProjectMeshFence()
        Dim doc = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim db = doc.Database
        Dim ed = doc.Editor
        Try
            Dim options As New PromptEntityOptions(vbLf & "Выберите полилинию-ограждение для удаления связанных элементов: ")
            options.SetRejectMessage(vbLf & "Требуется полилиния.")
            options.AddAllowedClass(GetType(Polyline), True)
            Dim selected = ed.GetEntity(options)
            If selected.Status <> PromptStatus.OK Then Return

            Dim parentLocalId As String = Nothing
            Dim relatedIds As New List(Of ObjectId)
            Using tr = db.TransactionManager.StartTransaction()
                Dim route = TryCast(tr.GetObject(selected.ObjectId, OpenMode.ForRead), Polyline)
                If route Is Nothing Then Throw New InvalidOperationException("Не удалось прочитать выбранную полилинию.")
                Dim owner = TryCast(tr.GetObject(route.OwnerId, OpenMode.ForRead), BlockTableRecord)
                If owner Is Nothing OrElse (Not owner.IsLayout AndAlso
                    Not owner.Name.Equals(BlockTableRecord.ModelSpace, StringComparison.OrdinalIgnoreCase)) Then
                    Throw New InvalidOperationException("Выберите полилинию в пространстве модели или листа, а не внутри определения блока.")
                End If

                Dim routeData As CadastralTools.StructureElement = Nothing
                If Not FuncXRecords.getXRecords(route, routeData) OrElse routeData Is Nothing Then
                    Throw New InvalidOperationException("У выбранной полилинии нет StructureElement в XRecord PROJECT_STRUCTURES.")
                End If
                ' StructureElement.IdElement — локальный ID полилинии; связанные элементы хранят его в IdStructure.
                parentLocalId = If(routeData.IdElement, "").Trim()
                If String.IsNullOrWhiteSpace(parentLocalId) Then
                    Throw New InvalidOperationException("У выбранной полилинии не задан локальный идентификатор StructureElement.IdElement.")
                End If

                Dim blockTable = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
                For Each recordId As ObjectId In blockTable
                    Dim space = TryCast(tr.GetObject(recordId, OpenMode.ForRead), BlockTableRecord)
                    If space Is Nothing OrElse (Not space.IsLayout AndAlso
                        Not space.Name.Equals(BlockTableRecord.ModelSpace, StringComparison.OrdinalIgnoreCase)) Then Continue For

                    For Each entityId As ObjectId In space
                        If entityId = selected.ObjectId Then Continue For
                        Dim entity = TryCast(tr.GetObject(entityId, OpenMode.ForRead), Entity)
                        If entity Is Nothing OrElse entity.ExtensionDictionary.IsNull Then Continue For
                        Dim elementData As CadastralTools.StructureElement = Nothing
                        If FuncXRecords.getXRecords(entity, elementData) AndAlso elementData IsNot Nothing AndAlso
                            String.Equals(If(elementData.IdStructure, "").Trim(), parentLocalId, StringComparison.OrdinalIgnoreCase) Then
                            relatedIds.Add(entityId)
                        End If
                    Next
                Next
            End Using

            If relatedIds.Count = 0 Then
                ed.WriteMessage(vbLf & "Не найдено элементов с IdStructure, равным IdElement выбранной полилинии.")
                Return
            End If

            Dim confirmation As New PromptKeywordOptions(vbLf & "Найдено элементов: " & relatedIds.Count & ". Удалить? [Да/Нет] <Нет>: ")
            confirmation.Keywords.Add("Да")
            confirmation.Keywords.Add("Нет")
            confirmation.AllowNone = True
            Dim answer = ed.GetKeywords(confirmation)
            If answer.Status <> PromptStatus.OK OrElse Not answer.StringResult.Equals("Да", StringComparison.OrdinalIgnoreCase) Then Return

            Dim deleted = 0
            Using tr = db.TransactionManager.StartTransaction()
                For Each entityId In relatedIds
                    If entityId.IsNull OrElse entityId.IsErased Then Continue For
                    Dim entity = TryCast(tr.GetObject(entityId, OpenMode.ForWrite), Entity)
                    If entity Is Nothing OrElse entity.IsErased Then Continue For
                    entity.Erase()
                    deleted += 1
                Next
                tr.Commit()
            End Using
            ed.WriteMessage(vbLf & "Удалено элементов ограждения: " & deleted & ".")
        Catch ex As System.Exception
            ed.WriteMessage(vbLf & "Ошибка удаления элементов ограждения: " & ex.Message)
        End Try
    End Sub
    ''' <summary>Собирает имена и ObjectId поверхностей TIN в чертеже; возвращает словарь для выбора поверхностей и последующего вычисления отметок.</summary>
    Private Shared Function ReadFenceSurfaceIds(db As Database) As Dictionary(Of String, ObjectId)
        Dim result As New Dictionary(Of String, ObjectId)(StringComparer.OrdinalIgnoreCase)
        Using tr = db.TransactionManager.StartTransaction()
            For Each id As ObjectId In CivilApplication.ActiveDocument.GetSurfaceIds()
                Dim surface = TryCast(tr.GetObject(id, OpenMode.ForRead), TinSurface)
                If surface IsNot Nothing Then result(surface.Name) = id
            Next
        End Using
        Return result
    End Function
    ''' <summary>Проверяет обязательные XML- и DWG-файлы выбранного шаблона и сообщает об отсутствующем или несогласованном шаблоне исключением.</summary>
    Private Shared Sub ValidateFenceTemplate(settings As CadastralTools.FormProjectFence)
        If Not IO.File.Exists(settings.putchTemplateXML) Then Throw New IO.FileNotFoundException("Не найден выбранный XML-шаблон.", settings.putchTemplateXML)
        Dim templateDWG = IO.Path.ChangeExtension(settings.putchTemplateXML, ".dwg")
        If Not IO.File.Exists(templateDWG) Then Throw New IO.FileNotFoundException("Для XML-шаблона не найден одноимённый DWG.", templateDWG)
    End Sub
    ''' <summary>Читает параметры выбранной стойки и её PropertySet/XRecord, формирует внутреннее описание стойки для дальнейшего изменения или размещения фундамента.</summary>
    Private Shared Function ReadSelectedFencePost(tr As Transaction, db As Database, reference As BlockReference,
                                                   surfaceIds As Dictionary(Of String, ObjectId),
                                                   settings As CadastralTools.FormProjectFence) As FencePost
        If reference Is Nothing Then Throw New InvalidOperationException("Выбранный объект не является блоком.")
        Dim space = DirectCast(tr.GetObject(reference.OwnerId, OpenMode.ForRead), BlockTableRecord)
        If Not space.Name.Equals(BlockTableRecord.ModelSpace, StringComparison.OrdinalIgnoreCase) Then
            Throw New InvalidOperationException("Выбирайте блоки стоек в пространстве модели.")
        End If
        Dim axis As New Point3d(reference.Position.X, reference.Position.Y, 0)
        Dim post As New FencePost With {.Axis = axis, .Angle = reference.Rotation,
            .Number = StyleCadastralAttributeBlock.readTextStringByAttribute(db, reference, "NUMBER"), .Rng = ""}
        If String.IsNullOrWhiteSpace(post.Number) Then post.Number = reference.Handle.ToString()
        Dim record As CadastralTools.StructureElement = Nothing
        If FuncXRecords.getXRecords(reference, record) AndAlso record IsNot Nothing Then post.Rng = record.IdStructure

        For Each surfaceName In {settings.nameProjectSurface, settings.nameEgSurface}.Distinct()
            Dim surfaceId As ObjectId
            If Not surfaceIds.TryGetValue(surfaceName, surfaceId) Then Continue For
            Dim surface = TryCast(tr.GetObject(surfaceId, OpenMode.ForRead), TinSurface)
            If surface Is Nothing Then Continue For
            Try
                post.Ground = surface.FindElevationAtXY(axis.X, axis.Y)
                Return post
            Catch ex As Autodesk.Civil.PointNotOnEntityException
                ' Вне покрытия этой поверхности: проверяем следующую.
            End Try
        Next
        Throw New InvalidOperationException("Не удалось определить отметку поверхности у выбранной стойки " & post.Number & ".")
    End Function
    ''' <summary>Считывает выбранный блок стойки как опорную точку калитки, извлекает номер и связь IDRNG из его семантической записи.</summary>
    Private Shared Function ReadGateAnchor(tr As Transaction, db As Database, reference As BlockReference) As FencePost
        If reference Is Nothing Then Throw New InvalidOperationException("Выбранный объект не является блоком.")
        Dim space = DirectCast(tr.GetObject(reference.OwnerId, OpenMode.ForRead), BlockTableRecord)
        If Not space.Name.Equals(BlockTableRecord.ModelSpace, StringComparison.OrdinalIgnoreCase) Then
            Throw New InvalidOperationException("Выбирайте блоки в пространстве модели.")
        End If
        Dim anchor As New FencePost With {
            .Axis = New Point3d(reference.Position.X, reference.Position.Y, 0),
            .Number = StyleCadastralAttributeBlock.readTextStringByAttribute(db, reference, "NUMBER"), .Rng = ""}
        If String.IsNullOrWhiteSpace(anchor.Number) Then anchor.Number = reference.Handle.ToString()
        Dim record As CadastralTools.StructureElement = Nothing
        If FuncXRecords.getXRecords(reference, record) AndAlso record IsNot Nothing Then anchor.Rng = record.IdStructure
        Return anchor
    End Function
    ''' <summary>Извлекает указанное числовое значение из JSON-параметров StructureElement стойки; проверяет наличие, числовой формат и конечность числа.</summary>
    Private Shared Function ReadFencePostDimension(structureData As CadastralTools.StructureElement, fieldName As String) As Double
        If structureData Is Nothing OrElse String.IsNullOrWhiteSpace(structureData.KeyParameter) Then
            Throw New InvalidOperationException("В XData стойки отсутствует набор параметров.")
        End If
        Dim parameters = CadastralTools.JsonValidator.DeserializeJsonToDictionary(structureData.KeyParameter)
        Dim rawValue As Object = Nothing
        If parameters Is Nothing OrElse Not parameters.TryGetValue(fieldName, rawValue) OrElse rawValue Is Nothing Then
            Throw New InvalidOperationException("В XData стойки отсутствует параметр «" & fieldName & "».")
        End If
        Dim value As Double
        Dim invariantText = Convert.ToString(rawValue, Globalization.CultureInfo.InvariantCulture)
        Dim localText = Convert.ToString(rawValue, Globalization.CultureInfo.CurrentCulture)
        If Not Double.TryParse(invariantText, Globalization.NumberStyles.Float,
                               Globalization.CultureInfo.InvariantCulture, value) AndAlso
            Not Double.TryParse(localText, Globalization.NumberStyles.Float,
                                Globalization.CultureInfo.CurrentCulture, value) Then
            Throw New InvalidOperationException("Параметр «" & fieldName & "» в XData не является числом.")
        End If
        If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then
            Throw New InvalidOperationException("Параметр «" & fieldName & "» в XData не является конечным числом.")
        End If
        Return value
    End Function
    ''' <summary>Находит поверхность TIN по имени и вычисляет её отметку в XY-точке; преобразует выход точки за границы поверхности в понятную ошибку.</summary>
    Private Shared Function FindFenceElevation(tr As Transaction, surfaces As Dictionary(Of String, ObjectId),
                                                surfaceName As String, x As Double, y As Double) As Double
        Dim surfaceId As ObjectId
        If Not surfaces.TryGetValue(surfaceName, surfaceId) Then
            Throw New InvalidOperationException("Не найдена выбранная поверхность «" & surfaceName & "».")
        End If
        Dim surface = TryCast(tr.GetObject(surfaceId, OpenMode.ForRead), TinSurface)
        If surface Is Nothing Then Throw New InvalidOperationException("Выбранный объект не является поверхностью TIN.")
        Try
            Return surface.FindElevationAtXY(x, y)
        Catch ex As Autodesk.Civil.PointNotOnEntityException
            Throw New InvalidOperationException("Точка вставки калитки находится вне покрытия поверхности «" & surfaceName & "».")
        End Try
    End Function
    ''' <summary>Выполняет основную транзакцию построения ограждения: обновляет FENCE_PANEL выбранной полилинии, читает стойки и поверхность, рассчитывает пролёты, строит 3D-тела и записывает их PropertySet/XRecord.</summary>
    Private Shared Sub BuildMeshFence(db As Database, ed As Editor, routeId As ObjectId, surfaceIds As Dictionary(Of String, ObjectId), settings As CadastralTools.FormProjectFence)
        Dim templateXML As String = settings.putchTemplateXML
        If Not IO.File.Exists(templateXML) Then Throw New InvalidOperationException("Не найден выбранный XML: " & templateXML)
        Dim templateDWG = IO.Path.ChangeExtension(templateXML, ".dwg")
        If Not IO.File.Exists(templateDWG) Then Throw New IO.FileNotFoundException("Для шаблона «" & templateXML & "» требуется файл «" & templateDWG & "».", templateDWG)
        Using tr = db.TransactionManager.StartTransaction(),
              progress As New ProgressImportForm(1, "Сетчатое ограждение — подготовка")
            progress.lbl.Text = "Поиск стоек на выбранной полилинии…"
            progress.Show()
            progress.Refresh()
            Dim route = DirectCast(tr.GetObject(routeId, OpenMode.ForWrite), Polyline)
            Dim routeLocalId = ReadFenceProperty(tr, route, "FENCE_PANEL", "LOCALID")
            If String.IsNullOrWhiteSpace(routeLocalId) Then Throw New InvalidOperationException("У выбранной полилинии не задан LOCALID в PropertySet FENCE_PANEL.")
            Dim panelSettings As New Dictionary(Of String, String) From {
                {"TypePanel", settings.namePanel}, {"DiameterRod", (settings.diameterPr * 1000).ToString("0.###", Globalization.CultureInfo.InvariantCulture)},
                {"HorizontalSizeRow", (settings.sizeBox * 1000).ToString("0.###", Globalization.CultureInfo.InvariantCulture)},
                {"HeightUpGround", settings.offsetUpPillar.ToString("0.###", Globalization.CultureInfo.InvariantCulture)},
                {"OffsetCenterPillar", settings.panelEdgeClearance.ToString("0.###", Globalization.CultureInfo.InvariantCulture)},
                {"Fastening", "Крайний: " & settings.nameLastHm & ", средний: " & settings.nameMiddleHm},
                {"FirstUpGrountFastening", settings.firstUpGroundFastening.ToString("0.###", Globalization.CultureInfo.InvariantCulture)},
                {"DistanceFastening", settings.distanceFastening.ToString("0.###", Globalization.CultureInfo.InvariantCulture)}}
            WriteFenceProperties(tr, route, "FENCE_PANEL", panelSettings)
            Dim posts = ReadFencePosts(tr, db, route, surfaceIds, settings)
            For Each post In posts
                post.Rng = routeLocalId
            Next
            Dim spanCount = If(route.Closed, posts.Count, posts.Count - 1)
            ' Подготовка, каждая стойка, каждый пролёт и фиксация транзакции.
            Dim totalSteps = 1 + posts.Count + spanCount + 1
            progress.bar.Maximum = totalSteps
            progress.lbl.Text = "Расчёт пролётов и подготовка блоков…"
            progress.Refresh()
            Dim table = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
            Dim model = DirectCast(tr.GetObject(table(BlockTableRecord.ModelSpace), OpenMode.ForWrite), BlockTableRecord)
            Dim profileData = ReadFenceBlockRow(templateXML, settings.namePanel, StructureElement.typeGeometryObject.block)
            Dim profileId = FenceBlock(tr, db, CadastralTools.MathFunction.findValueToArray2d(profileData, "Name"), templateDWG)
            Dim profileLine = LongestFenceProfile(tr, DirectCast(tr.GetObject(profileId, OpenMode.ForRead), BlockTableRecord))
            If profileLine Is Nothing Then Throw New InvalidOperationException("В выбранном блоке нет открытой полилинии профиля.")
            Dim height = profileLine.Length
            If settings.diameterPr <= 0 OrElse settings.sizeBox <= 0 Then
                Throw New InvalidOperationException("Проверьте ширину панели, диаметр прутка и шаг ячейки.")
            End If

            For i = 0 To posts.Count - 1
                Dim terminal = Not route.Closed AndAlso (i = 0 OrElse i = posts.Count - 1)
                Dim post = posts(i)
                Dim prev = posts((i + posts.Count - 1) Mod posts.Count)
                Dim following = posts((i + 1) Mod posts.Count)
                Dim direction As Vector3d
                If terminal Then
                    direction = post.Axis.GetVectorTo(If(i = 0, following.Axis, prev.Axis))
                Else
                    direction = prev.Axis.GetVectorTo(post.Axis).GetNormal() + post.Axis.GetVectorTo(following.Axis).GetNormal()
                    If direction.Length < 0.000001 Then direction = post.Axis.GetVectorTo(following.Axis)
                End If
                post.Angle = Math.Atan2(direction.Y, direction.X)
            Next
            Dim tops(spanCount - 1), widths(spanCount - 1), starts(spanCount - 1), lateralOffsets(spanCount - 1) As Double

            For i = 0 To spanCount - 1
                Dim a = posts(i), b = posts((i + 1) Mod posts.Count)
                Dim distance = a.Axis.DistanceTo(b.Axis)
                If distance < 0.000001 Then Throw New InvalidOperationException("Совпадают оси стоек " & a.Number & " и " & b.Number & ".")
                Dim runAngle = Math.Atan2(b.Axis.Y - a.Axis.Y, b.Axis.X - a.Axis.X)
                Dim leftFace = DistanceToPostFace(settings, runAngle - a.Angle)
                Dim rightFace = DistanceToPostFace(settings, runAngle - b.Angle)
                Const standardWidth As Double = 2.4
                Dim centerOffset = settings.panelEdgeClearance
                Dim opening = distance - 2 * centerOffset
                widths(i) = Math.Min(standardWidth, opening)
                If widths(i) <= settings.diameterPr Then Throw New InvalidOperationException(
                    "Недостаточно места для панели между стойками " & a.Number & " и " & b.Number & ".")
                starts(i) = centerOffset + (opening - widths(i)) / 2
                Dim postThickness = If(settings.widthPillar > 0, settings.widthPillar, settings.diameterPillar)
                If opening < postThickness / 2 Then lateralOffsets(i) = postThickness / 2

                tops(i) = Math.Min(a.Ground, b.Ground) + settings.offsetUpPillar + height
                For Each post In {a, b}
                    post.Top = Math.Round(Math.Max(post.Top, tops(i) + settings.offsetUpPillar), 3, MidpointRounding.AwayFromZero)
                    post.LowPanel = Math.Min(post.LowPanel, tops(i) - height)
                Next
            Next
            'вычисление и построение стоек, заглушек и хомутов.
            Dim cap = ReadFenceFitting(tr, db, templateXML, templateDWG, settings.nameZg, StructureElement.typeGeometryObject.model)
            Dim middle As FenceFitting = Nothing, last As FenceFitting = Nothing
            If route.Closed OrElse posts.Count > 2 Then middle = ReadFenceFitting(tr, db, templateXML, templateDWG, settings.nameMiddleHm, StructureElement.typeGeometryObject.model)
            If Not route.Closed Then last = ReadFenceFitting(tr, db, templateXML, templateDWG, settings.nameLastHm, StructureElement.typeGeometryObject.model)

            Dim layers = DirectCast(tr.GetObject(db.LayerTableId, OpenMode.ForRead), LayerTable)

            Dim postLayer = FenceLayer(tr, layers, "Сетчатое ограждение 3D-Стойки")
            Dim foundationLayer = FenceLayer(tr, layers, "Сетчатое ограждение 3D-Фундаменты")
            Dim bedLayer = FenceLayer(tr, layers, "Сетчатое ограждение 3D-Подготовка фундаментов")
            Dim panelLayer = FenceLayer(tr, layers, "Сетчатое ограждение 3D-Сетка")
            Dim pillarPS = FuncPropertySet.FuncCreateTablePSByXML(templateXML, "PROJECT_PILLAR")
            Dim panelPS = FuncPropertySet.FuncCreateTablePSByXML(templateXML, "FENCE_PANEL")
            Dim objectPS = FuncPropertySet.FuncCreateTablePSByXML(templateXML, "OBJECT")
            Dim completed = 1
            progress.Text = "Сетчатое ограждение — стойки и крепления"
            progress.StepProgress(completed, totalSteps)
            For i = 0 To posts.Count - 1
                Dim terminal = Not route.Closed AndAlso (i = 0 OrElse i = posts.Count - 1)
                Dim post = posts(i)
                Dim postReference = DirectCast(tr.GetObject(post.BlockId, OpenMode.ForWrite), BlockReference)
                If Math.Abs(postReference.Position.Z - post.Ground) > 0.000001 Then
                    postReference.TransformBy(Matrix3d.Displacement(New Vector3d(0, 0, post.Ground - postReference.Position.Z)))
                End If
                WriteFenceProperties(tr, postReference, "PROJECT_PILLAR", New Dictionary(Of String, String) From {{"HeightUpGroundPillar", (post.Top - post.Ground).ToString("0.###", Globalization.CultureInfo.InvariantCulture)}})
                BuildFencePost(tr, model, post, settings, post.Angle, postLayer, foundationLayer, bedLayer,
                               cap, If(terminal, last, middle), If(terminal, post.Angle + Math.PI, post.Angle), objectPS, objectPS)
                completed += 1
                progress.StepProgress(completed, totalSteps)
            Next
            progress.Text = "Сетчатое ограждение — панели"
            progress.Refresh()
            Dim radius = settings.diameterPr / 2
            Dim rails As New List(Of Point3d)
            Using wire = CreateFenceWire(profileLine, radius, rails)
                For i = 0 To spanCount - 1
                    Dim a = posts(i), b = posts((i + 1) Mod posts.Count)
                    Dim width = widths(i)
                    Dim panel = BuildFencePanel(tr, model, wire, rails, a.Axis, b.Axis, starts(i), width, tops(i) - height, settings.sizeBox, radius, lateralOffsets(i))
                    panel.LayerId = panelLayer
                    Dim panelData As New Dictionary(Of String, String) From {
                        {"NumberPillar1", a.Number}, {"NumberPillar2", b.Number}, {"Height", height}, {"Width", width},
                        {"OffsetUpPillar", settings.offsetUpPillar}, {"Size", settings.sizeBox}, {"Material", settings.materialPillar}, {"IDRNG", b.Rng}}
                    SetFenceProperties(tr, panel, panelPS, New Dictionary(Of String, String)(panelData))
                    SetFenceProperties(tr, panel, objectPS, New Dictionary(Of String, String) From {{"LABEL", "Сетка ограждения"}, {"KeyParameters", "Расчетная ширина: " & width.ToString("0.###", Globalization.CultureInfo.InvariantCulture) & " м, Высота: " & height.ToString("0.###", Globalization.CultureInfo.InvariantCulture) & " м"}})
                    SetFenceObjectXData(tr, panel, "Сетка ограждения", routeLocalId, "Расчетная ширина: " & width.ToString("0.###", Globalization.CultureInfo.InvariantCulture) & " м, Высота: " & height.ToString("0.###", Globalization.CultureInfo.InvariantCulture) & " м")
                    completed += 1
                    progress.StepProgress(completed, totalSteps)
                Next
            End Using
            progress.Text = "Сетчатое ограждение — завершение"
            progress.Refresh()
            tr.Commit()
            progress.StepProgress(totalSteps, totalSteps)
            ed.WriteMessage(vbLf & "Ограждение построено. Стоек: " & posts.Count & ", панелей: " & spanCount &
                            ", заглушек: " & posts.Count & ", крепежи размещены по заданному шагу.")
        End Using
    End Sub
    ''' <summary>Находит в XML строку описания выбранного блока или модели и проверяет, что у неё задано имя блока; возвращает массив свойств строки.</summary>
    Private Shared Function ReadFenceBlockRow(xml As String, description As String, typeGeometry As StructureElement.typeGeometryObject) As String(,)
        Dim row As String(,) = {}
        If String.IsNullOrWhiteSpace(description) OrElse Not CadastralTools.TemplateXML.FuncReadPropertiesObjectToXML(
            xml, "Благоустройство и озеленение территории", "Сетчатое ограждение автомобильной дороги",
            typeGeometry, description, row) OrElse
            row.Length = 0 OrElse String.IsNullOrWhiteSpace(CadastralTools.MathFunction.findValueToArray2d(row, "Name")) Then
            Throw New InvalidOperationException("Не найдено определение блока «" & description & "» в " & xml)
        End If
        Return row
    End Function
    ''' <summary>Обходит геометрию определения блока и вычисляет общий параллелепипед габаритов; пропускает сущности без доступных габаритов и сообщает ошибку, если геометрии нет.</summary>
    Private Shared Function GetBlockDefinitionExtents(tr As Transaction, definition As BlockTableRecord) As Extents3d
        Dim hasExtents = False
        Dim minX As Double = Double.MaxValue, minY As Double = Double.MaxValue, minZ As Double = Double.MaxValue
        Dim maxX As Double = Double.MinValue, maxY As Double = Double.MinValue, maxZ As Double = Double.MinValue

        For Each id As ObjectId In definition
            Dim entity = TryCast(tr.GetObject(id, OpenMode.ForRead), Entity)
            If entity Is Nothing Then Continue For
            Try
                Dim current = entity.GeometricExtents
                minX = Math.Min(minX, current.MinPoint.X)
                minY = Math.Min(minY, current.MinPoint.Y)
                minZ = Math.Min(minZ, current.MinPoint.Z)
                maxX = Math.Max(maxX, current.MaxPoint.X)
                maxY = Math.Max(maxY, current.MaxPoint.Y)
                maxZ = Math.Max(maxZ, current.MaxPoint.Z)
                hasExtents = True
            Catch ex As System.Exception
                'Некоторые служебные сущности не имеют геометрических габаритов.
            End Try
        Next

        If Not hasExtents Then Throw New InvalidOperationException("В определении блока калитки нет геометрии с доступными габаритами.")
        Return New Extents3d(New Point3d(minX, minY, minZ), New Point3d(maxX, maxY, maxZ))
    End Function

    Private Class FenceFitting
        Public BlockId, PropertySetId As ObjectId
        Public LayerName, Description As String
    End Class

    ''' <summary>Читает описание фитинга из XML, применяет стиль слоя, загружает определение блока и находит связанный PropertySet; возвращает сведения для последующей вставки.</summary>

    Private Shared Function ReadFenceFitting(tr As Transaction, db As Database, templateXML As String, templateDWG As String, description As String, typeGeometry As StructureElement.typeGeometryObject) As FenceFitting
        Dim row = ReadFenceBlockRow(templateXML, description, typeGeometry)
        Dim name = CadastralTools.MathFunction.findValueToArray2d(row, "Name")
        Dim style As New StyleCadastralBlock With {.DBDrawing = db, .TemplateDWG = templateDWG, .TemplateXML = templateXML}
        If Not style.createBlockStyle(row) Then Throw New InvalidOperationException("Не удалось применить стиль блока «" & name & "».")
        Dim fitting As New FenceFitting With {.BlockId = FenceBlock(tr, db, name, templateDWG), .LayerName = style.NameLayer, .Description = description}
        Dim ps = CadastralTools.MathFunction.findValueToArray2d(row, "PS")
        If Not String.IsNullOrWhiteSpace(ps) Then fitting.PropertySetId = FuncPropertySet.FuncCreateTablePSByXML(templateXML, ps)
        Return fitting
    End Function

    Private Class FencePost
        Public Axis As Point3d
        Public BlockId As ObjectId
        Public Station, Ground, Angle As Double
        Public Top As Double = Double.NegativeInfinity
        Public LowPanel As Double = Double.PositiveInfinity
        Public Number, Rng As String
    End Class

    ''' <summary>Вычисляет расстояние от оси стойки до её грани по заданному направлению с учётом круглого или прямоугольного сечения.</summary>

    Private Shared Function DistanceToPostFace(s As CadastralTools.FormProjectFence, relativeAngle As Double) As Double
        If s.widthPillar = 0 Then Return s.diameterPillar / 2
        ' Пересечение луча из центра с ближайшей гранью повёрнутого прямоугольника.
        Return 0.5 / Math.Max(Math.Abs(Math.Cos(relativeAngle)) / s.diameterPillar,
                              Math.Abs(Math.Sin(relativeAngle)) / s.widthPillar)
    End Function

    ''' <summary>Находит в определении блока самую длинную открытую полилинию и возвращает её как профиль панели; если подходящего профиля нет, возвращает Nothing.</summary>

    Private Shared Function LongestFenceProfile(tr As Transaction, block As BlockTableRecord) As Polyline
        Dim longest As Polyline = Nothing
        For Each id As ObjectId In block
            Dim pl = TryCast(tr.GetObject(id, OpenMode.ForRead), Polyline)
            If pl IsNot Nothing AndAlso Not pl.Closed AndAlso pl.NumberOfVertices >= 2 AndAlso pl.Length > 0 AndAlso
                (longest Is Nothing OrElse pl.Length > longest.Length) Then longest = pl
        Next
        Return longest
    End Function

    ''' <summary>Просматривает определения блоков чертежа и добавляет имена блоков с пригодным открытым профилем в переданный отсортированный набор.</summary>

    Private Shared Sub AddFenceProfiles(db As Database, names As SortedSet(Of String))
        Using tr = db.TransactionManager.StartTransaction()
            Dim table = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
            For Each id As ObjectId In table
                Dim block = DirectCast(tr.GetObject(id, OpenMode.ForRead), BlockTableRecord)
                If Not (block.IsLayout OrElse block.IsAnonymous OrElse block.IsDependent OrElse block.IsFromExternalReference) AndAlso
                    LongestFenceProfile(tr, block) IsNot Nothing Then names.Add(block.Name)
            Next
        End Using
    End Sub

    ''' <summary>Возвращает ObjectId уже загруженного блока или импортирует его из первого доступного DWG; при импорте освобождает файл шаблона и сохраняет запись в текущей базе.</summary>

    Private Shared Function FenceBlock(tr As Transaction, db As Database, name As String, ParamArray files() As String) As ObjectId
        Dim table = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
        If table.Has(name) Then Return table(name)
        For Each file In files
            If Not IO.File.Exists(file) Then Continue For
            Using source As New Database(False, True)
                source.ReadDwgFile(file, IO.FileShare.Read, True, "")
                'Сразу завершаем чтение и освобождаем файловый дескриптор шаблона.
                source.CloseInput(True)
                Using st = source.TransactionManager.StartTransaction()
                    Dim blocks = DirectCast(st.GetObject(source.BlockTableId, OpenMode.ForRead), BlockTable)
                    If Not blocks.Has(name) Then Continue For
                    Dim ids As New ObjectIdCollection From {blocks(name)}
                    Using mapping As New IdMapping()
                        source.WblockCloneObjects(ids, db.BlockTableId, mapping, DuplicateRecordCloning.Ignore, False)
                    End Using
                    st.Commit()
                    Return table(name)
                End Using
            End Using
        Next
        Throw New InvalidOperationException("Не найден блок «" & name & "».")
    End Function

    ''' <summary>Находит блоки стоек, расположенные на выбранной полилинии, считывает их номера и семантические связи, рассчитывает отметки по выбранным поверхностям и возвращает стойки в порядке пикетажа.</summary>

    Private Shared Function ReadFencePosts(tr As Transaction, db As Database, route As Polyline,
                                           surfaces As Dictionary(Of String, ObjectId), settings As CadastralTools.FormProjectFence) As List(Of FencePost)
        Const marker As String = "A-Стойка металлическая сетчатого ограждения"
        Const tolerance As Double = 0.001
        Dim result As New List(Of FencePost)
        Dim terrain As New List(Of TinSurface)
        For Each name In {settings.nameProjectSurface, settings.nameEgSurface}.Distinct()
            Dim surfaceId As ObjectId
            If surfaces.TryGetValue(name, surfaceId) Then terrain.Add(DirectCast(tr.GetObject(surfaceId, OpenMode.ForRead), TinSurface))
        Next
        Dim space = DirectCast(tr.GetObject(route.OwnerId, OpenMode.ForRead), BlockTableRecord)
        If Not space.Name.Equals(BlockTableRecord.ModelSpace, StringComparison.OrdinalIgnoreCase) Then
            Throw New InvalidOperationException("Выберите полилинию в пространстве модели.")
        End If
        For Each id As ObjectId In space
            Dim ref = TryCast(tr.GetObject(id, OpenMode.ForRead), BlockReference)
            If ref Is Nothing OrElse Not ref.Visible Then Continue For
            Dim def = DirectCast(tr.GetObject(If(ref.IsDynamicBlock, ref.DynamicBlockTableRecord, ref.BlockTableRecord), OpenMode.ForRead), BlockTableRecord)
            If Not marker.Equals(def.Name, StringComparison.OrdinalIgnoreCase) Then Continue For
            Dim layer = DirectCast(tr.GetObject(ref.LayerId, OpenMode.ForRead), LayerTableRecord)
            If layer.IsOff OrElse layer.IsFrozen Then Continue For
            Dim xy As New Point3d(ref.Position.X, ref.Position.Y, 0)
            Dim nearest = route.GetClosestPointTo(xy, Vector3d.ZAxis, False)
            If xy.DistanceTo(New Point3d(nearest.X, nearest.Y, 0)) > tolerance Then Continue For
            Dim post As New FencePost With {.Axis = xy, .BlockId = ref.ObjectId, .Station = route.GetDistAtPoint(nearest),
                .Number = StyleCadastralAttributeBlock.readTextStringByAttribute(db, ref, "NUMBER"), .Rng = ""}
            If String.IsNullOrWhiteSpace(post.Number) Then post.Number = ref.Handle.ToString()
            Dim record As CadastralTools.StructureElement = Nothing
            If FuncXRecords.getXRecords(ref, record) AndAlso record IsNot Nothing Then post.Rng = record.IdStructure
            Dim elevation As Double? = Nothing
            For Each surface In terrain
                Try
                    elevation = surface.FindElevationAtXY(xy.X, xy.Y)
                    Exit For
                Catch ex As Autodesk.Civil.PointNotOnEntityException
                    ' Вне покрытия выбранной поверхности: пробуем следующую.
                End Try
            Next
            If Not elevation.HasValue Then Throw New InvalidOperationException("Нет отметки поверхности у стойки " & post.Number & ".")
            post.Ground = Math.Round(elevation.Value, 3, MidpointRounding.AwayFromZero)
            result.Add(post)
        Next
        If result.Count < If(route.Closed, 3, 2) Then Throw New InvalidOperationException("На выбранной полилинии недостаточно стоек.")
        Return result.OrderBy(Function(p) p.Station).ToList()
    End Function

    ''' <summary>Создаёт для одной стойки тела подготовки, фундамента и металлической трубы, записывает их параметры и семантику OBJECT, затем вставляет заглушку и крепежи на рассчитанных отметках.</summary>

    Private Shared Sub BuildFencePost(tr As Transaction, model As BlockTableRecord, p As FencePost, s As CadastralTools.FormProjectFence,
                                      angle As Double, layer As ObjectId, foundationLayer As ObjectId, bedLayer As ObjectId,
                                      cap As FenceFitting, clamp As FenceFitting, clampAngle As Double, pillarPS As ObjectId, foundationPS As ObjectId,
                                      Optional foundationType As String = "")
        Dim objectPS = FuncPropertySet.FuncCreateTablePSByXML(s.putchTemplateXML, "OBJECT")
        Dim baseZ = p.Ground - s.depthPillar
        Dim halfSize = If(s.widthPillar = 0, s.diameterPillar, Math.Min(s.diameterPillar, s.widthPillar)) / 2
        If p.Top <= baseZ OrElse s.heightFund <= s.heightPg OrElse s.diametrFund <= 0 OrElse s.heightPg < 0 OrElse s.tichnessPillar <= 0 OrElse
            s.depthPillar < 0 OrElse s.widthFund < 0 OrElse s.deltaUshPg < 0 OrElse
            s.diameterPillar <= 0 OrElse s.widthPillar < 0 OrElse halfSize <= s.tichnessPillar Then Throw New InvalidOperationException("Проверьте размеры стойки и фундамента.")
        Dim concreteHeight = s.heightFund - s.heightPg
        For Each isBed In {False, True}
            Dim h = If(isBed, s.heightPg, concreteHeight)
            If h = 0 Then Continue For
            Using body As New Solid3d()
                Dim extra = If(isBed, 2 * s.deltaUshPg, 0)
                Dim length = s.diametrFund + extra
                Dim sizeText = CStr(length)
                If s.widthFund = 0 Then
                    body.CreateFrustum(h, length / 2, length / 2, length / 2)
                Else
                    Dim width = s.widthFund + extra
                    body.CreateBox(length, width, h)
                    body.TransformBy(Matrix3d.Rotation(angle, Vector3d.ZAxis, Point3d.Origin))
                    sizeText &= "x" & width
                End If
                Dim center As New Point3d(p.Axis.X, p.Axis.Y, p.Ground - If(isBed, concreteHeight, 0) - h / 2)
                body.TransformBy(Matrix3d.Displacement(center - Point3d.Origin))
                body.SetDatabaseDefaults(model.Database)
                body.LayerId = If(isBed, bedLayer, foundationLayer)
                model.AppendEntity(body)
                tr.AddNewlyCreatedDBObject(body, True)
                Dim bodyData As New Dictionary(Of String, String) From {
                    {"NumberPillar", p.Number}, {"Height", h}, {"Size", sizeText},
                    {"Material", If(isBed, s.materialPg, s.materialFund)}, {"IDRNG", p.Rng}}
                If Not String.IsNullOrWhiteSpace(foundationType) Then bodyData("Foundation") = foundationType
                SetFenceProperties(tr, body, foundationPS, New Dictionary(Of String, String)(bodyData))
                Dim objectLabel = If(isBed, "Подготовка фундамента", "Фундамент")
                Dim objectParameters = If(isBed, "Объем: " & FenceFoundationVolume(length, s.widthFund + extra, h, s.widthFund = 0).ToString("0.###", Globalization.CultureInfo.InvariantCulture) & " м³, Материал: " & s.materialPg, "Объем: " & FenceFoundationVolume(length, s.widthFund, h, s.widthFund = 0).ToString("0.###", Globalization.CultureInfo.InvariantCulture) & " м³, Материал: " & s.materialFund)
                SetFenceProperties(tr, body, objectPS, New Dictionary(Of String, String) From {{"LABEL", objectLabel}, {"KeyParameters", objectParameters}})
                SetFenceObjectXData(tr, body, If(isBed, "Подготовка фундамента", "Фундамент"), p.Rng, If(isBed, "Объем: " & FenceFoundationVolume(length, s.widthFund + extra, h, s.widthFund = 0).ToString("0.###", Globalization.CultureInfo.InvariantCulture) & " м³, Материал: " & s.materialPg, "Объем: " & FenceFoundationVolume(length, s.widthFund, h, s.widthFund = 0).ToString("0.###", Globalization.CultureInfo.InvariantCulture) & " м³, Материал: " & s.materialFund))
            End Using
        Next
        Dim pipeHeight = p.Top - baseZ
        Using pipe As New Solid3d(), bore As New Solid3d()
            If s.widthPillar = 0 Then
                Dim r = s.diameterPillar / 2
                pipe.CreateFrustum(pipeHeight, r, r, r)
                bore.CreateFrustum(pipeHeight + 0.002, r - s.tichnessPillar, r - s.tichnessPillar, r - s.tichnessPillar)
            Else
                pipe.CreateBox(s.diameterPillar, s.widthPillar, pipeHeight)
                bore.CreateBox(s.diameterPillar - 2 * s.tichnessPillar, s.widthPillar - 2 * s.tichnessPillar, pipeHeight + 0.002)
            End If
            pipe.BooleanOperation(BooleanOperationType.BoolSubtract, bore)
            pipe.TransformBy(Matrix3d.Rotation(angle, Vector3d.ZAxis, Point3d.Origin))
            pipe.TransformBy(Matrix3d.Displacement(New Point3d(p.Axis.X, p.Axis.Y, baseZ + pipeHeight / 2) - Point3d.Origin))
            pipe.SetDatabaseDefaults(model.Database)
            pipe.LayerId = layer
            model.AppendEntity(pipe)
            tr.AddNewlyCreatedDBObject(pipe, True)
            Dim size As String = CStr(s.diameterPillar)
            If s.widthPillar > 0 Then size &= "x" & s.widthPillar
            Dim pipeData As New Dictionary(Of String, String) From {
                {"NumberPillar", p.Number}, {"Number", p.Number}, {"Height", p.Top - p.Ground}, {"DepthGround", s.depthPillar},
                {"Size", size}, {"Thickness", s.tichnessPillar * 1000}, {"Material", s.materialPillar}, {"IDRNG", p.Rng}}
            SetFenceProperties(tr, pipe, pillarPS, New Dictionary(Of String, String)(pipeData))
            SetFenceProperties(tr, pipe, objectPS, New Dictionary(Of String, String) From {{"LABEL", "Стойка сетчатого ограждения"}, {"KeyParameters", "Высота: " & (p.Top - p.Ground).ToString("0.###", Globalization.CultureInfo.InvariantCulture) & " м, Материал: " & s.materialPillar}})
            SetFenceObjectXData(tr, pipe, "Стойка сетчатого ограждения", p.Rng, "Высота: " & (p.Top - p.Ground).ToString("0.###", Globalization.CultureInfo.InvariantCulture) & " м, Материал: " & s.materialPillar)
        End Using
        If cap IsNot Nothing Then InsertFenceFitting(tr, model, cap, New Point3d(p.Axis.X, p.Axis.Y, p.Top), angle, layer,
                                                     p.Rng, "Заглушка стойки ограждения")
        If clamp IsNot Nothing Then
            Dim bottom = p.LowPanel
            Dim top = p.Top - s.offsetUpPillar
            If top <= bottom Then Throw New InvalidOperationException("Недостаточная высота стойки для размещения хомутов.")
            Dim firstOffset = s.firstUpGroundFastening
            Dim fasteningStep = s.distanceFastening
            If firstOffset <= 0 OrElse fasteningStep <= 0 Then Throw New InvalidOperationException("Высота первого крепежа и шаг крепежей должны быть больше нуля.")
            Dim firstZ = p.Ground + firstOffset
            Dim topZ = top - firstOffset
            If firstZ > topZ Then Throw New InvalidOperationException("На панели недостаточно места для крепежей с заданными отступами.")
            Dim z = firstZ
            While z < topZ - 0.000001
                InsertFenceFitting(tr, model, clamp, New Point3d(p.Axis.X, p.Axis.Y, z), clampAngle, layer,
                                   p.Rng, "Хомут стойки ограждения")
                z += fasteningStep
            End While
            InsertFenceFitting(tr, model, clamp, New Point3d(p.Axis.X, p.Axis.Y, topZ), clampAngle, layer,
                               p.Rng, "Хомут стойки ограждения")
        End If
    End Sub

    ''' <summary>Вставляет выбранный блок фитинга в указанную точку и с заданным поворотом; при наличии определения добавляет PropertySet, а затем записывает семантику объекта.</summary>

    Private Shared Sub InsertFenceFitting(tr As Transaction, model As BlockTableRecord, spec As FenceFitting, at As Point3d, angle As Double,
                                          layer As ObjectId, rng As String, description As String)
        Dim definition = DirectCast(tr.GetObject(spec.BlockId, OpenMode.ForRead), BlockTableRecord)
        Using fitting As New BlockReference(at, spec.BlockId)
            fitting.SetDatabaseDefaults(model.Database)
            If definition.Units <> UnitsValue.Undefined Then
                fitting.ScaleFactors = New Scale3d(UnitsConverter.GetConversionFactor(definition.Units, UnitsValue.Meters))
            End If
            fitting.LayerId = layer
            If Not String.IsNullOrWhiteSpace(spec.LayerName) Then fitting.Layer = spec.LayerName
            fitting.Rotation = angle
            model.AppendEntity(fitting)
            tr.AddNewlyCreatedDBObject(fitting, True)
            SetFenceProperties(tr, fitting, spec.PropertySetId, New Dictionary(Of String, String) From {{"LABEL", spec.Description}, {"IDRNG", rng}})
            SetFenceObjectXData(tr, fitting, description, rng, "Описание блока: " & spec.Description, StructureElement.typeGeometryObject.block)
        End Using
    End Sub

    ''' <summary>Вставляет блок створки калитки с заданным масштабом, поворотом и слоем, заполняет атрибут номера и назначает PropertySet и семантическую запись.</summary>

    Private Shared Sub InsertFenceGate(tr As Transaction, model As BlockTableRecord, spec As FenceFitting,
                                       at As Point3d, angle As Double, layer As ObjectId, unitScale As Double,
                                       rng As String, values As Dictionary(Of String, String))
        Dim definition = DirectCast(tr.GetObject(spec.BlockId, OpenMode.ForRead), BlockTableRecord)
        Using gate As New BlockReference(at, spec.BlockId)
            gate.SetDatabaseDefaults(model.Database)
            gate.ScaleFactors = New Scale3d(unitScale)
            gate.Rotation = angle
            gate.LayerId = layer
            model.AppendEntity(gate)
            tr.AddNewlyCreatedDBObject(gate, True)

            For Each id As ObjectId In definition
                Dim attributeDefinition = TryCast(tr.GetObject(id, OpenMode.ForRead), AttributeDefinition)
                If attributeDefinition Is Nothing OrElse attributeDefinition.Constant Then Continue For
                Dim attributeReference As New AttributeReference()
                attributeReference.SetAttributeFromBlock(attributeDefinition, gate.BlockTransform)
                If attributeReference.Tag.Equals("NUMBER", StringComparison.OrdinalIgnoreCase) AndAlso values.ContainsKey("NUMBER") Then
                    attributeReference.TextString = values("NUMBER")
                End If
                gate.AttributeCollection.AppendAttribute(attributeReference)
                tr.AddNewlyCreatedDBObject(attributeReference, True)
            Next

            SetFenceProperties(tr, gate, spec.PropertySetId, values)
            SetFenceXData(tr, gate, "Калитка сетчатого ограждения", rng, values,
                          StructureElement.typeGeometryObject.block)
        End Using
    End Sub

    ''' <summary>Рассчитывает объём фундамента: для круглого сечения использует площадь круга, для прямоугольного — произведение длины и ширины; возвращает объём в кубических единицах входных размеров.</summary>

    Private Shared Function FenceFoundationVolume(length As Double, width As Double, height As Double, circular As Boolean) As Double
        If circular Then Return Math.PI * Math.Pow(length / 2, 2) * height
        Return length * width * height
    End Function
    ''' <summary>Формирует StructureElement для таблицы OBJECT с заданной подписью и строкой KeyParameters и записывает его в XRecord объекта; при неудаче сообщает исключением.</summary>
    Private Shared Sub SetFenceObjectXData(tr As Transaction, entity As Entity, description As String, idStructure As String, keyParameters As String,
                                            Optional geometryType As StructureElement.typeGeometryObject = StructureElement.typeGeometryObject.model)
        Dim structureData = FenceProject.createFenceLineStructures(description, "OBJECT", geometryType, idStructure, Nothing, entity.Handle.ToString())
        If structureData Is Nothing Then Throw New InvalidOperationException("Не удалось сформировать семантику OBJECT для «" & description & "».")
        structureData.KeyParameter = If(keyParameters, String.Empty)
        If Not FuncXRecords.setXRecords(entity, structureData, tr) Then Throw New InvalidOperationException("Не удалось записать семантику OBJECT объекта «" & description & "».")
    End Sub
    ''' <summary>Формирует StructureElement ограждения с таблицей семантики, типом геометрии, связью IDRNG и набором параметров; записывает запись через FuncXRecords.</summary>
    Private Shared Sub SetFenceXData(tr As Transaction, entity As Entity, description As String, idStructure As String,
                                     properties As Dictionary(Of String, String),
                                     Optional geometryType As StructureElement.typeGeometryObject = StructureElement.typeGeometryObject.model)
        If tr Is Nothing OrElse entity Is Nothing Then Throw New ArgumentNullException("Не задана транзакция или создаваемый объект.")
        Dim data As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        If properties IsNot Nothing Then
            For Each item In properties
                data(item.Key) = item.Value
            Next
        End If
        If Not data.ContainsKey("IDRNG") Then data("IDRNG") = If(idStructure, "")
        Dim structureData = FenceProject.createFenceLineStructures(
            description, "Сетчатое ограждение автомобильной дороги", geometryType,
            If(idStructure, ""), data, entity.Handle.ToString())
        If structureData Is Nothing Then Throw New InvalidOperationException("Не удалось сформировать StructureElement для «" & description & "».")
        If String.IsNullOrWhiteSpace(structureData.KeyParameter) Then structureData.KeyParameter = "{}"
        Dim target As Entity = entity
        If Not FuncXRecords.setXRecords(target, structureData, tr) Then
            Throw New InvalidOperationException("Не удалось записать XData объекта «" & description & "» (" & entity.Handle.ToString() & ").")
        End If
    End Sub

    ''' <summary>Возвращает существующий слой с указанным именем либо создаёт его в таблице слоёв текущей транзакции.</summary>

    Private Shared Function FenceLayer(tr As Transaction, layers As LayerTable, name As String) As ObjectId
        If layers.Has(name) Then Return layers(name)
        If Not layers.IsWriteEnabled Then layers.UpgradeOpen()
        Using layer As New LayerTableRecord With {.Name = name}
            Dim id = layers.Add(layer)
            tr.AddNewlyCreatedDBObject(layer, True)
            Return id
        End Using
    End Function

    ''' <summary>Находит определение PropertySet по имени; если его нет и доступен шаблон, копирует таблицу из шаблона и возвращает ObjectId определения.</summary>

    Private Shared Function FencePropertyDefinition(name As String, template As String) As ObjectId
        Dim id = FuncPropertySet.FuncReturnIDDictSetProperties(name)
        If id.IsNull AndAlso IO.File.Exists(template) Then
            AcadFunction.FuncCopyTablePSDestDraw(template, name)
            id = FuncPropertySet.FuncReturnIDDictSetProperties(name)
        End If
        If id.IsNull Then Application.DocumentManager.MdiActiveDocument.Editor.WriteMessage(vbLf & "Недоступен набор свойств " & name & ".")
        Return id
    End Function

    ''' <summary>Находит прикреплённый к объекту PropertySet указанного имени и возвращает значение заданного поля строкой; если набор или поле отсутствуют, возвращает Nothing.</summary>

    Private Shared Function ReadFenceProperty(tr As Transaction, entity As Entity, setName As String, fieldName As String) As String
        For Each propertySetId As ObjectId In Autodesk.Aec.PropertyData.DatabaseServices.PropertyDataServices.GetPropertySets(entity)
            Dim propertySet = TryCast(tr.GetObject(propertySetId, OpenMode.ForRead, False, False), Autodesk.Aec.PropertyData.DatabaseServices.PropertySet)
            If propertySet Is Nothing OrElse Not propertySet.PropertySetDefinitionName.Equals(setName, StringComparison.OrdinalIgnoreCase) Then Continue For
            For Each data As Autodesk.Aec.PropertyData.DatabaseServices.PropertySetData In propertySet.PropertySetData
                If propertySet.PropertyIdToName(data.Id).Equals(fieldName, StringComparison.OrdinalIgnoreCase) Then Return Convert.ToString(data.GetData(), Globalization.CultureInfo.InvariantCulture)
            Next
        Next
        Return Nothing
    End Function

    ''' <summary>Обновляет существующий PropertySet объекта значениями словаря с учётом типов полей; если нужного набора нет, сообщает об этом исключением.</summary>

    Private Shared Sub WriteFenceProperties(tr As Transaction, entity As Entity, setName As String, values As Dictionary(Of String, String))
        For Each propertySetId As ObjectId In Autodesk.Aec.PropertyData.DatabaseServices.PropertyDataServices.GetPropertySets(entity)
            Dim propertySet = TryCast(tr.GetObject(propertySetId, OpenMode.ForWrite, False, False), Autodesk.Aec.PropertyData.DatabaseServices.PropertySet)
            If propertySet Is Nothing OrElse Not propertySet.PropertySetDefinitionName.Equals(setName, StringComparison.OrdinalIgnoreCase) Then Continue For
            For Each data As Autodesk.Aec.PropertyData.DatabaseServices.PropertySetData In propertySet.PropertySetData
                Dim name = propertySet.PropertyIdToName(data.Id)
                Dim value As String = Nothing
                If Not values.TryGetValue(name, value) Then Continue For
                Select Case data.DataType
                    Case Autodesk.Aec.PropertyData.DataType.Integer
                        propertySet.SetAt(data.Id, Convert.ToInt32(value, Globalization.CultureInfo.InvariantCulture))
                    Case Autodesk.Aec.PropertyData.DataType.Real
                        propertySet.SetAt(data.Id, Convert.ToDouble(value, Globalization.CultureInfo.InvariantCulture))
                    Case Autodesk.Aec.PropertyData.DataType.Text
                        propertySet.SetAt(data.Id, value)
                End Select
            Next
            Return
        Next
        Throw New InvalidOperationException("У выбранного объекта не найден PropertySet " & setName & ".")
    End Sub
    ''' <summary>Прикрепляет к объекту PropertySet по ObjectId определения, создаёт для него LOCALID и записывает совпадающие по имени значения с преобразованием к типу каждого поля.</summary>
    Private Shared Sub SetFenceProperties(tr As Transaction, body As Entity, definition As ObjectId, values As Dictionary(Of String, String))
        If definition.IsNull Then Return
        values("LOCALID") = Guid.NewGuid().ToString()
        Autodesk.Aec.PropertyData.DatabaseServices.PropertyDataServices.AddPropertySet(body, definition)
        Dim id = Autodesk.Aec.PropertyData.DatabaseServices.PropertyDataServices.GetPropertySet(body, definition)
        Dim ps = DirectCast(tr.GetObject(id, OpenMode.ForWrite), Autodesk.Aec.PropertyData.DatabaseServices.PropertySet)
        For Each field As Autodesk.Aec.PropertyData.DatabaseServices.PropertySetData In ps.PropertySetData
            Dim value As Object = Nothing
            If Not values.TryGetValue(ps.PropertyIdToName(field.Id), value) Then Continue For
            Select Case field.DataType
                Case Autodesk.Aec.PropertyData.DataType.Integer
                    ps.SetAt(field.Id, Convert.ToInt32(value))
                Case Autodesk.Aec.PropertyData.DataType.Real
                    ps.SetAt(field.Id, Convert.ToDouble(value))
                Case Autodesk.Aec.PropertyData.DataType.Text
                    ps.SetAt(field.Id, Convert.ToString(value))
            End Select
        Next
    End Sub

    ''' <summary>Находит на 3D-стойке PropertySet FENCE_PILLAR и обновляет поле Height новым значением; сообщает ошибку при отсутствии набора или поля.</summary>

    Private Shared Sub UpdateFencePostHeightProperty(tr As Transaction, post As Solid3d, newHeight As Double)
        Dim propertySetIds = Autodesk.Aec.PropertyData.DatabaseServices.PropertyDataServices.GetPropertySets(post)
        For Each propertySetId As ObjectId In propertySetIds
            Dim propertySet = TryCast(tr.GetObject(propertySetId, OpenMode.ForWrite, False, False),
                                      Autodesk.Aec.PropertyData.DatabaseServices.PropertySet)
            If propertySet Is Nothing OrElse
                Not propertySet.PropertySetDefinitionName.Equals("FENCE_PILLAR", StringComparison.OrdinalIgnoreCase) Then Continue For

            For Each propertyData As Autodesk.Aec.PropertyData.DatabaseServices.PropertySetData In propertySet.PropertySetData
                If Not propertySet.PropertyIdToName(propertyData.Id).Equals("Height", StringComparison.OrdinalIgnoreCase) Then Continue For
                Select Case propertyData.DataType
                    Case Autodesk.Aec.PropertyData.DataType.Real
                        propertyData.SetData(newHeight)
                    Case Autodesk.Aec.PropertyData.DataType.Integer
                        propertyData.SetData(CInt(Math.Round(newHeight)))
                    Case Autodesk.Aec.PropertyData.DataType.Text
                        propertyData.SetData(newHeight.ToString("0.###", Globalization.CultureInfo.InvariantCulture))
                    Case Else
                        Throw New InvalidOperationException("Поле Height в PropertySet FENCE_PILLAR имеет неподдерживаемый тип данных.")
                End Select
                Return
            Next
            Throw New InvalidOperationException("В PropertySet FENCE_PILLAR нет поля Height.")
        Next
        Throw New InvalidOperationException("У выбранной стойки не найден PropertySet FENCE_PILLAR.")
    End Sub

    ' Локальные оси панели: X вдоль пролёта, Y поперёк, Z вверх.
    ''' <summary>Строит базовое проволочное 3D-тело по профилю сетки, масштабирует высоту профиля и формирует точки горизонтальных направляющих для построения панели.</summary>
    Private Shared Function CreateFenceWire(profile As Polyline, radius As Double, rails As List(Of Point3d)) As Solid3d
        Dim target = profile.Length
        Using path = DirectCast(profile.Clone(), Polyline)
            path.TransformBy(Matrix3d.Displacement(Point3d.Origin - path.StartPoint))
            path.TransformBy(Matrix3d.Rotation(Math.PI / 2, Vector3d.XAxis, Point3d.Origin))
            path.TransformBy(Matrix3d.Rotation(Math.PI / 2, Vector3d.ZAxis, Point3d.Origin))
            Dim dz = path.GeometricExtents.MaxPoint.Z - path.GeometricExtents.MinPoint.Z
            If dz < 0.000001 OrElse target <= 2 * radius Then Throw New InvalidOperationException("Проверьте вертикальный размер профиля и диаметр прутка.")
            Dim scale = target / dz
            For attempt = 1 To 6
                Using scaled = DirectCast(path.Clone(), Polyline)
                    scaled.TransformBy(Matrix3d.Scaling(scale, Point3d.Origin))
                    rails.Clear()
                    rails.Add(scaled.StartPoint)
                    For j = 0 To scaled.NumberOfVertices - 2
                        Dim anchor As Point3d
                        If scaled.GetSegmentType(j) = SegmentType.Arc Then
                            anchor = scaled.GetPointAtParameter(j + 0.5)
                        Else
                            anchor = scaled.GetPoint3dAt(j + 1)
                        End If
                        If rails.Last().DistanceTo(anchor) >= 2 * radius Then rails.Add(anchor)
                    Next
                    If rails.Last().DistanceTo(scaled.EndPoint) > 0.000001 Then rails.Add(scaled.EndPoint)
                    Dim wire As New Solid3d()
                    Try
                        Dim builder As New SweepOptionsBuilder()
                        Using circle As New Circle(scaled.StartPoint, scaled.GetFirstDerivative(scaled.StartPoint).GetNormal(), radius)
                            builder.Align = SweepOptionsAlignOption.AlignSweepEntityToPath
                            builder.BasePoint = scaled.StartPoint
                            Using opts = builder.ToSweepOptions()
                                wire.CreateSweptSolid(circle, scaled, opts)
                            End Using
                        End Using
                        Dim bounds = wire.GeometricExtents
                        Dim bottom = Math.Min(bounds.MinPoint.Z, rails.Min(Function(p) p.Z) - radius)
                        Dim top = Math.Max(bounds.MaxPoint.Z, rails.Max(Function(p) p.Z) + radius)
                        Dim correction = target - (top - bottom)
                        If Math.Abs(correction) <= 0.000001 Then
                            Dim lift As New Vector3d(0, 0, -bottom)
                            wire.TransformBy(Matrix3d.Displacement(lift))
                            For i = 0 To rails.Count - 1
                                rails(i) = rails(i) + lift
                            Next
                            Return wire
                        End If
                        scale += correction / dz
                    Catch
                        wire.Dispose()
                        Throw
                    End Try
                    wire.Dispose()
                End Using
            Next
        End Using
        Throw New InvalidOperationException("Не удалось получить высоту панели по длине профиля.")
    End Function

    ''' <summary>Копирует проволочное тело, добавляет горизонтальные и вертикальные прутки с заданным шагом, ориентирует панель между стойками и добавляет её в модель.</summary>

    Private Shared Function BuildFencePanel(tr As Transaction, model As BlockTableRecord, wire As Solid3d, rails As List(Of Point3d),
                                            a As Point3d, b As Point3d, startOffset As Double, width As Double, bottom As Double, pitch As Double, radius As Double, Optional lateralOffset As Double = 0) As Solid3d
        Dim run = a.GetVectorTo(b).GetNormal()
        Dim rodRun = width - 2 * radius
        Dim intervals = CInt(Math.Ceiling(rodRun / pitch))
        Dim panel = DirectCast(wire.Clone(), Solid3d)
        Try
            panel.TransformBy(Matrix3d.Displacement(New Vector3d(radius, 0, 0)))
            For Each anchor In rails
                Using rail As New Solid3d()
                    rail.CreateFrustum(width, radius, radius, radius)
                    rail.TransformBy(Matrix3d.Rotation(Math.PI / 2, Vector3d.YAxis, Point3d.Origin))
                    rail.TransformBy(Matrix3d.Displacement(New Vector3d(width / 2, anchor.Y, anchor.Z)))
                    panel.BooleanOperation(BooleanOperationType.BoolUnite, rail)
                End Using
            Next
            For j = 1 To intervals
                Using rod = DirectCast(wire.Clone(), Solid3d)
                    rod.TransformBy(Matrix3d.Displacement(New Vector3d(radius + rodRun * j / intervals, 0, 0)))
                    panel.BooleanOperation(BooleanOperationType.BoolUnite, rod)
                End Using
            Next
            panel.TransformBy(Matrix3d.Rotation(Math.Atan2(run.Y, run.X), Vector3d.ZAxis, Point3d.Origin))
            Dim perpendicular As New Vector3d(-run.Y, run.X, 0)
            Dim origin = a + run * startOffset + perpendicular * lateralOffset + New Vector3d(0, 0, bottom)
            panel.TransformBy(Matrix3d.Displacement(origin - Point3d.Origin))
            panel.SetDatabaseDefaults(model.Database)
            model.AppendEntity(panel)
            tr.AddNewlyCreatedDBObject(panel, True)
            Return panel
        Catch
            panel.Dispose()
            Throw
        End Try
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'тип сечения стойки под хомут
    Public Enum TypePostClamp
        Square = 0   'квадратная/прямоугольная труба
        Round = 1    'круглая труба
    End Enum

    ''' <summary>
    ''' Построение хомутового болтового соединения (Solid3d) вокруг стойки.
    ''' Хомут — две отдельные половинки-ленты, зазор между ними 2 мм. Каждая
    ''' половинка имеет по одному ушку-пластине с каждой выбранной стороны шва;
    ''' обе пластины стороны стянуты одним болтом (отдельное тело), проходящим
    ''' сквозь отверстия в пластинах. Итого: 1 болт при boolTwoSides=False, 2 — при True.
    ''' </summary>
    ''' <param name="db">База данных чертежа</param>
    ''' <param name="typePost">тип сечения стойки (Square/Round)</param>
    ''' <param name="sizePost">для квадрата — сторона сечения, для круга — диаметр</param>
    ''' <param name="widthClamp">общая ширина хомута вдоль оси стойки (включая зазор 2 мм между половинками)</param>
    ''' <param name="thickness">толщина металла ленты</param>
    ''' <param name="gap">зазор между стойкой и хомутом</param>
    ''' <param name="boltDiameter">диаметр болта</param>
    ''' <param name="boolTwoSides">False — ушки с одной стороны шва, True — с двух противоположных</param>
    ''' <param name="basePoint">центр хомута (точка на оси стойки)</param>
    ''' <param name="angleSeam">направление шва/ушков в плане, рад (0 — вдоль +X)</param>
    ''' <returns>Список ObjectId: (0) — хомут, далее — болты. Пустой список при ошибке.</returns>
    Public Shared Function CreateClampFence(
        db As Database,
        typePost As TypePostClamp,
        sizePost As Double,
        widthClamp As Double,
        thickness As Double,
        gap As Double,
        boltDiameter As Double,
        boolTwoSides As Boolean,
        basePoint As Point3d,
        angleSeam As Double) As List(Of ObjectId)

        Dim listId As New List(Of ObjectId)
        'проверка параметров
        If db Is Nothing OrElse sizePost <= 0 OrElse widthClamp <= 0 OrElse thickness <= 0 OrElse boltDiameter <= 0 Then
            Return listId
        End If
        If gap < 0 Then gap = 0

        'зазор между половинками хомута (фиксированный, мм)
        Const halfsGap As Double = 2.0
        Dim halfH As Double = (widthClamp - halfsGap) / 2.0
        If halfH <= 0 Then Return listId

        'внутренний/наружный полуразмер (радиус) ленты (локально, шов к +X, центр в начале координат)
        Dim ai As Double = sizePost / 2.0 + gap
        Dim ao As Double = ai + thickness
        'ушко-пластина: врастает в ленту на earEmbed, выступает наружу на earLen
        Dim earLen As Double = sizePost * 0.63
        Dim earWidth As Double = 4.0 * thickness
        Dim earEmbed As Double = 0.5 * thickness
        Dim holeRadius As Double = boltDiameter * 0.5 * 1.15
        'болт (гайка уменьшена)
        Dim headThick As Double = boltDiameter * 0.66
        Dim headRadius As Double = boltDiameter * 0.82
        Dim nutThick As Double = boltDiameter * 0.7
        Dim nutRadius As Double = boltDiameter * 0.62
        'оси половинок по Z
        Dim zc1 As Double = halfsGap / 2.0 + halfH / 2.0
        Dim zc2 As Double = -zc1

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim clamp As Solid3d = Nothing

            '1. кольца двух половинок ленты вокруг сечения
            For Each zc As Double In New Double() {zc1, zc2}
                Dim bandCenter As New Point3d(0, 0, zc)
                Dim ring As Solid3d
                If typePost = TypePostClamp.Round Then
                    ring = CreateCylSolid(ao, halfH, bandCenter, Vector3d.ZAxis)
                    Dim innerCyl As Solid3d = CreateCylSolid(ai, halfH + 2.0, bandCenter, Vector3d.ZAxis)
                    ring.BooleanOperation(BooleanOperationType.BoolSubtract, innerCyl)
                Else
                    ring = CreateBoxSolid(bandCenter, 2.0 * ao, 2.0 * ao, halfH)
                    Dim innerBox As Solid3d = CreateBoxSolid(bandCenter, 2.0 * ai, 2.0 * ai, halfH + 2.0)
                    ring.BooleanOperation(BooleanOperationType.BoolSubtract, innerBox)
                End If
                If clamp Is Nothing Then
                    clamp = ring
                Else
                    clamp.BooleanOperation(BooleanOperationType.BoolUnite, ring)
                End If
            Next

            '2. ушки, отверстия и болты на сторонах шва
            Dim listBoltSolid As New List(Of Solid3d)
            Dim listSides As New List(Of Integer) From {1}
            If boolTwoSides Then listSides.Add(-1)

            For Each sideSign As Integer In listSides
                'ушко-пластина в каждой половинке
                Dim u1 As Double = ao - earEmbed
                Dim u2 As Double = ao + earLen
                For Each zc As Double In New Double() {zc1, zc2}
                    Dim ear As Solid3d = CreateBoxSolid(
                        New Point3d((u1 + u2) / 2.0, 0, zc),
                        u2 - u1, earWidth, halfH)
                    clamp.BooleanOperation(BooleanOperationType.BoolUnite, ear)
                Next

                '3. сквозное отверстие под болт (вдоль u, сквозь обе половинки)
                Dim hole As Solid3d = CreateCylSolid(
                    holeRadius, widthClamp + 4.0,
                    New Point3d((u1 + u2) / 2.0, 0, 0), New Vector3d(sideSign, 0, 0))
                clamp.BooleanOperation(BooleanOperationType.BoolSubtract, hole)

                '4. болт (отдельное тело: стержень + головка + гайка)
                Dim xShankEnd As Double = sideSign * (ao - earEmbed - nutThick)
                Dim xHeadFace As Double = sideSign * (ao + earLen)
                Dim shank As Solid3d = CreateCylSolid(
                    boltDiameter / 2.0, Math.Abs(xHeadFace - xShankEnd),
                    New Point3d((xShankEnd + xHeadFace) / 2.0, 0, 0), New Vector3d(sideSign, 0, 0))
                Dim head As Solid3d = CreateHexSolid(
                    headRadius, headThick, New Point3d(sideSign * (ao + earLen + headThick / 2.0), 0, 0),
                    New Vector3d(sideSign, 0, 0))
                Dim nut As Solid3d = CreateHexSolid(
                    nutRadius, nutThick, New Point3d(sideSign * (ao - earEmbed - nutThick / 2.0), 0, 0),
                    New Vector3d(sideSign, 0, 0))
                shank.BooleanOperation(BooleanOperationType.BoolUnite, head)
                shank.BooleanOperation(BooleanOperationType.BoolUnite, nut)
                listBoltSolid.Add(shank)
            Next

            '5. перенос сборки в точку вставки с поворотом шва
            Dim xform As Matrix3d =
                Matrix3d.Displacement(basePoint - Point3d.Origin) *
                Matrix3d.Rotation(angleSeam, Vector3d.ZAxis, Point3d.Origin)
            clamp.TransformBy(xform)
            Dim btr As BlockTableRecord = tr.GetObject(db.CurrentSpaceId, OpenMode.ForWrite)
            btr.AppendEntity(clamp)
            tr.AddNewlyCreatedDBObject(clamp, True)
            SetFenceXData(tr, clamp, "Хомут стойки ограждения", "", New Dictionary(Of String, String))
            listId.Add(clamp.ObjectId)
            For Each boltSolid As Solid3d In listBoltSolid
                boltSolid.TransformBy(xform)
                btr.AppendEntity(boltSolid)
                tr.AddNewlyCreatedDBObject(boltSolid, True)
                SetFenceXData(tr, boltSolid, "Болт крепления хомута стойки ограждения", "", New Dictionary(Of String, String))
                listId.Add(boltSolid.ObjectId)
            Next

            tr.Commit()
        End Using
        Return listId
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'команда: отрисовка хомута вокруг стойки (по запросу размеров, точки вставки и направления шва)
    ''' <summary>Команда интерактивного построения хомута: запрашивает тип и размеры стойки, параметры ленты и болта, количество сторон с ушками, точку и направление шва.</summary>
    <CommandMethod("DrawClampFence")>
    Public Sub DrawClampFence()
        Dim acDoc As Document = Application.DocumentManager.MdiActiveDocument
        Dim ed As Editor = acDoc.Editor
        Dim db As Database = acDoc.Database
        'тип стойки
        Dim typePost As TypePostClamp = TypePostClamp.Square
        Dim pko As New PromptKeywordOptions(vbLf & "Тип стойки [Квадратная/Круглая] <Квадратная>: ")
        pko.Keywords.Add("Квадратная")
        pko.Keywords.Add("Круглая")
        pko.AllowNone = True
        Dim pkr As PromptResult = ed.GetKeywords(pko)
        If pkr.Status <> PromptStatus.OK AndAlso pkr.Status <> PromptStatus.None Then Exit Sub
        If pkr.Status = PromptStatus.OK AndAlso pkr.StringResult = "Круглая" Then typePost = TypePostClamp.Round
        'размеры
        Dim sizePost As Double = AskPositiveDouble(ed, If(typePost = TypePostClamp.Round,
            "Диаметр стойки", "Сторона сечения стойки"), 0)
        If sizePost <= 0 Then Exit Sub
        Dim widthClamp As Double = AskPositiveDouble(ed, "Ширина хомута вдоль стойки", 40)
        If widthClamp <= 0 Then Exit Sub
        Dim thickness As Double = AskPositiveDouble(ed, "Толщина металла", 2)
        If thickness <= 0 Then Exit Sub
        Dim gap As Double = AskPositiveDouble(ed, "Зазор между стойкой и хомутом", 1)
        If gap <= 0 Then Exit Sub
        Dim boltDiameter As Double = AskPositiveDouble(ed, "Диаметр болта", 8)
        If boltDiameter <= 0 Then Exit Sub
        'число сторон с ушками
        Dim boolTwoSides As Boolean = False
        Dim pkoSides As New PromptKeywordOptions(vbLf & "Ушки [Одна сторона/Две стороны] <Одна сторона>: ")
        pkoSides.Keywords.Add("Одна")
        pkoSides.Keywords.Add("Две")
        pkoSides.AllowNone = True
        Dim pkrSides As PromptResult = ed.GetKeywords(pkoSides)
        If pkrSides.Status <> PromptStatus.OK AndAlso pkrSides.Status <> PromptStatus.None Then Exit Sub
        If pkrSides.Status = PromptStatus.OK AndAlso pkrSides.StringResult = "Две" Then boolTwoSides = True
        'точка вставки и направление шва
        Dim ppr As PromptPointResult = ed.GetPoint(vbLf & "Точка вставки (центр хомута на оси стойки): ")
        If ppr.Status <> PromptStatus.OK Then Exit Sub
        Dim basePoint As Point3d = ppr.Value
        Dim pdo As New PromptPointOptions(vbLf & "Направление шва (вторая точка): ")
        pdo.UseBasePoint = True
        pdo.BasePoint = basePoint
        Dim pdr As PromptPointResult = ed.GetPoint(pdo)
        If pdr.Status <> PromptStatus.OK Then Exit Sub
        Dim angleSeam As Double = Math.Atan2(pdr.Value.Y - basePoint.Y, pdr.Value.X - basePoint.X)

        Dim listId As List(Of ObjectId) = CreateClampFence(db, typePost, sizePost, widthClamp,
                                                           thickness, gap, boltDiameter, boolTwoSides,
                                                           basePoint, angleSeam)
        If listId.Count > 0 Then
            ed.WriteMessage(vbLf & "Хомут создан. Болтов: " & (listId.Count - 1).ToString)
        Else
            ed.WriteMessage(vbLf & "Не удалось построить хомут — проверьте параметры.")
        End If
    End Sub

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'запрос положительного числа с значением по умолчанию (Enter). Возвращает -1 при отмене
    ''' <summary>Запрашивает у пользователя числовое значение с подсказкой и значением по умолчанию; возвращает введённое положительное число либо отрицательное/нулевое значение при отмене или неверном вводе.</summary>
    Private Shared Function AskPositiveDouble(ByVal ed As Editor, ByVal prompt As String, ByVal defaultValue As Double) As Double
        Dim pdo As New PromptDoubleOptions(vbLf & prompt & If(defaultValue > 0, " <" & defaultValue.ToString() & ">", "") & ": ")
        pdo.AllowNegative = False
        pdo.AllowZero = False
        If defaultValue > 0 Then
            pdo.DefaultValue = defaultValue
            pdo.UseDefaultValue = True
        End If
        Dim pdr As PromptDoubleResult = ed.GetDouble(pdo)
        If pdr.Status <> PromptStatus.OK Then Return -1
        Return pdr.Value
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'параллелепипед с центром в заданной точке
    ''' <summary>Создаёт прямоугольное 3D-тело заданных размеров, переносит его центр в указанную точку и возвращает Solid3d.</summary>
    Private Shared Function CreateBoxSolid(ByVal center As Point3d, ByVal sizeX As Double,
                                           ByVal sizeY As Double, ByVal sizeZ As Double) As Solid3d
        Dim solid As New Solid3d()
        solid.CreateBox(sizeX, sizeY, sizeZ)
        solid.TransformBy(Matrix3d.Displacement(center - Point3d.Origin))
        Return solid
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'цилиндр с центром в заданной точке, ось — заданный вектор
    ''' <summary>Создаёт цилиндрическое 3D-тело заданного радиуса и высоты, центрированное в точке и ориентированное вдоль заданного вектора.</summary>
    Private Shared Function CreateCylSolid(ByVal radius As Double, ByVal height As Double,
                                           ByVal center As Point3d, ByVal axis As Vector3d) As Solid3d
        Dim solid As New Solid3d()
        solid.CreateFrustum(height, radius, radius, radius)
        solid.TransformBy(RotationFromZ(axis))
        solid.TransformBy(Matrix3d.Displacement(center - Point3d.Origin))
        Return solid
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'шестигранная призма с центром в заданной точке, ось — заданный вектор
    ''' <summary>Создаёт шестигранное призматическое 3D-тело заданного радиуса и высоты, устанавливает его в точку и ориентирует вдоль заданной оси.</summary>
    Private Shared Function CreateHexSolid(ByVal radius As Double, ByVal height As Double,
                                           ByVal center As Point3d, ByVal axis As Vector3d) As Solid3d
        Dim solid As New Solid3d()
        solid.CreatePyramid(height, 6, radius, radius)
        solid.TransformBy(RotationFromZ(axis))
        solid.TransformBy(Matrix3d.Displacement(center - Point3d.Origin))
        Return solid
    End Function

    '/////////////////////////////////////////////////////////////////////////////////////////////////////////
    'матрица поворота, переводящая ось +Z на заданное направление
    ''' <summary>Строит матрицу поворота, переводящую вертикальную ось Z в заданное направление; используется для ориентации цилиндрических и шестигранных деталей.</summary>
    Private Shared Function RotationFromZ(ByVal target As Vector3d) As Matrix3d
        Dim zAxis As Vector3d = Vector3d.ZAxis
        Dim t As Vector3d = target.GetNormal()
        Dim dot As Double = zAxis.DotProduct(t)
        If dot > 0.999999 Then Return Matrix3d.Identity
        If dot < -0.999999 Then Return Matrix3d.Rotation(Math.PI, Vector3d.XAxis, Point3d.Origin)
        Dim axis As Vector3d = zAxis.CrossProduct(t)
        Return Matrix3d.Rotation(Math.Acos(dot), axis, Point3d.Origin)
    End Function

End Class
