Imports Autodesk.AutoCAD.Runtime
Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD

Public Class CreateDWGObject
    Private _db As Database = Nothing
    Public Sub New(ByRef DBDrawing As Database)
        _db = DBDrawing
    End Sub

    Public Property DBDrawing As Database
        Get
            Return _db
        End Get
        Set(value As Database)
            _db = value
        End Set
    End Property
    '==================================================================================================
    'МУЛЬТИВЫНОСКА       
    '==================================================================================================
    'функция вставляет мультивыноску в чертеж (точка вставки, текст, смещениеX, смещениеY,) новая версия
    Public Function createLeader(ByVal firstVertex As Point3d, ByVal contextText As String, Optional lastVertex As Point3d = Nothing, Optional ByVal idStyleMLeader As ObjectId = Nothing, Optional ByVal NameLayer As String = "0", Optional ByVal M As Double = 1, Optional ByVal StyleTextID As ObjectId = Nothing, Optional ByVal IndexColorText As Double = -1, Optional ByVal Background As Boolean = True) As MLeader
        createLeader = Nothing
        Dim myMLeaderId As ObjectId = ObjectId.Null
        If IsNothing(DBDrawing) = False Then
            Try
                Using acTrans As Transaction = DBDrawing.TransactionManager.StartTransaction()
                    Dim acBlkTbl As BlockTable = acTrans.GetObject(DBDrawing.BlockTableId, OpenMode.ForRead)
                    Dim acBlkTblRec As BlockTableRecord = acTrans.GetObject(acBlkTbl(BlockTableRecord.ModelSpace), OpenMode.ForWrite)
                    Dim mlStyles As DBDictionary = acTrans.GetObject(DBDrawing.MLeaderStyleDictionaryId, OpenMode.ForRead)
                    Dim myleaderStyleId As ObjectId = DBDrawing.MLeaderstyle
                    Dim mlstyle As MLeaderStyle = TryCast(acTrans.GetObject(myleaderStyleId, OpenMode.ForRead), MLeaderStyle)
                    'создаем новый MLeader
                    Dim myMLeader As MLeader = New MLeader()
                    myMLeader.SetDatabaseDefaults()
                    myMLeaderId = myMLeader.ObjectId
                    'назначаем стиль
                    If IsNothing(idStyleMLeader) = False Then
                        If idStyleMLeader.IsNull = False Then
                            If mlStyles.Contains(idStyleMLeader) = True Then
                                myMLeader.MLeaderStyle = idStyleMLeader
                                mlstyle = TryCast(acTrans.GetObject(idStyleMLeader, OpenMode.ForRead), MLeaderStyle)
                            End If
                        End If
                    End If
                    'назначаем положение
                    Dim myMText As MText = TryCast(mlstyle.DefaultMText.Clone(), MText)
                    Dim leaderIndex As Integer = myMLeader.AddLeader()
                    Dim leaderLineIndex As Integer = myMLeader.AddLeaderLine(leaderIndex)
                    If lastVertex.X = 0 And lastVertex.Y = 0 And lastVertex.Z = 0 Then
                        myMLeader.AddFirstVertex(leaderLineIndex, firstVertex)
                        myMLeader.RemoveLeaderLine(leaderLineIndex)
                        myMText.Location = firstVertex
                    Else
                        myMLeader.AddFirstVertex(leaderLineIndex, firstVertex)
                        myMLeader.AddLastVertex(leaderLineIndex, lastVertex)
                    End If
                    'назначаем содержимое
                    If myMText IsNot Nothing Then
                        If IsNothing(StyleTextID) = False Then
                            If StyleTextID.IsNull = False Then
                                Dim acTextStyleTbl As TextStyleTable = acTrans.GetObject(DBDrawing.TextStyleTableId, OpenMode.ForRead)
                                If acTextStyleTbl.Has(StyleTextID) = True Then
                                    Dim acTextStyleRec As TextStyleTableRecord = acTrans.GetObject(StyleTextID, OpenMode.ForRead)
                                    myMText.TextStyleId = StyleTextID
                                End If
                            End If
                        End If
                        myMLeader.ContentType = ContentType.MTextContent
                        myMText.Contents = contextText
                        myMText.TextHeight = myMText.TextHeight * M
                        myMLeader.MText = myMText
                        'характеристики текста
                        If IndexColorText > -1 Then
                            myMText.ColorIndex = IndexColorText
                        End If
                        myMText.BackgroundFill = Background
                    End If
                    Dim acLyrTbl As LayerTable = acTrans.GetObject(DBDrawing.LayerTableId, OpenMode.ForRead)
                    If acLyrTbl.Has(NameLayer) = True Then
                        myMLeader.Layer = NameLayer
                    End If
                    myMLeader.ArrowSize = myMLeader.ArrowSize * M
                    createLeader = myMLeader
                    acBlkTblRec.AppendEntity(myMLeader)
                    acTrans.AddNewlyCreatedDBObject(myMLeader, True)
                    acTrans.Commit()
                End Using
            Catch ex As Autodesk.AutoCAD.Runtime.Exception
            End Try
        End If
    End Function

    '==================================================================================================
    'БЛОКИ
    '==================================================================================================
    'вставка в Чертеж блока с атрибутами точки
    Public Shared Function CreateBlock(ByVal insertPosition As Point3d, ByVal styleBlock As StyleCadastralBlock, ByVal listAttributes As List(Of StyleCadastralAttributeBlock)) As BlockReference

        If styleBlock Is Nothing Then Return Nothing

        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return Nothing
        Dim db As Database = doc.Database

        Using tr As Transaction = doc.TransactionManager.StartTransaction()
            Try
                Dim bt As BlockTable = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
                If String.IsNullOrWhiteSpace(styleBlock.NameBlock) OrElse Not bt.Has(styleBlock.NameBlock) Then
                    tr.Abort()
                    Return Nothing
                End If

                Dim blockId As ObjectId = bt(styleBlock.NameBlock)
                Dim br As New BlockReference(insertPosition, blockId)

                br.Layer = styleBlock.NameLayer
                br.ScaleFactors = New Scale3d(styleBlock.ScaleBlock, styleBlock.ScaleBlock, styleBlock.ScaleBlock)
                br.ColorIndex = styleBlock.Color
                br.LinetypeScale = styleBlock.ScaleTypeLine
                br.Linetype = styleBlock.TypeLine
                br.LineWeight = styleBlock.WeightLine

                Dim curSpace As BlockTableRecord = DirectCast(tr.GetObject(db.CurrentSpaceId, OpenMode.ForWrite), BlockTableRecord)
                curSpace.AppendEntity(br)
                tr.AddNewlyCreatedDBObject(br, True)

                ' --- Атрибуты ---
                Dim btrDef As BlockTableRecord = DirectCast(tr.GetObject(blockId, OpenMode.ForRead), BlockTableRecord)
                If btrDef.HasAttributeDefinitions Then
                    For Each id As ObjectId In btrDef
                        Dim ad As AttributeDefinition = TryCast(tr.GetObject(id, OpenMode.ForRead), AttributeDefinition)
                        If ad Is Nothing Then Continue For

                        ' Ищем пользовательское значение по тегу
                        Dim userAttrib As StyleCadastralAttributeBlock = Nothing
                        If listAttributes IsNot Nothing Then
                            For Each ua In listAttributes
                                If String.Equals(ua.TagAttribute, ad.Tag, StringComparison.OrdinalIgnoreCase) Then
                                    userAttrib = ua
                                    Exit For
                                End If
                            Next
                        End If

                        ' Если для этого атрибута нет данных — не создаём ссылку
                        If userAttrib Is Nothing Then Continue For

                        Dim ar As New AttributeReference()
                        ar.SetAttributeFromBlock(ad, br.BlockTransform)
                        ar.Layer = "0"
                        ar.TextString = If(userAttrib.TextStringAttribute, String.Empty)
                        'ar.Visible = userAttrib.VisibleAttribute

                        ' Локальные координаты внутри блока -> WCS
                        Dim ptWcs As New Point3d(userAttrib.XAttribute, userAttrib.YAttribute, 0)

                        If userAttrib.VisibleAttribute Then
                            ar.Oblique = userAttrib.RotationAttribute
                            ar.Height = userAttrib.HeightAttribute
                            ar.ColorIndex = userAttrib.ColorAttribute

                            If userAttrib.HorizontalAlignment = 1 Then
                                ar.HorizontalMode = TextHorizontalMode.TextLeft
                            Else
                                ar.HorizontalMode = TextHorizontalMode.TextRight
                            End If

                            If userAttrib.VerticalAlignment = 1 Then
                                ar.VerticalMode = TextVerticalMode.TextBottom
                            Else
                                ar.VerticalMode = TextVerticalMode.TextTop
                            End If

                            ar.Position = ptWcs
                            ar.AlignmentPoint = ptWcs
                        Else
                            ar.Position = ptWcs
                        End If

                        br.AttributeCollection.AppendAttribute(ar)
                        tr.AddNewlyCreatedDBObject(ar, True)
                    Next
                End If

                tr.Commit()
                Return br

            Catch ex As System.Exception
                tr.Abort()
                Return Nothing
            End Try
        End Using
    End Function

    '====================================================================================================
    '3d моделирование
    '====================================================================================================
    ''' <summary>
    ''' Создаёт Solid3d путём вытягивания круглого профиля вдоль заданной полилинии.
    ''' </summary>
    ''' <param name="pathPolyline">Траектория (исходная полилиния).</param>
    ''' <param name="radius">Радиус сечения.</param>
    ''' <returns>Новый Solid3d, ещё не добавленный в чертёж.</returns>
    Public Function CreateSweptSolidAlongPolyline(pathPolyline As Polyline, radius As Double) As Solid3d
        ' 1. Создаём круглый профиль в начале траектории.
        ' Точка центра — первая вершина полилинии.
        Dim sweptSolid As Solid3d = Nothing
        Try
            Dim startPoint As Point3d = pathPolyline.StartPoint
            Dim profileCircle As New Circle(startPoint, Vector3d.ZAxis, radius)
            ' 2. Настраиваем опции вытягивания.
            Dim optBuilder As New SweepOptionsBuilder()
            ' Обязательно: выравнивать профиль по пути, иначе результат будет непредсказуемым.
            optBuilder.Align = SweepOptionsAlignOption.AlignSweepEntityToPath
            Dim sweepOpts As SweepOptions = optBuilder.ToSweepOptions()
            ' 3. Создаём Solid3d.
            sweptSolid = New Solid3d()
            sweptSolid.CreateSweptSolid(profileCircle, pathPolyline, sweepOpts)
            ' Профиль больше не нужен — освобождаем память.
            profileCircle.Dispose()
        Catch ex As Autodesk.AutoCAD.Runtime.Exception
            sweptSolid = Nothing
        End Try

        Return sweptSolid
    End Function
End Class
