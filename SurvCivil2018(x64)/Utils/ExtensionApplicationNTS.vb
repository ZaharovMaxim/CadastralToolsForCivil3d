Imports Autodesk.AutoCAD.Runtime
Imports NetTopologySuite
Imports NetTopologySuite.Geometries

'Инициализация NetTopologySuite при загрузке плагина.
'Статические конструкторы Geometry/GeometryFactory (NtsGeometryServices.Instance, Lazy)
'отрабатывают сейчас, в момент когда поток гарантированно не прерывается.
'Иначе при первом обращении к NTS (например в AddUserKounterObject) прерывание потока
'(остановка в отладчике, выгрузка сборки) приводит к необратимому TypeInitializationException
'до перезагрузки плагина/сессии AutoCAD.
Public Class ExtensionApplicationNTS
    Implements IExtensionApplication

    Public Sub Initialize() Implements IExtensionApplication.Initialize
        Try
            Dim services As NtsGeometryServices = NtsGeometryServices.Instance
            Dim gf As GeometryFactory = services.CreateGeometryFactory()
            Dim pt As Point = gf.CreatePoint(New Coordinate(0, 0))
            GC.KeepAlive(pt)
        Catch ex As System.Exception
            'не критично: NTS проинициализируется при первом реальном обращении
        End Try
    End Sub

    Public Sub Terminate() Implements IExtensionApplication.Terminate
    End Sub
End Class
