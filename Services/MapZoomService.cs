using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using ArcGIS.Core.Geometry;
using ArcGIS.Desktop.Framework.Threading.Tasks;
using ArcGIS.Desktop.Mapping;

namespace SVT_UN.Services
{
    public sealed class ZoomResult
    {
        public bool Ok { get; set; }
        public bool HasBasemap { get; set; }
        public double CenterLon { get; set; }
        public double CenterLat { get; set; }
    }

    public static class MapZoomService
    {
        private static IDisposable _zoomHaloOverlay;
        private static IDisposable _zoomPinOverlay;
        private static IDisposable _tablePointsOverlay;
        private static IDisposable _tableBoxesOverlay;

        private static bool HasBasemap(Map map)
        {
            if (map == null) return false;
            return map.GetLayersAsFlattenedList().Any(l =>
                l is TiledServiceLayer ||
                l.GetType().Name.Contains("Basemap", StringComparison.OrdinalIgnoreCase) ||
                l.GetType().Name.Contains("Tile", StringComparison.OrdinalIgnoreCase));
        }

        private static void DisposeHandle(ref IDisposable handle)
        {
            try { handle?.Dispose(); } catch { }
            handle = null;
        }

        public static Task<bool> ZoomToWgs84BoundsAsync(double[] bounds, double pointPadDeg = 0.002)
        {
            return ZoomAndPinWgs84BoundsAsync(bounds, pointPadDeg).ContinueWith(t => t.Result.Ok);
        }

        public static Task<ZoomResult> ZoomAndPinWgs84BoundsAsync(double[] bounds, double pointPadDeg = 0.002)
        {
            if (bounds == null || (bounds.Length != 2 && bounds.Length != 4))
                return Task.FromResult(new ZoomResult { Ok = false });

            double minLon = bounds[0];
            double minLat = bounds[1];
            double maxLon = bounds.Length == 4 ? bounds[2] : bounds[0];
            double maxLat = bounds.Length == 4 ? bounds[3] : bounds[1];
            double centerLon = (minLon + maxLon) * 0.5;
            double centerLat = (minLat + maxLat) * 0.5;
            bool isPoint = Math.Abs(maxLon - minLon) < 1e-6 && Math.Abs(maxLat - minLat) < 1e-6;

            if (Math.Abs(maxLon - minLon) < 1e-6)
            {
                minLon -= pointPadDeg;
                maxLon += pointPadDeg;
            }
            if (Math.Abs(maxLat - minLat) < 1e-6)
            {
                minLat -= pointPadDeg;
                maxLat += pointPadDeg;
            }

            return QueuedTask.Run(() =>
            {
                DisposeHandle(ref _zoomHaloOverlay);
                DisposeHandle(ref _zoomPinOverlay);

                var mv = MapView.Active;
                if (mv?.Map == null) return new ZoomResult { Ok = false };

                var targetSr = mv.Map.SpatialReference ?? SpatialReferences.WGS84;
                var env4326 = EnvelopeBuilderEx.CreateEnvelope(minLon, minLat, maxLon, maxLat, SpatialReferences.WGS84);
                var projected = GeometryEngine.Instance.Project(env4326, targetSr) as Envelope;
                if (projected == null) return new ZoomResult { Ok = false };

                var center4326 = MapPointBuilderEx.CreateMapPoint(centerLon, centerLat, SpatialReferences.WGS84);
                var centerProj = GeometryEngine.Instance.Project(center4326, targetSr) as MapPoint;

                if (isPoint && centerProj != null)
                {
                    var haloColor = ColorFactory.Instance.CreateRGBColor(220, 38, 38, 25);
                    var pinColor = ColorFactory.Instance.CreateRGBColor(220, 38, 38, 100);
                    var haloSym = SymbolFactory.Instance.ConstructPointSymbol(haloColor, 22, SimpleMarkerStyle.Circle).MakeSymbolReference();
                    var pinSym = SymbolFactory.Instance.ConstructPointSymbol(pinColor, 10, SimpleMarkerStyle.Circle).MakeSymbolReference();
                    _zoomHaloOverlay = mv.AddOverlay(centerProj, haloSym);
                    _zoomPinOverlay = mv.AddOverlay(centerProj, pinSym);
                }
                else
                {
                    var poly = PolygonBuilderEx.CreatePolygon(projected, targetSr);
                    var fill = ColorFactory.Instance.CreateRGBColor(0, 82, 204, 15);
                    var stroke = SymbolFactory.Instance.ConstructStroke(
                        ColorFactory.Instance.CreateRGBColor(220, 38, 38, 100),
                        2.5,
                        SimpleLineStyle.Solid);
                    var polySym = SymbolFactory.Instance.ConstructPolygonSymbol(fill, SimpleFillStyle.Solid, stroke).MakeSymbolReference();
                    _zoomHaloOverlay = mv.AddOverlay(poly, polySym);
                    if (centerProj != null)
                    {
                        var pinSym = SymbolFactory.Instance.ConstructPointSymbol(
                            ColorFactory.Instance.CreateRGBColor(220, 38, 38, 100),
                            8,
                            SimpleMarkerStyle.Circle).MakeSymbolReference();
                        _zoomPinOverlay = mv.AddOverlay(centerProj, pinSym);
                    }
                }

                var expanded = projected.Expand(1.35, 1.35, true);
                var ok = mv.ZoomTo(expanded, TimeSpan.FromMilliseconds(450));
                return new ZoomResult
                {
                    Ok = ok,
                    HasBasemap = HasBasemap(mv.Map),
                    CenterLon = centerLon,
                    CenterLat = centerLat,
                };
            });
        }

        public static Task<(int PlottedCount, bool HasBasemap)> PlotTableBoundsAsync(IEnumerable<double[]> boundsList, double pointPadDeg = 0.002)
        {
            if (boundsList == null)
                return Task.FromResult((0, false));

            var centers = new List<(double Lon, double Lat)>();
            double minLon = double.PositiveInfinity;
            double minLat = double.PositiveInfinity;
            double maxLon = double.NegativeInfinity;
            double maxLat = double.NegativeInfinity;

            foreach (var b in boundsList)
            {
                if (b == null || (b.Length != 2 && b.Length != 4)) continue;
                double bMinLon = b[0];
                double bMinLat = b[1];
                double bMaxLon = b.Length == 4 ? b[2] : b[0];
                double bMaxLat = b.Length == 4 ? b[3] : b[1];
                if (double.IsNaN(bMinLon) || double.IsNaN(bMinLat) || double.IsNaN(bMaxLon) || double.IsNaN(bMaxLat)) continue;

                centers.Add(((bMinLon + bMaxLon) * 0.5, (bMinLat + bMaxLat) * 0.5));
                if (bMinLon < minLon) minLon = bMinLon;
                if (bMinLat < minLat) minLat = bMinLat;
                if (bMaxLon > maxLon) maxLon = bMaxLon;
                if (bMaxLat > maxLat) maxLat = bMaxLat;
                if (centers.Count >= 5000) break;
            }

            if (centers.Count == 0)
                return Task.FromResult((0, false));

            if (Math.Abs(maxLon - minLon) < 1e-6)
            {
                minLon -= pointPadDeg;
                maxLon += pointPadDeg;
            }
            if (Math.Abs(maxLat - minLat) < 1e-6)
            {
                minLat -= pointPadDeg;
                maxLat += pointPadDeg;
            }

            return QueuedTask.Run(() =>
            {
                DisposeHandle(ref _tablePointsOverlay);
                DisposeHandle(ref _tableBoxesOverlay);

                var mv = MapView.Active;
                if (mv?.Map == null) return (0, false);

                var targetSr = mv.Map.SpatialReference ?? SpatialReferences.WGS84;
                var pts4326 = centers
                    .Select(c => MapPointBuilderEx.CreateMapPoint(c.Lon, c.Lat, SpatialReferences.WGS84))
                    .ToList();
                var mp4326 = MultipointBuilderEx.CreateMultipoint(pts4326, SpatialReferences.WGS84);
                var mpProj = GeometryEngine.Instance.Project(mp4326, targetSr) as Multipoint;
                if (mpProj != null)
                {
                    var blueSym = SymbolFactory.Instance.ConstructPointSymbol(
                        ColorFactory.Instance.CreateRGBColor(0, 82, 204, 95),
                        7.5,
                        SimpleMarkerStyle.Circle).MakeSymbolReference();
                    _tablePointsOverlay = mv.AddOverlay(mpProj, blueSym);
                }

                var union4326 = EnvelopeBuilderEx.CreateEnvelope(minLon, minLat, maxLon, maxLat, SpatialReferences.WGS84);
                var unionProj = GeometryEngine.Instance.Project(union4326, targetSr) as Envelope;
                if (unionProj != null)
                    mv.ZoomTo(unionProj.Expand(1.25, 1.25, true), TimeSpan.FromMilliseconds(450));

                return (centers.Count, HasBasemap(mv.Map));
            });
        }

        public static Task ClearAllOverlaysAsync()
        {
            return QueuedTask.Run(() =>
            {
                DisposeHandle(ref _zoomHaloOverlay);
                DisposeHandle(ref _zoomPinOverlay);
                DisposeHandle(ref _tablePointsOverlay);
                DisposeHandle(ref _tableBoxesOverlay);
            });
        }
    }
}
