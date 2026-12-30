using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using ArcGIS.Core.CIM;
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

    public sealed class PlotItem
    {
        public double[] Bounds { get; set; }
        public string GroupKey { get; set; }
        public string SortKey { get; set; }
        public int RowOrder { get; set; }
    }

    public sealed class PlotTableResult
    {
        public int PointCount { get; set; }
        public int LineCount { get; set; }
        public int GroupCount { get; set; }
        public bool HasBasemap { get; set; }
    }

    public static class MapZoomService
    {
        private static IDisposable _zoomHaloOverlay;
        private static IDisposable _zoomPinOverlay;
        private static readonly List<IDisposable> _tableOverlays = new List<IDisposable>();

        private static readonly (double R, double G, double B)[] FeederPalette =
        {
            (0, 82, 204),    // Electric Blue
            (13, 148, 136),  // Teal
            (217, 119, 6),   // Amber
            (124, 58, 237),  // Violet
            (225, 29, 72),   // Rose
            (5, 150, 105),   // Emerald
            (37, 99, 235),   // Azure
            (234, 88, 12),   // Orange
        };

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

        private static void DisposeTableOverlays()
        {
            foreach (var h in _tableOverlays)
            {
                try { h?.Dispose(); } catch { }
            }
            _tableOverlays.Clear();
        }

        /// <summary>Builds a modern circle marker without Pro's heavy black default outline.</summary>
        private static CIMSymbolReference BuildModernCircleSymbol(
            CIMColor fillColor,
            double size,
            CIMColor outlineColor = null,
            double outlineWidth = 0)
        {
            var marker = SymbolFactory.Instance.ConstructMarker(fillColor, size, SimpleMarkerStyle.Circle) as CIMVectorMarker;
            if (marker?.MarkerGraphics != null)
            {
                var fill = SymbolFactory.Instance.ConstructSolidFill(fillColor);
                var stroke = (outlineColor != null && outlineWidth > 0)
                    ? SymbolFactory.Instance.ConstructStroke(outlineColor, outlineWidth, SimpleLineStyle.Solid)
                    : SymbolFactory.Instance.ConstructStroke(ColorFactory.Instance.CreateRGBColor(0, 0, 0, 0), 0, SimpleLineStyle.Null);

                foreach (var mg in marker.MarkerGraphics)
                    mg.Symbol = SymbolFactory.Instance.ConstructPolygonSymbol(fill, stroke);

                return SymbolFactory.Instance.ConstructPointSymbol(marker).MakeSymbolReference();
            }
            return SymbolFactory.Instance.ConstructPointSymbol(fillColor, size, SimpleMarkerStyle.Circle).MakeSymbolReference();
        }

        private static int CompareNatural(string a, string b, int orderA, int orderB)
        {
            a = (a ?? "").Trim();
            b = (b ?? "").Trim();
            if (double.TryParse(a, NumberStyles.Float, CultureInfo.InvariantCulture, out double da) &&
                double.TryParse(b, NumberStyles.Float, CultureInfo.InvariantCulture, out double db))
            {
                int cmpNum = da.CompareTo(db);
                if (cmpNum != 0) return cmpNum;
            }

            if (a.Length > 0 && b.Length > 0)
            {
                var ta = Regex.Matches(a, @"\d+|\D+");
                var tb = Regex.Matches(b, @"\d+|\D+");
                int n = Math.Min(ta.Count, tb.Count);
                for (int i = 0; i < n; i++)
                {
                    var sa = ta[i].Value;
                    var sb = tb[i].Value;
                    if (long.TryParse(sa, out long la) && long.TryParse(sb, out long lb))
                    {
                        int c = la.CompareTo(lb);
                        if (c != 0) return c;
                    }
                    else
                    {
                        int c = StringComparer.OrdinalIgnoreCase.Compare(sa, sb);
                        if (c != 0) return c;
                    }
                }
                int lenCmp = ta.Count.CompareTo(tb.Count);
                if (lenCmp != 0) return lenCmp;
            }
            else if (a.Length != b.Length)
            {
                return b.Length.CompareTo(a.Length); // non-empty sorts before empty
            }
            return orderA.CompareTo(orderB);
        }

        private static double HaversineKm(double lon1, double lat1, double lon2, double lat2)
        {
            const double R = 6371.0;
            double dLat = (lat2 - lat1) * Math.PI / 180.0;
            double dLon = (lon2 - lon1) * Math.PI / 180.0;
            double a = Math.Sin(dLat * 0.5) * Math.Sin(dLat * 0.5) +
                       Math.Cos(lat1 * Math.PI / 180.0) * Math.Cos(lat2 * Math.PI / 180.0) *
                       Math.Sin(dLon * 0.5) * Math.Sin(dLon * 0.5);
            return 2.0 * R * Math.Asin(Math.Min(1.0, Math.Sqrt(a)));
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
                    var haloSym = BuildModernCircleSymbol(
                        ColorFactory.Instance.CreateRGBColor(239, 68, 68, 22),
                        26,
                        ColorFactory.Instance.CreateRGBColor(239, 68, 68, 45),
                        1.0);
                    var pinSym = BuildModernCircleSymbol(
                        ColorFactory.Instance.CreateRGBColor(220, 38, 38, 100),
                        11,
                        ColorFactory.Instance.CreateRGBColor(255, 255, 255, 100),
                        2.2);
                    _zoomHaloOverlay = mv.AddOverlay(centerProj, haloSym);
                    _zoomPinOverlay = mv.AddOverlay(centerProj, pinSym);
                }
                else
                {
                    var poly = PolygonBuilderEx.CreatePolygon(projected, targetSr);
                    var fill = ColorFactory.Instance.CreateRGBColor(0, 82, 204, 14);
                    var stroke = SymbolFactory.Instance.ConstructStroke(
                        ColorFactory.Instance.CreateRGBColor(0, 82, 204, 95),
                        2.2,
                        SimpleLineStyle.Solid);
                    var polySym = SymbolFactory.Instance.ConstructPolygonSymbol(fill, SimpleFillStyle.Solid, stroke).MakeSymbolReference();
                    _zoomHaloOverlay = mv.AddOverlay(poly, polySym);
                    if (centerProj != null)
                    {
                        var pinSym = BuildModernCircleSymbol(
                            ColorFactory.Instance.CreateRGBColor(220, 38, 38, 100),
                            9,
                            ColorFactory.Instance.CreateRGBColor(255, 255, 255, 100),
                            1.8);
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
            if (boundsList == null) return Task.FromResult((0, false));
            var items = boundsList.Select((b, idx) => new PlotItem { Bounds = b, RowOrder = idx });
            return PlotTableFeaturesAsync(items, connectLines: false, pointPadDeg: pointPadDeg)
                .ContinueWith(t => (t.Result.PointCount, t.Result.HasBasemap));
        }

        public static Task<PlotTableResult> PlotTableFeaturesAsync(
            IEnumerable<PlotItem> items,
            bool connectLines,
            double maxJumpKm = 5.0,
            double pointPadDeg = 0.002)
        {
            if (items == null)
                return Task.FromResult(new PlotTableResult());

            var valid = new List<(double Lon, double Lat, string GroupKey, string SortKey, int Order)>();
            double minLon = double.PositiveInfinity;
            double minLat = double.PositiveInfinity;
            double maxLon = double.NegativeInfinity;
            double maxLat = double.NegativeInfinity;

            foreach (var it in items)
            {
                var b = it?.Bounds;
                if (b == null || (b.Length != 2 && b.Length != 4)) continue;
                double bMinLon = b[0], bMinLat = b[1];
                double bMaxLon = b.Length == 4 ? b[2] : b[0];
                double bMaxLat = b.Length == 4 ? b[3] : b[1];
                if (double.IsNaN(bMinLon) || double.IsNaN(bMinLat) || double.IsNaN(bMaxLon) || double.IsNaN(bMaxLat)) continue;

                double lon = (bMinLon + bMaxLon) * 0.5;
                double lat = (bMinLat + bMaxLat) * 0.5;
                valid.Add((lon, lat, (it.GroupKey ?? "").Trim(), (it.SortKey ?? "").Trim(), it.RowOrder));

                if (bMinLon < minLon) minLon = bMinLon;
                if (bMinLat < minLat) minLat = bMinLat;
                if (bMaxLon > maxLon) maxLon = bMaxLon;
                if (bMaxLat > maxLat) maxLat = bMaxLat;
                if (valid.Count >= 5000) break;
            }

            if (valid.Count == 0)
                return Task.FromResult(new PlotTableResult());

            if (Math.Abs(maxLon - minLon) < 1e-6) { minLon -= pointPadDeg; maxLon += pointPadDeg; }
            if (Math.Abs(maxLat - minLat) < 1e-6) { minLat -= pointPadDeg; maxLat += pointPadDeg; }

            // Build contiguous polyline segments per non-empty GroupKey
            var groupedSegments = new List<(int ColorIdx, List<List<(double Lon, double Lat)>> Segments)>();
            int totalSegments = 0;
            if (connectLines)
            {
                int colorIdx = 0;
                foreach (var grp in valid.Where(v => !string.IsNullOrEmpty(v.GroupKey))
                                         .GroupBy(v => v.GroupKey, StringComparer.OrdinalIgnoreCase))
                {
                    var ordered = grp.OrderBy(v => v, Comparer<(double Lon, double Lat, string GroupKey, string SortKey, int Order)>.Create(
                        (x, y) => CompareNatural(x.SortKey, y.SortKey, x.Order, y.Order))).ToList();
                    if (ordered.Count < 2) continue;

                    var segs = new List<List<(double Lon, double Lat)>>();
                    var cur = new List<(double Lon, double Lat)> { (ordered[0].Lon, ordered[0].Lat) };
                    for (int i = 1; i < ordered.Count; i++)
                    {
                        var prev = cur[cur.Count - 1];
                        var next = (ordered[i].Lon, ordered[i].Lat);
                        if (Math.Abs(prev.Lon - next.Lon) < 1e-9 && Math.Abs(prev.Lat - next.Lat) < 1e-9)
                            continue;
                        double distKm = HaversineKm(prev.Lon, prev.Lat, next.Lon, next.Lat);
                        if (distKm > maxJumpKm)
                        {
                            if (cur.Count >= 2) segs.Add(cur);
                            cur = new List<(double Lon, double Lat)> { next };
                        }
                        else
                        {
                            cur.Add(next);
                        }
                    }
                    if (cur.Count >= 2) segs.Add(cur);
                    if (segs.Count > 0)
                    {
                        groupedSegments.Add((colorIdx % FeederPalette.Length, segs));
                        totalSegments += segs.Count;
                        colorIdx++;
                    }
                }
            }

            return QueuedTask.Run(() =>
            {
                DisposeTableOverlays();

                var mv = MapView.Active;
                if (mv?.Map == null) return new PlotTableResult();

                var targetSr = mv.Map.SpatialReference ?? SpatialReferences.WGS84;

                // 1. White polyline casing underneath for contrast on any basemap
                if (groupedSegments.Count > 0)
                {
                    var casingSym = SymbolFactory.Instance.ConstructLineSymbol(
                        ColorFactory.Instance.CreateRGBColor(255, 255, 255, 88),
                        4.6,
                        SimpleLineStyle.Solid).MakeSymbolReference();

                    var projectedByGroup = new List<(int ColorIdx, List<Polyline> Lines)>();
                    foreach (var gs in groupedSegments)
                    {
                        var linesProj = new List<Polyline>();
                        foreach (var seg in gs.Segments)
                        {
                            var pts = seg.Select(p => MapPointBuilderEx.CreateMapPoint(p.Lon, p.Lat, SpatialReferences.WGS84));
                            var pl4326 = PolylineBuilderEx.CreatePolyline(pts, SpatialReferences.WGS84);
                            if (GeometryEngine.Instance.Project(pl4326, targetSr) is Polyline plProj)
                            {
                                _tableOverlays.Add(mv.AddOverlay(plProj, casingSym));
                                linesProj.Add(plProj);
                            }
                        }
                        if (linesProj.Count > 0) projectedByGroup.Add((gs.ColorIdx, linesProj));
                    }

                    // 2. Colored feeder polylines on top of white casing
                    foreach (var pg in projectedByGroup)
                    {
                        var c = FeederPalette[pg.ColorIdx];
                        var lineSym = SymbolFactory.Instance.ConstructLineSymbol(
                            ColorFactory.Instance.CreateRGBColor(c.R, c.G, c.B, 95),
                            2.5,
                            SimpleLineStyle.Solid).MakeSymbolReference();
                        foreach (var plProj in pg.Lines)
                            _tableOverlays.Add(mv.AddOverlay(plProj, lineSym));
                    }
                }

                // 3. Modern white-rimmed electric-blue pole/device points on top
                var pts4326 = valid
                    .Select(v => MapPointBuilderEx.CreateMapPoint(v.Lon, v.Lat, SpatialReferences.WGS84))
                    .ToList();
                var mp4326 = MultipointBuilderEx.CreateMultipoint(pts4326, SpatialReferences.WGS84);
                if (GeometryEngine.Instance.Project(mp4326, targetSr) is Multipoint mpProj)
                {
                    var ptSym = BuildModernCircleSymbol(
                        ColorFactory.Instance.CreateRGBColor(0, 82, 204, 100),
                        8.0,
                        ColorFactory.Instance.CreateRGBColor(255, 255, 255, 100),
                        1.8);
                    _tableOverlays.Add(mv.AddOverlay(mpProj, ptSym));
                }

                var union4326 = EnvelopeBuilderEx.CreateEnvelope(minLon, minLat, maxLon, maxLat, SpatialReferences.WGS84);
                if (GeometryEngine.Instance.Project(union4326, targetSr) is Envelope unionProj)
                    mv.ZoomTo(unionProj.Expand(1.25, 1.25, true), TimeSpan.FromMilliseconds(450));

                return new PlotTableResult
                {
                    PointCount = valid.Count,
                    LineCount = totalSegments,
                    GroupCount = groupedSegments.Count,
                    HasBasemap = HasBasemap(mv.Map),
                };
            });
        }

        public static Task ClearAllOverlaysAsync()
        {
            return QueuedTask.Run(() =>
            {
                DisposeHandle(ref _zoomHaloOverlay);
                DisposeHandle(ref _zoomPinOverlay);
                DisposeTableOverlays();
            });
        }
    }
}
