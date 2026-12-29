using System;
using System.Threading.Tasks;
using ArcGIS.Core.Geometry;
using ArcGIS.Desktop.Framework.Threading.Tasks;
using ArcGIS.Desktop.Mapping;

namespace SVT_UN.Services
{
    public static class MapZoomService
    {
        public static Task<bool> ZoomToWgs84BoundsAsync(double[] bounds, double pointPadDeg = 0.002)
        {
            if (bounds == null || (bounds.Length != 2 && bounds.Length != 4))
                return Task.FromResult(false);

            double minLon = bounds[0];
            double minLat = bounds[1];
            double maxLon = bounds.Length == 4 ? bounds[2] : bounds[0];
            double maxLat = bounds.Length == 4 ? bounds[3] : bounds[1];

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
                var mv = MapView.Active;
                if (mv?.Map == null) return false;

                var env4326 = EnvelopeBuilderEx.CreateEnvelope(minLon, minLat, maxLon, maxLat, SpatialReferences.WGS84);
                var targetSr = mv.Map.SpatialReference ?? SpatialReferences.WGS84;
                var projected = GeometryEngine.Instance.Project(env4326, targetSr) as Envelope;
                if (projected == null) return false;
                var expanded = projected.Expand(1.35, 1.35, true);
                return mv.ZoomTo(expanded, TimeSpan.FromMilliseconds(450));
            });
        }
    }
}
