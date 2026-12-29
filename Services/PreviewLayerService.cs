using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using ArcGIS.Desktop.Framework.Threading.Tasks;
using ArcGIS.Desktop.Mapping;

namespace SVT_UN.Services
{
    public static class PreviewLayerService
    {
        public const string PreviewGroupName = "SVT_UN · Xem nháp DRY-RUN";
        private static readonly string[] PreviewClasses =
        {
            "Preview_Lines",
            "Preview_Offset_Links",
            "Preview_Devices",
            "Preview_Poles",
        };

        public static Task<int> LoadPreviewGdbToActiveMapAsync(string previewGdbPath)
        {
            if (string.IsNullOrWhiteSpace(previewGdbPath) || !Directory.Exists(previewGdbPath))
                return Task.FromResult(0);

            return QueuedTask.Run(() =>
            {
                var mv = MapView.Active;
                var map = mv?.Map;
                if (map == null) return 0;

                var existing = map.Layers.OfType<GroupLayer>()
                    .FirstOrDefault(g => string.Equals(g.Name, PreviewGroupName, StringComparison.OrdinalIgnoreCase));
                if (existing != null)
                    map.RemoveLayer(existing);

                var group = LayerFactory.Instance.CreateGroupLayer(map, 0, PreviewGroupName);
                int added = 0;
                Layer firstZoom = null;

                foreach (var fc in PreviewClasses)
                {
                    var uri = new Uri(Path.Combine(previewGdbPath, fc));
                    try
                    {
                        var lyr = LayerFactory.Instance.CreateLayer(uri, group);
                        if (lyr != null)
                        {
                            added++;
                            if (firstZoom == null) firstZoom = lyr;
                        }
                    }
                    catch
                    {
                        // Optional preview FC may not exist if batch had 0 features of that geometry type
                    }
                }

                if (firstZoom != null)
                {
                    var ext = firstZoom.QueryExtent();
                    if (ext != null && !ext.IsEmpty)
                        mv.ZoomTo(ext.Expand(1.25, 1.25, true), TimeSpan.FromMilliseconds(450));
                }
                return added;
            });
        }

        public static Task<bool> RemovePreviewGroupAsync()
        {
            return QueuedTask.Run(() =>
            {
                var map = MapView.Active?.Map;
                if (map == null) return false;
                var existing = map.Layers.OfType<GroupLayer>()
                    .FirstOrDefault(g => string.Equals(g.Name, PreviewGroupName, StringComparison.OrdinalIgnoreCase));
                if (existing == null) return false;
                map.RemoveLayer(existing);
                return true;
            });
        }
    }
}
