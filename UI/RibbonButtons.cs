using ArcGIS.Desktop.Framework.Contracts;

namespace SVT_UN.UI
{
    internal class SqlViewerButton : Button
    {
        protected override void OnClick() => SvtDockPaneViewModel.Show(0);
    }

    internal class ExcelViewerButton : Button
    {
        protected override void OnClick() => SvtDockPaneViewModel.Show(1);
    }

    internal class SchemaInspectorButton : Button
    {
        protected override void OnClick() => SvtDockPaneViewModel.Show(2);
    }

    internal class PmisProfilerButton : Button
    {
        protected override void OnClick() => SvtDockPaneViewModel.Show(3);
    }

    internal class MappingStudioButton : Button
    {
        protected override void OnClick() => SvtDockPaneViewModel.Show(4);
    }

    internal class UnLoaderButton : Button
    {
        protected override void OnClick() => SvtDockPaneViewModel.Show(5);
    }

    internal class TopologyVerifierButton : Button
    {
        protected override void OnClick() => SvtDockPaneViewModel.Show(6);
    }
}
