using ArcGIS.Desktop.Framework.Contracts;

namespace SVT_UN.UI
{
    internal class OpenSvtPaneButton : Button
    {
        protected override void OnClick() => SvtDockPaneViewModel.ShowCurrent();
    }
}
