using ArcGIS.Desktop.Framework;
using ArcGIS.Desktop.Framework.Contracts;
using SVT_UN.Services;

namespace SVT_UN
{
    internal class SvtModule : Module
    {
        private static SvtModule _this;

        public static SvtModule Current =>
            _this ??= (SvtModule)FrameworkApplication.FindModule("SVT_UN_Module");

        protected override bool CanUnload()
        {
            PythonBridge.RequestCancelActive();
            return true;
        }
    }
}
