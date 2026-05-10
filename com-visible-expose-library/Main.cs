using System.Diagnostics.CodeAnalysis;
using System.Runtime.InteropServices;

namespace Wang.VbaLibrary
{
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    [Guid("E59B8E5B-6440-493D-99D1-87C631CC9029")]
    [ComVisible(true)]
    public interface IVbaHelper
    {
        string Hello();
        double Sgr(double waterViscosity);
    }

    [ClassInterface(ClassInterfaceType.None)]
    [Guid("DCD082E4-9A77-40C6-A08D-BC98867529C2")]
    [ProgId("cvl")]
    [ComVisible(true)]
    public class VbaHelper : DotNetCalc, IVbaHelper
    {
        public string Hello()
        {
            return "Hello";
        }
    }

    /// <summary>
    /// Reservoir engineering calculations exposed to VBA via COM interop.
    /// </summary>
    [ClassInterface(ClassInterfaceType.AutoDual)]
    [Guid("860D6655-9472-4B42-B943-076B12E0B03B")]
    [ComVisible(true)]
    public class DotNetCalc
    {
        /// <summary>
        /// Placeholder: returns double the water viscosity value.
        /// </summary>
        /// <param name="waterViscosity">Water viscosity (cP).</param>
        [SuppressMessage("Performance", "CA1822:Mark members as static",
            Justification = "COM interop requires instance methods; static methods are not included in the AutoDual type library.")]
        public double Sgr(double waterViscosity)
        {
            return waterViscosity * 2.0;
        }
    }
}
