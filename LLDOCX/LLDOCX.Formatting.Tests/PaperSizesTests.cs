using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class PaperSizesTests
{
    [DataTestMethod]
    [DataRow(612.0, 792.0, PaperSize.Letter)]
    [DataRow(792.0, 612.0, PaperSize.Letter)]
    [DataRow(613.5, 790.5, PaperSize.Letter)]
    [DataRow(612.0, 1008.0, PaperSize.Legal)]
    [DataRow(595.3, 841.9, PaperSize.A4)]
    [DataRow(841.9, 595.3, PaperSize.A4)]
    public void Identifies_known_sizes_in_either_orientation(double w, double h, PaperSize expected)
    {
        Assert.AreEqual(expected, PaperSizes.Identify(w, h));
    }

    [TestMethod]
    public void Unknown_sizes_are_null()
    {
        Assert.IsNull(PaperSizes.Identify(500, 700));
        Assert.IsNull(PaperSizes.Identify(612, 795));
    }

    [TestMethod]
    public void Portrait_dimensions()
    {
        PaperSizes.Portrait(PaperSize.Legal, out var w, out var h);
        Assert.AreEqual(612.0, w);
        Assert.AreEqual(1008.0, h);
    }
}
