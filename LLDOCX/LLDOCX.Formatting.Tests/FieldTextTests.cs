using System.Globalization;
using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class FieldTextTests
{
    static readonly CultureInfo Us = CultureInfo.GetCultureInfo("en-US");
    static readonly CultureInfo German = CultureInfo.GetCultureInfo("de-DE");

    [TestMethod]
    public void Empty_is_dont_change()
    {
        Assert.IsTrue(FieldText.TryParseOptional("  ", FieldText.PointsPerInch, Us, out var v));
        Assert.IsNull(v);
        Assert.AreEqual("", FieldText.FormatOptional(null, FieldText.PointsPerInch, Us));
    }

    [TestMethod]
    public void Inches_become_points_and_back()
    {
        Assert.IsTrue(FieldText.TryParseOptional("1.25", FieldText.PointsPerInch, Us, out var v));
        Assert.AreEqual(90.0, v);
        Assert.AreEqual("1.25", FieldText.FormatOptional(90, FieldText.PointsPerInch, Us));
        Assert.AreEqual("0.333", FieldText.FormatOptional(24, FieldText.PointsPerInch, Us));
    }

    [TestMethod]
    public void Points_stay_points_and_negative_is_allowed()
    {
        Assert.IsTrue(FieldText.TryParseOptional("-0.5", FieldText.PointsPerInch, Us, out var v));
        Assert.AreEqual(-36.0, v);
        Assert.IsTrue(FieldText.TryParseOptional("12", 1, Us, out v));
        Assert.AreEqual(12.0, v);
    }

    [TestMethod]
    public void Uses_the_given_culture()
    {
        Assert.IsTrue(FieldText.TryParseOptional("1,5", 1, German, out var v));
        Assert.AreEqual(1.5, v);
        Assert.AreEqual("1,5", FieldText.FormatOptional(1.5, 1, German));
    }

    [DataTestMethod]
    [DataRow("abc")]
    [DataRow("1 inch")]
    [DataRow("NaN")]
    public void Rejects_non_numbers(string text)
    {
        Assert.IsFalse(FieldText.TryParseOptional(text, 1, Us, out _));
    }

    [TestMethod]
    public void Whole_numbers()
    {
        Assert.IsTrue(FieldText.TryParseOptionalInt("", Us, out var n));
        Assert.IsNull(n);
        Assert.IsTrue(FieldText.TryParseOptionalInt(" 3 ", Us, out n));
        Assert.AreEqual(3, n);
        Assert.IsFalse(FieldText.TryParseOptionalInt("2.5", Us, out _));
    }
}
