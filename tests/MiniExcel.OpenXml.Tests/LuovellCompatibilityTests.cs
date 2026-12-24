#pragma warning disable CS0618

using Apache.Luovell;
using MiniExcelLibs;
using MiniSoftware;
using System.Reflection;
using Luovell = Apache.Luovell;

namespace MiniExcelLib.OpenXml.Tests;

public sealed class LuovellCompatibilityTests
{
    [Theory]
    [InlineData(typeof(MiniExcel))]
    [InlineData(typeof(MiniExcelV2))]
    [InlineData(typeof(MiniExcelConverter))]
    [InlineData(typeof(MiniWord))]
    [InlineData(typeof(MiniPdf))]
    public void LegacyEntryPointsAreObsolete(Type legacyType)
        => Assert.NotNull(legacyType.GetCustomAttribute<ObsoleteAttribute>());

    [Fact]
    public void ExcelFacadeCoversLegacyMethods()
        => Assert.Empty(GetMissingMethods(typeof(MiniExcel), typeof(Apache.Luovell.Excel)));

    [Fact]
    public void ExcelFacadeCoversMiniExcelV2Providers()
        => Assert.Empty(GetMissingFields(typeof(MiniExcelV2), typeof(Apache.Luovell.Excel)));

    [Fact]
    public void WordFacadeCoversLegacyMethods()
        => Assert.Empty(GetMissingMethods(typeof(MiniWord), typeof(Apache.Luovell.Word)));

    [Fact]
    public void PdfFacadeCoversLegacyMethods()
        => Assert.Empty(GetMissingMethods(typeof(MiniPdf), typeof(Apache.Luovell.Pdf)));

    [Fact]
    public void NamespaceAliasKeepsLuovellCallSite()
    {
        Assert.Equal(typeof(Apache.Luovell.Excel), typeof(Luovell.Excel));
        Assert.Equal(typeof(Apache.Luovell.Word), typeof(Luovell.Word));
        Assert.Equal(typeof(Apache.Luovell.Pdf), typeof(Luovell.Pdf));
    }

    private static IEnumerable<string> GetMissingMethods(Type legacyType, Type facadeType)
    {
        var facadeMethods = facadeType
            .GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly)
            .Select(method => GetSignature(method))
            .ToHashSet();

        return legacyType
            .GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly)
            .Select(GetSignature)
            .Where(signature => !facadeMethods.Contains(signature));
    }

    private static string GetSignature(MethodInfo method)
        => $"{method.Name}({string.Join(",", method.GetParameters().Select(parameter => parameter.ParameterType.FullName))})";

    private static IEnumerable<string> GetMissingFields(Type legacyType, Type facadeType)
    {
        var facadeFields = facadeType
            .GetFields(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly)
            .Select(field => field.Name)
            .ToHashSet();

        return legacyType
            .GetFields(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly)
            .Select(field => field.Name)
            .Where(name => !facadeFields.Contains(name));
    }
}
