using Sbroenne.ExcelMcp.Core.Commands.Drawing;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "Drawing")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class DrawingObjectUpdateValidationTests
{
    [Theory]
    [InlineData("width", 1e300)]
    [InlineData("width", 1e-100)]
    [InlineData("height", 1e-100)]
    [InlineData("left", double.NaN)]
    [InlineData("top", double.NegativeInfinity)]
    [InlineData("rotation", 1e100)]
    [InlineData("lineWeight", 1e100)]
    [InlineData("lineWeight", -1d)]
    [InlineData("fontSize", double.PositiveInfinity)]
    public void UpdateObject_RejectsInvalidNumbersBeforeWorkbookExecution(string parameter, double value)
    {
        var exception = Assert.ThrowsAny<ArgumentException>(() =>
            new DrawingCommands().UpdateObject(null!, "Sheet1", "Group",
                newName: "MustNotBeApplied",
                left: parameter == "left" ? value : 30,
                top: parameter == "top" ? value : null,
                width: parameter == "width" ? value : null,
                height: parameter == "height" ? value : null,
                rotation: parameter == "rotation" ? value : null,
                lineWeight: parameter == "lineWeight" ? value : null,
                fontSize: parameter == "fontSize" ? value : null));

        Assert.Equal(parameter, exception.ParamName);
    }

    [Theory]
    [InlineData("shape", "width", 1e300)]
    [InlineData("shape", "left", 1e300)]
    [InlineData("shape", "lineWeight", 1e300)]
    [InlineData("image", "height", 1e-100)]
    [InlineData("text-box", "top", -1e300)]
    [InlineData("text-box", "fontSize", double.PositiveInfinity)]
    [InlineData("connector", "beginX", 1e300)]
    [InlineData("connector", "endY", -1e300)]
    [InlineData("connector", "lineWeight", 1e300)]
    [InlineData("form-control", "left", 2147483647.5d)]
    [InlineData("form-control", "top", double.NaN)]
    [InlineData("form-control", "width", 0.5d)]
    [InlineData("form-control", "height", 0.1d)]
    public void AddObject_RejectsInvalidNumbersBeforeWorkbookExecution(string kind, string parameter, double value)
    {
        var commands = new DrawingCommands();
        var left = parameter == "left" ? value : 20;
        var top = parameter == "top" ? value : 20;
        var width = parameter == "width" ? value : 120;
        var height = parameter == "height" ? value : 60;
        var lineWeight = parameter == "lineWeight" ? value : 1;

        var exception = Assert.ThrowsAny<ArgumentException>(() => kind switch
        {
            "shape" => commands.AddShape(null!, "Sheet1",
                left: left, top: top, width: width, height: height, lineWeight: lineWeight),
            "image" => commands.AddImage(null!, "Sheet1", typeof(DrawingObjectUpdateValidationTests).Assembly.Location,
                left: left, top: top, width: width, height: height),
            "text-box" => commands.AddTextBox(null!, "Sheet1", "Label",
                left: left, top: top, width: width, height: height, fontSize: parameter == "fontSize" ? value : 10),
            "connector" => commands.AddConnector(null!, "Sheet1",
                beginX: parameter == "beginX" ? value : 20, endY: parameter == "endY" ? value : 20, lineWeight: lineWeight),
            "form-control" => commands.AddFormControl(null!, "Sheet1",
                left: left, top: top, width: width, height: height),
            _ => throw new InvalidOperationException($"Unexpected test object '{kind}'.")
        });

        Assert.Equal(parameter, exception.ParamName);
    }
}
