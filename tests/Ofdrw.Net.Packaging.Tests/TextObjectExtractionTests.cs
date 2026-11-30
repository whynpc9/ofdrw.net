using System.IO;
using System.Linq;
using System.Threading.Tasks;
using Ofdrw.Net.Core.Models;
using Ofdrw.Net.Packaging;
using Ofdrw.Net.Reader.Extraction;
using Ofdrw.Net.Reader.Readers;
using Xunit;

namespace Ofdrw.Net.Packaging.Tests;

// Plan 037: ExtractObjects exposes the source object ID of each text object, so custom-tag ObjectRef values can be
// bound to page text, and stays consistent with ExtractPages.
public sealed class TextObjectExtractionTests
{
    [Fact]
    public async Task ExtractObjects_KeepsSourceIdsAndReadingOrder()
    {
        var package = new OfdDocumentPackage();
        package.Pages.Add(new OfdPage
        {
            Index = 0, WidthMillimeters = 210, HeightMillimeters = 297,
            Elements =
            {
                // Added out of reading order on purpose.
                new OfdTextElement { Text = "Pneumonia", XMillimeters = 50, YMillimeters = 40, WidthMillimeters = 30, HeightMillimeters = 8 },
                new OfdTextElement { Text = "Diagnosis:", XMillimeters = 20, YMillimeters = 40, WidthMillimeters = 30, HeightMillimeters = 8 },
                new OfdTextElement { Text = "Summary", XMillimeters = 20, YMillimeters = 20, WidthMillimeters = 30, HeightMillimeters = 8 }
            }
        });
        await using var stream = new MemoryStream();
        await new OfdPackageWriter().WriteAsync(package, stream);
        stream.Position = 0;
        var parsed = await new OfdReader().ReadAsync(stream);

        var objects = new OfdTextExtractor().ExtractObjects(parsed);

        Assert.Equal(new[] { "Summary", "Diagnosis:", "Pneumonia" }, objects.Select(item => item.Text));
        Assert.All(objects, item => Assert.False(string.IsNullOrEmpty(item.ObjectId)));
        Assert.Equal(parsed.Pages[0].Elements.Select(element => element.ObjectId).OrderBy(id => id),
            objects.Select(item => item.ObjectId).OrderBy(id => id));
        Assert.Equal(new OfdTextExtractor().ExtractPages(parsed)[0].Replace("\r", "").Replace("\n", ""),
            string.Concat(objects.Select(item => item.Text)));
    }

    [Fact]
    public void ExtractObjects_ReadsOneRoundedLineLeftToRight_LikeExtractPages()
    {
        // Both Y values round to 40.0, but the left object sits slightly lower.
        var package = new OfdDocumentPackage();
        package.Pages.Add(new OfdPage
        {
            Index = 0, WidthMillimeters = 210, HeightMillimeters = 297,
            Elements =
            {
                new OfdTextElement { Text = "Left", XMillimeters = 10, YMillimeters = 40.04, WidthMillimeters = 20, HeightMillimeters = 8 },
                new OfdTextElement { Text = "Right", XMillimeters = 80, YMillimeters = 39.96, WidthMillimeters = 20, HeightMillimeters = 8 }
            }
        });
        var extractor = new OfdTextExtractor();

        Assert.Equal(new[] { "Left", "Right" }, extractor.ExtractObjects(package).Select(item => item.Text));
        Assert.Equal("LeftRight", extractor.ExtractPages(package)[0]);
    }
}
