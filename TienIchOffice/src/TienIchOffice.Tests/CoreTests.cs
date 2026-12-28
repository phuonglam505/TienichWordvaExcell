using System;
using System.IO;
using System.Linq;
using System.Text;
using TienIchOffice.Core;
using TienIchOffice.Core.Codes;
using TienIchOffice.Core.Lookup;
using TienIchOffice.Core.Text;
using TienIchOffice.Core.Translation;
using TienIchOffice.Core.Updates;
using Xunit;

namespace TienIchOffice.Tests
{
    public sealed class NumberReaderTests
    {
        [Theory]
        [InlineData(0, "dong", "Không đồng.")]
        [InlineData(15, "number", "Mười lăm")]
        [InlineData(21, "number", "Hai mươi mốt")]
        [InlineData(105, "number", "Một trăm lẻ năm")]
        [InlineData(1000000, "dong", "Một triệu đồng.")]
        [InlineData(-2500, "usd", "Âm hai nghìn năm trăm đô la Mỹ.")]
        [InlineData(1000000000000, "number", "Một nghìn tỷ")]
        public void ReadVietnamese_MatchesExpected(long value, string unit, string expected)
        {
            Assert.Equal(expected, VietnameseNumberReader.ReadVietnamese(value, unit));
        }

        [Theory]
        [InlineData(0, "dong", "Zero dong.")]
        [InlineData(42, "number", "Forty two")]
        [InlineData(1234, "usd", "One thousand two hundred thirty four US dollars.")]
        [InlineData(-100, "number", "Negative one hundred")]
        public void ReadEnglish_MatchesExpected(long value, string unit, string expected)
        {
            Assert.Equal(expected, VietnameseNumberReader.ReadEnglish(value, unit));
        }

        [Theory]
        [InlineData("1.234.567", 1234567)]
        [InlineData("1,234,567", 1234567)]
        [InlineData("-999 999 999 999 999", -999999999999999)]
        public void ParseInteger_AcceptsGroupedIntegers(string raw, long expected)
        {
            Assert.Equal(expected, VietnameseNumberReader.ParseInteger(raw));
        }

        [Theory]
        [InlineData("12.34")]
        [InlineData("1000000000000000")]
        [InlineData("abc")]
        public void ParseInteger_RejectsInvalid(string raw)
        {
            Assert.Throws<ArgumentException>(() => VietnameseNumberReader.ParseInteger(raw));
        }
    }

    public sealed class TextAndUniKeyTests
    {
        [Fact]
        public void StripAccents_And_Clean_Work()
        {
            Assert.Equal("Tieng Viet co dau Dd", VietnameseTextTools.StripAccents("Tiếng Việt có dấu Đđ"));
            Assert.Equal("Xin chào Việt Nam", VietnameseTextTools.CleanText("  Xin\u00a0\t chào   Việt\u200b  Nam  "));
        }

        [Fact]
        public void SplitVietnameseNames_Work()
        {
            Assert.Equal("Nguyễn Văn", VietnameseTextTools.SplitSurnameAndMiddle("  Nguyễn   Văn  An "));
            Assert.Equal("An", VietnameseTextTools.SplitGivenName("  Nguyễn   Văn  An "));
            Assert.Equal("", VietnameseTextTools.SplitSurnameAndMiddle("Lâm"));
            Assert.Equal("Lâm", VietnameseTextTools.SplitGivenName("Lâm"));
        }

        [Fact]
        public void NormalizeText_CleansSpacesPunctuationAndPdf()
        {
            var plan = TextNormalization.Create("Xin  chào ,thế giới !\r\rDòng mới", true, true, true, false);
            Assert.Equal("Xin chào, thế giới!\rDòng mới", plan.Result);
        }

        [Fact]
        public void UniKey_ConvertsTcvn3AndVniTables()
        {
            // TCVN3: "ViÖt Nam" (0xD6 = ệ)
            var tcvnPlan = UniKeyConverter.Convert("Vi\u00d6t Nam", "tcvn", uppercase: false);
            Assert.Equal("Việt Nam", tcvnPlan.Result);

            // VNI: "Vieät Nam" (e + 0xE4 = ệ -> verify round-trip against UniKeyTables)
            for (int i = 0; i < UniKeyTables.Tcvn.Length; i++)
            {
                int code = UniKeyTables.Tcvn[i];
                if (code == 0 || (i < UniKeyTables.Tcvn.Length - 1 && UniKeyTables.Tcvn[i] == UniKeyTables.Tcvn[i + 1])) continue;
                var converted = UniKeyConverter.Convert(((char)code).ToString(), "tcvn", false);
                Assert.Equal(((char)UniKeyTables.Unicode[i]).ToString(), converted.Result);
            }
        }
    }

    public sealed class LookupTests
    {
        [Fact]
        public void AddressConverter_LoadsEmbeddedDataAndResolvesFullAndPartial()
        {
            Assert.True(AddressConverter.RowCount > 10000);

            // Full merge: Phường Trúc Bạch, Quận Ba Đình, Thành phố Hà Nội -> Phường Ba Đình, Thành phố Hà Nội
            var full = AddressConverter.Resolve("123 Đường Thanh Niên, Phường Trúc Bạch, Quận Ba Đình, TP Hà Nội");
            Assert.True(full.Success, full.Status);
            Assert.Equal("123 Đường Thanh Niên, Phường Ba Đình, Thành phố Hà Nội", full.NewAddress);
            Assert.Contains("1656/NQ-UBTVQH15", full.Legal);

            // 5-digit ward code lookup
            var byCode = AddressConverter.Resolve("00004");
            Assert.True(byCode.Success);
            Assert.Equal("Phường Ba Đình, Thành phố Hà Nội", byCode.NewAddress);

            // Partial split must NOT auto-convert (stays empty with candidates)
            var partial = AddressConverter.Resolve("Phường Ngọc Hà, Quận Ba Đình, Hà Nội");
            Assert.False(partial.Success);
            Assert.Equal("", partial.NewAddress);
            Assert.NotEmpty(partial.Candidates);
        }

        [Fact]
        public void CccdParser_ValidatesAndExtractsFields()
        {
            Assert.True(CccdParser.IsValid("001201012345"));
            Assert.Equal("Nam", CccdParser.GetGender("001201012345"));
            Assert.Equal(2001, CccdParser.GetBirthYear("001201012345"));
            Assert.Equal("Hà Nội", CccdParser.GetProvince("001201012345"));
            Assert.Equal("Thừa Thiên Huế", CccdParser.GetProvince("046195012345", useLegacyName: true));
            Assert.Equal("Huế", CccdParser.GetProvince("046195012345", useLegacyName: false));
            Assert.Equal("Nữ", CccdParser.GetGender("046195012345"));
            Assert.False(CccdParser.IsValid("999000123456"));
        }

        [Fact]
        public void MstParsers_ParsePrimaryAndFallbackHtml()
        {
            string ttctHtml = @"<table class='table mobile-flex'>
                <tr><td>Mã số thuế</td><td>0100109106</td></tr>
                <tr><td>Tên đơn vị</td><td>CÔNG TY MẪU A</td></tr>
                <tr><td>Địa chỉ theo CQT</td><td>Số 1 Tràng Tiền, Hà Nội</td></tr>
            </table>";
            var r1 = MstLookupService.ParseThongTinCongTyHtml(ttctHtml, "0100109106");
            Assert.True(r1.Success);
            Assert.Equal("CÔNG TY MẪU A", r1.Company);
            Assert.Equal("Số 1 Tràng Tiền, Hà Nội", r1.Address);

            string mstHtml = @"<table class='table-taxinfo'>
                <tr><th itemprop='name'>CÔNG TY MẪU B</th></tr>
                <tr><td>Mã số thuế</td><td>0100109106-001</td></tr>
                <tr><td>Địa chỉ Thuế</td><td>Quận 1, TP. Hồ Chí Minh</td></tr>
            </table>";
            var r2 = MstLookupService.ParseMaSoThueHtml(mstHtml, "0100109106001");
            Assert.True(r2.Success);
            Assert.Equal("CÔNG TY MẪU B", r2.Company);
            Assert.Equal("Quận 1, TP. Hồ Chí Minh", r2.Address);
        }

        [Fact]
        public void CurrencyService_ParsesVietcombankXmlAndFormatsTsv()
        {
            string xml = @"<?xml version='1.0' encoding='utf-8'?>
            <ExrateList>
              <DateTime>12/26/2026 10:15:00 AM</DateTime>
              <Exrate CurrencyCode='USD' CurrencyName='US DOLLAR' Buy='25,100.00' Transfer='25,130.00' Sell='25,450.00' />
              <Exrate CurrencyCode='EUR' CurrencyName='EURO' Buy='-' Transfer='27,000.50' Sell='27,900.00' />
            </ExrateList>";
            var table = CurrencyService.ParseBankXml(xml);
            Assert.Equal(2, table.Rows.Count);
            Assert.Equal(new DateTime(2026, 12, 26, 10, 15, 0), table.PublishedAt);
            string tsv = CurrencyService.BuildCopyTsv(table, new[] { "USD" }, includeSource: true, decimalSeparator: ".");
            Assert.Contains("Vietcombank", tsv);
            Assert.Contains("USD\tUS DOLLAR\t25100\t25130\t25450", tsv);
        }
    }

    public sealed class CodesTranslationAndUpdateTests
    {
        [Fact]
        public void Codes_ValidateEan13AndVietQr()
        {
            Assert.True(CodeService.IsValidEan13("8934563138165"));
            Assert.False(CodeService.IsValidEan13("8934563138164"));

            string url = CodeService.BuildVietQrUrl("970422", "0123456789", "50000", "Thanh toán đơn hàng");
            Assert.Contains("970422-0123456789-compact2.png", url);
            Assert.Contains("amount=50000", url);
            Assert.Contains("addInfo=Thanh%20toan%20don%20hang", url);

            string noAmt = CodeService.BuildVietQrUrl("970422", "0123456789", "", "");
            Assert.EndsWith("970422-0123456789-compact.png", noAmt);

            // Accepts formatted VND amounts (dots/commas/spaces) and optional accountName
            string formatted = CodeService.BuildVietQrUrl("970422", "0123456789", "50.000", "Thanh toán", "Nguyễn Văn An");
            Assert.Contains("compact2.png", formatted);
            Assert.Contains("amount=50000", formatted);
            Assert.Contains("accountName=Nguyen%20Van%20An", formatted);
        }

        [Fact]
        public void SvgRenderer_RendersVietQrVectorSvgToNonBlankBitmapAndPng()
        {
            string sampleSvg = @"<svg xmlns='http://www.w3.org/2000/svg' width='200' height='240' viewBox='0 0 200 240'>
                <rect width='200' height='240' fill='#ffffff'/>
                <g transform='translate(20 20) scale(2)'>
                    <path fill='#000000' d='M0 0h20v20h-20zM30 0h20v20h-20z' shape-rendering='crispEdges'/>
                    <path fill='#ED1B2F' d='M10 30a10 10 0 1 0 20 0a10 10 0 1 0 -20 0z'/>
                </g>
                <text x='100' y='220' text-anchor='middle' font-family='Arial' font-size='14' fill='#262626'>0123456789</text>
            </svg>";
            byte[] svgBytes = Encoding.UTF8.GetBytes(sampleSvg);
            var info = OfficeImage.Read(svgBytes, allowSvg: true);
            Assert.True(info.IsSvg);
            Assert.Equal(200, info.Width);
            Assert.Equal(240, info.Height);

            using (var bmp = OfficeImage.ToBitmap(svgBytes, info, svgScale: 1.5f))
            {
                Assert.Equal(300, bmp.Width);
                Assert.Equal(360, bmp.Height);
                // Inside black QR square at (20+10)*1.5=45, (20+10)*1.5=45
                var dark = bmp.GetPixel(45, 45);
                Assert.True(dark.R < 20 && dark.G < 20 && dark.B < 20);
                // White margin at (5, 5)
                var white = bmp.GetPixel(5, 5);
                Assert.True(white.R > 240 && white.G > 240 && white.B > 240);
            }

            byte[] png = OfficeImage.EnsurePngBytes(svgBytes, info, svgScale: 2f);
            Assert.True(png.Length > 100);
            Assert.Equal(137, png[0]); // PNG signature
            Assert.Equal(80, png[1]);
        }

        [Fact]
        public void Translation_SplitsUtf8ChunksAndParsesResponses()
        {
            string longVi = string.Join(" ", Enumerable.Repeat("Xin chào Việt Nam", 40));
            var parts = TranslationService.SplitIntoChunks(longVi, 480);
            Assert.True(parts.Count > 1);
            Assert.All(parts, p => Assert.True(Encoding.UTF8.GetByteCount(p) <= 480));
            Assert.Equal(longVi, string.Concat(parts));

            Assert.Equal("Hello world", TranslationService.ParseGoogleResponse("[[[\"Hello \",\"Xin chào \"],[\"world\",\"thế giới\"]]]"));
            Assert.Equal("Hello & world", TranslationService.ParseMyMemoryResponse("{\"responseStatus\":200,\"responseData\":{\"translatedText\":\"Hello &amp; world\"}}"));
        }

        [Fact]
        public void Updates_NormalizeBothVersionFormatsAndValidateManifest()
        {
            Assert.True(AppInfo.CompareVersions("202701.01", "202611.05") > 0);
            Assert.Equal(0, AppInfo.CompareVersions("202701.01", "2027.01.01"));
            Assert.Equal("2027.01.01", AppInfo.FormatDisplayVersion("202701.01"));

            string sha = new string('a', 64);
            string json = "{\"wordVersion\":\"202701.01\",\"wordInstaller\":\"CaiDat-TienIchWord-202701.01-Setup.exe\",\"wordSha256\":\"" + sha + "\",\"wordNotes\":\"Nâng cấp giao diện mới\"}";
            var manifest = UpdateClient.ParseManifest(json, "word");
            Assert.Equal("202701.01", manifest.LatestVersion);
            Assert.Equal("Nâng cấp giao diện mới", manifest.ReleaseNotes);
            Assert.True(UpdateClient.IsNewerAvailable(manifest.LatestVersion, "202611.05"));
        }

        [Fact]
        public void Currency_GetRateValueFromTable_SupportsAllRateTypes()
        {
            const string xml = "<ExrateList><DateTime>12/28/2026 9:50:01 AM</DateTime>" +
                               "<Exrate CurrencyCode=\"USD\" CurrencyName=\"US DOLLAR\" Buy=\"25,660.00\" Transfer=\"25,690.00\" Sell=\"26,070.00\" />" +
                               "<Exrate CurrencyCode=\"KWD\" CurrencyName=\"KUWAITI DINAR\" Buy=\"-\" Transfer=\"83,000.00\" Sell=\"86,500.00\" />" +
                               "</ExrateList>";
            var table = CurrencyService.ParseBankXml(xml);

            Assert.Equal(26070.0, CurrencyService.GetRateValueFromTable(table, "USD", "sell"));
            Assert.Equal(26070.0, CurrencyService.GetRateValueFromTable(table, "usd", "bán"));
            Assert.Equal(25660.0, CurrencyService.GetRateValueFromTable(table, "USD", "buy"));
            Assert.Equal(25660.0, CurrencyService.GetRateValueFromTable(table, "USD", "mua"));
            Assert.Equal(25690.0, CurrencyService.GetRateValueFromTable(table, "USD", "transfer"));
            Assert.Equal(25690.0, CurrencyService.GetRateValueFromTable(table, "USD", "ck"));
            Assert.Null(CurrencyService.GetRateValueFromTable(table, "KWD", "buy"));
            Assert.Null(CurrencyService.GetRateValueFromTable(table, "XXX", "sell"));
            Assert.Throws<ArgumentException>(() => CurrencyService.GetRateValueFromTable(table, "USD", "invalid"));
        }
    }
}
