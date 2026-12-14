// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Framework.Metadata;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Xunit;

using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Tests.Validation
{
    public class ConcurrentValidationTests
    {
        [Fact]
        public async Task ValidationsRacingToBuildMetadataReportTheSameErrors()
        {
            const int Rounds = 50;
            const int Threads = 8;

            for (var round = 0; round < Rounds; round++)
            {
                var metadata = new ElementMetadataFactoryFeature();
                using var barrier = new Barrier(Threads);
                var results = new string[Threads][];

                var validations = Enumerable.Range(0, Threads)
                    .Select(i => Task.Factory.StartNew(() => results[i] = Validate(metadata, barrier), TaskCreationOptions.LongRunning))
                    .ToArray();

                await Task.WhenAll(validations);

                foreach (var errors in results)
                {
                    Assert.Equal(3, errors.Length);
                    Assert.Equal(results[0], errors);
                }
            }
        }

        private static string[] Validate(IElementMetadataFactoryFeature metadata, Barrier barrier)
        {
            using var stream = GetStream(TestDataStorage.V2FxTestFiles.ForTestCase.Bug539654_529755);
            using var package = SpreadsheetDocument.Open(stream, false);
            package.Features.Set(metadata);

            barrier.SignalAndWait();

            return new OpenXmlValidator(FileFormatVersions.Office2007)
                .Validate(package)
                .Select(e => $"{e.Id} {e.Path?.XPath} {e.Part?.Uri}")
                .ToArray();
        }
    }
}
