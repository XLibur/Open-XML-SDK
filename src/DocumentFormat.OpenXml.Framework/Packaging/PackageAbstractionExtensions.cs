// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;

namespace DocumentFormat.OpenXml.Packaging;

internal static class PackageAbstractionExtensions
{
    public static Stream GetStream(this IPackagePart part)
        => part.GetStream(FileMode.OpenOrCreate);

    public static Stream GetStream(this IPackagePart part, FileMode mode)
        => part.GetStream(mode, part.Package.FileOpenAccess);

    /// <summary>
    /// Opens the stored content of a part for reading. Asking for read access whatever the package's access lets
    /// System.IO.Packaging 11+ stream the entry of an editable package instead of buffering all of it in memory.
    /// </summary>
    /// <remarks>
    /// The stream can be forward-only: use <see cref="Stream.Length"/> and sequential reads, never seek.
    /// </remarks>
    public static Stream OpenRead(this IPackagePart part)
        => part.GetStream(FileMode.OpenOrCreate, FileAccess.Read);
}
