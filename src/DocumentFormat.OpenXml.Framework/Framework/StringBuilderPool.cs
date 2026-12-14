// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Text;

namespace DocumentFormat.OpenXml.Framework
{
    /// <summary>
    /// Caches one <see cref="StringBuilder"/> per thread so short-lived string building does not allocate a builder each time.
    /// </summary>
    internal static class StringBuilderPool
    {
        // Larger builders are dropped so a single long string does not stay rooted by the thread.
        private const int MaxBuilderCapacity = 360;

        [ThreadStatic]
        private static StringBuilder? _cached;

        public static StringBuilder Acquire()
        {
            var sb = _cached;

            if (sb is null)
            {
                return new StringBuilder();
            }

            _cached = null;
            return sb;
        }

        public static string GetStringAndRelease(StringBuilder sb)
        {
            var result = sb.ToString();

            if (sb.Capacity <= MaxBuilderCapacity)
            {
                sb.Clear();
                _cached = sb;
            }

            return result;
        }
    }
}
