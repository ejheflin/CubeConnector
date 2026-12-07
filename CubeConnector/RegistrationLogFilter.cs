/*
 * CubeConnector - Excel-DNA add-in for querying Power BI datasets
 * Copyright (C) 2026
 *
 * This program is free software: you can redistribute it and/or modify
 * it under the terms of the GNU General Public License as published by
 * the Free Software Foundation, either version 3 of the License, or
 * (at your option) any later version.
 *
 * This program is distributed in the hope that it will be useful,
 * but WITHOUT ANY WARRANTY; without even the implied warranty of
 * MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
 * GNU General Public License for more details.
 *
 * You should have received a copy of the GNU General Public License
 * along with this program. If not, see <https://www.gnu.org/licenses/>.
 */

using System;
using System.Diagnostics;
using System.Globalization;
using System.Reflection;

namespace CubeConnector
{
    /// <summary>
    /// Hides Excel-DNA's "Repeated function name: 'X' - previous registration will be
    /// overwritten" log entry when CubeConnector deliberately re-registers a function it
    /// already registered this session (e.g. after a parameter is added in the wizard).
    /// Excel-DNA logs that at Error level, which pops up its log window, even though the
    /// overwrite is exactly what we want. Every other message is passed through unchanged,
    /// and the entry is only hidden while <see cref="ExpectRepeatOf"/> is active for that name.
    /// </summary>
    internal sealed class RegistrationLogFilter : TraceFilter
    {
        private const string RepeatPrefix = "Repeated function name: '";

        [ThreadStatic] private static string _expectedRepeat;

        private readonly TraceFilter _inner;

        private RegistrationLogFilter(TraceFilter inner) { _inner = inner; }

        /// <summary>
        /// Wrap the filter on Excel-DNA's log-window listener. Best-effort: if Excel-DNA's
        /// internals differ (other version), nothing changes and the message shows as before.
        /// </summary>
        public static void Install()
        {
            try
            {
                var loggerType = typeof(ExcelDna.Integration.ExcelIntegration).Assembly
                    .GetType("ExcelDna.Logging.TraceLogger");
                var field = loggerType?.GetField("IntegrationTraceSource",
                    BindingFlags.Static | BindingFlags.NonPublic | BindingFlags.Public);
                var source = field?.GetValue(null) as TraceSource;
                if (source == null) return;

                foreach (TraceListener listener in source.Listeners)
                {
                    if (listener is ExcelDna.Logging.LogDisplayTraceListener
                        && !(listener.Filter is RegistrationLogFilter))
                    {
                        listener.Filter = new RegistrationLogFilter(listener.Filter);
                    }
                }
            }
            catch { /* best-effort: leave Excel-DNA logging untouched */ }
        }

        /// <summary>While the returned scope is open, a repeat-name entry for <paramref name="functionName"/> is hidden.</summary>
        public static IDisposable ExpectRepeatOf(string functionName)
        {
            _expectedRepeat = functionName;
            return new Scope();
        }

        private sealed class Scope : IDisposable
        {
            public void Dispose() { _expectedRepeat = null; }
        }

        public override bool ShouldTrace(TraceEventCache cache, string source, TraceEventType eventType,
            int id, string formatOrMessage, object[] args, object data1, object[] data)
        {
            if (_inner != null && !_inner.ShouldTrace(cache, source, eventType, id, formatOrMessage, args, data1, data))
                return false;
            return !IsExpectedRepeat(formatOrMessage, args);
        }

        private static bool IsExpectedRepeat(string formatOrMessage, object[] args)
        {
            string expected = _expectedRepeat;
            if (expected == null || formatOrMessage == null) return false;

            string message = formatOrMessage;
            if (args != null && args.Length > 0)
            {
                try { message = string.Format(CultureInfo.InvariantCulture, formatOrMessage, args); }
                catch (FormatException) { return false; }
            }

            if (!message.StartsWith(RepeatPrefix, StringComparison.Ordinal)) return false;
            int end = message.IndexOf('\'', RepeatPrefix.Length);
            if (end < 0) return false;
            string name = message.Substring(RepeatPrefix.Length, end - RepeatPrefix.Length);
            return string.Equals(name, expected, StringComparison.OrdinalIgnoreCase);
        }
    }
}
