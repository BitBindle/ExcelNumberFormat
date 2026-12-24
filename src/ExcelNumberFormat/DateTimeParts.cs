using System;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The parts of a date and time that a number format shows.
    /// </summary>
    [Flags]
    public enum DateTimeParts
    {
        /// <summary>The format shows no part of a date or time.</summary>
        None = 0,

        /// <summary>The year: y, yy, yyyy, or the era year e. In an elapsed time, only y, yy and yyyy.</summary>
        Year = 1,

        /// <summary>The month: m or mm if it is not a minute, or mmm, mmmm or mmmmm.</summary>
        Month = 2,

        /// <summary>The day: d or dd, or the weekday ddd or dddd.</summary>
        Day = 4,

        /// <summary>The hour: h, hh or [h]. In an elapsed time, only [h].</summary>
        Hour = 8,

        /// <summary>The minute: m or mm after an hour or before a second, or [m]. In an elapsed time, also an m after a second. An m directly after [m] is the month.</summary>
        Minute = 16,

        /// <summary>The second: s, ss, [s], or a fraction of a second such as .00.</summary>
        Second = 32,
    }
}
