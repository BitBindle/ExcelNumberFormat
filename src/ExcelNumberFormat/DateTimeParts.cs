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

        /// <summary>The year: y, yy, yyyy, the era year e, or the Thai year b.</summary>
        Year = 1,

        /// <summary>The month: m or mm if it is not a minute, or mmm, mmmm or mmmmm.</summary>
        Month = 2,

        /// <summary>The day: d or dd, or the weekday ddd or dddd.</summary>
        Day = 4,

        /// <summary>The hour: h, hh or [h].</summary>
        Hour = 8,

        /// <summary>
        /// The minute: [m], or the next m or mm after an hour. Also m or mm directly before a second or a fraction of a second.
        /// If a second or a fraction has no m or mm directly before it, the next m or mm is a minute. A fraction directly after
        /// a second belongs to this second. In an elapsed time, the first m or mm after [h] or [s] is also a minute.
        /// </summary>
        Minute = 16,

        /// <summary>The second: s, ss, [s], or a fraction of a second such as .00.</summary>
        Second = 32,
    }
}
