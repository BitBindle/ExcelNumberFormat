namespace ExcelNumberFormat
{
    /// <summary>
    /// The letters of the month and the minute in a format. In some languages, Excel has two letters for them.
    /// A caller can translate a format of such a language and keep the difference with an upper case M and a lower case m.
    /// Three or more letters are the month in each case, and a code in brackets is the minute.
    /// </summary>
    public enum MonthAndMinuteLetters
    {
        /// <summary>
        /// M, MM, m and mm are the month or the minute. The codes next to them select it, as in an English format.
        /// </summary>
        Same,

        /// <summary>
        /// m and mm are always the minute. M and MM are the month or the minute, as in a German format.
        /// </summary>
        LowerCaseIsMinute,

        /// <summary>
        /// M and MM are always the month, and m and mm are always the minute. A Turkish format has different letters for them.
        /// </summary>
        Separate,
    }
}
