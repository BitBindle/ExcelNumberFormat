using System;
using System.Collections.Generic;
using System.Text;

namespace ExcelNumberFormat
{
    internal static class Evaluator
    {
        private static readonly Section GeneralSection = new Section()
        {
            Type = SectionType.General,
            GeneralTextDateDurationParts = new List<string> { "General" }
        };

        public static Section GetSection(List<Section> sections, object value)
        {
            // Standard format has up to 4 sections:
            // Positive;Negative;Zero;Text
            switch (value)
            {
                case string s:
                    if (sections.Count >= 4)
                        return sections[3];

                    // Fewer than four sections: Excel applies the text-only section containing '@', if any.
                    return GetTextSectionWithPlaceholder(sections);

                case DateTime dt:
                    // TODO: Check date conditions need date helpers and Date1904 knowledge
                    return GetFirstSection(sections, SectionType.Date);

                case TimeSpan ts:
                    return GetNumericSection(sections, ts.TotalDays);

                case double d:
                    return GetNumericSection(sections, d);

                case int i:
                    return GetNumericSection(sections, i);

                case short s:
                    return GetNumericSection(sections, s);

                default:
                    return null;
            }
        }

        private static Section GetTextSectionWithPlaceholder(List<Section> sections)
        {
            foreach (var section in sections)
            {
                if (IsTextSectionWithPlaceholder(section))
                    return section;
            }

            return null;
        }

        private static bool IsTextSectionWithPlaceholder(Section section)
        {
            return section.Type == SectionType.Text && section.GeneralTextDateDurationParts.Contains("@");
        }

        public static Section GetFirstSection(List<Section> sections, SectionType type)
        {
            foreach (var section in sections)
                if (section.Type == type)
                    return section;
            return null;
        }

        /// <summary>
        /// The number of sections for numbers. A last section with "@" is only for text: Excel shows -1.5 with "0;@" as -2.
        /// </summary>
        private static int GetNumericSectionCount(List<Section> sections)
        {
            var count = sections.Count;
            return count > 0 && IsTextSectionWithPlaceholder(sections[count - 1]) ? count - 1 : count;
        }

        /// <summary>
        /// Finds the sections that show a negative number without its sign.
        /// A first or second section with a condition hides the sign only if no number from 0 on meets the condition.
        /// The second of two sections without a condition hides the sign if the first condition is an inequality with a value of 0 or less.
        /// </summary>
        public static void SetHidesSign(List<Section> sections)
        {
            for (var i = 0; i < sections.Count && i < 2; i++)
            {
                var section = sections[i];
                if (section.Condition != null)
                    section.HidesSign = section.Condition.MatchesOnlyNegative();
                else if (i == 1)
                    section.HidesSign = sections[0].Condition == null || GetNumericSectionCount(sections) != 2 || sections[0].Condition.HidesSignOfNextSection();
            }
        }

        private static Section GetNumericSection(List<Section> sections, double value)
        {
            // First section applies if 
            // - Has a condition:
            // - There is 1 section, or
            // - There are 2 sections, and the value is 0 or positive, or
            // - There are >2 sections, and the value is positive
            // The number of sections does not include a last section with "@".
            if (sections.Count < 1)
            {
                return null;
            }

            // A number without another section shows as General: Excel shows 1 with "\"Name: \"@" as 1.
            var count = GetNumericSectionCount(sections);
            if (count == 0)
                return GeneralSection;

            var section0 = sections[0];

            if (section0.Condition != null)
            {
                if (section0.Condition.Evaluate(value))
                {
                    return section0;
                }
            }
            else if (count == 1 || (count == 2 && value >= 0) || (count >= 2 && value > 0))
            {
                return section0;
            }

            if (count < 2)
            {
                return null;
            }

            var section1 = sections[1];

            // First condition didnt match, or was a negative number. Second condition applies if:
            // - Has a condition, or
            // - Value is negative, or
            // - There are two sections, and the first section had a non-matching condition
            if (section1.Condition != null)
            {
                if (section1.Condition.Evaluate(value))
                {
                    return section1;
                }
            }
            else if (value < 0 || (count == 2 && section0.Condition != null))
            {
                return section1;
            }

            // Second condition didnt match, or was positive. The following 
            // sections cannot have conditions, always fall back to the third 
            // section (for zero formatting) if specified.
            if (count < 3)
            {
                return null;
            }

            return sections[2];
        }
    }
}
