namespace ExcelNumberFormat
{
    internal class Condition
    {
        public string Operator { get; set; }
        public double Value { get; set; }

        public bool Evaluate(double lhs)
        {
            switch (Operator)
            {
                case "<":
                    return lhs < Value;
                case "<=":
                    return lhs <= Value;
                case ">":
                    return lhs > Value;
                case ">=":
                    return lhs >= Value;
                case "<>":
                    return lhs != Value;
                case "=":
                    return lhs == Value;
            }

            return false;
        }

        /// <summary>
        /// True if the section after this condition gets a negative number without its sign, as in "[>0]0;0".
        /// Excel keeps the sign if the condition does not match all positive numbers: "[>=100]0;0.00" shows -1.5 as -1.50.
        /// </summary>
        public bool HidesSignOfNextSection()
        {
            return Operator != "=" && Value <= 0;
        }

        /// <summary>
        /// True if only negative numbers can meet the condition. "[&lt;=0]" also matches 0, so its section keeps the sign.
        /// </summary>
        public bool MatchesOnlyNegative()
        {
            switch (Operator)
            {
                case "<":
                    return Value <= 0;
                case "<=":
                case "=":
                    return Value < 0;
            }

            return false;
        }
    }
}
