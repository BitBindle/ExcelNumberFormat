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
        /// True if a positive value can meet the condition.
        /// </summary>
        public bool CanMatchPositive()
        {
            switch (Operator)
            {
                case "<":
                case "<=":
                case "=":
                    return Value > 0;
            }

            return true;
        }
    }
}
