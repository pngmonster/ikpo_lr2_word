namespace WordLabUI.Models
{
    public class FunctionResult
    {
        public double X { get; set; }
        public double Y { get; set; }
        public double Z { get; set; }
        public double F { get; set; }
    }

    public class CalculationParameters
    {
        public double Start { get; set; }
        public double End { get; set; }
        public double Step { get; set; }
    }
}