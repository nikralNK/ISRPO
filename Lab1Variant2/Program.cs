namespace Lab1Variant2;

internal class Program
{
    private static void Main()
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Console.InputEncoding = System.Text.Encoding.UTF8;

        Console.WriteLine("Лабораторная работа №1. Вариант 2");
        Console.WriteLine("Проверка симметричности квадратной матрицы 5x5 относительно главной диагонали.");
        Console.WriteLine();

        var matrix = new IntegerMatrix();
        matrix.ReadFromConsole();

        Console.WriteLine();
        Console.WriteLine("Введенная матрица:");
        matrix.Print();

        Console.WriteLine();
        if (matrix.IsSymmetricByMainDiagonal())
        {
            Console.WriteLine("Матрица является симметричной относительно главной диагонали.");
        }
        else
        {
            Console.WriteLine("Матрица не является симметричной относительно главной диагонали.");
        }

        Console.WriteLine();
        Console.WriteLine("Работа программы завершена.");
    }
}
