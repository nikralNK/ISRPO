namespace Lab1Variant2;

internal class IntegerMatrix
{
    private const int MatrixSize = 5;
    private readonly int[,] values;

    public IntegerMatrix()
    {
        values = new int[MatrixSize, MatrixSize];
    }

    public IntegerMatrix(int[,] source)
    {
        if (source.GetLength(0) != MatrixSize || source.GetLength(1) != MatrixSize)
        {
            throw new ArgumentException($"Матрица должна иметь размер {MatrixSize}x{MatrixSize}.");
        }

        values = new int[MatrixSize, MatrixSize];

        for (var row = 0; row < MatrixSize; row++)
        {
            for (var column = 0; column < MatrixSize; column++)
            {
                values[row, column] = source[row, column];
            }
        }
    }

    public void ReadFromConsole()
    {
        Console.WriteLine($"Введите элементы матрицы {MatrixSize}x{MatrixSize}:");

        for (var row = 0; row < MatrixSize; row++)
        {
            for (var column = 0; column < MatrixSize; column++)
            {
                values[row, column] = ReadInteger($"A[{row + 1},{column + 1}] = ");
            }
        }
    }

    public void Print()
    {
        for (var row = 0; row < MatrixSize; row++)
        {
            for (var column = 0; column < MatrixSize; column++)
            {
                Console.Write($"{values[row, column],6}");
            }

            Console.WriteLine();
        }
    }

    public bool IsSymmetricByMainDiagonal()
    {
        for (var row = 0; row < MatrixSize; row++)
        {
            for (var column = row + 1; column < MatrixSize; column++)
            {
                if (values[row, column] != values[column, row])
                {
                    return false;
                }
            }
        }

        return true;
    }

    private static int ReadInteger(string prompt)
    {
        while (true)
        {
            Console.Write(prompt);
            var input = Console.ReadLine();

            if (int.TryParse(input, out var number))
            {
                return number;
            }

            Console.WriteLine("Ошибка ввода. Введите целое число.");
        }
    }
}
