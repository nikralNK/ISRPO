import java.util.Scanner;

public class Main {
    public static void main(String[] args) {
        java.io.Console console = System.console();

        String name;
        if (console != null) {
            name = console.readLine("Введите ваше имя: ");
        } else {
            Scanner scanner = new Scanner(System.in, "CP866");
            System.out.print("Введите ваше имя: ");
            name = scanner.hasNextLine() ? scanner.nextLine() : "студент";
        }

        System.out.println("Привет, " + name + ", добро пожаловать в мир программирования!");
    }
}
