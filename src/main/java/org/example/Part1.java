package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.sql.*;
import java.util.Scanner;

public class Part1 {
    static Scanner input = new Scanner(System.in);

    static String url = "jdbc:postgresql://localhost:5432/laba1";
    static String user = "postgres";
    static String password = "1";

    public static void main(String[] args) {
        int menu;

        do {
            System.out.println();
            System.out.println("1. Вывести все таблицы из MySQL/PostgreSQL.");
            System.out.println("2. Создать таблицу в MySQL/PostgreSQL.");
            System.out.println("3. Сложение чисел, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("4. Вычитание чисел, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("5. Умножение чисел, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("6. Деление чисел, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("7. Деление чисел по модулю (остаток), результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("8. Возведение числа в модуль, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("9. Возведение числа в степень, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("10. Сохранить все данные (вышеполученные результаты) из MySQL/PostgreSQL в Excel и вывести на экран.");
            System.out.println("0. Выход");
            System.out.print("Введите пункт меню: ");

            menu = input.nextInt();

            if (menu == 1) {
                showTables();
            } else if (menu == 2) {
                createTable();
            } else if (menu == 3) {
                addition();
            } else if (menu == 4) {
                subtraction();
            } else if (menu == 5) {
                multiplication();
            } else if (menu == 6) {
                division();
            } else if (menu == 7) {
                remainder();
            } else if (menu == 8) {
                module();
            } else if (menu == 9) {
                power();
            } else if (menu == 10) {
                saveToExcel();
            } else if (menu == 0) {
                System.out.println("Программа завершена");
            } else {
                System.out.println("Такого пункта нет");
            }

        } while (menu != 0);
    }

    static Connection getConnection() throws SQLException {
        Connection con = DriverManager.getConnection(url, user, password);
        return con;
    }

    static void showTables() {
        try {
            Connection con = getConnection();
            Statement stmt = con.createStatement();

            ResultSet rs = stmt.executeQuery(
                    "SELECT table_name FROM information_schema.tables WHERE table_schema = 'public'"
            );

            System.out.println("Таблицы в базе данных:");

            while (rs.next()) {
                System.out.println(rs.getString("table_name"));
            }

            rs.close();
            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    static void createTable() {
        try {
            Connection con = getConnection();
            Statement stmt = con.createStatement();

            stmt.executeUpdate(
                    "CREATE TABLE IF NOT EXISTS results (" +
                            "id SERIAL PRIMARY KEY, " +
                            "operation VARCHAR(100), " +
                            "number1 DOUBLE PRECISION, " +
                            "number2 DOUBLE PRECISION, " +
                            "result DOUBLE PRECISION" +
                            ")"
            );

            System.out.println("Таблица results создана");

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    static void addition() {
        System.out.print("Введите первое число: ");
        double a = input.nextDouble();

        System.out.print("Введите второе число: ");
        double b = input.nextDouble();

        double result = a + b;

        saveResult("Сложение", a, b, result);
        System.out.println("Результат: " + result);
    }

    static void subtraction() {
        System.out.print("Введите первое число: ");
        double a = input.nextDouble();

        System.out.print("Введите второе число: ");
        double b = input.nextDouble();

        double result = a - b;

        saveResult("Вычитание", a, b, result);
        System.out.println("Результат: " + result);
    }

    static void multiplication() {
        System.out.print("Введите первое число: ");
        double a = input.nextDouble();

        System.out.print("Введите второе число: ");
        double b = input.nextDouble();

        double result = a * b;

        saveResult("Умножение", a, b, result);
        System.out.println("Результат: " + result);
    }

    static void division() {
        System.out.print("Введите первое число: ");
        double a = input.nextDouble();

        System.out.print("Введите второе число: ");
        double b = input.nextDouble();

        if (b == 0) {
            System.out.println("На ноль делить нельзя");
        } else {
            double result = a / b;
            saveResult("Деление", a, b, result);
            System.out.println("Результат: " + result);
        }
    }

    static void remainder() {
        System.out.print("Введите первое число: ");
        double a = input.nextDouble();

        System.out.print("Введите второе число: ");
        double b = input.nextDouble();

        if (b == 0) {
            System.out.println("На ноль делить нельзя");
        } else {
            double result = a % b;
            saveResult("Деление по модулю", a, b, result);
            System.out.println("Результат: " + result);
        }
    }

    static void module() {
        System.out.print("Введите число: ");
        double a = input.nextDouble();

        double result = Math.abs(a);

        saveResult("Возведение числа в модуль", a, 0, result);
        System.out.println("Результат: " + result);
    }

    static void power() {
        System.out.print("Введите число: ");
        double a = input.nextDouble();

        System.out.print("Введите степень: ");
        double b = input.nextDouble();

        double result = Math.pow(a, b);

        saveResult("Возведение числа в степень", a, b, result);
        System.out.println("Результат: " + result);
    }

    static void saveResult(String operation, double number1, double number2, double result) {
        try {
            Connection con = getConnection();

            PreparedStatement stmt = con.prepareStatement(
                    "INSERT INTO results(operation, number1, number2, result) VALUES (?, ?, ?, ?)"
            );

            stmt.setString(1, operation);
            stmt.setDouble(2, number1);
            stmt.setDouble(3, number2);
            stmt.setDouble(4, result);

            stmt.executeUpdate();

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка сохранения: " + e.getMessage());
        }
    }

    static void saveToExcel() {
        try {
            Connection con = getConnection();
            Statement stmt = con.createStatement();
            ResultSet rs = stmt.executeQuery("SELECT * FROM results");

            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("results");

            Row row = sheet.createRow(0);
            row.createCell(0).setCellValue("id");
            row.createCell(1).setCellValue("operation");
            row.createCell(2).setCellValue("number1");
            row.createCell(3).setCellValue("number2");
            row.createCell(4).setCellValue("result");

            int i = 1;

            System.out.println("Данные из таблицы results:");

            while (rs.next()) {
                int id = rs.getInt("id");
                String operation = rs.getString("operation");
                double number1 = rs.getDouble("number1");
                double number2 = rs.getDouble("number2");
                double result = rs.getDouble("result");

                System.out.println(id + " | " + operation + " | " + number1 + " | " + number2 + " | " + result);

                Row newRow = sheet.createRow(i);
                newRow.createCell(0).setCellValue(id);
                newRow.createCell(1).setCellValue(operation);
                newRow.createCell(2).setCellValue(number1);
                newRow.createCell(3).setCellValue(number2);
                newRow.createCell(4).setCellValue(result);

                i++;
            }

            FileOutputStream file = new FileOutputStream("results.xlsx");
            workbook.write(file);

            file.close();
            workbook.close();
            rs.close();
            stmt.close();
            con.close();

            System.out.println("Файл results.xlsx создан");
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}