package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.sql.*;
import java.util.Scanner;

public class Part4{
    static Scanner input = new Scanner(System.in);

    static String url = "jdbc:postgresql://localhost:5432/laba1";
    static String user = "postgres";
    static String password = "1";

    static String firstString = "";
    static String secondString = "";

    public static void main(String[] args) {
        int menu;

        do {
            System.out.println();
            System.out.println("1. Вывести все таблицы из MySQL/PostgreSQL.");
            System.out.println("2. Создать таблицу в MySQL/PostgreSQL.");
            System.out.println("3. Возвращение подстроки по индексам, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("4. Перевод строк в верхний и нижний регистры, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("5. Поиск подстроки и определение окончания подстроки, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("6. Сохранить все данные (вышеполученные результаты) из MySQL/PostgreSQL в Excel и вывести на экран.");
            System.out.println("0. Выход");
            System.out.print("Введите пункт меню: ");

            menu = input.nextInt();
            input.nextLine();

            if (menu == 1) {
                showTables();
            } else if (menu == 2) {
                createTable();
            } else if (menu == 3) {
                substringTask();
            } else if (menu == 4) {
                registerTask();
            } else if (menu == 5) {
                searchTask();
            } else if (menu == 6) {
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
                    "CREATE TABLE IF NOT EXISTS string_part4_results (" +
                            "id SERIAL PRIMARY KEY, " +
                            "operation VARCHAR(200), " +
                            "first_string TEXT, " +
                            "second_string TEXT, " +
                            "result TEXT" +
                            ")"
            );

            System.out.println("Таблица string_part4_results создана");

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    static void inputStrings() {
        System.out.print("Введите первую строку: ");
        firstString = input.nextLine();

        System.out.print("Введите вторую строку: ");
        secondString = input.nextLine();
    }

    static void substringTask() {
        inputStrings();

        System.out.print("Введите начальный индекс: ");
        int start = input.nextInt();

        System.out.print("Введите конечный индекс: ");
        int end = input.nextInt();
        input.nextLine();

        try {
            String result1 = firstString.substring(start, end);
            String result2 = secondString.substring(start, end);

            String result = "Первая подстрока: " + result1 + "; Вторая подстрока: " + result2;

            saveResult("Возвращение подстроки по индексам", firstString, secondString, result);

            System.out.println(result);
        } catch (Exception e) {
            System.out.println("Ошибка: неверные индексы");
        }
    }

    static void registerTask() {
        inputStrings();

        String result = "Первая строка верхний регистр: " + firstString.toUpperCase() +
                "; Первая строка нижний регистр: " + firstString.toLowerCase() +
                "; Вторая строка верхний регистр: " + secondString.toUpperCase() +
                "; Вторая строка нижний регистр: " + secondString.toLowerCase();

        saveResult("Перевод строк в верхний и нижний регистры", firstString, secondString, result);

        System.out.println(result);
    }

    static void searchTask() {
        inputStrings();

        System.out.print("Введите подстроку для поиска: ");
        String search = input.nextLine();

        boolean containsFirst = firstString.contains(search);
        boolean containsSecond = secondString.contains(search);

        boolean endsFirst = firstString.endsWith(search);
        boolean endsSecond = secondString.endsWith(search);

        String result = "Первая строка содержит подстроку: " + containsFirst +
                "; Вторая строка содержит подстроку: " + containsSecond +
                "; Первая строка заканчивается подстрокой: " + endsFirst +
                "; Вторая строка заканчивается подстрокой: " + endsSecond;

        saveResult("Поиск подстроки и определение окончания подстроки", firstString, secondString, result);

        System.out.println(result);
    }

    static void saveResult(String operation, String firstString, String secondString, String result) {
        try {
            Connection con = getConnection();

            PreparedStatement stmt = con.prepareStatement(
                    "INSERT INTO string_part4_results(operation, first_string, second_string, result) VALUES (?, ?, ?, ?)"
            );

            stmt.setString(1, operation);
            stmt.setString(2, firstString);
            stmt.setString(3, secondString);
            stmt.setString(4, result);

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
            ResultSet rs = stmt.executeQuery("SELECT * FROM string_part4_results");

            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("string_part4_results");

            Row row = sheet.createRow(0);
            row.createCell(0).setCellValue("id");
            row.createCell(1).setCellValue("operation");
            row.createCell(2).setCellValue("first_string");
            row.createCell(3).setCellValue("second_string");
            row.createCell(4).setCellValue("result");

            int i = 1;

            System.out.println("Данные из таблицы string_part4_results:");

            while (rs.next()) {
                int id = rs.getInt("id");
                String operation = rs.getString("operation");
                String first = rs.getString("first_string");
                String second = rs.getString("second_string");
                String result = rs.getString("result");

                System.out.println(id + " | " + operation + " | " + first + " | " + second + " | " + result);

                Row newRow = sheet.createRow(i);
                newRow.createCell(0).setCellValue(id);
                newRow.createCell(1).setCellValue(operation);
                newRow.createCell(2).setCellValue(first);
                newRow.createCell(3).setCellValue(second);
                newRow.createCell(4).setCellValue(result);

                i++;
            }

            FileOutputStream file = new FileOutputStream("string_part4_results.xlsx");
            workbook.write(file);

            file.close();
            workbook.close();
            rs.close();
            stmt.close();
            con.close();

            System.out.println("Файл string_part4_results.xlsx создан");
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}