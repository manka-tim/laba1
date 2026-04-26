package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.sql.*;
import java.util.Scanner;

public class Part2 {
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
            System.out.println("3. Ввести две строки с клавиатуры, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("4. Подсчитать размер ранее введенных строк, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("5. Объединить две строки в единое целое, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("6. Сравнить две ранее введенные строки, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("7. Сохранить все данные (вышеполученные результаты) из MySQL/PostgreSQL в Excel и вывести на экран.");
            System.out.println("0. Выход");
            System.out.print("Введите пункт меню: ");

            menu = input.nextInt();
            input.nextLine();

            if (menu == 1) {
                showTables();
            } else if (menu == 2) {
                createTable();
            } else if (menu == 3) {
                enterStrings();
            } else if (menu == 4) {
                countSize();
            } else if (menu == 5) {
                joinStrings();
            } else if (menu == 6) {
                compareStrings();
            } else if (menu == 7) {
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
                    "CREATE TABLE IF NOT EXISTS string_results (" +
                            "id SERIAL PRIMARY KEY, " +
                            "operation VARCHAR(150), " +
                            "first_string TEXT, " +
                            "second_string TEXT, " +
                            "result TEXT" +
                            ")"
            );

            System.out.println("Таблица string_results создана");

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    static void enterStrings() {
        System.out.print("Введите первую строку: ");
        firstString = input.nextLine();

        System.out.print("Введите вторую строку: ");
        secondString = input.nextLine();

        saveResult("Ввод двух строк", firstString, secondString, "Строки сохранены");

        System.out.println("Первая строка: " + firstString);
        System.out.println("Вторая строка: " + secondString);
    }

    static void countSize() {
        if (firstString.equals("") && secondString.equals("")) {
            System.out.println("Сначала введите строки через пункт 3");
        } else {
            int size1 = firstString.length();
            int size2 = secondString.length();

            String result = "Размер первой строки: " + size1 + ", размер второй строки: " + size2;

            saveResult("Подсчет размера строк", firstString, secondString, result);

            System.out.println(result);
        }
    }

    static void joinStrings() {
        if (firstString.equals("") && secondString.equals("")) {
            System.out.println("Сначала введите строки через пункт 3");
        } else {
            String result = firstString + secondString;

            saveResult("Объединение строк", firstString, secondString, result);

            System.out.println("Результат: " + result);
        }
    }

    static void compareStrings() {
        if (firstString.equals("") && secondString.equals("")) {
            System.out.println("Сначала введите строки через пункт 3");
        } else {
            String result;

            if (firstString.equals(secondString)) {
                result = "Строки равны";
            } else {
                result = "Строки не равны";
            }

            saveResult("Сравнение строк", firstString, secondString, result);

            System.out.println(result);
        }
    }

    static void saveResult(String operation, String firstString, String secondString, String result) {
        try {
            Connection con = getConnection();

            PreparedStatement stmt = con.prepareStatement(
                    "INSERT INTO string_results(operation, first_string, second_string, result) VALUES (?, ?, ?, ?)"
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
            ResultSet rs = stmt.executeQuery("SELECT * FROM string_results");

            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("string_results");

            Row row = sheet.createRow(0);
            row.createCell(0).setCellValue("id");
            row.createCell(1).setCellValue("operation");
            row.createCell(2).setCellValue("first_string");
            row.createCell(3).setCellValue("second_string");
            row.createCell(4).setCellValue("result");

            int i = 1;

            System.out.println("Данные из таблицы string_results:");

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

            FileOutputStream file = new FileOutputStream("string_results.xlsx");
            workbook.write(file);

            file.close();
            workbook.close();
            rs.close();
            stmt.close();
            con.close();

            System.out.println("Файл string_results.xlsx создан");
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}