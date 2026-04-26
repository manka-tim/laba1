package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.sql.*;
import java.util.Scanner;

public class Part3 {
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
            System.out.println("3. Выполнение задачи базового варианта, результат сохранить в MySQL/PostgreSQL с последующим выводом в консоль.");
            System.out.println("4. Сохранить все данные (вышеполученные результаты) из MySQL/PostgreSQL в Excel и вывести на экран.");
            System.out.println("0. Выход");
            System.out.print("Введите пункт меню: ");

            menu = input.nextInt();
            input.nextLine();

            if (menu == 1) {
                showTables();
            } else if (menu == 2) {
                createTable();
            } else if (menu == 3) {
                checkNumbers();
            } else if (menu == 4) {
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
                    "CREATE TABLE IF NOT EXISTS number_results (" +
                            "id SERIAL PRIMARY KEY, " +
                            "value TEXT, " +
                            "result TEXT" +
                            ")"
            );

            System.out.println("Таблица number_results создана");

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    static void checkNumbers() {
        System.out.print("Сколько значений хотите ввести: ");
        int count = input.nextInt();
        input.nextLine();

        for (int i = 0; i < count; i++) {

            int number;

            while (true) {
                System.out.print("Введите число: ");
                String value = input.nextLine();

                try {
                    number = Integer.parseInt(value);
                    break;
                } catch (Exception e) {
                    System.out.println("Ошибка: введите целое число");
                }
            }

            String result;

            if (number % 2 == 0) {
                result = "Целое число, четное";
            } else {
                result = "Целое число, нечетное";
            }

            saveResult(String.valueOf(number), result);

            System.out.println(number + " | " + result);
        }
    }

    static void saveResult(String value, String result) {
        try {
            Connection con = getConnection();

            PreparedStatement stmt = con.prepareStatement(
                    "INSERT INTO number_results(value, result) VALUES (?, ?)"
            );

            stmt.setString(1, value);
            stmt.setString(2, result);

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
            ResultSet rs = stmt.executeQuery("SELECT * FROM number_results");

            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("number_results");

            Row row = sheet.createRow(0);
            row.createCell(0).setCellValue("id");
            row.createCell(1).setCellValue("value");
            row.createCell(2).setCellValue("result");

            int i = 1;

            System.out.println("Данные из таблицы number_results:");

            while (rs.next()) {
                int id = rs.getInt("id");
                String value = rs.getString("value");
                String result = rs.getString("result");

                System.out.println(id + " | " + value + " | " + result);

                Row newRow = sheet.createRow(i);
                newRow.createCell(0).setCellValue(id);
                newRow.createCell(1).setCellValue(value);
                newRow.createCell(2).setCellValue(result);

                i++;
            }

            FileOutputStream file = new FileOutputStream("number_results.xlsx");
            workbook.write(file);

            file.close();
            workbook.close();
            rs.close();
            stmt.close();
            con.close();

            System.out.println("Файл number_results.xlsx создан");
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}