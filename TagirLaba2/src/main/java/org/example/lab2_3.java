package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.sql.*;
import java.util.Scanner;

abstract class ArrayPI2 {
    protected static Scanner input = new Scanner(System.in);

    protected static String url = "jdbc:postgresql://localhost:5432/dblabs";
    protected static String login = "postgres";
    protected static String password = "1234";

    protected static int[] array = new int[35];

    static Connection podkluchenie() throws SQLException {
        Connection con = DriverManager.getConnection(url, login, password);
        return con;
    }

    public abstract void action();

    protected void vivodMassiva(int[] arr) {
        for (int i = 0; i < arr.length; i++) {
            System.out.print(arr[i] + " ");
        }
        System.out.println();
    }

    protected void zapisMassiva(String operation, int[] arr) {
        try {
            Connection con = podkluchenie();

            PreparedStatement stmt = con.prepareStatement(
                    "INSERT INTO array_sort_history(operation, position_number, value_number) VALUES (?, ?, ?)"
            );

            for (int i = 0; i < arr.length; i++) {
                stmt.setString(1, operation);
                stmt.setInt(2, i + 1);
                stmt.setInt(3, arr[i]);

                stmt.executeUpdate();
            }

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка записи: " + e.getMessage());
        }
    }
}

class ShowTables extends ArrayPI2 {
    @Override
    public void action() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();

            ResultSet rs = stmt.executeQuery(
                    "SELECT table_name FROM information_schema.tables WHERE table_schema = 'public'"
            );

            System.out.println("Таблицы базы данных:");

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
}

class CreateArrayTable extends ArrayPI2 {
    @Override
    public void action() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();

            String sql = "CREATE TABLE IF NOT EXISTS array_sort_history (" +
                    "id SERIAL PRIMARY KEY, " +
                    "operation VARCHAR(100), " +
                    "position_number INT, " +
                    "value_number INT" +
                    ")";

            stmt.executeUpdate(sql);

            System.out.println("Таблица array_sort_history создана");

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}

class InputArray extends ArrayPI2 {
    @Override
    public void action() {
        System.out.println("Введите одномерный массив из 35 элементов:");

        for (int i = 0; i < array.length; i++) {
            while (true) {
                try {
                    System.out.print("array[" + i + "] = ");
                    array[i] = Integer.parseInt(input.nextLine());
                    break;
                } catch (Exception e) {
                    System.out.println("Ошибка. Введите целое число.");
                }
            }
        }

        zapisMassiva("Исходный массив", array);

        System.out.println("Исходный массив:");
        vivodMassiva(array);
    }
}

final class Sort extends ArrayPI2 {
    @Override
    public void action() {
        int[] vozrastanie = array.clone();
        int[] ubyvanie = array.clone();

        for (int i = 0; i < vozrastanie.length - 1; i++) {
            for (int j = 0; j < vozrastanie.length - i - 1; j++) {
                if (vozrastanie[j] > vozrastanie[j + 1]) {
                    int temp = vozrastanie[j];
                    vozrastanie[j] = vozrastanie[j + 1];
                    vozrastanie[j + 1] = temp;
                }
            }
        }

        for (int i = 0; i < ubyvanie.length - 1; i++) {
            for (int j = 0; j < ubyvanie.length - i - 1; j++) {
                if (ubyvanie[j] < ubyvanie[j + 1]) {
                    int temp = ubyvanie[j];
                    ubyvanie[j] = ubyvanie[j + 1];
                    ubyvanie[j + 1] = temp;
                }
            }
        }

        zapisMassiva("Сортировка по возрастанию", vozrastanie);
        zapisMassiva("Сортировка по убыванию", ubyvanie);

        System.out.println("Массив по возрастанию:");
        vivodMassiva(vozrastanie);

        System.out.println("Массив по убыванию:");
        vivodMassiva(ubyvanie);
    }
}

class ExportExcel extends ArrayPI2 {
    @Override
    public void action() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();

            ResultSet rs = stmt.executeQuery("SELECT * FROM array_sort_history ORDER BY id");

            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("array_sort_history");

            Row row = sheet.createRow(0);
            row.createCell(0).setCellValue("id");
            row.createCell(1).setCellValue("operation");
            row.createCell(2).setCellValue("position_number");
            row.createCell(3).setCellValue("value_number");

            int i = 1;

            System.out.println("Данные из таблицы array_sort_history:");
            System.out.println("id | operation | position_number | value_number");

            while (rs.next()) {
                int id = rs.getInt("id");
                String operation = rs.getString("operation");
                int position = rs.getInt("position_number");
                int value = rs.getInt("value_number");

                System.out.println(id + " | " + operation + " | " + position + " | " + value);

                Row newRow = sheet.createRow(i);

                newRow.createCell(0).setCellValue(id);
                newRow.createCell(1).setCellValue(operation);
                newRow.createCell(2).setCellValue(position);
                newRow.createCell(3).setCellValue(value);

                i++;
            }

            for (int j = 0; j < 4; j++) {
                sheet.autoSizeColumn(j);
            }

            FileOutputStream file = new FileOutputStream("array_sort_history.xlsx");
            workbook.write(file);

            file.close();
            workbook.close();
            rs.close();
            stmt.close();
            con.close();

            System.out.println("Файл array_sort_history.xlsx создан");
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}

public class lab2_3 {
    static Scanner input = new Scanner(System.in);

    public static void main(String[] args) {
        int punkt = -1;

        while (punkt != 0) {
            System.out.println();
            System.out.println("1. Вывести все таблицы из PostgreSQL.");
            System.out.println("2. Создать таблицу в PostgreSQL.");
            System.out.println("3. Ввести одномерный массив и сохранить в PostgreSQL.");
            System.out.println("4. Отсортировать массив и сохранить в PostgreSQL.");
            System.out.println("5. Сохранить результаты из PostgreSQL в Excel и вывести их в консоль.");
            System.out.println("0. Выход");

            while (true) {
                try {
                    System.out.print("Введите пункт меню: ");
                    punkt = Integer.parseInt(input.nextLine());
                    break;
                } catch (Exception e) {
                    System.out.println("Ошибка. Введите число.");
                }
            }

            ArrayPI2 object = null;

            if (punkt == 1) {
                object = new ShowTables();
            } else if (punkt == 2) {
                object = new CreateArrayTable();
            } else if (punkt == 3) {
                object = new InputArray();
            } else if (punkt == 4) {
                object = new Sort();
            } else if (punkt == 5) {
                object = new ExportExcel();
            } else if (punkt == 0) {
                System.out.println("Выход из программы");
            } else {
                System.out.println("Такого пункта меню нет");
            }

            if (object != null) {
                object.action();
            }
        }
    }
}