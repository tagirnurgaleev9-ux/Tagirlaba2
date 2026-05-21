package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.sql.*;
import java.util.Scanner;

class TextOperation {
    private String firstString;
    private String secondString;
    private String resultString;

    public TextOperation() {
        firstString = "";
        secondString = "";
        resultString = "";
    }

    public String getFirstString() {
        return firstString;
    }

    public void setFirstString(String firstString) {
        this.firstString = firstString;
    }

    public String getSecondString() {
        return secondString;
    }

    public void setSecondString(String secondString) {
        this.secondString = secondString;
    }

    public String getResultString() {
        return resultString;
    }

    public void setResultString(String resultString) {
        this.resultString = resultString;
    }

    public void reverseText() {
        StringBuffer buffer = new StringBuffer(firstString);
        resultString = buffer.reverse().toString();
    }

    public void appendText() {
        StringBuffer buffer = new StringBuffer(firstString);
        buffer.append(secondString);
        resultString = buffer.toString();
    }
}

public class lab2_1 {
    static Scanner input = new Scanner(System.in);

    static String url = "jdbc:postgresql://localhost:5432/dblabs";
    static String login = "postgres";
    static String password = "1234";

    public static void main(String[] args) {
        int punkt = -1;

        while (punkt != 0) {
            System.out.println();
            System.out.println("1. Вывести все таблицы из PostgreSQL.");
            System.out.println("2. Создать таблицу в PostgreSQL.");
            System.out.println("3. Изменить порядок символов строки на обратный.");
            System.out.println("4. Добавить одну строку в другую.");
            System.out.println("5. Сохранить данные из PostgreSQL в Excel и вывести.");
            System.out.println("0. Выход");
            System.out.print("Введите пункт меню: ");

            punkt = Integer.parseInt(input.nextLine());

            if (punkt == 1) {
                vivodTablic();
            } else if (punkt == 2) {
                sozdatTablicu();
            } else if (punkt == 3) {
                obratniyPoryadok();
            } else if (punkt == 4) {
                dobavlenieStroki();
            } else if (punkt == 5) {
                excel();
            } else if (punkt == 0) {
                System.out.println("Выход из программы");
            } else {
                System.out.println("Такого пункта меню нет");
            }
        }
    }

    static Connection podkluchenie() throws SQLException {
        Connection con = DriverManager.getConnection(url, login, password);
        return con;
    }

    static void vivodTablic() {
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

    static void sozdatTablicu() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();

            String sql = "CREATE TABLE IF NOT EXISTS string_buffer_history (" +
                    "id SERIAL PRIMARY KEY, " +
                    "operation VARCHAR(100), " +
                    "first_string TEXT, " +
                    "second_string TEXT, " +
                    "result_string TEXT" +
                    ")";

            stmt.executeUpdate(sql);

            System.out.println("Таблица string_buffer_history создана");

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    static String vvodDlinnoyStroki(String text) {
        String stroka;

        do {
            System.out.print(text);
            stroka = input.nextLine();

            if (stroka.length() < 50) {
                System.out.println("Ошибка. Строка должна быть не менее 50 символов.");
            }

        } while (stroka.length() < 50);

        return stroka;
    }

    static void obratniyPoryadok() {
        TextOperation operation = new TextOperation();

        String stroka = vvodDlinnoyStroki("Введите строку не менее 50 символов: ");

        operation.setFirstString(stroka);
        operation.reverseText();

        zapis(
                "Обратный порядок символов",
                operation.getFirstString(),
                operation.getSecondString(),
                operation.getResultString()
        );

        System.out.println("Исходная строка: " + operation.getFirstString());
        System.out.println("Результат: " + operation.getResultString());
    }

    static void dobavlenieStroki() {
        TextOperation operation = new TextOperation();

        String stroka1 = vvodDlinnoyStroki("Введите первую строку не менее 50 символов: ");
        String stroka2 = vvodDlinnoyStroki("Введите вторую строку не менее 50 символов: ");

        operation.setFirstString(stroka1);
        operation.setSecondString(stroka2);
        operation.appendText();

        zapis(
                "Добавление одной строки в другую",
                operation.getFirstString(),
                operation.getSecondString(),
                operation.getResultString()
        );

        System.out.println("Первая строка: " + operation.getFirstString());
        System.out.println("Вторая строка: " + operation.getSecondString());
        System.out.println("Результат: " + operation.getResultString());
    }

    static void zapis(String operation, String firstString, String secondString, String resultString) {
        try {
            Connection con = podkluchenie();

            PreparedStatement stmt = con.prepareStatement(
                    "INSERT INTO string_buffer_history(operation, first_string, second_string, result_string) VALUES (?, ?, ?, ?)"
            );

            stmt.setString(1, operation);
            stmt.setString(2, firstString);
            stmt.setString(3, secondString);
            stmt.setString(4, resultString);

            stmt.executeUpdate();

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка записи: " + e.getMessage());
        }
    }

    static void excel() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();
            ResultSet rs = stmt.executeQuery("SELECT * FROM string_buffer_history ORDER BY id");

            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("string_buffer_history");

            Row row = sheet.createRow(0);
            row.createCell(0).setCellValue("id");
            row.createCell(1).setCellValue("operation");
            row.createCell(2).setCellValue("first_string");
            row.createCell(3).setCellValue("second_string");
            row.createCell(4).setCellValue("result_string");

            int i = 1;

            System.out.println("Данные из таблицы string_buffer_history:");

            while (rs.next()) {
                int id = rs.getInt("id");
                String operation = rs.getString("operation");
                String firstString = rs.getString("first_string");
                String secondString = rs.getString("second_string");
                String resultString = rs.getString("result_string");

                System.out.println(id + " | " + operation + " | " + firstString + " | " + secondString + " | " + resultString);

                Row newRow = sheet.createRow(i);

                newRow.createCell(0).setCellValue(id);
                newRow.createCell(1).setCellValue(operation);
                newRow.createCell(2).setCellValue(firstString);
                newRow.createCell(3).setCellValue(secondString);
                newRow.createCell(4).setCellValue(resultString);

                i++;
            }

            for (int j = 0; j < 5; j++) {
                sheet.autoSizeColumn(j);
            }

            FileOutputStream file = new FileOutputStream("string_buffer_history.xlsx");
            workbook.write(file);

            file.close();
            workbook.close();
            rs.close();
            stmt.close();
            con.close();

            System.out.println("Файл string_buffer_history.xlsx создан");
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}