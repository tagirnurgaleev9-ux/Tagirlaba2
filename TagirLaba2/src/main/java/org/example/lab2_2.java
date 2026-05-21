package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.sql.*;
import java.util.Scanner;

abstract class ArrayPI {
    protected static Scanner input = new Scanner(System.in);

    protected static String url = "jdbc:postgresql://localhost:5432/dblabs";
    protected static String login = "postgres";
    protected static String password = "1234";

    protected static int[][] matrica1 = new int[7][7];
    protected static int[][] matrica2 = new int[7][7];
    protected static int[][] result = new int[7][7];

    static Connection podkluchenie() throws SQLException {
        Connection con = DriverManager.getConnection(url, login, password);
        return con;
    }

    public abstract void action();

    protected void vivodMatrici(int[][] matrix) {
        for (int i = 0; i < 7; i++) {
            for (int j = 0; j < 7; j++) {
                System.out.print(matrix[i][j] + "\t");
            }
            System.out.println();
        }
    }

    protected void zapisMatrici(String name, int[][] matrix) {
        try {
            Connection con = podkluchenie();

            PreparedStatement stmt = con.prepareStatement(
                    "INSERT INTO matrix_history(matrix_name, row_number, col1, col2, col3, col4, col5, col6, col7) " +
                            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)"
            );

            for (int i = 0; i < 7; i++) {
                stmt.setString(1, name);
                stmt.setInt(2, i + 1);

                for (int j = 0; j < 7; j++) {
                    stmt.setInt(j + 3, matrix[i][j]);
                }

                stmt.executeUpdate();
            }

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка записи: " + e.getMessage());
        }
    }
}

class TableView extends ArrayPI {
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

class TableCreate extends ArrayPI {
    @Override
    public void action() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();

            String sql = "CREATE TABLE IF NOT EXISTS matrix_history (" +
                    "id SERIAL PRIMARY KEY, " +
                    "matrix_name VARCHAR(100), " +
                    "row_number INT, " +
                    "col1 INT, " +
                    "col2 INT, " +
                    "col3 INT, " +
                    "col4 INT, " +
                    "col5 INT, " +
                    "col6 INT, " +
                    "col7 INT" +
                    ")";

            stmt.executeUpdate(sql);

            System.out.println("Таблица matrix_history создана");

            stmt.close();
            con.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}

class MatrixInput extends ArrayPI {
    @Override
    public void action() {
        System.out.println("Введите первую матрицу 7 на 7:");

        for (int i = 0; i < 7; i++) {
            for (int j = 0; j < 7; j++) {
                while (true) {
                    try {
                        System.out.print("matrica1[" + i + "][" + j + "] = ");
                        matrica1[i][j] = Integer.parseInt(input.nextLine());
                        break;
                    } catch (Exception e) {
                        System.out.println("Ошибка. Введите целое число.");
                    }
                }
            }
        }

        System.out.println("Введите вторую матрицу 7 на 7:");

        for (int i = 0; i < 7; i++) {
            for (int j = 0; j < 7; j++) {
                while (true) {
                    try {
                        System.out.print("matrica2[" + i + "][" + j + "] = ");
                        matrica2[i][j] = Integer.parseInt(input.nextLine());
                        break;
                    } catch (Exception e) {
                        System.out.println("Ошибка. Введите целое число.");
                    }
                }
            }
        }

        zapisMatrici("Первая матрица", matrica1);
        zapisMatrici("Вторая матрица", matrica2);

        System.out.println("Первая матрица:");
        vivodMatrici(matrica1);

        System.out.println("Вторая матрица:");
        vivodMatrici(matrica2);
    }
}

class MatrixMultiply extends ArrayPI {
    @Override
    public void action() {
        for (int i = 0; i < 7; i++) {
            for (int j = 0; j < 7; j++) {
                result[i][j] = 0;

                for (int k = 0; k < 7; k++) {
                    result[i][j] = result[i][j] + matrica1[i][k] * matrica2[k][j];
                }
            }
        }

        zapisMatrici("Произведение матриц", result);

        System.out.println("Произведение матриц:");
        vivodMatrici(result);
    }
}

class MatrixExcel extends ArrayPI {
    @Override
    public void action() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();
            ResultSet rs = stmt.executeQuery("SELECT * FROM matrix_history ORDER BY id");

            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("matrix_history");

            Row row = sheet.createRow(0);
            row.createCell(0).setCellValue("id");
            row.createCell(1).setCellValue("matrix_name");
            row.createCell(2).setCellValue("row_number");
            row.createCell(3).setCellValue("col1");
            row.createCell(4).setCellValue("col2");
            row.createCell(5).setCellValue("col3");
            row.createCell(6).setCellValue("col4");
            row.createCell(7).setCellValue("col5");
            row.createCell(8).setCellValue("col6");
            row.createCell(9).setCellValue("col7");

            int i = 1;

            System.out.println("Данные из таблицы matrix_history:");

            while (rs.next()) {
                int id = rs.getInt("id");
                String name = rs.getString("matrix_name");
                int rowNumber = rs.getInt("row_number");

                System.out.println(
                        id + " | " + name + " | " + rowNumber + " | " +
                                rs.getInt("col1") + " | " +
                                rs.getInt("col2") + " | " +
                                rs.getInt("col3") + " | " +
                                rs.getInt("col4") + " | " +
                                rs.getInt("col5") + " | " +
                                rs.getInt("col6") + " | " +
                                rs.getInt("col7")
                );

                Row newRow = sheet.createRow(i);

                newRow.createCell(0).setCellValue(id);
                newRow.createCell(1).setCellValue(name);
                newRow.createCell(2).setCellValue(rowNumber);
                newRow.createCell(3).setCellValue(rs.getInt("col1"));
                newRow.createCell(4).setCellValue(rs.getInt("col2"));
                newRow.createCell(5).setCellValue(rs.getInt("col3"));
                newRow.createCell(6).setCellValue(rs.getInt("col4"));
                newRow.createCell(7).setCellValue(rs.getInt("col5"));
                newRow.createCell(8).setCellValue(rs.getInt("col6"));
                newRow.createCell(9).setCellValue(rs.getInt("col7"));

                i++;
            }

            for (int j = 0; j < 10; j++) {
                sheet.autoSizeColumn(j);
            }

            FileOutputStream file = new FileOutputStream("matrix_history.xlsx");
            workbook.write(file);

            file.close();
            workbook.close();
            rs.close();
            stmt.close();
            con.close();

            System.out.println("Файл matrix_history.xlsx создан");
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}

public class lab2_2 {
    static Scanner input = new Scanner(System.in);

    public static void main(String[] args) {
        int punkt = -1;

        while (punkt != 0) {
            System.out.println();
            System.out.println("1. Вывести все таблицы из PostgreSQL.");
            System.out.println("2. Создать таблицу в PostgreSQL.");
            System.out.println("3. Ввести две матрицы и сохранить их в PostgreSQL.");
            System.out.println("4. Перемножить матрицы, сохранить результат и вывести.");
            System.out.println("5. Сохранить результаты из PostgreSQL в Excel и вывести.");
            System.out.println("0. Выход");
            System.out.print("Введите пункт меню: ");

            punkt = Integer.parseInt(input.nextLine());

            ArrayPI object = null;

            if (punkt == 1) {
                object = new TableView();
            } else if (punkt == 2) {
                object = new TableCreate();
            } else if (punkt == 3) {
                object = new MatrixInput();
            } else if (punkt == 4) {
                object = new MatrixMultiply();
            } else if (punkt == 5) {
                object = new MatrixExcel();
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