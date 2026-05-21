package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.sql.*;
import java.util.Scanner;

abstract class Student {
    protected static Scanner input = new Scanner(System.in);

    protected static String url = "jdbc:postgresql://localhost:5432/dblabs";
    protected static String login = "postgres";
    protected static String password = "1234";

    private String name;
    private int age;

    static Connection podkluchenie() throws SQLException {
        Connection con = DriverManager.getConnection(url, login, password);
        return con;
    }

    public String getName() {
        return name;
    }

    public void setName(String name) {
        this.name = name;
    }

    public int getAge() {
        return age;
    }

    public void setAge(int age) {
        this.age = age;
    }

    public void action() {
    }
}

class Worker extends Student {
    private double salary;

    public double getSalary() {
        return salary;
    }

    public void setSalary(double salary) {
        this.salary = salary;
    }
}

class ShowTablesPart4 extends Worker {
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
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}

class CreateTablePart4 extends Worker {
    @Override
    public void action() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();

            String sql = "CREATE TABLE IF NOT EXISTS worker_history (" +
                    "id SERIAL PRIMARY KEY, " +
                    "name VARCHAR(100), " +
                    "age INT, " +
                    "salary DOUBLE PRECISION" +
                    ")";

            stmt.executeUpdate(sql);

            System.out.println("Таблица worker_history создана");

            stmt.close();
            con.close();
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}

class InputWorkerPart4 extends Worker {
    @Override
    public void action() {
        System.out.print("Введите имя: ");
        setName(input.nextLine());

        while (true) {
            try {
                System.out.print("Введите возраст: ");
                setAge(Integer.parseInt(input.nextLine()));
                break;
            } catch (Exception e) {
                System.out.println("Ошибка. Введите целое число.");
            }
        }

        while (true) {
            try {
                System.out.print("Введите зарплату: ");
                setSalary(Double.parseDouble(input.nextLine()));
                break;
            } catch (Exception e) {
                System.out.println("Ошибка. Введите число.");
            }
        }

        try {
            Connection con = podkluchenie();

            PreparedStatement stmt = con.prepareStatement(
                    "INSERT INTO worker_history(name, age, salary) VALUES (?, ?, ?)"
            );

            stmt.setString(1, getName());
            stmt.setInt(2, getAge());
            stmt.setDouble(3, getSalary());

            stmt.executeUpdate();

            System.out.println("Данные сохранены:");
            System.out.println(getName() + " | " + getAge() + " | " + getSalary());

            stmt.close();
            con.close();
        } catch (Exception e) {
            System.out.println("Ошибка записи: " + e.getMessage());
        }
    }
}

class SaveResultsPart4 extends Worker {
    @Override
    public void action() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();

            ResultSet rs = stmt.executeQuery(
                    "SELECT * FROM worker_history ORDER BY id"
            );

            System.out.println("Данные из таблицы worker_history:");
            System.out.println("id | name | age | salary");

            while (rs.next()) {
                System.out.println(
                        rs.getInt("id") + " | " +
                                rs.getString("name") + " | " +
                                rs.getInt("age") + " | " +
                                rs.getDouble("salary")
                );
            }

            rs.close();
            stmt.close();
            con.close();
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}

class ExportExcelPart4 extends Worker {
    @Override
    public void action() {
        try {
            Connection con = podkluchenie();
            Statement stmt = con.createStatement();

            ResultSet rs = stmt.executeQuery(
                    "SELECT * FROM worker_history ORDER BY id"
            );

            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("worker_history");

            Row row = sheet.createRow(0);
            row.createCell(0).setCellValue("id");
            row.createCell(1).setCellValue("name");
            row.createCell(2).setCellValue("age");
            row.createCell(3).setCellValue("salary");

            int i = 1;

            System.out.println("Данные из таблицы worker_history:");
            System.out.println("id | name | age | salary");

            while (rs.next()) {
                int id = rs.getInt("id");
                String name = rs.getString("name");
                int age = rs.getInt("age");
                double salary = rs.getDouble("salary");

                System.out.println(id + " | " + name + " | " + age + " | " + salary);

                Row newRow = sheet.createRow(i);

                newRow.createCell(0).setCellValue(id);
                newRow.createCell(1).setCellValue(name);
                newRow.createCell(2).setCellValue(age);
                newRow.createCell(3).setCellValue(salary);

                i++;
            }

            for (int j = 0; j < 4; j++) {
                sheet.autoSizeColumn(j);
            }

            FileOutputStream file = new FileOutputStream("worker_history.xlsx");
            workbook.write(file);

            file.close();
            workbook.close();
            rs.close();
            stmt.close();
            con.close();

            System.out.println("Файл worker_history.xlsx создан");
        } catch (Exception e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }
}

public class lab2_4 {
    static Scanner input = new Scanner(System.in);

    public static void main(String[] args) {
        int punkt = -1;

        while (punkt != 0) {
            System.out.println();
            System.out.println("1. Вывести все таблицы из PostgreSQL.");
            System.out.println("2. Создать таблицу в PostgreSQL.");
            System.out.println("3. Ввести значения всех полей, сохранить в PostgreSQL и вывести в консоль.");
            System.out.println("4. Сохранить все результаты в PostgreSQL с последующим выводом в консоль.");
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

            Student object = null;

            if (punkt == 1) {
                object = new ShowTablesPart4();
            } else if (punkt == 2) {
                object = new CreateTablePart4();
            } else if (punkt == 3) {
                object = new InputWorkerPart4();
            } else if (punkt == 4) {
                object = new SaveResultsPart4();
            } else if (punkt == 5) {
                object = new ExportExcelPart4();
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