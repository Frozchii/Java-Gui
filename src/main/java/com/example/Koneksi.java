package com.example;

import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.SQLException;


public class Koneksi {
    private static final String URL = "jdbc:mysql://localhost:3306/datakaryawan";
    private static final String USER = "phpmyadmin";
    private static final String PASSWORD = "1122334455";
    private static Connection koneksi;

    public static Connection getConnection() throws SQLException {
        if (koneksi == null) {
            try  {

                koneksi = DriverManager.getConnection(URL, USER, PASSWORD);

            } catch (SQLException e) {
                System.out.println("Koneksi gagal: " + e.getMessage());
            }

        }
      
        return koneksi;



    }


}
