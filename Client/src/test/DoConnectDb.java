package test;

import java.io.FileInputStream;

import java.io.IOException;

import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;

import java.util.ArrayList;
import java.util.List;
import java.util.Properties;

import fpg.com.ConnectDb;

public class DoConnectDb {
    public static void main(String[] args) throws IOException {
        /**
         * 從外部讀入屬性檔
         * args = S:/fsa001/p0nj05/config/prop.properties
         * */
        if (args.length > 1) { // 若傳入的參數大於1個，顯示訊息並離開程式
            System.out.print("<屬性檔絕對路徑>"); //S:/fsa001/p0nj05/config/prop.properties
            System.exit(1);
        }
        String propFile = args[0];
        Properties p = new Properties();
        p.load(new FileInputStream(propFile));
        System.out.println("連線DB執行整檔....");
        ConnectDb conDB = ConnectDb.getInstance(p);
        try (Connection conn = conDB.getConnection();
             Statement stmt = conn.createStatement();
             ResultSet rs = stmt.executeQuery("SELECT dummy FROM dual")) {
            DatabaseMetaData dbm = conn.getMetaData();
            System.out.println("Driver Version: " + dbm.getDriverVersion());
            System.out.println("Database Username is: " + dbm.getUserName());
            System.out.println("Database URL is:" + dbm.getURL());
            if (rs.next()) {
                System.out.println("Dummy is equal to: " + rs.getString(1));
            }
        } catch (SQLException e) {
            e.printStackTrace();
        } 
    }
}
