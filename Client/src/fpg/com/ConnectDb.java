package fpg.com;

import java.sql.Connection;
import java.sql.SQLException;

import java.util.Properties;

import oracle.jdbc.pool.OracleDataSource;

public class ConnectDb {
    private static ConnectDb instance = null;
    private String dbName;
    private String user;
    private String password;
    //final static String TNSNAME = "C:/app/Administrator/product/11.2.0/client_1/network/admin";
    final static String TNSNAME = System.getenv("TNS_ADMIN");

    private ConnectDb(Properties prop) {
        this.user = prop.getProperty("db.username");
        this.password = prop.getProperty("db.password");
        this.dbName = prop.getProperty("db.alias");
    }

    public static synchronized ConnectDb getInstance(Properties prop) {
        if (instance == null) {
            instance = new ConnectDb(prop);
        }
        return instance;
    }

    public Connection getConnection() throws SQLException {
        System.setProperty("oracle.net.tns_admin", TNSNAME);
        OracleDataSource ods = new OracleDataSource();
        ods.setUser(user);
        ods.setPassword(password);
        ods.setTNSEntryName(dbName);
        ods.setDriverType("thin");
        Connection conn = ods.getConnection();
        conn.setClientInfo("OCSID.ACTION", "EWSPublic");
        return conn;
    }
}
