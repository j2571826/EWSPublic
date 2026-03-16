package fpg.com;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.io.PrintStream;

import java.sql.Connection;

import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;

import java.text.DateFormat;
import java.text.SimpleDateFormat;

import java.util.Arrays;
import java.util.Date;

import java.util.List;
import java.util.Properties;
import java.util.logging.Logger;

import java.util.stream.Collectors;

import microsoft.exchange.webservices.data.core.ExchangeService;

public class DoEwsSend {
    private static final Logger LOGGER = Logger.getLogger(Logger.GLOBAL_LOGGER_NAME);

    /**
     * 程式的主要入口點。
     *
     * @param args 包含單一屬性檔案路徑的命令列參數
     * @throws Exception 如果發生任何錯誤
     */
    public static void main(String[] args) throws Exception {
        // Load properties
        Properties p = loadProperties(args);
        List<String> requiredKeys =
            Arrays.asList("db.alias", "db.username", "db.password", "logPath", "del.log.mk", "do.rtn.forward", "areId",
                          "del.flag");

        List<String> missingKeys = requiredKeys.stream()
                                               .filter(key -> p.getProperty(key) == null || p.getProperty(key)
                                                                                             .trim()
                                                                                             .isEmpty())
                                               .collect(Collectors.toList());
        setupLogging(p);
        if (!missingKeys.isEmpty()) {
            System.err.println("屬性檔缺少必要屬性宣告，中止執行: " + String.join(", ", missingKeys));
            System.exit(1);
        }
        /**
         * 擷取刪除log檔註記，允許執行批次作業刪除30天之前的log檔
         * */
        boolean delLogMk = getProperty(p, "del.log.mk", "del.log.mk is not set").equals("Y");
        //設定log路徑
        //        String logPath = getProperty(p, "logPath", "logPath is not set");
        //處理退信與轉寄
        boolean runRtnForward = getProperty(p, "do.rtn.forward", "do.rtn.forward is not set").equals("Y");
        //地區代號
        String areId = getProperty(p, "areId", "areId is not set");
        //刪除郵件註記
        boolean delFlag = getProperty(p, "del.flag", "del.flag is not set").equals("Y");
        String alias = getProperty(p, "db.alias", "db.alias is not set");
        //擷取郵件帳號資料、使用者帳號、密碼、網域、收件人、副本收件人、附件路徑
        String sentQuery =
            "SELECT ntisqno, frmno, sqno, areid, uracno, pswd, domain, mailserver, frmnm, mailnm, cont, " +
            "inpcpes, cpyinpcpes, attpath, prwpesnm, prwpesbx, prwempid, sentm, rtntm, " +
            "rem1, rem2, prwshokd FROM t0njml03 " +
            "WHERE areid=? and sentm is null and xtoatm is null order by ntisqno";
        ConnectDb conDB = ConnectDb.getInstance(p);
        try (Connection conn = conDB.getConnection();
             PreparedStatement pstmt = conn.prepareStatement(sentQuery)) {
            //資料庫連線
            if (!conn.isClosed()) {
                System.out.println("資料庫[" + alias + "]已連線...");
            }
            pstmt.setString(1, areId);
            LOGGER.info("登入EWS開始發送郵件");
            try (ResultSet rs = pstmt.executeQuery()) {
                while (rs.next()) {
                    System.out.println("EWS帳號:" + rs.getString("uracno") + " 通知序號:" + rs.getString("ntisqno"));
                    DateFormat dateFormat = new SimpleDateFormat("yyyyMMdd.HHmmss");
                    String runEWSTime = dateFormat.format(new Date());
                    System.out.println("EWS Send mail Begin Time:" + runEWSTime);
                    //取得EWS的服務
                    GetExchangeService getExchangeService = new GetExchangeService(rs);
                    ExchangeService service = getExchangeService.getExchangeService();
                    //send mail
                    EWSSend ewsSend = new EWSSend(rs, conn);
                    ewsSend.sendEWSMail(service);
                    String endEWSTime = dateFormat.format(new Date());
                    System.out.println("EWS Send mail End Time:" + endEWSTime);
                    System.out.println("");
                }
            }
            //寄信完畢，繼續執行退信處理
            if (runRtnForward) {
                //                System.out.println();
                System.out.println("-=-=-=-=-=-=--=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-");
                System.out.println("**************開始檢查退回郵件**************");
                System.out.println("-=-=-=-=-=-=--=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-");
                System.out.println();
                //檢查退信須提供帳號、密碼、網域、server url
                String rtnQuery =
                    "SELECT DISTINCT uracno, pswd, domain, mailserver from t0njml03 where areId=? ORDER BY uracno";
                try (PreparedStatement pstmt2 = conn.prepareStatement(rtnQuery)) {
                    pstmt2.setString(1, areId);
                    LOGGER.info("登入EWS檢查退回郵件");
                    try (ResultSet rsRtn = pstmt2.executeQuery()) {
                        while (rsRtn.next()) {
                            System.out.println("EWS帳號:" + rsRtn.getString("uracno"));
                            DateFormat dateFormat = new SimpleDateFormat("yyyyMMdd.HHmmss");
                            String runEWSTime = dateFormat.format(new Date());
                            System.out.println("開始時間:" + runEWSTime);
                            //取得EWS的服務
                            GetExchangeService getExchangeService = new GetExchangeService(rsRtn);
                            ExchangeService service = getExchangeService.getExchangeService();
                            //檢查退信
                            EWSReturn ewsRtn = new EWSReturn(conn);
                            ewsRtn.rtnEWSMail(service);
                            String endEWSTime = dateFormat.format(new Date());
                            System.out.println("結束時間:" + endEWSTime);

                            //執行刪除收件匣超過7日信件
                            if (delFlag) {
                                System.out.println();
                                System.out.println("-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-");
                                System.out.println("**************刪除收件匣超過7日郵件**************");
                                System.out.println("-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-");
                                System.out.println();
                                //刪除郵件
                                DeleteMails deleteMails = new DeleteMails();
                                deleteMails.deleteMails(service);
                            }
                        }
                    }
                }
            }
        } catch (SQLException e) {
            System.err.println("錯誤訊息:" + e.getMessage());
            System.err.println("資料庫處理錯誤!!!");
            throw new Exception(e.getMessage());
        } catch (FileNotFoundException e) {
            e.printStackTrace();
            System.exit(1);
        } catch (Exception ex) // 除了SQLException以外之錯誤
        {
            System.err.println("錯誤訊息:" + ex.getMessage());
            System.err.println("除了資料庫處理錯誤以外的錯誤!!!");
            System.exit(1);
        }

        /**
             * 刪除超過30天log目錄下的歷史檔案
             * @param logFile 指log目錄
             * */
        if (delLogMk)
            deleteLogFile(new File(p.getProperty("logPath")));
    }

    /**
     * 刪除指定目錄下超過30天的歷史檔案。
     *
     * @param file 指定的目錄
     * @throws IOException 如果發生任何IO錯誤
     */
    private static void deleteLogFile(File file) throws IOException {
        File[] files = file.listFiles();
        long thDay = 30L * 24 * 60 * 60 * 1000; // 30天的毫秒數

        for (File f : files) {
            long diffen = System.currentTimeMillis() - f.lastModified(); //時間差

            if (diffen >= thDay) {
                if (f.isDirectory()) {
                    deleteLogFile(f); // 先刪除目錄內的檔案
                }
                f.delete();
                System.out.println("Log目錄，超過30日的歷史檔案已刪除...." + f.getName());
            }
        }
    }

    /**
     * 從屬性中獲取指定的屬性值。如果屬性不存在或為空，則拋出RuntimeException。
     *
     * @param p            屬性
     * @param key          屬性鍵
     * @param errorMessage 錯誤訊息
     * @return 屬性值
     */
    private static String getProperty(Properties p, String key, String errorMessage) {
        String value = p.getProperty(key);
        if (value == null || value.isEmpty()) {
            throw new RuntimeException(errorMessage);
        }
        return value;
    }

    /**
     * 從命令列參數中載入屬性檔案。
     *
     * @param args 包含單一屬性檔案路徑的命令列參數
     * @return 包含屬性的Properties物件
     * @throws IOException 如果發生任何IO錯誤
     */
    private static Properties loadProperties(String[] args) throws IOException {
        if (args.length != 1) {
            throw new IllegalArgumentException("Usage: java DoHttpGetData <properties_file>");
        }
        String propFilePath = args[0];
        Properties properties = new Properties();
        try (FileInputStream fis = new FileInputStream(propFilePath)) {
            properties.load(fis);
        }
        return properties;
    }

    private static void setupLogging(Properties properties) throws IOException {
        String logPath = properties.getProperty("logPath");
        DateFormat dateFormat = new SimpleDateFormat("yyyyMMdd.HHmmss");
        Date date = new Date();
        String executedTime = dateFormat.format(date);
        String logFileName = String.format("%s/t0njml03_ews_public_%s.log", logPath, executedTime);
        File logFile = new File(logFileName);
        PrintStream logStream = new PrintStream(logFile);
        System.setOut(logStream);
        System.setErr(logStream);
    }
}
