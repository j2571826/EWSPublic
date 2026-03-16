package fpg.com;

import java.io.File;

import java.sql.Connection;

import java.sql.ResultSet;

import java.sql.SQLException;

import java.text.SimpleDateFormat;

import java.util.ArrayList;
import java.util.Date;

import java.util.List;

import java.util.TimeZone;

import java.util.regex.Matcher;
import java.util.regex.Pattern;

import microsoft.exchange.webservices.data.core.ExchangeService;
import microsoft.exchange.webservices.data.core.enumeration.property.WellKnownFolderName;
import microsoft.exchange.webservices.data.core.service.item.EmailMessage;
import microsoft.exchange.webservices.data.property.complex.MessageBody;

/**
 * 此類別用於透過Exchange Web Service發送電子郵件。.
 */
public class EWSSend {
    private ResultSet rs;
    private Connection conn = null;
    private List<String> absPath = new ArrayList<>();
    //    private static final Map<String, String> noteParamMap = new HashMap<>();
    String errAttPath = "";
    //    static {
    //        noteParamMap.put("E",
    //                         "Remark：This email is automatically sent by the system. Please do not reply directly. If you have any questions, please contact");
    //        noteParamMap.put("T", "備註：本郵件為系統自動發送，請勿直接回信，如有任何問題請連絡");
    //        noteParamMap.put("C", "备注：本邮件为系统自动发送，请勿直接回复，如有任何问题请联系");
    //        noteParamMap.put("V",
    //                         "Ghi chú：Email này được gửi tự động bởi hệ thống. Vui lòng không trả lời trực tiếp. Nếu bạn có bất kỳ câu hỏi nào, vui lòng liên hệ");
    //    }

    public EWSSend() {
        super();
    }

    /**
     * 建構子,傳入ResultSet和資料庫連線。.
     *
     * @param rs 包含郵件資訊的ResultSet
     * @param conn 資料庫連線
     * @throws SQLException 如果發生任何SQL例外
     */
    public EWSSend(ResultSet rs, Connection conn) throws SQLException {
        this.rs = rs;
        this.conn = conn;
    }

    /**
     * 透過Exchange Web Service發送電子郵件。.
     *
     * @param service Exchange服務的實例
     * @param rs 包含郵件資訊的ResultSet
     * @throws Exception 如果發生任何錯誤
     */
    protected void sendEWSMail(ExchangeService service) throws Exception {
        // 從 noteParamMap 和 seqParamMap 中取得對應的值
        //        String noteParam = noteParamMap.getOrDefault(areId, "備註：本郵件為系統自動發送，請勿直接回信，如有任何問題請連絡"); // 預設值避免找不到Key
        //        String noteEngParam = noteParamMap.getOrDefault("E", ""); // 預設值避免找不到Key
        String seqParam = "Notification No.";
        // 建立 subject(表單名稱/信件名稱-[通知序號 表單編號流水號])
        String frmNm = rs.getString("frmnm");
        String mailNm = rs.getString("mailnm");
        String ntiSqno = rs.getString("ntisqno");
        String subject = frmNm + "/" + mailNm + "-[" + seqParam + ntiSqno + "]";

        // 檢查 rs.getString("cont") 是否為空
        String content = rs.getString("cont");
        if (content == null || content.trim().isEmpty()) {
            content = ""; // 若為空，轉換為空字串
        }
        //承辦人顯示格式：可選擇顯示姓名及EMAIL(預設)、僅姓名、僅 EMAIL
        String prwpesnm = rs.getString("prwpesnm");
        String prwpesbx = rs.getString("prwpesbx");
        String rem1 = rs.getString("rem1"); //備註1
        String rem2 = rs.getString("rem2"); //備註2
        String prwShoKd = rs.getString("prwshokd"); //經辦顯示類別
        // 拼接承办人信息
        String handlerInfo = "";
        if ("A".equals(prwShoKd)) {
            handlerInfo = prwpesnm + (prwpesbx != null && !prwpesbx.isEmpty() ? " E-MAIL: " + prwpesbx : "");
        } else if ("B".equals(prwShoKd)) {
            handlerInfo = prwpesnm;
        } else if ("C".equals(prwShoKd)) {
            handlerInfo = (prwpesbx != null && !prwpesbx.isEmpty() ? "E-MAIL: " + prwpesbx : "");
        }
        // 拼接最终内容
        String bodyContent =
            content + "<br>" + (rem1 != null && !rem1.isEmpty() ? rem1 : "") +
            (handlerInfo.isEmpty() ? "<br>" : " " + handlerInfo + "<br>") +
            (rem2 != null && !rem2.isEmpty() ? rem2 : "") + (handlerInfo.isEmpty() ? "" : " " + handlerInfo);
        //        String bodyContent = content + "<br>" + noteParam +
        //            ((prwpesnm != null && !prwpesnm.isEmpty()) ?
        //                prwpesnm + (prwpesbx != null && !prwpesbx.isEmpty() ? " E-MAIL: " + prwpesbx : "") :
        //                (prwpesbx != null && !prwpesbx.isEmpty() ? " E-MAIL: " + prwpesbx : "")) +
        //            "<br>" + noteEngParam +
        //            ((prwpesnm != null && !prwpesnm.isEmpty()) ?
        //                prwpesnm + (prwpesbx != null && !prwpesbx.isEmpty() ? " E-MAIL: " + prwpesbx : "") :
        //                (prwpesbx != null && !prwpesbx.isEmpty() ? " E-MAIL: " + prwpesbx : ""));

        // 收件人與附件
        String to = rs.getString("inpcpes");
        String cc = rs.getString("cpyinpcpes");
        String attachments = rs.getString("attpath");
        // 建立新郵件
        EmailMessage email = new EmailMessage(service);
        //設定主旨
        email.setSubject(subject);
        //        設定內文
        email.setBody(MessageBody.getMessageBodyFromText(bodyContent));
        // 產生收件人
        if (to != null) {
            //轉換收件人分隔號，將逗號轉成分號，再依據分號拆解成list
            to = to.replaceAll(",", ";");
            String[] mailTos = to.split(";");
            for (String mailTo : mailTos) {
                email.getToRecipients().add(mailTo);
                System.out.println("To:" + mailTo);
            }
        }
        // 產生副本收件人
        if (cc != null) {
            //轉換cc分隔號，將逗號轉成分號，再依據分號拆解成list
            cc = cc.replaceAll(",", ";");
            String[] mailCcs = cc.split(";");
            for (String mailCc : mailCcs) {
                email.getCcRecipients().add(mailCc);
                System.out.println("Cc:" + mailCc);
            }
        }
        //產生附件檔案清單
        if (attachments != null) {
            //展開附件到每個檔案的絕對路徑
            String[] splitPaths = attachments.split("[,;](?=[A-Za-z]:\\\\)");
            for (String path : splitPaths) {
                processFileOrDirectory(new File(path.trim()));
            }
            for (String path : absPath) {
                File file = new File(path);
                if (file.exists()) {
                    //                    System.out.println("File path: " + path);
                    email.getAttachments().addFileAttachment(path); //附加檔案到mail
                } else {
                    System.err.println("Error:File not found: " + path);
                    errAttPath += path + ";";
                }
            }
            absPath.clear();
        }
        // 回覆指定收件人(Reply-To)
        //        if (rs.getString("prwpesbx") != null)
        //            email.getReplyTo().add(rs.getString("prwpesbx"));

        try {
            UpdateT0njml03 upT0njml03 = new UpdateT0njml03(conn);
//            String ntiSqno = rs.getString("ntiSqno");
            //判斷空字串
            if (errAttPath.isEmpty()) {
                //發送郵件並移至刪除刪除郵件匣
                email.sendAndSaveCopy(WellKnownFolderName.DeletedItems);
                //寄信完成更新時間註記
                upT0njml03.updateT0njml03Sentm(ntiSqno, errAttPath);
                errAttPath = "";
                System.out.println("-=-=-=-=-=-=-=-=-=-=-=-=-=-=-");
                System.out.println("郵件發送完成並移到刪除郵件匣.");
                System.out.println("-=-=-=-=-=-=-=-=-=-=-=-=-=-=-");
            } else {
                upT0njml03.updateT0njml03ErrAttPath(ntiSqno, errAttPath);
                System.err.println("-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-");
                System.err.println("郵件附檔不存在: " + errAttPath + "，※本郵件略過發送※");
                System.err.println("-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-");
            }
        } catch (Exception ex) {
            ex.getStackTrace();
            System.err.println("寄信發生錯誤:" + ex.getMessage());
            throw ex;
        } //查詢郵箱try catch
    }

    /**
     * 將指定的日期轉換為簡短的時間字串格式。.
     *
     * @param dt 日期
     * @return 簡短的時間字串
     */
    protected String toShortTimeString(Date dt) {
        SimpleDateFormat sdf = new SimpleDateFormat("yyyyMMddHHmmss");
        sdf.setTimeZone(TimeZone.getDefault());
        return sdf.format(dt);
    }

    /**
     * 處理指定的檔案或目錄,將檔案的絕對路徑添加到absPath列表中。.
     *
     * @param fileOrDirectory 要處理的檔案或目錄
     */
    protected void processFileOrDirectory(File fileOrDirectory) {
        if (fileOrDirectory.isDirectory()) {
            for (File file : fileOrDirectory.listFiles()) {
                processFileOrDirectory(file);
            }
        } else {
            if (!fileOrDirectory.exists()) {
                // 檔案不存在，拋出自定義的例外或處理錯誤訊息
                System.err.println("Error: 檔案不存在: " + fileOrDirectory.getAbsolutePath());
                errAttPath += fileOrDirectory.getAbsolutePath() + ";";
            } else {
                //            System.out.println(fileOrDirectory.getAbsolutePath());
                Pattern pattern = Pattern.compile("(.*?\\.[^,]+),");
                Matcher matcher = pattern.matcher(fileOrDirectory.getAbsolutePath() + ",");
                while (matcher.find()) {
                    //                System.out.println(matcher.group(1).trim());
                    absPath.add(matcher.group(1).trim());
                }
            }
        }
    }
}
