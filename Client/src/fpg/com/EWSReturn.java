package fpg.com;

import java.sql.Connection;

import java.sql.PreparedStatement;
import java.sql.ResultSet;

import java.sql.SQLException;
import java.sql.Timestamp;

import java.text.SimpleDateFormat;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.Date;

import java.util.List;
import java.util.TimeZone;

import java.util.regex.Matcher;
import java.util.regex.Pattern;

import microsoft.exchange.webservices.data.core.ExchangeService;
import microsoft.exchange.webservices.data.core.enumeration.property.WellKnownFolderName;
import microsoft.exchange.webservices.data.core.enumeration.search.LogicalOperator;
import microsoft.exchange.webservices.data.core.exception.service.local.ServiceLocalException;
import microsoft.exchange.webservices.data.core.service.folder.Folder;
import microsoft.exchange.webservices.data.core.service.item.EmailMessage;
import microsoft.exchange.webservices.data.core.service.item.Item;
import microsoft.exchange.webservices.data.core.service.schema.EmailMessageSchema;
import microsoft.exchange.webservices.data.property.complex.EmailAddress;

import microsoft.exchange.webservices.data.property.complex.MessageBody;
import microsoft.exchange.webservices.data.search.FindItemsResults;
import microsoft.exchange.webservices.data.search.ItemView;

import microsoft.exchange.webservices.data.search.filter.SearchFilter;

/**
 * 此類別用於檢查Exchange收件匣中的退信郵件,並將其轉寄給指定的經辦人員。
 */
public class EWSReturn {
    private Connection conn = null;
    private String assnPrwBx = "";
    private String flag = "N"; //預設沒有退回郵件

    public EWSReturn() {
        super();
    }

    /**
     * 建構子,傳入資料庫連線。
     *
     * @param conn 資料庫連線
     */
    public EWSReturn(Connection conn) {
        this.conn = conn;
    }

    /**
     * 檢查Exchange收件匣中的退信郵件,並將其轉寄給指定的經辦人員。
     *
     * @param service Exchange服務的實例
     * @throws Exception 如果發生任何錯誤
     */
    protected void rtnEWSMail(ExchangeService service) throws Exception {
        int count = 0;
        List<String> subjectKeywords =
            Arrays.asList("未傳遞的主旨", "延遲的傳遞", "郵件傳送失敗", "Undeliverable", "Delivery Status Notification", "Returned mail",
                          "Failure Notice");
        Folder inbox;
        try {
            inbox = Folder.bind(service, WellKnownFolderName.Inbox);
            //        獲取郵件數量
            count = inbox.getTotalCount();
        } catch (Exception ex) {
            ex.getStackTrace();
            System.err.println("錯誤訊息:" + ex.getMessage());
            throw new Exception("Failed to bind Inbox Folder on EWS Server", ex);
        }
        //        System.out.println("Count:"+count);
        if (count > 0) {
            SearchFilter.SearchFilterCollection subjectFilter =
                new SearchFilter.SearchFilterCollection(LogicalOperator.Or); //過濾主旨為"未傳遞的主旨"或"延遲的傳遞"
            for (String keyword : subjectKeywords) {
                subjectFilter.add(new SearchFilter.ContainsSubstring(EmailMessageSchema.Subject, keyword));
            }
            //逐封信處理，異常信件跳過，繼續讀下一封
            for (int k = 0; k < count; k++) {
                try {
                    FindItemsResults<Item> results =
                        service.findItems(inbox.getId(), subjectFilter,
                                          new ItemView(1, k)); // Find the emails in the inbox
                    for (Item item : results.getItems()) {
                        try {
                            EmailMessage emsg = EmailMessage.bind(service, item.getId());
                            //擷取郵件內容的序號，擷取管制檔對應序號的指定收件人資料
                            //公用信箱檢查退信，依序流水號擷取管制檔指定收件經辦
                            String emailSubj = emsg.getSubject();
                            System.out.println("主旨:" + emailSubj);
                            Pattern pattern = Pattern.compile("\\w{6}(\\d{10})");
                            Matcher matcher = pattern.matcher(emailSubj);
                            String ntiSqno = null;
                            flag = "N"; //預設判斷沒有退回郵件
                            if (matcher.find()) {
                                //擷取符合的字段
                                ntiSqno = matcher.group();
                            }
                            if (ntiSqno != null) {
                                String sql = "select PrwPesBx,rtntm from T0njml03 where ntisqno=?";
                                try (PreparedStatement stmt = conn.prepareStatement(sql)) {
                                    stmt.setString(1, ntiSqno);
                                    try (ResultSet rs = stmt.executeQuery()) {
                                        while (rs.next()) {
                                            assnPrwBx = rs.getString("prwpesbx"); //指定經辦
                                            Timestamp rtntm = rs.getTimestamp("rtntm"); //取得rtntm的值
                                            if (!rs.wasNull()) {
                                                System.out.println("退信時間:" + rtntm.toString());
                                                flag = "Y"; //判斷有退回郵件
                                            }
                                        }
                                    }
                                } catch (SQLException sqle) {
                                    System.err.println("錯誤訊息(rtnEWSMail):" + sqle.getMessage());
                                    throw new Exception(sqle.getMessage());
                                }
                                //退信啟動更新時間註記
                                UpdateT0njml03 upT0njml03 = new UpdateT0njml03(conn);
                                upT0njml03.updateT0njml03Rtntm(ntiSqno, emsg.getDateTimeCreated());
                            }
                            //顯示寄件者
                            System.out.println("寄件者:" + emsg.getFrom().getName());
                            //轉寄郵件
                            forWarding(emsg, flag);
                            //20251119 轉寄完成後reset參數
                            flag = "N";
                            assnPrwBx = "";
                        } catch (Exception ex) {
                            ex.getStackTrace();
                            System.err.println("EWS_ITEM錯誤訊息:" + ex.getMessage());
                            continue;
                        }
                    }
                } catch (Exception ex) {
                    ex.getStackTrace();
                    System.err.println("fineitems錯誤訊息:" + ex.getMessage());
                    continue;
                } //查詢郵箱try catch
            }
        }
    }

    /**
     * 將退信郵件轉寄給指定的經辦人員。
     *
     * @param emsg 退信郵件
     * @param flag 是否有退回郵件的標誌
     * @throws Exception 如果發生任何錯誤
     */
    private void forWarding(EmailMessage emsg, String flag) throws Exception {
        String messageBodyPrefix = "This email has been forwarded.";

        if ("Microsoft Outlook".equals(emsg.getSender().getName()) && "Y".equals(flag)) {
            //內部退件郵件寄件者為Microsoft Outlook，已退過一次者直接刪除
            System.out.println("內部退回信件，不轉寄直接移至刪除的郵件。");
            emsg.move(WellKnownFolderName.DeletedItems);
        } else {
            if (assnPrwBx == null)
                assnPrwBx = "";
            if (!assnPrwBx.isEmpty()) {
                //轉換指定收件人分隔號，將逗號轉成分號，再依據分號拆解成list
                assnPrwBx = assnPrwBx.replaceAll(",", ";");
                String[] recMails = assnPrwBx.split(";");
                ArrayList<EmailAddress> emailAddresses = new ArrayList<EmailAddress>();
                for (String emailAddress : recMails) {
                    emailAddresses.add(new EmailAddress(emailAddress));
                }
                // 修改處理附檔的邏輯
                MessageBody body = MessageBody.getMessageBodyFromText(messageBodyPrefix + getEmailBody(emsg));
                emsg.forward(body, emailAddresses);
                System.out.println("信件已轉寄給經辦:" + assnPrwBx + "，並移至刪除的郵件。");
                System.out.println("-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-=-");
                emsg.move(WellKnownFolderName.DeletedItems);
            }
        }
    }

    /**
     * 將指定的日期轉換為簡短的時間字串格式。
     *
     * @param dt 日期
     * @return 簡短的時間字串
     */
    protected String toShortTimeString(Date dt) {
        SimpleDateFormat f = new SimpleDateFormat("yyyyMMddHHmmss");
        f.setTimeZone(TimeZone.getDefault());
        return f.format(dt);
    }

    /**
     * 獲取郵件正文的HTML格式,用於轉寄郵件時。
     *
     * @param emsg 郵件
     * @return 郵件正文的HTML格式
     * @throws ServiceLocalException 如果發生任何Exchange服務錯誤
     */
    private String getEmailBody(EmailMessage emsg) throws ServiceLocalException {
        StringBuffer concateBody = new StringBuffer();
        String toRecipients = emsg.getToRecipients()
                                  .getItems()
                                  .toString();
        String sentDate = convertDateToTaipei(emsg.getDateTimeSent());
        if (emsg.getCcRecipients().getCount() > 0) {
            String cc = emsg.getCcRecipients()
                            .getItems()
                            .toString();
            concateBody.append("<br><br><b>From: </b>" + emsg.getFrom() + "<br>" + "<b>Sent: </b>" + sentDate + "<br>" +
                               "<b>To: </b>" + toRecipients + "<br>" + "<b>Cc: </b>" + cc + "<br>" +
                               "<b>Subject: </b>" + emsg.getSubject() + "<br>");
        } else
            concateBody.append("<br><br><b>From: </b>" + emsg.getFrom() + "<br>" + "<b>Sent: </b>" + sentDate + "<br>" +
                               "<b>To: </b>" + toRecipients + "<br>" + "<b>Subject: </b>" + emsg.getSubject() + "<br>");
        return concateBody.toString();
    }

    /**
     * 將指定的日期轉換為台北時區的日期時間字串。
     *
     * @param date 日期
     * @return 台北時區的日期時間字串
     */
    private String convertDateToTaipei(Date date) {
        //12小時制顯示上下午
        SimpleDateFormat f = new SimpleDateFormat("yyyy年MM月dd日 a hh:mm:ss");
        //24小時制
        //        SimpleDateFormat f = new SimpleDateFormat("yyyy年MM月dd日 HH:mm:ss");
        f.setTimeZone(TimeZone.getDefault());
        return f.format(date);
    }
}
