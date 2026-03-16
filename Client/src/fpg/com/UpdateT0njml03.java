package fpg.com;

import java.sql.Connection;
import java.sql.Date;
import java.sql.PreparedStatement;
import java.sql.SQLException;
import java.sql.Timestamp;

/**
 * 此類別用於更新T0njml03資料表中的相關欄位。
 */
public class UpdateT0njml03 {
    private Connection conn = null;

    /**
     * 建構子,傳入資料庫連線。
     *
     * @param conn 資料庫連線
     */
    public UpdateT0njml03(Connection conn) {
        this.conn = conn;
    }

    /**
     * 更新T0njml03資料表中的sentm(寄信時間)和errAttPath(附件路徑異常)欄位。
     *
     * @param ntiSqno    通知序號
     * @param errAttPath 附件路徑異常字串
     * @throws Exception 如果發生任何錯誤
     */
    protected void updateT0njml03Sentm(String ntiSqno, String errAttPath) throws Exception {
        String sql = "UPDATE T0njml03 SET sentm = ?,errAttPath=? WHERE ntisqno = ?";
        try (PreparedStatement ps = conn.prepareStatement(sql)) {
            Date date = new Date(System.currentTimeMillis());
            Timestamp today = new Timestamp(date.getTime());
            ps.setTimestamp(1, today);
            ps.setString(2, errAttPath);
            ps.setString(3, ntiSqno);
            int i = ps.executeUpdate();
            System.out.println("通知序號:" + ntiSqno + "寄信時間已更新，更新紀錄共:" + i + "筆");
        } catch (SQLException e) {
            throw new Exception(e.getMessage());
        }
    }

    /**
     * 更新T0njml03資料表中的errAttPath(附件路徑異常)欄位。
     *
     * @param ntiSqno    通知序號
     * @param errAttPath 附件路徑異常字串
     * @throws Exception 如果發生任何錯誤
     */
    protected void updateT0njml03ErrAttPath(String ntiSqno, String errAttPath) throws Exception {
        String sql = "UPDATE T0njml03 SET errAttPath=? WHERE ntisqno = ?";
        try (PreparedStatement ps = conn.prepareStatement(sql)) {
            ps.setString(1, errAttPath);
            ps.setString(2, ntiSqno);
            int i = ps.executeUpdate();
            System.out.println("通知序號:" + ntiSqno + "附件路徑異常已更新，更新紀錄共:" + i + "筆");
        } catch (SQLException e) {
            throw new Exception(e.getMessage());
        }
    }

    /**
     * 更新T0njml03資料表中的rtntm(退信時間)欄位。
     *
     * @param ntiSqno   通知序號
     * @param createTime 退信郵件的建立時間
     * @throws Exception 如果發生任何錯誤
     */
    protected void updateT0njml03Rtntm(String ntiSqno, java.util.Date createTime) throws Exception {
        String sql = "UPDATE T0njml03 SET rtntm = ? WHERE ntisqno = ?";
        try (PreparedStatement ps = conn.prepareStatement(sql)) {
            //            Date date = new Date(System.currentTimeMillis());
            //            Timestamp today = new Timestamp(date.getTime());
            Date sqlDate = new Date(createTime.getTime());
            Timestamp rtnTime = new Timestamp(sqlDate.getTime());
            ps.setTimestamp(1, rtnTime);
            ps.setString(2, ntiSqno);
            int i = ps.executeUpdate();
            System.out.println("通知序號:" + ntiSqno + "退信時間已更新，更新紀錄共:" + i + "筆");
        } catch (SQLException e) {
            throw new Exception(e.getMessage());
        }
    }
}
