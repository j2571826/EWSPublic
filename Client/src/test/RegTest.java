package test;

import java.util.regex.Matcher;
import java.util.regex.Pattern;

public class RegTest {
    public static void main(String[] args) {
        String input = "未傳遞的主旨: 轉寄: 包裝材料對帳單/包裝材料對帳單-台化公司2023年7月(TEST:收件者:id錯,domain對、經辦退信)-[通知序號 G000010000000104]";
        String pattern = "\\w{6}(\\d{10})";

        Pattern regex = Pattern.compile(pattern);
        Matcher matcher = regex.matcher(input);

        if (matcher.find()) {
            String result = matcher.group();
            System.out.println(result);
        }
    }
}
