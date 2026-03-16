package fpg.com;

import java.io.FileInputStream;

import java.util.Properties;
import java.util.Timer;
import java.util.TimerTask;

public final class RunScheduler {
    private static int executionCount = 0;

    private RunScheduler() {
        // 私有Constructor，防止實例化
    }

    public static void scheduleTask(String propFile) {
        // 讀取属性文件
        Properties prop = new Properties();
        try {
            prop.load(new FileInputStream(propFile));
        } catch (Exception e) {
            e.printStackTrace();
            return;
        }

        // 獲取執行週期
        int runWith = Integer.parseInt(prop.getProperty("run.with", "10"));
        // 獲取執行次數
        int runCount = Integer.parseInt(prop.getProperty("run.count", "0"));
        // 創建定時器
        Timer timer = new Timer();

        // 設定定時任務
        timer.schedule(new TimerTask() {
            @Override
            public void run() {
                try {
                    // 执行程序的代码
                    DoEwsSend.main(new String[] { propFile });
                    executionCount++;
                    if (executionCount >= runCount) {
                        timer.cancel(); // 执行3个周期后停止程序
                    }
                } catch (Exception e) {
                    e.printStackTrace();
                }
            }
        }, 0, runWith * 60 * 1000); // 每10分钟执行一次
    }
}
