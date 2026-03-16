package fpg.com;

public class DoScheduler {

    public static void main(String[] args) {
        if (args.length != 1) {
            System.out.println("請提供屬性文件的路徑當作參數");
            return;
        }
        String propFile = args[0];
        RunScheduler.scheduleTask(propFile);
    }
}
