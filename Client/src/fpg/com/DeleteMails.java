package fpg.com;

import java.util.Calendar;

import java.util.Date;

import microsoft.exchange.webservices.data.core.ExchangeService;
import microsoft.exchange.webservices.data.core.enumeration.property.WellKnownFolderName;
import microsoft.exchange.webservices.data.core.service.folder.Folder;
import microsoft.exchange.webservices.data.core.service.item.EmailMessage;
import microsoft.exchange.webservices.data.core.service.item.Item;
import microsoft.exchange.webservices.data.core.service.schema.EmailMessageSchema;
import microsoft.exchange.webservices.data.search.FindItemsResults;
import microsoft.exchange.webservices.data.search.ItemView;
import microsoft.exchange.webservices.data.search.filter.SearchFilter;

/**
 * 此類別用於刪除Exchange收件匣中收信時間超過7天的郵件。
 */
public class DeleteMails {
    /**
     * 刪除Exchange收件匣中收信時間超過7天的郵件。
     *
     * @param service Exchange服務的實例
     * @throws Exception 如果發生任何錯誤
     */
    protected void deleteMails(ExchangeService service) throws Exception {
        // 取得收件匣
        Folder inbox = Folder.bind(service, WellKnownFolderName.Inbox);

        // 設定過濾條件：收信時間超過7天
        Calendar calendar = Calendar.getInstance();
        calendar.add(Calendar.DAY_OF_MONTH, -7);
        Date sevenDaysAgo = calendar.getTime();
        SearchFilter searchFilter = new SearchFilter.IsLessThan(EmailMessageSchema.DateTimeReceived, sevenDaysAgo);

        // 搜尋郵件
        FindItemsResults<Item> results = service.findItems(inbox.getId(), searchFilter, new ItemView(100));

        // 將郵件移到刪除的郵件匣
        for (Item item : results.getItems()) {
            EmailMessage message = EmailMessage.bind(service, item.getId());
            message.move(WellKnownFolderName.DeletedItems);
        }

        System.out.println("已將收信時間超過7天的郵件移到刪除郵件匣。");
    }
}
