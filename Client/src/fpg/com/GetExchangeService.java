package fpg.com;

import java.net.URI;
import java.net.URISyntaxException;

import java.sql.ResultSet;

import java.sql.SQLException;

import microsoft.exchange.webservices.data.core.ExchangeService;
import microsoft.exchange.webservices.data.core.enumeration.misc.ExchangeVersion;
import microsoft.exchange.webservices.data.credential.ExchangeCredentials;
import microsoft.exchange.webservices.data.credential.WebCredentials;

/**
 * 此類別用於獲取Exchange Web Service的實例。
 */
public class GetExchangeService {
    private String mailServer = "";
    private String user = "";
    private String password = "";
    private String domain = "";

    public GetExchangeService() {
        super();
    }

    /**
     * 建構子,從ResultSet中獲取必要的參數。
     *
     * @param rs ResultSet
     * @throws SQLException 如果發生任何SQL例外
     */
    public GetExchangeService(ResultSet rs) throws SQLException {
        super();
        this.mailServer = rs.getString("mailServer");
        this.user = rs.getString("uracno");
        this.password = rs.getString("pswd");
        this.domain = rs.getString("domain");
    }

    /**
     * 獲取Exchange Web Service的實例。
     *
     * @return Exchange Web Service的實例
     */
    protected ExchangeService getExchangeService() {
        ExchangeService service = new ExchangeService(ExchangeVersion.Exchange2013);
        ExchangeCredentials credentials = new WebCredentials(user, password, domain);
        // Set the URL.
        service.setCredentials(credentials);
        try {
            service.setUrl(new URI(mailServer));
        } catch (URISyntaxException e) {
            // TODO: Add catch code
            e.printStackTrace();
        }
        return service;
    }
}
