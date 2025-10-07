package bas;

import com.fasterxml.jackson.databind.ObjectMapper;
import com.microsoft.aad.msal4j.*;
import jakarta.servlet.*;
import jakarta.servlet.http.*;
import java.io.*;
import java.net.*;
import java.util.*;

public class SharePointListServlet extends HttpServlet {
    // Configuración de Azure AD y SharePoint
    private static final String CLIENT_ID = "TU_CLIENT_ID";
    private static final String CLIENT_SECRET = "TU_CLIENT_SECRET";
    private static final String TENANT_ID = "TU_TENANT_ID";
    private static final String SITE_ID = "TU_SITE_ID";
    private static final String LIST_ID = "TU_LIST_ID";

    private static final String AUTHORITY = "https://login.microsoftonline.com/" + TENANT_ID;
    private static final String SCOPE = "https://graph.microsoft.com/.default";

    @Override
    protected void doGet(HttpServletRequest req, HttpServletResponse resp) throws ServletException, IOException {
        try {
            String accessToken = getAccessToken();
            String apiUrl = "https://graph.microsoft.com/v1.0/sites/" + SITE_ID + "/lists/" + LIST_ID + "/items";
            HttpURLConnection conn = (HttpURLConnection) new URL(apiUrl).openConnection();
            conn.setRequestProperty("Authorization", "Bearer " + accessToken);
            conn.setRequestProperty("Accept", "application/json");

            InputStream is = conn.getInputStream();
            ObjectMapper mapper = new ObjectMapper();
            Map<?,?> result = mapper.readValue(is, Map.class);

            resp.setContentType("application/json");
            resp.setCharacterEncoding("UTF-8");
            mapper.writeValue(resp.getWriter(), result); 
        } catch (Exception e) {
            resp.setStatus(500);
            resp.getWriter().write("{\"error\":\"" + e.getMessage() + "\"}");
        }
    }

    private String getAccessToken() throws Exception {
        ConfidentialClientApplication app = ConfidentialClientApplication.builder(
                CLIENT_ID,
                ClientCredentialFactory.createFromSecret(CLIENT_SECRET))
                .authority(AUTHORITY)
                .build();

        ClientCredentialParameters params = ClientCredentialParameters.builder(
                Collections.singleton(SCOPE))
                .build();

        IAuthenticationResult result = app.acquireToken(params).get();
        return result.accessToken();
    }
}

