import * as msal from "@azure/msal-node";
import fetch from "node-fetch";
import dotenv from "dotenv";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.join(__dirname, '.env') });

const CLIENT_ID = process.env.AZURE_CLIENT_ID;
const TENANT_ID = process.env.AZURE_TENANT_ID;
const GRAPH_ENDPOINT = "https://graph.microsoft.com/v1.0";

const msalConfig = {
    auth: {
        clientId: CLIENT_ID,
        authority: `https://login.microsoftonline.com/${TENANT_ID}`,
    },
};

const TOKEN_CACHE_PATH = path.join(__dirname, "token_cache.json");

const beforeCacheAccess = async (cacheContext) => {
    if (fs.existsSync(TOKEN_CACHE_PATH)) {
        cacheContext.tokenCache.deserialize(
            fs.readFileSync(TOKEN_CACHE_PATH, "utf-8")
        );
    }
};

const afterCacheAccess = async (cacheContext) => {
    if (cacheContext.cacheHasChanged) {
        fs.writeFileSync(
            TOKEN_CACHE_PATH,
            cacheContext.tokenCache.serialize()
        );
    }
};

const pca = new msal.PublicClientApplication({
    ...msalConfig,
    cache: {
        cachePlugin: { beforeCacheAccess, afterCacheAccess },
    },
});

async function getAccessToken() {
    const accounts = await pca.getTokenCache().getAllAccounts();
    if (accounts.length === 0) throw new Error("No accounts in cache");

    const result = await pca.acquireTokenSilent({
        account: accounts[0],
        scopes: ["User.Read", "Chat.Read", "Chat.ReadWrite", "Team.ReadBasic.All", "ChannelMessage.Send"]
    });
    return result.accessToken;
}

async function testGraph() {
    try {
        console.log("Acquiring token...");
        const token = await getAccessToken();
        console.log("Token acquired.");

        console.log("\n--- Testing GET /me/chats (EXACT SERVER QUERY) ---");
        // This includes $orderby which we suspect is failing
        const chatRes = await fetch(`${GRAPH_ENDPOINT}/me/chats?$expand=lastMessagePreview&$top=10&$orderby=lastUpdatedDateTime desc`, {
            headers: { Authorization: `Bearer ${token}` }
        });

        if (!chatRes.ok) {
            console.error(`Error ${chatRes.status}:`, await chatRes.text());
        } else {
            console.log("Success:", await chatRes.json());
        }

    } catch (e) {
        console.error("Test failed:", e);
    }
}

testGraph();
