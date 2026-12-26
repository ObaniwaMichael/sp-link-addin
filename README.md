# Insert from SharePoint (Outlook add-in)

1. Entra ID > App registrations > New registration (single tenant).
2. Authentication > Add platform > Single-page application, redirect URI:
   `brk-multihub://obaniwamichael.github.io`
3. API permissions > SharePoint > Delegated: `MyFiles.Read`, `AllSites.Read`. Grant admin consent.
4. Put the client ID and tenant ID at the top of `taskpane.js`.
5. Create a GitHub repo `sp-link-addin`, upload these files, enable Pages.
6. Test: open https://aka.ms/olksideload > My add-ins > Add a custom add-in > from file > `manifest.xml`.
7. Staff rollout: Microsoft 365 admin center > Integrated apps > Upload custom apps.
# sp-link-addin
# sp-link-addin
