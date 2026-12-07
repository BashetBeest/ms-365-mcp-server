# Setup of this stuff in azure 

1. Create two apps:
    - One for the read-tools
    - One for the search tool. This one can be reused for future projects using this ms365 MCP server
2. On the read app:
    - Go to "Expose an API"
    - Set the Application ID URI to api://<read-app-id> (this might already be set correctly)
    - Add a scope named `access_as_user`, Delegated and admins and users can consent
    - Under Authorized client applications, add the search app's client id and tick that scope
3. On the search app:
    - Go to API permissions
    - Add a permission and find the read app here. This could be under My APIs, or in APIs my organization uses. For the latter, enter the read app client id to look it up
    - Choose Delegated permissions and tick access_as_user
    - Grant admin consent
4. On the search app:
    - Go to "Expose an API"
    - Add a scope called `access_as_user`
    - This makes sure the user can log in
5. Add and check permissions for both apps:
    - The search app should have `Files.Read.All` and `access_as_user` (on the read app). Note that `offline_access` might be present, but this is okay, as this handles the refresh tokens so a user does not have to login every time
    - The read app should have `Files.SelectedOperations.Selected`, but NOT `Files.Read.All`
6. Use the python script to set folder permission for the `Files.SelectedOperations.Selected` scope in the read app (see also dual-app-tokens)
7. The first login should be of an admin, so they can grant access for the organization
8. If something is not yet working, check that admin consent has been granted wherever possible, also in the enterprise-part of both apps.
9. It now should work. If not, good luck!
