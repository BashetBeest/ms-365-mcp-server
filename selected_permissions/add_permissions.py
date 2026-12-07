import asyncio
import json
import os
from dotenv import load_dotenv

from azure.identity import DeviceCodeCredential
from msgraph import GraphServiceClient
from msgraph.generated.models.identity import Identity
from msgraph.generated.models.permission import Permission
from msgraph.generated.models.share_point_identity_set import SharePointIdentitySet

# For the ms libraries, run:
# pip install msgraph-sdk

load_dotenv()

TENANT_ID = os.environ["MS365_MCP_TENANT_ID"]
CLIENT_ID = os.environ["MS365_MCP_CLIENT_ID"]
DRIVE_ID = os.environ["DRIVE_ID"]
ITEM_IDS = json.loads(os.environ["ITEM_IDS"])

credential = DeviceCodeCredential(tenant_id=TENANT_ID, client_id=CLIENT_ID)
graph = GraphServiceClient(
    credentials=credential,
    scopes=["https://graph.microsoft.com/Sites.FullControl.All"],
)


async def grant_read(item_id: str) -> None:
    body = Permission(
        granted_to_v2=SharePointIdentitySet(
            application=Identity(id=CLIENT_ID),
        ),
        roles=["read"],
    )
    result = await (
        graph.drives.by_drive_id(DRIVE_ID)
        .items.by_drive_item_id(item_id)
        .permissions.post(body)
    )
    if result is not None:
        print(item_id, result.id)
        print(result)
    else:
        print("result is None")


async def main() -> None:
    for item_id in ITEM_IDS:
        await grant_read(item_id)


if __name__ == "__main__":
    asyncio.run(main())
