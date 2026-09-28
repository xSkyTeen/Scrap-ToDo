import msal

CLIENT_ID = "f7b10369-96d3-4a79-a7b6-1ebac4232def"
SCOPES = ["Tasks.ReadWrite", "User.Read"]

cache = msal.SerializableTokenCache()
app = msal.PublicClientApplication(
    CLIENT_ID, authority="https://login.microsoftonline.com/common", token_cache=cache
)
flow = app.initiate_device_flow(scopes=SCOPES)
print(flow["message"])
result = app.acquire_token_by_device_flow(flow)
assert "access_token" in result, result

with open("token_cache.bin", "w") as f:
    f.write(cache.serialize())
