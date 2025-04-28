# PCF with MSAL

For blog post: https://hajekj.net/2025/04/28/using-entra-authentication-in-power-apps-pcfs-and-client-scripts/

## Deploy
```pwsh
pac solution import -env https://hajekj.crm4.dynamics.com -pc
```

## Update PCF
```pwsh
pac pcf push -env https://hajekj.crm4.dynamics.com --solution-unique-name PcfMsal --incremental
```