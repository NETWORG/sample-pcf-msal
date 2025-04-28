import { IInputs, IOutputs } from "./generated/ManifestTypes";
import * as msal from "@azure/msal-browser";

export class Msal1 implements ComponentFramework.StandardControl<IInputs, IOutputs> {
    // Replace with your own clientId or use my own, which is multi-tenant enabled
    public clientId = "b79440a5-9e89-4d08-ac35-045e3365c8c7";

    private _ready = false;

    private _context: ComponentFramework.Context<IInputs>;
    private _notifyOutputChanged: () => void;
    private _container: HTMLDivElement;

    private _logDiv: HTMLDivElement;

    private _msal: msal.IPublicClientApplication;
    private _msalInteractionRequired = false;
    private _msalAccount: msal.AccountInfo | null = null;

    constructor() {
        // Empty
    }

    public init(context: ComponentFramework.Context<IInputs>, notifyOutputChanged: () => void, state: ComponentFramework.Dictionary, container: HTMLDivElement): void {
        this._context = context;
        this._notifyOutputChanged = notifyOutputChanged;
        this._container = container;

        this._logDiv = document.createElement("div");
        const logHeader = document.createElement("h2");
        logHeader.innerText = "Log";
        this._logDiv.appendChild(logHeader);
        container.appendChild(this._logDiv);

        (async () => {
            const globalContext = Xrm.Utility.getGlobalContext();
            const redirectUrl = globalContext.getWebResourceUrl(`cc_hajekj.PCF.${this.constructor.name}/popup.html`);
            
            this._msal = await msal.createStandardPublicClientApplication({
                auth: {
                    clientId: this.clientId,
                    authority: `https://login.microsoftonline.com/${this._getTenantId()}`,
                    redirectUri: redirectUrl
                }
            });

            try {
                this._log("Attempting to login silently...");
                await this._login();
            }
            catch (error) {
                this._log(`Silent login failed, display login button - ${JSON.stringify(error)}`);
            }

            this._ready = true;
            this._context.factory.requestRender();
        })();
    }

    public updateView(context: ComponentFramework.Context<IInputs>): void {
        this._context = context;

        // Swallow all updateViews until we have everything initialized
        if(!this._ready) {
            return;
        }

        this._container.innerHTML = "";

        if(!this._msalAccount || this._msalInteractionRequired) {
            const button = document.createElement("button");
            button.innerText = "Login";
            // Login with popup should be initiated by button click to avoid popup blockers
            button.onclick = async () => {
                button.disabled = true;
                button.innerText = "Logging in...";
                try {
                    await this._login(true);
                    this._context.factory.requestRender();
                    this._log("Login successful!");
                }
                catch (error) {
                    this._log(`Login failed - ${JSON.stringify(error)}`);
                }
                finally {
                    button.disabled = false;
                    button.innerText = "Login";
                }
            };
            this._container.appendChild(button);
        }
        else {
            const userInfo = document.createElement("div");
            userInfo.innerText = `Logged in as ${this._msalAccount.tenantId} : ${this._msalAccount.username}`;
            this._container.appendChild(userInfo);

            const callGraphButton = document.createElement("button");
            callGraphButton.innerText = "Call Graph API";
            callGraphButton.onclick = async () => {
                callGraphButton.disabled = true;
                callGraphButton.innerText = "Calling Graph API...";
                try {
                    const token = await this._msal.acquireTokenSilent({
                        scopes: ["https://graph.microsoft.com/.default"],
                        account: this._msalAccount!
                    });
                    this._log(`Token acquired - ${token.account.tenantId} : ${token.account.username} - ${JSON.stringify(token.idTokenClaims)}`);

                    const result = await fetch("https://graph.microsoft.com/v1.0/me", {
                        method: "GET",
                        headers: {
                            "Authorization": `Bearer ${token.accessToken}`,
                            "Content-Type": "application/json"
                        }
                    });
                    if(result.ok) {
                        this._log(`Graph API call successful - ${await result.text()}`);
                    }
                    else {
                        this._log(`Graph API call failed - ${await result.text()}`);
                    }
                }
                catch (error) {
                    this._log(`Graph API call failed - ${JSON.stringify(error)}`);
                    // You should decide based on the error what to do - if it requires interaction, display login button again
                    if(error instanceof msal.InteractionRequiredAuthError) {
                        this._log("Interaction required, displaying login button...");
                        this._msalAccount = null;
                        this._msalInteractionRequired = true;
                        this._context.factory.requestRender();
                    }
                    else {
                        this._log(`Graph API call failed - ${JSON.stringify(error)}`);
                    }
                }
                finally {
                    callGraphButton.disabled = false;
                    callGraphButton.innerText = "Call Graph API";
                }
            };
            this._container.appendChild(callGraphButton);
        }
        this._container.appendChild(this._logDiv);
    }

    public getOutputs(): IOutputs {
        return {};
    }

    public destroy(): void {
        // Add code to cleanup control if necessary
    }

    private _log(message: string) {
        message = `${this.constructor.name}: ${message}`;
        console.log(message);
        const logElement = document.createElement("div");
        logElement.innerText = message;
        this._logDiv.appendChild(logElement);
    }

    private async _login(popup = false): Promise<void> {
        const account = this._msal.getAccountByUsername(this._getUserPrincipalName());

        if((!account || account?.tenantId === this._getTenantId()) && !this._msalInteractionRequired) {
            if(account) {
                this._log(`Account found - ${account.tenantId} : ${account.username}`);
            }

            try {
                const result = await this._msal.ssoSilent({
                    scopes: ["https://graph.microsoft.com/.default"],
                    account: account ?? undefined,
                    loginHint: this._getUserPrincipalName()
                });

                this._msalAccount = result.account;
                this._log(`ssoSilent succeeded - ${result.account.tenantId} : ${result.account.username} - ${JSON.stringify(result.idTokenClaims)}`);
            }
            catch (error) {
                if(error instanceof msal.InteractionRequiredAuthError) {
                    this._msalInteractionRequired = true;
                    this._log(`ssoSilent failed - ${JSON.stringify(error)}`);
                }
                else {
                    throw error;
                }
            }
        }
        else if (account && !popup) {
            this._log(`Account found, but tenant ID does not match - ${account.tenantId} : ${account.username}, must do interactive`);
            this._msalInteractionRequired = true;
            this._msalAccount = null;
        }
        else if(popup) {
            const result = await this._msal.loginPopup({
                scopes: ["https://graph.microsoft.com/.default"],
                loginHint: this._getUserPrincipalName()
            });

            this._msalAccount = result.account;
            this._log(`loginPopup succeeded - ${result.account.tenantId} : ${result.account.username} - ${JSON.stringify(result.idTokenClaims)}`);

            this._msalInteractionRequired = false;
        }
        else {
            this._log("Popup login not explicitly allowed, please use the button to login.");
        }
    }

    private _getTenantId(): string {
        // @ts-expect-error - https://hajekj.net/2025/04/17/all-the-ways-of-retrieving-user-id-tenant-id-upn-and-environment-id-in-power-apps/#pcf-1
        const tenantId: string = this._context.orgSettings.tenantId;
        return tenantId;
    }

    private _getUserPrincipalName(): string {
        // @ts-expect-error - https://hajekj.net/2025/04/17/all-the-ways-of-retrieving-user-id-tenant-id-upn-and-environment-id-in-power-apps/#pcf-3
        const upn: string = window.__preload.aadLoginHint;
        return upn;
    }
}
