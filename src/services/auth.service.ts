import { Injectable } from '@angular/core';
import { MsalService } from '@azure/msal-angular';
import { AuthenticationResult } from '@azure/msal-browser';

@Injectable({ providedIn: 'root' })
export class AuthService {
  constructor(private msalService: MsalService) {}

  getActiveAccount() {
    const account = this.msalService.instance.getActiveAccount();
    if (!account && this.msalService.instance.getAllAccounts().length > 0) {
      this.msalService.instance.setActiveAccount(this.msalService.instance.getAllAccounts()[0]);
    }
    return this.msalService.instance.getActiveAccount();
  }

  async getAccessToken(): Promise<string | null> {
    const account = this.getActiveAccount();
    if (!account) return null;

    try {
      const result: AuthenticationResult = await this.msalService.instance.acquireTokenSilent({
        scopes: ['user.read'],
        account: account
      });
      return result.accessToken;
    } catch (error) {
      console.error('Silent token acquisition failed, redirecting...', error);
      await this.msalService.instance.acquireTokenRedirect({
        scopes: ['user.read']
      });
      return null;
    }
  }
}
