import { ApplicationConfig } from '@angular/core';
import { provideRouter } from '@angular/router';

import { routes } from './app.routes';
import { provideClientHydration } from '@angular/platform-browser';
import { MSAL_GUARD_CONFIG, MSAL_INSTANCE, MSAL_INTERCEPTOR_CONFIG, MsalBroadcastService, MsalGuard, MsalGuardConfiguration, MsalInterceptor, MsalInterceptorConfiguration, MsalModule, MsalService } from '@azure/msal-angular';
import { BrowserCacheLocation, InteractionType, IPublicClientApplication, PublicClientApplication } from '@azure/msal-browser';
import { HTTP_INTERCEPTORS } from '@angular/common/http';

//test_sso_1@thanglequoc1912outlook.onmicrosoft.com
//rwyqgp5rFw493F7D

const msalConfig = {
  auth: {
    clientId: '5abce0a1-a974-4724-a716-2b5d0d83ff2d',
    authority:
      'https://login.microsoftonline.com/5d0bab8d-cd6a-40ec-a09b-2e2308defc9d',
    redirectUri: 'http://localhost:4200',
  },
  cache: {
    cacheLocation: 'localStorage',
  },
};

export function MSALGuardConfigFactory(): MsalGuardConfiguration {
  return {
    interactionType: InteractionType.Redirect,
    authRequest: {
      scopes:  ['user.read'],
    },
    loginFailedRoute: '/login-failed',
  };
}


export function MSALInstanceFactory(): IPublicClientApplication {
  return new PublicClientApplication({
    auth: {
      clientId: '5abce0a1-a974-4724-a716-2b5d0d83ff2d',
      authority: `https://login.microsoftonline.com/5d0bab8d-cd6a-40ec-a09b-2e2308defc9d`,
      knownAuthorities: [`login.microsoftonline.com`],
      redirectUri: 'http://localhost:4200',
      postLogoutRedirectUri: '/',
    },
    cache: {
      cacheLocation: BrowserCacheLocation.LocalStorage,
    }
  });
}

export function MSALInterceptorConfigFactory(): MsalInterceptorConfiguration {

  //have this set if more microservice used or requires different scope for different controllers
  let protectedResourceMap = new Map([
        ['https://graph.microsoft.com/v1.0/me', ['Directory.Read.All']],
        ['https://localhost:7069/api/', [`${msalConfig.auth.clientId}/.default`]],
        ['/', [`${msalConfig.auth.clientId}/.default`]],
        ['/', ['Directory.Read.All']],
        ['/', [`${msalConfig.auth.clientId}/.default`]]
      ])
  return {
    interactionType: InteractionType.Redirect,
    protectedResourceMap,
  };
}

export const appConfig: ApplicationConfig = {
  providers: [
    provideRouter(routes),
    provideClientHydration(),
    {
      provide: HTTP_INTERCEPTORS,
      useClass: MsalInterceptor,
      multi: true,
    },
    {
      provide: MSAL_INSTANCE,
      useFactory: MSALInstanceFactory,
    },
    {
      provide: MSAL_GUARD_CONFIG,
      useFactory: MSALGuardConfigFactory,
    },
    {
      provide: MSAL_INTERCEPTOR_CONFIG,
      useFactory: MSALInterceptorConfigFactory,
    },
    MsalService,
    MsalGuard,
    MsalBroadcastService

  ],

};
