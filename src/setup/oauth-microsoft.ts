import { AccountServer } from '@mcp-z/oauth';
import type { AuthorizationServerBearerAuth } from '@mcp-z/oauth-microsoft';
import { AuthorizationServerProvider, createLoopbackCallbackRouter, DeviceCodeProvider, LoopbackOAuthProvider } from '@mcp-z/oauth-microsoft';
import type { Logger, PromptModule, ToolModule } from '@mcp-z/server';
import type { Router } from 'express';
import type { Keyv } from 'keyv';
import { MS_SCOPE } from '../constants.ts';
import type { ServerConfig } from '../types.ts';

/**
 * Outlook OAuth runtime dependencies
 *
 * Contains the required dependencies for OAuth functionality including logger,
 * and token storage.
 */
export interface OAuthRuntimeDeps {
  logger: Logger;
  tokenStore: Keyv<unknown>;
}

/**
 * Auth middleware wrapper with withToolAuth/withResourceAuth/withPromptAuth methods
 *
 * Provides authentication middleware methods for tools, resources, and prompts.
 */
export interface AuthMiddleware {
  withToolAuth<T extends ToolModule>(module: T): T;
  withResourceAuth<T>(module: T): T;
  withPromptAuth<T>(module: T): T;
}

/**
 * Result of OAuth adapter creation
 *
 * Contains the primary OAuth adapter, middleware, auth adapter,
 * account tools, prompts, and optional routers.
 */
export interface OAuthAdapters {
  primary: LoopbackOAuthProvider | DeviceCodeProvider | AuthorizationServerProvider;
  middleware: AuthMiddleware;
  accountTools: ToolModule[];
  accountPrompts: PromptModule[];
  /** Bearer gate for '/mcp' in authorization-server mode, always with expectedResource. */
  bearerAuth?: AuthorizationServerBearerAuth;
  /** RFC 9728 protected resource metadata document and paths in authorization-server mode. */
  protectedResourceMetadata?: ReturnType<AuthorizationServerProvider['protectedResourceMetadata']>;
  /** Looks up the authorization server at HTTP startup so misconfiguration fails fast. */
  start?: () => Promise<void>;
  loopbackRouter?: Router;
}

/**
 * Create Outlook OAuth adapters based on transport configuration
 *
 * Returns primary adapter, pre-configured middleware, auth email provider,
 * and pre-selected account tools based on auth mode.
 * @param config - Outlook server configuration
 * @param deps - Runtime dependencies (logger, tokenStore, etc.)
 * @returns OAuth adapters with pre-configured middleware and account tools
 */
export async function createOAuthAdapters(config: ServerConfig, deps: OAuthRuntimeDeps, baseUrl?: string): Promise<OAuthAdapters> {
  const { logger, tokenStore } = deps;

  if (config.auth === 'authorization-server') {
    logger.debug('Creating authorization-server provider', { service: config.name });
    const primary = new AuthorizationServerProvider({
      authorizationServer: config.authorizationServer,
      logger,
    });
    return {
      primary,
      middleware: primary.authMiddleware() as AuthMiddleware,
      accountTools: [],
      accountPrompts: [],
      bearerAuth: primary.bearerAuth(),
      protectedResourceMetadata: primary.protectedResourceMetadata(),
      start: () => primary.start(),
    };
  }

  const oauthStaticConfig = {
    service: config.name,
    clientId: config.clientId,
    clientSecret: config.clientSecret,
    scope: MS_SCOPE,
    tenantId: config.tenantId,
    auth: config.auth,
    headless: config.headless,
    redirectUri: config.transport.type === 'stdio' ? undefined : config.redirectUri,
    ...(baseUrl && { baseUrl }),
  };

  let primary: LoopbackOAuthProvider | DeviceCodeProvider;

  // Device code mode - similar to service accounts (single static identity)
  if (oauthStaticConfig.auth === 'device-code') {
    logger.debug('Creating device code provider', { service: oauthStaticConfig.service });
    const deviceCodeProvider = new DeviceCodeProvider({
      service: oauthStaticConfig.service,
      clientId: oauthStaticConfig.clientId,
      tenantId: oauthStaticConfig.tenantId,
      scope: oauthStaticConfig.scope,
      logger,
      tokenStore,
      headless: oauthStaticConfig.headless,
    });
    primary = deviceCodeProvider;

    // Device code uses single-user middleware (no account management needed)
    const middleware = deviceCodeProvider.authMiddleware();

    // No account management tools for device code (like service accounts)
    const accountTools: ToolModule[] = [];
    const accountPrompts: PromptModule[] = [];

    logger.info('Device code provider created for Outlook', {
      service: oauthStaticConfig.service,
    });

    return { primary, middleware: middleware as AuthMiddleware, accountTools, accountPrompts };
  }

  // Always create primary adapter for file-based OAuth (loopback mode)
  primary = new LoopbackOAuthProvider({
    service: oauthStaticConfig.service,
    clientId: oauthStaticConfig.clientId,
    clientSecret: oauthStaticConfig.clientSecret,
    scope: oauthStaticConfig.scope,
    tenantId: oauthStaticConfig.tenantId,
    headless: oauthStaticConfig.headless,
    logger,
    tokenStore,
    ...(oauthStaticConfig.redirectUri !== undefined && { redirectUri: oauthStaticConfig.redirectUri }),
  });

  // Select middleware AND account tools based on auth mode
  const middleware: ReturnType<LoopbackOAuthProvider['authMiddleware']> = primary.authMiddleware();

  // Loopback OAuth - multi-account mode
  const result = AccountServer.createLoopback({
    service: oauthStaticConfig.service,
    store: tokenStore,
    logger,
    auth: primary,
  });
  const accountTools: ToolModule[] = result.tools as ToolModule[];
  const accountPrompts: PromptModule[] = result.prompts as PromptModule[];
  logger.debug('Loopback OAuth (multi-account mode)', { service: oauthStaticConfig.service });

  const loopbackRouter = oauthStaticConfig.redirectUri ? createLoopbackCallbackRouter(primary) : undefined;

  return { primary, middleware: middleware as AuthMiddleware, accountTools, accountPrompts, loopbackRouter };
}
