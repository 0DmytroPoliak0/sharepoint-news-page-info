import * as React from 'react';
import * as ReactDom from 'react-dom';
import type { IReadonlyTheme } from '@microsoft/sp-component-base';
import { DisplayMode, Log } from '@microsoft/sp-core-library';
import { SPHttpClient } from '@microsoft/sp-http';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { NewsPageInfo } from './NewsPageInfo';
import { readNewsPageData, type NewsPageData } from './newsPageData';

export default class NewsPageInfoWebPart extends BaseClientSideWebPart<Record<string, never>> {
  private data: NewsPageData | undefined;

  protected async onInit(): Promise<void> {
    const { list, listItem } = this.context.pageContext;
    try {
      this.data = await readNewsPageData({
        listId: list?.id.toString(),
        itemId: listItem?.id
      }, this.getJson);
    } catch {
      Log.warn('NewsPageInfo', 'Unable to read metadata from the current Site Pages item.');
    }
  }

  public render(): void {
    const element = React.createElement(NewsPageInfo, {
      data: this.data,
      editing: this.displayMode === DisplayMode.Edit,
      webUrl: this.context.pageContext.web.absoluteUrl
    });
    ReactDom.render(element, this.domElement);
  }

  protected onThemeChanged(theme: IReadonlyTheme | undefined): void {
    const { bodySubtext, link, linkHovered } = theme?.semanticColors ?? {};
    this.domElement.style.setProperty('--news-page-info-text', bodySubtext ?? '');
    this.domElement.style.setProperty('--news-page-info-link', link ?? '');
    this.domElement.style.setProperty('--news-page-info-link-hover', linkHovered ?? '');
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  private readonly getJson = async <T>(path: string, scope: 'web' | 'site' = 'web'): Promise<T> => {
    const { pageContext, spHttpClient } = this.context;
    const baseUrl = scope === 'site' ? pageContext.site.absoluteUrl : pageContext.web.absoluteUrl;
    const response = await spHttpClient.get(
      `${baseUrl.replace(/\/$/, '')}${path}`,
      SPHttpClient.configurations.v1,
      { headers: { Accept: 'application/json;odata=nometadata', 'OData-Version': '' } }
    );
    if (!response.ok) {
      throw new Error(`News Page Info request failed with HTTP ${response.status}.`);
    }
    return await response.json() as T;
  };
}
