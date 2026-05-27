import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import ViewAllNews from './components/ViewAllNews';
import { IViewAllNewsProps } from './components/IViewAllNewsProps';

// ===== PnP Imports =====
import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/attachments';


export interface IViewAllNewsWebPartProps {
description: string;
}

export default class ViewAllNewsWebPart extends BaseClientSideWebPart<IViewAllNewsWebPartProps> {

private _isDarkTheme: boolean = false;
private _environmentMessage: string = '';
// eslint-disable-next-line @typescript-eslint/no-explicit-any
private _sp: any; // PnP instance

// =====================================================
// INIT
// =====================================================
protected onInit(): Promise<void> {
return super.onInit().then(_ => {
// ---- Setup PnP with SPFx Context ----
this._sp = spfi().using(SPFx(this.context));

});
}
// =====================================================
// RENDER
// =====================================================
public render(): void {
const element: React.ReactElement<IViewAllNewsProps> = React.createElement(
ViewAllNews,
    {
    description: this.properties.description,
    isDarkTheme: this._isDarkTheme,
    environmentMessage: this._environmentMessage,
    hasTeamsContext: !!this.context.sdks.microsoftTeams,
    userDisplayName: this.context.pageContext.user.displayName,
    context: this.context ,
    // ---- PnP instance passed to React ----
    sp: this._sp
    }
    );
    ReactDom.render(element, this.domElement);
    }
protected onDispose(): void {
  ReactDom.unmountComponentAtNode(this.domElement);
}

}


