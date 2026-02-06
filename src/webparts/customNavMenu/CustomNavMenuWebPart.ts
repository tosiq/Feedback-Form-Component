import * as ReactDom from "react-dom";

import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";
import CustomNavMenu from "./components/CustomNavMenu";
import { ICustomNavMenuProps } from "./components/ICustomNavMenuProps";
import * as React from 'react';
// import { SPHttpClient } from "@microsoft/sp-http";

export default class CustomNavMenuWebPart extends BaseClientSideWebPart<ICustomNavMenuProps> {
	

	public render(): void {
		const element = React.createElement(CustomNavMenu, {
			spHttpClient: this.context.spHttpClient,
			siteUrl: this.context.pageContext.web.absoluteUrl,
		});

		ReactDom.render(element, this.domElement);
	}
}
