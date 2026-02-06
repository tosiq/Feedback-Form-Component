import { SPHttpClient } from "@microsoft/sp-http";

export interface ICustomNavMenuProps {
	spHttpClient: SPHttpClient;
	siteUrl: string;
}

export interface ISiteTab {
	Title: string;
	IconUrl: string;
	Order: number;
	Link: {
		Url: string;
		Description?: string;
	};
}
