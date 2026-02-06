import * as React from "react";

import type { ICustomNavMenuProps, ISiteTab } from "./ICustomNavMenuProps";
import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";

import styles from "./CustomNavMenu.module.scss";

const CustomNavMenu: React.FC<ICustomNavMenuProps> = ({
	spHttpClient,
	siteUrl,
}) => {
	const [tabs, setTabs] = React.useState<ISiteTab[]>([]);
	const [loading, setLoading] = React.useState<boolean>(true);
	const [error, setError] = React.useState<string>("");

	React.useEffect(() => {
		if (!spHttpClient || !siteUrl) return;

		let isMounted = true;

		const loadTabs = async () => {
			try {
				const response: SPHttpClientResponse = await spHttpClient.get(
					`${siteUrl}/_api/web/lists/getbytitle('SiteTabs')/items?$select=ID,Title,Order,Link,Icon&$orderby=Order`,
					SPHttpClient.configurations.v1,
				);

				if (!response.ok) throw new Error(`HTTP error ${response.status}`);

				const data = await response.json();
				const items: ISiteTab[] = data.value.map((item: any) => {
					let iconUrl = "";

					// Parse the JSON string from the Image column
					if (item.Icon) {
						try {
							const imageData = JSON.parse(item.Icon);

							// SharePoint stores the URL here:
							iconUrl = imageData.serverRelativeUrl;

							// Fallback: If for some reason serverRelativeUrl is missing,
							// construct it (usually images are in Site Assets)
							if (!iconUrl && imageData.fileName) {
								iconUrl = `${siteUrl}/Lists/SiteTabs/Attachments/${item.ID}/${imageData.fileName}`;

								
							}
						} catch (e) {
							console.error("Failed to parse Icon JSON", e);
						}
					}

					return {
						Title: item.Title,
						Order: item.Order,
						Link: item.Link, // Assuming Link is a Hyperlink column (Url, Description)
						IconUrl: iconUrl, // Map the parsed URL to your interface property
					};
				});

				console.log(items);

				if (isMounted) {
					setTabs(items);
					setLoading(false);
				}
			} catch (e: any) {
				console.error("SiteTabs list not found or cannot be accessed.", e);
				if (isMounted) {
					setError("SiteTabs list not found or cannot be accessed.");
					setLoading(false);
				}
			}
		};

		void loadTabs();

		return () => {
			isMounted = false;
		};
	}, [spHttpClient, siteUrl]);

	// const currentUrl = window.location.pathname;

	if (loading) return <div>Loading tabs...</div>;
	if (error) return <div>{error}</div>;
	if (tabs.length === 0) return <div>No tabs found.</div>;

	return (
		<ul className={styles.tabs}>
			{tabs.map((t, i) => {
				// const isActive = currentUrl.indexOf(t.Link?.Url);
				return (
					<li key={i}>
						<a href={t.Link?.Url || "#"}>
							{t.IconUrl && <img src={t.IconUrl} alt={t.Title} />}
							{t.Title}
						</a>
					</li>
				);
			})}
		</ul>
	);
};

export default CustomNavMenu;
