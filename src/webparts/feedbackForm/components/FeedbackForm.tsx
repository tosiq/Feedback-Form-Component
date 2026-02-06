import * as React from 'react';
import { IFeedbackFormProps } from './IFeedbackFormProps';
import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/attachments";
import "@pnp/sp/site-users/web"; // 🔥 MUST for ensureUser
import "./style.css";

interface IFeedbackMenuItem { Id: number; Title: string; Description: string; IconUrl?: string; }
interface ICategoryItem { Id: number; Title: string; }
interface IFeedbackTypeItem { Id: number; Title: string; }

interface IFeedbackFormState {
  menus: IFeedbackMenuItem[];
  categories: ICategoryItem[];
  feedbackTypes: IFeedbackTypeItem[];
  activeTabId: number | null;
  selectedCategoryId: number | null;
  selectedFeedbackTypeId: number | null;
  message: string;
  selectedFile: File | null;
}
const ADMIN_SITE_URL = "https://advancyatechnologies.sharepoint.com/sites/Sprint/admin";


export default class FeedbackForm extends React.Component<IFeedbackFormProps, IFeedbackFormState> {
  private sp: ReturnType<typeof spfi>;

  constructor(props
    : IFeedbackFormProps) {
    super(props);

      this.sp = spfi(ADMIN_SITE_URL).using(SPFx(this.props.context));

    this.state = {
      menus: [],
      categories: [],
      feedbackTypes: [],
      activeTabId: null,
      selectedCategoryId: null,
      selectedFeedbackTypeId: null,
      message: '',
      selectedFile: null
    };
  }

  public componentDidMount(): void {
    this.loadMenus();
    this.loadCategories();
    this.loadFeedbackTypes();
  }

  /** ========== LOAD MENUS ========== */
  private async loadMenus(): Promise<void> {
    const items = await this.sp.web.lists
      .getByTitle("Feedback Menu")
      .items.select("Id", "Title", "Description")
      .filter("IsActive eq 1")
      .orderBy("Order0", true)();

    const menus: IFeedbackMenuItem[] = await Promise.all(
      items.map(async (item: any) => {
        let iconUrl = "";

        // Load attachment for icon
        const attachments = await this.sp.web.lists
          .getByTitle("Feedback Menu")
          .items.getById(item.Id)
          .attachmentFiles();

        if (attachments.length > 0) {
          iconUrl = attachments[0].ServerRelativeUrl;
        }

        return {
          Id: item.Id,
          Title: item.Title,
          Description: item.Description,
          IconUrl: iconUrl
        };
      })
    );

    this.setState({ menus, activeTabId: menus.length ? menus[0].Id : null });
  }

  /** ========== LOAD CATEGORIES ========== */
  private async loadCategories(): Promise<void> {
    const items = await this.sp.web.lists
      .getByTitle("Feedback Categories")
      .items.select("Id", "Title")
      .filter("IsActive eq 1")
      .orderBy("Order0", true)();
    this.setState({ categories: items });
  }

  /** ========== LOAD FEEDBACK TYPES ========== */
  private async loadFeedbackTypes(): Promise<void> {
    const items = await this.sp.web.lists
      .getByTitle("Feedback Type")
      .items.select("Id", "Title")
      .filter("IsActive eq 1")
      .orderBy("Order0", true)();
    this.setState({ feedbackTypes: items });
  }

  /** ========== FILE HANDLERS ========== */
  private handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0] || null;
    const fileText = document.getElementById('fileText') as HTMLInputElement;
    if (fileText) fileText.value = file?.name || '';
    this.setState({ selectedFile: file });
  };

  private triggerFileInput = () => {
    const hiddenFile = document.getElementById('hiddenFile') as HTMLInputElement;
    if (hiddenFile) hiddenFile.click();
  };

  private handleCloseClick = (): void => {
    const forms = document.querySelectorAll('form');
    forms.forEach(f => f.reset());
    const fileText = document.getElementById('fileText') as HTMLInputElement;
    if (fileText) fileText.value = '';
    this.setState({ selectedCategoryId: null, selectedFeedbackTypeId: null, message: '', selectedFile: null });
  };

  /** ========== SUBMIT FEEDBACK ========== */
  private handleSubmit = async (event: React.FormEvent) => {
    event.preventDefault();

    try {
      const { activeTabId, selectedCategoryId, selectedFeedbackTypeId, message, selectedFile } = this.state;

      if (!selectedCategoryId || !selectedFeedbackTypeId) {
        alert("Please select Category and Feedback Type");
        return;
      }

      if (!message?.trim()) {
        alert("Please enter message");
        return;
      }

      // 🔥 Get logged-in user
      const currentUser = await this.sp.web.currentUser();
      const ensuredUser = await this.sp.web.ensureUser(currentUser.LoginName);

      // 🔥 Add new feedback item
      const newItem = await this.sp.web.lists.getByTitle("Feedbacks").items.add({
        Title: message.substring(0, 255),
        Body: message,
        FeedbackMenuId: activeTabId,
        CategoryId: selectedCategoryId,
        FeedbackTypeId: selectedFeedbackTypeId,
        Date: new Date().toISOString(),
        UserId: ensuredUser.Id
      });
                                const newItemId =
                                                                            newItem?.data?.Id ||
                                                                            newItem?.item?.Id ||
                                                                            newItem?.Id;

                                                                        console.log("New item ID:", newItemId);
      // Upload attachment if any
      if (selectedFile) {
        await this.sp.web.lists.getByTitle("Feedbacks").items.getById(newItemId).attachmentFiles.add(selectedFile.name, selectedFile);
      }

      alert("✅ Feedback submitted successfully!");
          // 🔹 Redirect after submit
    window.location.href = "https://advancyatechnologies.sharepoint.com/sites/Sprint";
      this.handleCloseClick();

    } catch (err) {
      console.error("❌ ERROR:", err);
      alert("Something went wrong, check console.");
    }
  };

  /** ========== RENDER ========== */
  public render(): React.ReactElement<IFeedbackFormProps> {
    const { menus, categories, feedbackTypes, activeTabId } = this.state;

    return (
      <div className="main-container py-4">
        <div className="container">
          <nav style={{ '--bs-breadcrumb-divider': "'//'" } as React.CSSProperties}>
            <ol className="breadcrumb">
              <li className="breadcrumb-item"><a href="#">Home</a></li>
              <li className="breadcrumb-item active">Feedback</li>
            </ol>
          </nav>

          <div className="feedback-card">
            <div className="row">
              {/* LEFT MENU */}
              <div className="col-lg-4">
                <div className="sidebar-col">
                  <div className="nav custom-nav nav-pills flex-column">
                    {menus.map(menu => (
                      <button key={menu.Id} className={`nav-link ${activeTabId === menu.Id ? 'active' : ''}`} onClick={() => this.setState({ activeTabId: menu.Id })}>
                        <div className="icon-circle">
                          {menu.IconUrl ? (
                            <img src={menu.IconUrl} alt={menu.Title} className="menu-icon" />
                          ) : (
                            <i className="fa fa-folder"></i>
                          )}
                        </div>
                        <span className="nav-title">{menu.Title}</span>
                        <span className="nav-desc">{menu.Description}</span>
                      </button>
                    ))}
                  </div>
                </div>
              </div>

              {/* RIGHT CONTENT */}
              <div className="col-lg">
                <div className="content-col">
                  <div className="tab-content">
                    {menus.map(menu => (
                      <div key={menu.Id} className={`tab-pane fade ${activeTabId === menu.Id ? 'show active' : ''}`}>
                        <form onSubmit={this.handleSubmit}>
                          {/* FEEDBACK TYPE */}
                          <div className="mb-4">
                            <label className="form-label d-block">Feedback Type</label>
                            {feedbackTypes.map(ft => (
                              <div key={ft.Id} className="form-check form-check-inline">
                                <input className="form-check-input" type="radio" name="ftype" value={ft.Id} onChange={() => this.setState({ selectedFeedbackTypeId: ft.Id })} />
                                <label className="form-check-label">{ft.Title}</label>
                              </div>
                            ))}
                          </div>

                          {/* CATEGORY */}
                          <div className="mb-4">
                            <label className="form-label">Category</label>
                            <select className="form-select" onChange={e => this.setState({ selectedCategoryId: parseInt(e.target.value) })}>
                              <option value="">Select</option>
                              {categories.map(cat => <option key={cat.Id} value={cat.Id}>{cat.Title}</option>)}
                            </select>
                          </div>

                          {/* MESSAGE */}
                          <div className="mb-4">
                            <label className="form-label">Message</label>
                            <textarea className="form-control" rows={4} onChange={e => this.setState({ message: e.target.value })}></textarea>
                          </div>

                          {/* ATTACHMENT */}
                          <div className="mb-5">
                            <label className="form-label">Attachment</label>
                            <div className="file-wrapper d-flex gap-2">
                              <input type="text" id="fileText" className="form-control" readOnly />
                              <button type="button" className="btn btn-upload" onClick={this.triggerFileInput}>Upload</button>
                              <input type="file" id="hiddenFile" style={{ display: 'none' }} onChange={this.handleFileChange} />
                            </div>
                          </div>

                          {/* ACTION BUTTONS */}
                          <div className="d-flex gap-2">
                            <button type="submit" className="btn btn-submit">Submit</button>
                            <button type="button" className="btn btn-close-custom" onClick={this.handleCloseClick}>Close</button>
                          </div>
                        </form>
                      </div>
                    ))}
                  </div>
                </div>
              </div>

            </div>
          </div>
        </div>
      </div>
    );
  }
}
