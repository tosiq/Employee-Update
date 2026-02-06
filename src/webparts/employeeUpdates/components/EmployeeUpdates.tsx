import * as React from 'react';
import { IEmployeeUpdatesProps } from './IEmployeeUpdatesProps';
import 'bootstrap/dist/css/bootstrap.min.css';
import "./style.css";

/* ===== PnPjs ===== */
import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-users/web";

/* ===== React Slick ===== */
import Slider from "react-slick";
import "slick-carousel/slick/slick.css";
import "slick-carousel/slick/slick-theme.css";

/* ===== INTERFACES ===== */
interface IEmployeeItem {
  Id: number;
  JobTitle: string;
  Date: string;
  Type0: string;
  BusinessUnit?: { Title: string };
  Title0?: {
    Id: number;
    Title: string; // Display name
    EMail?: string; // Email
    
    
  };
}

interface IConfigItem {
  Type0: string;
  Button: string;
  Template: string;
  Text: string;
}

interface IState {
  dataByType: { [key: string]: IEmployeeItem[] };
  configByType: { [key: string]: IConfigItem };
  activeTab: string;
}

/* ===== COMPONENT ===== */
export default class EmployeeUpdates extends React.Component<IEmployeeUpdatesProps, IState> {
  private _sp: any;
  private siteUrl: string = "https://advancyatechnologies.sharepoint.com/sites/Sprint/Admin";

  constructor(props: IEmployeeUpdatesProps) {
    super(props);
    this.state = { dataByType: {}, configByType: {}, activeTab: "" };
  }

  public async componentDidMount() {
    this._sp = spfi(this.siteUrl).using(SPFx(this.props.context));

    await this.loadEmployeeUpdates();
    await this.loadConfigurations();
  }

  /* ===== SLIDER SETTINGS ===== */
  private getSliderSettings = (slidesCount: number) => ({
    dots: slidesCount > 1,
    arrows: false,
    infinite: false,
    speed: 500,
    slidesToShow: 1,
    slidesToScroll: 1,
    adaptiveHeight: true
  });

  /* ===== LOAD EMPLOYEE UPDATES ===== */
  private async loadEmployeeUpdates() {
    try {
      const items: IEmployeeItem[] = await this._sp.web.lists
        .getByTitle("Employee Updates")
        .items
        .select(
          "Id",
          "JobTitle",
          "Date",
          "Type0",
          "BusinessUnit/Title",
          "Title0/Id",
          "Title0/Title",
          "Title0/EMail",
          
        
        )
        .expand("BusinessUnit,Title0")();

      const grouped: any = {};
      items.forEach((i) => {
        if (!grouped[i.Type0]) grouped[i.Type0] = [];
        grouped[i.Type0].push(i);
      });

      this.setState({ dataByType: grouped });
    } catch (err) {
      console.error("Error loading Employee Updates:", err);
    }
  }

  /* ===== LOAD CONFIGURATION ===== */
  private async loadConfigurations() {
    try {
      const items: IConfigItem[] = await this._sp.web.lists
        .getByTitle("Employee Updates Configuration")
        .items
        .select("Type0", "Button", "Template", "Text")();

      const map: any = {};
      items.forEach((i) => { map[i.Type0] = i; });

      // Set first tab as active by default
      const firstTab = Object.keys(map)[0] || "";
      this.setState({ configByType: map, activeTab: firstTab });
    } catch (err) {
      console.error("Error loading configuration:", err);
    }
  }

  /* ===== SEND WISH ===== */
  private async sendWish(item: IEmployeeItem, type: string) {
    try {
      const user = this.props.context.pageContext.user;
      const ensuredUser = await this._sp.web.ensureUser(user.loginName);
      const fromId = ensuredUser.Id;

      if (!fromId) { alert("Current user not found!"); return; }
      if (!item.Title0?.Id) { alert("Employee user not found!"); return; }

      const toId = item.Title0.Id;
      const templateText = this.state.configByType[type]?.Template || "";

      await this._sp.web.lists.getByTitle("Employee Updates Actions").items.add({
        FromId: fromId,
        ToId: toId,
        Type0: type,
        Title: templateText,
        IsSent: false
      });

      alert(`Wish sent successfully to ${item.Title0.Title} 🎉`);
    } catch (err) {
      console.error("Error sending wish:", err);
      alert("Failed to send wish! Check console.");
    }
  }

  /* ===== HANDLE TAB CLICK ===== */
  private handleTabClick = (type: string) => {
    this.setState({ activeTab: type });
  };

  /* ===== RENDER ===== */
  public render(): React.ReactElement<IEmployeeUpdatesProps> {
    const { configByType, dataByType, activeTab } = this.state;
    const types = Object.keys(configByType);

    return (
      <div className="container py-5">

        {/* ===== TABS ===== */}
        <ul className="nav nav-tabs nav-tabs-style-1 nav-tabs-dropdown">
          {types.map((type) => (
            <li className="nav-item" key={type}>
              <button
                className={`nav-link ${activeTab === type ? "active" : ""}`}
                type="button"
                onClick={() => this.handleTabClick(type)}
              >
                {configByType[type]?.Text || type}
              </button>
            </li>
          ))}
        </ul>

        {/* ===== TAB CONTENT ===== */}
        <div className="tab-content">
          {types.map((type) => {
            if (activeTab !== type) return null; // only show active tab

            const cards = dataByType[type] || [];
            const slides: IEmployeeItem[][] = [];
            for (let i = 0; i < cards.length; i += 3) slides.push(cards.slice(i, i + 3));

            return (
              <div key={type} className="tab-pane fade show active py-4">
                <h5 className="fw-bold">
                  {configByType[type]?.Template?.split("\n").map((line, idx) => (
                    <React.Fragment key={idx}>{line}<br /></React.Fragment>
                  ))}
                </h5>

                {cards.length > 0 ? (
                  <Slider {...this.getSliderSettings(slides.length)}>
                    {slides.map((slide, sIndex) => (
                      <div key={sIndex} className="carousel-item active">
                        <div className="row g-3">
                          {slide.map((card, i) => (
                            <div className="col-lg-4 col-md-6" key={i}>
                              <div className="card card-style-1">
                                <div className="card-body ps-0 pb-0 pt-0">
                                  <div className="row">
                                    <div className="col-4">
                                 <img
  className="img-fluid1"
  src={
    card.Title0?.EMail
      ? `/_layouts/15/userphoto.aspx?size=L&accountname=${card.Title0.EMail}`
      : "images/Image 134.png"
  }
  alt={card.Title0?.Title || "User"}
  onError={(e) => {
    (e.currentTarget as HTMLImageElement).src = "images/Image 134.png";
  }}
/>


                                    </div>
                                    <div className="col p-2">
                                      <h6 className="text-primary mb-1">{card.Title0?.Title}</h6>
                                      <small>{card.JobTitle}<br />{card.BusinessUnit?.Title}</small>
                                      <div className="row mt-3 d-flex align-items-center">
                                        {/* <div className="col1">{type}</div> */}
                                          <div className="col1">
    {card.Date && new Date(card.Date).toDateString() === new Date().toDateString()
      ? `${type} Today`
      : type}
  </div>
                                        <div className="col-auto">
                                          <button
                                            className="btn btn-primary btn-sm rounded-3 fs-12"
                                            onClick={() => this.sendWish(card, type)}
                                          >
                                            {configByType[type]?.Button || "Send"}
                                          </button>
                                        </div>
                                      </div>
                                    </div>
                                  </div>
                                </div>
                              </div>
                            </div>
                          ))}
                        </div>
                      </div>
                    ))}
                  </Slider>
                ) : (
                  <div className="text-center text-muted py-4">No updates available.</div>
                )}
              </div>
            );
          })}
        </div>
      </div>
    );
  }
}
