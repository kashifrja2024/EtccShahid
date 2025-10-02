import * as React from 'react';
import styles from './Etccwfthree.module.scss';
import { IEtccwfthreeProps } from './IEtccwfthreeProps';
import { escape } from '@microsoft/sp-lodash-subset';
import EtccNewForm from './EtccNewForm';

import EtccViewForm from './EtccViewForm';

import * as moment from 'moment';
import { Web } from "@pnp/sp/presets/all";
import "datatables.net";
import * as $ from "jquery";
import Etccwfthree from './Etccwfthree';
import { SPComponentLoader } from "@microsoft/sp-loader";
import EditPage from './Editpage';
import LegalEtccViewFormEnglish from './LegalEtccViewFormEnglish';
import LegalEditpageEnglish from './LegalEditpageEnglish';
var sessionid = "";
const newweb = Web("https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE");

// const newweb = Web("https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE");
SPComponentLoader.loadCss("https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/ETCClegal/CSS/style.css?v=503.9")
SPComponentLoader.loadCss("https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/ETCClegal/CSS/Printstyle.css?v=910.9")
SPComponentLoader.loadCss("https://cdn.datatables.net/1.10.19/css/jquery.dataTables.min.css");
var create_sessionid = new Date().getTime();
var datetime = create_sessionid.toString();
export interface IEtccwfthreestate {
    IsEtccwfthreeLoaded: boolean;
    IsEtccNewFormLoaded: boolean;
    IsEtccViewFormLoaded: boolean;



    Items: any[];
    CurrentUserProfilePic: string;
    Name: string;
    ViewIDValue: number;
    Mode: string;
    Wfstatus: string;
}

export default class ETCC extends React.Component<IEtccwfthreeProps, IEtccwfthreestate, {}> {

    public constructor(props: IEtccwfthreeProps, state: IEtccwfthreestate) {
        super(props);

        this.state = {
            Items: [],
            IsEtccwfthreeLoaded: true,
            IsEtccNewFormLoaded: false,
            IsEtccViewFormLoaded: false,

            CurrentUserProfilePic: "",
            Name: "",
            ViewIDValue: null,
            Mode: "",
            Wfstatus: "anystatus"
        };
    }
    public async componentDidMount(): Promise<void> {
        $(".loader_inprogress").show();
        $(".date-main-eng-content").hide()


        setTimeout(() => {
            $(".loader_inprogress").hide();
            $(".date-main-eng-content").show()
        }, 3500);
        setTimeout(function () {
            $('#s4-ribbonrow').attr('style', 'display: none !important');
            $("#WebPartTitleWPQ5").attr('style', 'display: none !important');
            $('#s4-titlerow').attr('style', 'display: none !important');
            $('#sideNavBox').attr('style', 'display: none !important');
            $('#suiteBarTop').attr('style', 'display: none !important');
            $('#titleAreaRow').attr('style', 'display: none !important');

            $('#CommentsWrapper').attr('style', 'display: none !important');
            $('div[data-automation-id="pageHeader"]').attr('style', 'display: none !important');

        }, 500);

        const url: any = new URL(window.location.href);
        // const Viewmode=url.searchParams.get("View");
        // const Editmode=url.searchParams.get("edit");
        const Mode = url.searchParams.get("Mode");
        const ViewIDValue = url.searchParams.get("ViewID");

        this.setState({
            Mode: Mode,
            ViewIDValue: ViewIDValue,

        })
        // const itemsdata: any = await newweb.lists.getByTitle("Legal Department Requestor Information Transaction").items
        //     .filter("RequestID eq  '" + ViewIDValue + "'").get();
        //  if(itemsdata.length!=0){
        //   //  if (itemsdata[0]. WorkFlowStatus == "اعادة التقديم") {
        //         this.setState({
        //             Mode: Mode,
        //             ViewIDValue: ViewIDValue,
        //         })
    
        // // }
            
        // } else {
        //     this.setState({
        //         Mode: Mode,
        //         ViewIDValue: ViewIDValue,

        //     })
        // }


        this.GetCurrentUserDetails();
        // Get Viewpae SessionIdd
        ////(this.props.siteurl);



        // Get EditPage SessionId

    }

    public GetCurrentUserDetails() {
        var reacthandler = this;
        let urlUsernameProfile = `${this.props.siteurl}/_layouts/15/userphoto.aspx?size=l&username=`;
        $.ajax({
            url: `${reacthandler.props.siteurl}/_api/SP.UserProfiles.PeopleManager/GetMyProperties`,
            type: "GET",
            headers: { 'Accept': 'application/json; odata=verbose;' },
            success: function (resultData) {
                ////(resultData)
                //.log(resultData);
                // userLogin=resultData.d.AccountName;
                let CurrentuserEmail = resultData.d.Email;
                var Name = resultData.d.DisplayName;
                var Designation = resultData.d.Title;
                reacthandler.setState({
                    Name: Name,
                    // Currentposition: Designation,
                    // UserId: resultData.d.Id,
                    // EmailId: CurrentuserEmail,
                    CurrentUserProfilePic: `${urlUsernameProfile}${CurrentuserEmail}`,

                })
                ////(resultData)

            },
            error: function (jqXHR, textStatus, errorThrown) {
            }
        }).then(() => {
        })
    }

    public ShowNewForm() {
        this.setState({
            IsEtccwfthreeLoaded: false,

            IsEtccNewFormLoaded: true,

        });
    }


    public render(): React.ReactElement<IEtccwfthreeProps> {


        return (
            <>
                <div className='date-main-eng-content'>
                    {this.state.ViewIDValue == null ?

                        <Etccwfthree description='' newsessionID={""} context={this.props.context} siteurl={this.props.siteurl} itemId={undefined} graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient} />

                        :

                        this.state.Mode == "View" ?

                            <LegalEtccViewFormEnglish description='' newsessionID={""} context={this.props.context} siteurl={this.props.siteurl} itemId={this.state.ViewIDValue} graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient} />

                            :
                            (this.state.Mode == "update") &&
                            <LegalEditpageEnglish description='' newsessionID={""} context={this.props.context} siteurl={this.props.siteurl} itemId={this.state.ViewIDValue} graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient} />

                    }

                </div>
                <div className='loader_inprogress'>
                    <img src='https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/Spin-1.gif'></img>
                </div>
            </>
        );
    }
}
