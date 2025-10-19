<%@ language="VBScript" codepage="949"%> 
<!--#include file="../../../inc/dbcon.asp"-->
<!--#include file="../../../inc/elp_dbcon.asp"-->
<!--#include file="../../../inc/elps_dbcon.asp"-->
<!--#include file="../../../inc/common_functions.asp"-->
<!--#include file="../../../inc/edp_variables.asp"-->
<!--#include file="../../../inc/sms_functions.asp"-->
<!--#include file="../../../inc/encryption_functions.asp"-->
<!--#include file="../../../inc/app_functions.asp"-->
<!--#include file="../../../inc/crs_functions.asp"-->
<!--#include file="../../../uplus/account_functions.asp"-->
<%
	author_index = session("author_index")
	if author_index = "" then
		call fnAlertAndRedirect("로그인 하신후 사용가능 합니다.", "http://ucrs.elp.ne.kr", "self")
		response.end
	end if
	
	IS_CRS_ADMIN = IsCrsAdmin(author_index)
	if IS_CRS_ADMIN = false then
		call fnAlertAndClose("[무조건반사영어] 사용허가되지 않았습니다. \n문의: 02-6304-0246")
		response.end
	end if
	
	IS_GLOBAL21_ADMIN = false
	if CLng(author_index) = GLOBAL21_AUTHOR_INDEX then
		IS_GLOBAL21_ADMIN = true
	end if
	
	f_init_page = request("f_init_page")
	
	e4u_level = session("e4u_level")
	session("session_user_type") = "V2"
	
	Dim self_st_index
	self_st_index = 0
	
	'해당 학생이 저자 자신이면 기간에 관계없이 사용할 수 있으므로 따로 결제할 필요없음
	query = "select c_st_index from e4u_author_student_rel where c_au_index=" & author_index
	query = query & " and c_is_self='Y'"
	set checkRS = elpsdb.execute(query)
	if not checkRS.EOF then
		self_st_index = checkRS("c_st_index")
	end if
	set checkRS = nothing
	
	expired_student_count = GetExpiredStudentCount(author_index)
	betaTestAgreement = "N"
	isFreeUser = "Y"
	query = "select * from elps_author_agreement where c_au_index=" & author_index
	set tmpRS = elpsdb.execute(query)
	if tmpRS.EOF then
		call fnAlertAndRedirect("사용권한이 없습니다. 관리자에게 문의하세요.", "/newedp/edp_lecturer/e4u/bucket_list_main.asp", "_self")
		response.end
	else
		betaTestAgreement = tmpRS("c_beta_agreement")
		isFreeUser = tmpRS("c_free_user")
	end if
	set tmpRS = nothing
	
	'월말정산할 내역 체크
	bill_status = 0 '0 : 결제대상 없음, 1: 결제대상 있음, 2: 시간지난 결제대상 있음
	query = "select top 1 DateDiff(dd, Getdate(), c_start_date) as start_day,   DateDiff(dd, Getdate(), c_finish_date) as finish_day"
	query = query & " from elps_acc_monthly_bill where c_au_index=" & author_index 
	query = query & " and c_pay_status='N' "
	query = query & " order by c_index desc"
	set billRS = elpsdb.execute(query)
	if not billRS.EOF then
		start_day = billRS("start_day")
		finish_day = billRS("finish_day")
		
		if start_day <= 0 and finish_day >= 0 then
			bill_status = 1
		elseif start_day <= 0 and finish_day < 0 then
			bill_status = 2
		end if	
	end if
	set billRS = nothing
	
	query = "select c_id, c_name, c_cell_phone from elps_author where c_index=" & author_index
	set authorRS = elpsdb.execute(query)
	if not authorRS.EOF then
		au_id = authorRS("c_id")
		au_name = authorRS("c_name")
		au_phone = authorRS("c_cell_phone")
	end if
	set authorRS = nothing
	
	''''''''''''''''''''''''''''''''''''''''''''''''''''
	'앱 설치 안한 선생님에게 문자발송
	send_app_install_url = "N"
	app_install = "N"
	app_send_count = 0
	query = "select top 1 * from elps_mobile_user_app where c_user_type='A' and c_user_index=" & author_index
	query = query & " order by c_index desc"
	set appRS = elpsdb.execute(query)
	if not appRS.EOF then
		app_install = appRS("c_install")
		app_send_count = appRS("c_send_count")
	end if
	set appRS = nothing
	
	if app_install = "N" and app_send_count < 3 then
		call appSendAppUrlToAuthor(author_index)
		send_app_install_url = "Y"
	end if
	''''''''''''''''''''''''''''''''''''''''''''''''''''
	
	''''''''''''''''''''''''''''''
	'학습량 변경신청 조회
	schedule_request_count = 0
	query = "select count(*) as cnt from elps_daily_exam_schedule_request where c_au_index=" & author_index
	query = query & " and c_status <> 1"
	set cntRS = elpsdb.execute(query)
	if not cntRS.EOF then
		schedule_request_count = cntRS("cnt")
	end if
	set cntRS = nothing
	
	'학습량 변경신청 조회
	is_crs_group_admin = false
	query = "select c_index from crs_group where c_group_au_index=0 and c_au_index=" & author_index
	set groupRS = elpsdb.execute(query)
	if not groupRS.EOF then
		is_crs_group_admin = true
	end if
	set groupRS = nothing
%>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
    <head>
    <meta http-equiv="X-UA-Compatible" content="IE=edge">
        <meta http-equiv="Content-Type" content="text/html; charset=euc-kr" />
        <meta name="viewport" content="user-scalable=yes, initial-scale=1.0, maximum-scale=2.0, minimum-scale=1.0, width=400px" />
        <title>uCRS - Unconditional Response Speech</title>
        <link rel="shortcut icon" type="image/x-icon" href="/images/favicon.ico" />
        <script type="text/javascript" src="/jquery/1.4.0/jquery.min.js"></script>
    </head>
    <link rel="stylesheet" type="text/css" href="sdmenu/sdmenu.css" />
		<script type="text/javascript" src="sdmenu/sdmenu.js"></script>
		<script type="text/javascript" src="/jscript/cookie_functions.js"></script>
		
        <style type="text/css">
        body { font-family:Lucida Sans, Lucida Sans Unicode, Arial, Sans-Serif; font-size:13px; color:#222; margin:0;}
        p { margin:20px; padding:0;}
        
        #container { width:1024px; margin:0px auto; position:relative; list-style:none;}
        #container li { width:864px; height:700px; position:absolute; top:0px; left:0px; 
               text-align:center; border:solid 1px #483600;
               background:#7D7874 url(bkg.png) repeat-x scroll left top;}
        #container li a { color:#222; text-decoration:none;}              
        #container li.current { top:0px;border:solid 3px #800000; background:#7D7874 url(bkg-current.png) repeat-x scroll left top; cursor:default;}
        #container li.current a { color:#0010a9; text-decoration:underline;}
        
	#wrap {
		width:864px;
		margin:0 auto;
		background:#99c;
	}
	#header {
    	padding:5px 10px;
		background:#ddd;
	}
	h1 {
	    margin:0;
    }
	
	#main {
		float:right;
		width:704px;
		height:700px;
		padding:0px;
		background:#7D7874;
	}
	h2 {
		margin:0 0 1em;
	}
	
	div.sidebar {
		float:left;
		width:150px;
		height:690px;
		padding:5px;
		background:#B0A480;
		background-image:url(images/ucrs_left_bar.png);
		background-size:cover;
	}
	#footer {
		clear:both;
		padding:5px 10px;
		background:#cc9;
	}
	#footer p {
		margin:0;
    }
	* html #footer {
		height:1px;
	}

	.left_menu a{cursor:pointer;}     
	.left_menu .hide{display:none;}
</style>

<script>
  (function(i,s,o,g,r,a,m){i['GoogleAnalyticsObject']=r;i[r]=i[r]||function(){
  (i[r].q=i[r].q||[]).push(arguments)},i[r].l=1*new Date();a=s.createElement(o),
  m=s.getElementsByTagName(o)[0];a.async=1;a.src=g;m.parentNode.insertBefore(a,m)
  })(window,document,'script','//www.google-analytics.com/analytics.js','ga');

  ga('create', 'UA-54234415-1', 'auto');
  ga('send', 'pageview');

</script>
    
<script type="text/javascript">
<!--
	var myMenu = null;
	
	var gSelectedWordbookIndexList = "";
	var gSelectedWordbookSubjectList = "";
	var gSelectedStudentIndexList = "";
	var gSelectedClassIndexList = "";
	var gSelectedCrsClassIndexList = "";
	var gSelectedCrsBookIndexList = "";
	
	var gTargetFrom = 1;
	var gSourceType = 1; // 1:어휘집, 2:어휘책
	
	var iframeBaseURL = "/newedp/edp_lecturer/e4u_v2/";
	var iframeURL0 = "pane_iframe_contents0_crs.asp";
	var iframeURL1 = "crs/crs_class_list.asp";
	var iframeURL2 = "crs/crs_book_list.asp";
	
	var nInitPage = 1;
	function InitPage()
	{
		//uCRS 배너
		if(gfnGetCookie("hide_ucrs") == ""){
			
			var strURL = "/newedp/edp_lecturer/e4u_v2/banner_ucrs.asp";
			//GL_ToggleLayerPopup(true, strURL, 740, 750);
		}
		
		ShowBackButton();
		
		var showMsg = "";
		
		if("<%=send_app_install_url%>" == "Y"){
			showMsg = "앱 설치후 앱 로그인 되어야 [어휘관리조교] 정상 사용 가능합니다.\n\n";
			showMsg += "전화번호 [<%=au_phone%>]로 [어휘관리조교 앱] 문자 보내졌습니다.\n";
			showMsg += "다른 스마트폰설치하려면 받은문자전달->받아서 그대로 설치로그인.\n\n";
			showMsg += "스마트폰 설치-> 대소문자 구별된 비밀번호 로그인까지 해야합니다.\n";
			showMsg += "[안드로이드]는 playstore(엡)에 [선생님용 어휘관리조교]검색 설치\n\n";
			showMsg += "재전송 방법: [어휘] ->[학생]의 [성적표]밑 [선생님휴대폰App받기]\n\n";
			showMsg += "담당자문의 : [010-8541-4999] \n";
			alert(showMsg);
		}
		
		if(<%=expired_student_count%> > 0 ){
			showMsg = "신규등록 학생이 있습니다. [확인]눌러 설정해주면 시작됩니다. [취소]누르면, 등록생의 시작은 보류됩니다.";
			if(confirm(showMsg)){
				//임시 학생옵션 페이지로 이동
				nInitPage = 0;
				InitSideMenu(nInitPage);
				onClickTitle(nInitPage);
				document.getElementById("contents_frame0").src = iframeURL0 + "?f_hide_menu=Y";
				return;
			}
		}
		
		//eneo 초기 학생페이지
		if("<%=f_init_page%>" == "5"){
			InitShowStudentPage();
			return;
		}
		
		//어휘집이 초기에 나오도록
		InitSideMenu(nInitPage);
		onClickTitle(nInitPage);
		
		if("<%=betaTestAgreement%>" != "Y"){
			//GL_ToggleLayerPopup(true, "beta_agreement_form.asp", 600, 400);
			var wX = 810;
			var wY = 600;
  		var strURL = "/newedp/edp_lecturer/e4u_v2/author_agreement.asp";
			var winOpt = "left=0, top=0, width="+ wX + ", height="+ wY + ", scrollbars=no, status=no," ;
          winOpt += "scrollbars=yes,  resizable=no, direction=yes, location=no, menubar=no, toolbar=no, titlebar=yes, status=yes";
  		var agreementWin = window.open(strURL, "agreementWin", winOpt);
  		agreementWin.focus();
		}
		
		var bShowScheduleRequest = false;
		if(<%=schedule_request_count%> > 0 ){
			showMsg = "학습량 변경 신청이 접수되었습니다.\n\n[확인] 누르면 검토후 승인내릴 수 있습니다. [취소]누르면, 학습량 변경은 보류됩니다.";
			if(confirm(showMsg)){
				var strURL = "/newedp/edp_lecturer/e4u_v2/schedule_request_form.asp";
				GL_ToggleLayerPopup(true, strURL, 700, 600);
				bShowScheduleRequest = true;
			}
		}
		
		if(bShowScheduleRequest == false){
			if(("<%=bill_status%>" == "1" || "<%=bill_status%>" == "2") && gfnGetCookie("montyly_bill_alert") == ""){
				var strURL = "/newedp/edp_lecturer/e4u_v2/pop_monthly_bill_start.asp";
				GL_ToggleLayerPopup(true, strURL, 700, 600);
			}
		}
		
		//좌측 메뉴 누르고 들어오는 경우의 처리					        
		if("<%=f_init_page%>" == "2"){//인기순
			fnChangeURL('contents_frame2', 'bucket_list_main.asp?f_sort_opt=4')
		}else if("<%=f_init_page%>" == "3"){//학년별
			fnChangeURL('contents_frame2', 'wordbook_main.asp')
		}else if("<%=f_init_page%>" == "4"){//내어휘집
			fnChangeURL('contents_frame2', 'pane_iframe_contents2.asp')
		}
	}

	function InitShowStudentPage()
	{
		nInitPage = 0;
		InitSideMenu(nInitPage);
		onClickTitle(nInitPage);
		document.getElementById("contents_frame0").src = iframeURL0 + "?f_hide_menu=Y";
	}
	
	function ShowBackButton()
	{
		var UserAgent = navigator.userAgent;
		if (UserAgent.match(/iPhone|iPod|Android/i) != null)
		{
			var oBackBtnRight = document.getElementById("oBackBtnRight");
			oBackBtnRight.style.display = "block";
		}
	}
	
	function OnClickBack()
	{
		var f = document.cForm;
		var UserAgent = navigator.userAgent;
		if (UserAgent.match(/iPhone|iPod|Android/i) != null)
		{
			document.location.href = "http://m.elp.ne.kr/a_main.asp";
		}else{
			document.location.href = "http://ucrs.elp.ne.kr";
		}
	}
	
	/* 좌측 메뉴*/
	function InitSideMenu(num)
	{
		if(myMenu) myMenu = null;
		
		var obj0 = obj1 = obj2 = null;
		obj0 = document.getElementById("my_menu_0");
		obj1 = document.getElementById("my_menu_1");
		obj2 = document.getElementById("my_menu_2");
		if(num == 0){
			obj0.style.display = "block";
			obj1.style.display = "none";
			obj2.style.display = "none";
		}else if(num == 1){
			obj0.style.display = "none";
			obj1.style.display = "block";
			obj2.style.display = "none";
		}else if(num == 2){
			obj0.style.display = "none";
			obj1.style.display = "none";
			obj2.style.display = "block";
		}else{
			obj0.style.display = "none";
			obj1.style.display = "none";
			obj2.style.display = "none";
			return false;
		}
		
		myMenu = new SDMenu("my_menu_" + num);
		myMenu.init();
		
		//contact image position
		var c_left = 0;
		var p = $("#container").offset();
		if(num == 0){
			c_left = p.left + 5;
		}else if(num == 1){
			c_left = p.left + 95;
		}else{
			c_left = p.left + 180;
		}
		document.getElementById("oBtnImgContact").style.left = c_left + "px";		
	}
	
  $(document).ready(function() {
			
      var itemWidth = $("#container li").width();
      // hide 50% of each window
      //var itemPosition = itemWidth * 50 / 100;
      var itemPosition = itemWidth * 10 / 100;
      // slide each window 60% if its width    
      var itemMove = itemWidth * 60 / 100;        

      // move windows below eachother
      $("#container li").each(function(i) {
          $(this).attr("id", i).css("z-index", 100 - i).css("left", itemPosition * i);
      });

  });

	function onClickTitle(opt)
	{
		var itemWidth = $("#container li").width();
	  // hide 50% of each window
	  //var itemPosition = itemWidth * 50 / 100;
	  var itemPosition = itemWidth * 10 / 100;
	  // slide each window 60% if its width    
	  var itemMove = itemWidth * 60 / 100;
	  
		var _clickPage = $("#container li")[opt]; //document.getElementById();
	  var currentID = parseInt($(".current").attr("id"));
	  var clickedID = parseInt($(_clickPage).attr("id"));
		
		if (currentID != clickedID) {
	  	ChangePane(opt);
			
			ArrangeMenubar(opt);
			
			ChangePaneDefaultPage(opt);
		}
	}
	
	function onChangePaneURL(opt, strURL)
	{
		var itemWidth = $("#container li").width();
	  // hide 50% of each window
	  //var itemPosition = itemWidth * 50 / 100;
	  var itemPosition = itemWidth * 10 / 100;
	  // slide each window 60% if its width    
	  var itemMove = itemWidth * 60 / 100;
	  
		var _clickPage = $("#container li")[opt]; //document.getElementById();
	  var currentID = parseInt($(".current").attr("id"));
	  var clickedID = parseInt($(_clickPage).attr("id"));
		
		if (currentID != clickedID) {
	  	ChangePane(opt);
			
			ArrangeMenubar(opt);
			
			ChangePanePage(opt, strURL);
		}
	}
	
	function ChangePaneDefaultPage(cur)
	{
		//pws
		var oIframe = document.getElementById("contents_frame" + cur);
		var url = oIframe.src;
		if(cur == 0){
			//if(url.indexOf(iframeURL0) == -1) oIframe.src = iframeBaseURL + iframeURL0;
			oIframe.src = iframeBaseURL + iframeURL0;
		}else if(cur == 1){
			//if(url.indexOf(iframeURL1) == -1) oIframe.src = iframeBaseURL + iframeURL1;
			oIframe.src = iframeBaseURL + iframeURL1;
		}else if(cur == 2){
			if(url.indexOf(iframeURL2) == -1) oIframe.src = iframeBaseURL + iframeURL2;
		}
	}
	
	function ChangePanePage(cur, strURL)
	{
		var oIframe = document.getElementById("contents_frame" + cur);
		oIframe.src = strURL;
	}
	
	function ChangePane(opt)
	{
		var itemWidth = $("#container li").width();
	  // hide 50% of each window
	  //var itemPosition = itemWidth * 50 / 100;
	  var itemPosition = itemWidth * 10 / 100;
	  // slide each window 60% if its width    
	  var itemMove = itemWidth * 60 / 100;
	  
		var _clickPage = $("#container li")[opt]; //document.getElementById();
	  var currentID = parseInt($(".current").attr("id"));
	  var clickedID = parseInt($(_clickPage).attr("id"));
		
		if (currentID != clickedID) {
	  	//e.preventDefault();
	    var currentZ = 99;
	    var current = $(_clickPage);
	    setTimeout(function() { $(".current").removeClass("current"); current.css("z-index", currentZ).addClass("current"); }, 500);
	
	    if (clickedID > currentID) {
	      var i = 1;
	      var total = clickedID - currentID + 1;
	      for (j = clickedID - 1; j >= 0; j = j - 1) {
	          $("#" + j).animate({ "left": "-=" + itemMove * (i) + "px" }, 500);
	          $("#" + j).animate({ "left": "+=" + itemMove * (i) + "px" }, 300);
	          i = i + 1;
	      }
	      var i = 1;
	      setTimeout(function() {
	          for (j = clickedID - 1; j >= 0; j = j - 1) {
	              $("#" + j).css("z-index", total - i);
	              i = i + 1;
	          }
	      }, 500);
	    }
	    else {
	      var i = 1;
	      var total = $("#container li").length;
	      for (j = clickedID + 1; j <= total; j = j + 1) {
	          $("#" + j).animate({ "left": "+=" + itemMove * i + "px" }, 500);
	          $("#" + j).animate({ "left": "-=" + itemMove * i + "px" }, 300);
	          $("#" + j).css("z-index", currentZ - i);
	          i = i + 1;
	      }
			}
		}
		
		//back btn 처리
		var p = $("#container").offset();
		var w = $("#container").width();
		var posX = p.left + w - 35;

		var oBackBtnRight = document.getElementById("oBackBtnRight");
		oBackBtnRight.style.left = posX + "px";
		oBackBtnRight.style.top = "3px";
		
		var oBackBtnLeft = document.getElementById("oBackBtnLeft");
		if(clickedID == 0){
			oBackBtnLeft.style.display = "block";
			oBackBtnLeft.style.left = (p.left + 5) + "px";
			oBackBtnLeft.style.top = "3px";
		}else{
			oBackBtnLeft.style.display = "none";
		}
	}
	
	
	function ArrangeMenubar(cur)
	{
		InitSideMenu(cur);
		
		
		var obj0 = obj1 = obj2 = null;
		var img0 = img1 = img2 = null;
		var arrow0 = arrow1 = arrow2 = arrow_on = arrow_off = null;
		var nLeft = 0;
		var nTop = "270px";
		
		obj0 = document.getElementById("sidebar_0");
		obj1 = document.getElementById("sidebar_1");
		obj2 = document.getElementById("sidebar_2");
		
		img0 = document.getElementById("oBtnImg_0");
		img1 = document.getElementById("oBtnImg_1");
		img2 = document.getElementById("oBtnImg_2");
		
		arrow0 = document.getElementById("oArrowRestudy");
		arrow1 = document.getElementById("oArrowClass");
		arrow2 = document.getElementById("oArrowWordbook");
		arrow_on = document.getElementById("oArrowOnline");
		arrow_off = document.getElementById("oArrowOffline");
		if(cur == 0){
			obj0.style.styleFloat = "left";
			obj1.style.styleFloat = "right"; // 다른 브라우져 cssFloat
			obj2.style.styleFloat = "right";
			
			img0.align = "center";
			img1.align = "right";
			img2.align = "right";
			
			arrow1.style.display = "none";
			arrow2.style.display = "none";
			arrow_on.style.display = "none";
			arrow_off.style.display = "none";
			
			nLeft = getRealOffsetLeft(obj1)+30;
			arrow0.style.display = "block";
			arrow0.style.left = nLeft + "px";
			arrow0.style.top = nTop;
		}else if(cur == 1){
			obj0.style.styleFloat = "left";
			obj1.style.styleFloat = "left";
			obj2.style.styleFloat = "right";
			
			img0.align = "left";
			img1.align = "center";
			img2.align = "right";
			
			arrow0.style.display = "none";
			arrow_on.style.display = "none";
			arrow_off.style.display = "none";
			
			nLeft = getRealOffsetLeft(obj1) - 60;
			arrow1.style.display = "block";
			arrow1.style.left = nLeft + "px";
			arrow1.style.top = nTop;
			
			nLeft = getRealOffsetLeft(obj2) + 35;
			arrow2.style.display = "block";
			arrow2.style.left = nLeft+"px";
			arrow2.style.top = nTop;
		}else{
			obj0.style.styleFloat = "left";
			obj1.style.styleFloat = "left";
			obj2.style.styleFloat = "left";
			
			img0.align = "left";
			img1.align = "left";
			img2.align = "center";
			
			arrow0.style.display = "none";
			arrow1.style.display = "none";
			arrow2.style.display = "none";
			
			nLeft = getRealOffsetLeft(obj2) - 60;
			arrow_on.style.display = "block";
			arrow_on.style.left = nLeft+"px";
			arrow_on.style.top = nTop;
			
			//arrow_off.style.display = "block";
			arrow_off.style.left = nLeft+"px";
			arrow_off.style.top = parseInt(arrow_on.style.top)+110 +"px";
		}
		
		ChangeBackgroundImage(cur);
	}
	
	function OnClickArrow(opt)
	{
		switch(opt){
			case 0:
				if(gSelectedStudentIndexList == ""){
					alert("학생을 선택하세요.");
					return;
				}
				onClickTitle(1);//학습페이지 롤링
				break;
			case 1:
				onClickTitle(0);//학생페이지 롤링
				break;
			case 2:
				onClickTitle(2);//어휘집페이지 롤링
				break;
			case 3: //온라인 화살표 선택
				gTargetFrom = 2;
				if(gSourceType == 1){ //어휘집 선택 중
					if(gSelectedWordbookIndexList == ""){
						alert("CRS 책을 선택하세요.");
						return;
					}
					iframeURL1 = "/crs/crs_class_list.asp.asp";
				}else if(gSourceType == 2){ //어휘책 선택 중
					if(gSelectedVocabookIndexList == ""){
						alert("어휘집 책을 선택하세요.");
						return;
					}
					iframeURL1 = "/crs/crs_class_list.asp.asp";
				}else if(gSourceType == 3){ //CRS 책 선택 중
					if(gSelectedCrsBookIndexList == ""){
						alert("CRS 책을 선택하세요.");
						return;
					}
					iframeURL1 = "crs/crs_class_list.asp";
				}
				onClickTitle(1);//학습페이지 롤링
				break;
			case 4: //오프라인 화살표 선택
				if(gSelectedWordbookIndexList == ""){
					alert("어휘집을 선택하세요.");
					return;
				}
				PrintSelection();
				break;
			default:
				break;				
		}
	}
	
	function getRealOffsetLeft(o) {
	  return o ? o.offsetLeft + getRealOffsetLeft(o.offsetParent) : 0; 
	}
	
	function SetSelectedWordbookIndexList(idx_list, subject_list)
	{
		gSelectedWordbookIndexList = idx_list;
		gSelectedWordbookSubjectList = subject_list;
		gTargetFrom = 2;
		gSourceType = 1;
	}
	
	function SetSelectedStudentIndexList(idx_list)
	{
		gSelectedStudentIndexList = idx_list;
		gTargetFrom = 0;
	}
	
	function SetSelectedClassIndexList(idx_list)
	{
		gSelectedClassIndexList = idx_list;
	}
	
	function SetSelectedCrsClassIndexList(idx_list)
	{
		gSelectedCrsClassIndexList = idx_list;
	}
	
	function SetSelectedCrsBookIndexList(idx_list)
	{
		gSelectedCrsBookIndexList = idx_list;
		gSourceType = 3;
	}
	
	function SetSelectedVocabookIndexList(idx_list, subject_list)
	{
		gSelectedVocabookIndexList = idx_list;
		gSelectedVocabookSubjectList = subject_list;
		gTargetFrom = 2;
		gSourceType = 2;
	}
	
	function PrintSelection()
	{
		gTargetFrom = 3;//온라인 배정 못하도록
		onClickTitle(1); //학습화면 전환
		return;
		
		ShowPrintLayer();
		var bucket_list = gSelectedWordbookIndexList;
		//var strURL = "/newedp/edp_lecturer/print/print_wordbook_main.asp?f_bucket_index_list=" + bucket_list;
		
		var print_opt = 1;
		var strURL = "";
		if(print_opt == 1){
			strURL = "/newedp/edp_lecturer/print/print_main_v1.asp?f_word_bucket_list=" + bucket_list;
		}else{
			strURL = "/newedp/edp_lecturer/print/print_main_v2.asp?f_word_bucket_list=" + bucket_list;
		}
		
		GL_ToggleLayerPopup(true, strURL, 700, 700);
	}
	
	function fnChangeURL(if_obj, strURL)
	{
		document.getElementById(if_obj).src = strURL;
	}
	
	function ShowPrintLayer()
	{
		var nLeft = getRealOffsetLeft(document.getElementById("sidebar_1"))+120;
		nTop = 10;
		var obj = document.getElementById("oPopupLayer");
		obj.style.left = nLeft;
		obj.style.top = nTop;
		obj.style.display = "block";
		obj.style.width = 700;
		obj.style.height = 680;
		
		var oContents = document.getElementById("oPopupLayer_contents");
		oContents.style.width = 700;
		oContents.style.height = 655;
		
		var strURL = "/newedp/edp_lecturer/print/print_wordbook_main.asp?f_bucket_index_list=" + gSelectedWordbookIndexList;
		var ifObj = document.getElementById("popup_frame");
		ifObj.src = strURL;
	}
	
	function HideMakeWordbookLayer()
	{
		GL_ToggleLayerPopup(false, "", 0, 0);
		//document.getElementById('oPopupLayer').style.display='none';
	}
	
	function MakeWordbookDone()
	{
		alert("어휘집이 등록되었습니다.");
		HideMakeWordbookLayer();
		contents_frame2.location.reload();
	}
	
	function AddWordbook(nType)
	{
		var strURL = "/pc/wordbook/pop_make_bucket_step1.asp?f_open_node=0&f_parent_grade=1&f_type="+nType;
		GL_ToggleLayerPopup(true, strURL, 800, 625);
	
		/*
		var nLeft = getRealOffsetLeft(document.getElementById("sidebar_1"))+100;
		nTop = 10;
		var obj = document.getElementById("oPopupLayer");
		obj.style.left = nLeft;
		obj.style.top = nTop;
		obj.style.display = "block";
		obj.style.width = 800;
		obj.style.height = 625;
		
		var oContents = document.getElementById("oPopupLayer_contents");
		oContents.style.width = 800;
		oContents.style.height = 600;
		
		var strURL = "/pc/wordbook/pop_make_bucket_step1.asp?f_open_node=0&f_parent_grade=1&f_type="+nType;
		var ifObj = document.getElementById("popup_frame");
		ifObj.src = strURL;
		*/
	}
	
	/********************************************
	학생관리 메뉴
	********************************************/
	function ViewStudentList()
	{
		fnChangeURL('contents_frame0', 'pane_iframe_contents0_crs.asp');
	}
	
	function AddStudent()
	{
		var msg = "학생등록 : 등록할 학생 곁에서 시작하세요.(대리시험 불가하므로) \n\n";
		msg += "등록절차는 다음과 같은 순서로 진행됩니다.\n";
 		msg += "               1. 아이디/비번 개인정보등록.\n";
 		msg += "               2. 개인스케줄 매일학습량 작성.\n";
 		msg += "               3. 어휘력등급 측정시험\n";
 		msg += "        - 어휘력등급 : 최저1단계(유초등)- 최고100단계(영어전문가)\n\n";
 		msg += "        - 선생님이 별도 학습지정이 없으면 365일 자동출제 시험결과보고됩니다.\n\n";
		msg += "상단[어휘]클릭->[학생]->[학생관리]밑 [학생프로그램주기]에서 여러\n";
		msg += "학생들에게 동시대량 등록유도 문자발송 가능(단, 문자충전필요함)\n";
		msg += "이메일 등록유도 발송 : [학생프로그램주기]밑 메일발송\n\n";
		msg += "선생님엡 [학생등록유도 문자버튼]이용:학생스스로 등록하게만듭니다\n\n";
		msg += "담당자 문의 : 010-8541-4999 ";
		alert(msg);
		
		//var strURL = "/eschool/reg_student_ipin.asp?f_au_index=<%=author_index%>&f_return_type=2";
		var strURL = "/eschool/reg_student_step1.asp?f_au_index=<%=author_index%>&f_return_type=2";
		GL_ToggleLayerPopup(true, strURL, 800, 600);
	}
	
	function ForgetMain()
	{
		fnChangeURL('contents_frame0', '/newedp/edp_lecturer/forget_cycle/student_list.asp?f_return_url=e4u');
	}
	
	function ParentPayForm()
	{
		fnChangeURL('contents_frame0', '/newedp/edp_lecturer/account/student_unit_price_form2.asp?f_return_url=e4u');
	}
	
	function AccountMain()
	{
		var strURL = "/newedp/edp_lecturer/account/account_main.asp";
		GL_ToggleLayerPopup(true, strURL, 800, 600);
	}
	
	function ViewV1()
	{
		document.location.href = "/newedp/edp_lecturer/e4u/bucket_list_main.asp";
	}
	
	function RunClassMenu(opt)
	{
		var strURL = "";
		if(opt == 1){
			strURL = "class_form.asp";
		}else if(opt == 2){
			if(gSelectedClassIndexList == ""){
				alert("삭제할 학급을 하나만 선택하십시오.");
				return;
			}
			if(gSelectedClassIndexList.indexOf(",") != -1){
				alert("삭제할 학급을 하나만 선택하십시오.");
				return;
			}
			
			if(confirm("선택하신 학급을 삭제하시겠습니까?")){
				strURL = "class_manager.asp?f_action=del&f_class_index=" + gSelectedClassIndexList;
				document.contents_frame1.location.href = strURL;
				return;
			}else{
				return;
			}
		}else if(opt == 3){
			if(gSelectedClassIndexList == ""){
				alert("수정할 학급을 하나만 선택하십시오.");
				return;
			}
			strURL = "class_form.asp?f_class_index=" + gSelectedClassIndexList;
		}
		
		GL_ToggleLayerPopup(true, strURL, 600, 500);
	}
	
	function RunCrsClassMenu(opt)
	{
		if(!CheckCrsAuthor()) return;
		
		var curURL = document.contents_frame1.location.href;
		var strCrsBaseURL = "/newedp/edp_lecturer/e4u_v2/crs/";
		var strURL = "";
		
		if(curURL.indexOf("crs_class_list.asp") == -1){
			document.contents_frame1.location.href = strCrsBaseURL + "crs_class_list.asp";
		}
		
		if(opt == 0){
			return;
		}else	if(opt == 1){
			strURL = strCrsBaseURL + "crs_class_form.asp";
		}else if(opt == 2){
			if(gSelectedCrsClassIndexList == ""){
				alert("삭제할 학급을 하나만 선택하십시오.");
				return;
			}
			if(gSelectedCrsClassIndexList.indexOf(",") != -1){
				alert("삭제할 학급을 하나만 선택하십시오.");
				return;
			}
			
			if(!confirm("선택하신 학급을 삭제하시겠습니까?")){
				return;
			}
			
			strURL = strCrsBaseURL + "crs_class_manager.asp?f_action=del&f_class_index=" + gSelectedCrsClassIndexList;
		}else if(opt == 3){
			if(gSelectedCrsClassIndexList == ""){
				alert("수정할 학급을 하나만 선택하십시오.");
				return;
			}
			
			if(gSelectedCrsClassIndexList.indexOf(",") != -1){
				alert("수정할 학급을 하나만 선택하십시오.");
				return;
			}
			strURL = strCrsBaseURL + "crs_class_form.asp?f_class_index=" + gSelectedCrsClassIndexList;
		}
		
		GL_ToggleLayerPopup(true, strURL, 600, 500);
	}
	
	function RunRemoteConf(opt)
	{
		var strURL = "/newedp/edp_lecturer/e4u/conf_main.asp?f_auto_launch=" + opt;
		GL_ToggleLayerPopup(true, strURL, 670, 600);
	}
	
	function AddMyWordbook()
	{
		if(gSelectedWordbookIndexList == ""){
			alert("내 어휘집에 추가할 어휘집을 선택하세요.");
			return;
		}
		
		var strURL = "copy_to_my_wordbook_v2.asp?f_bucket_index=" + gSelectedWordbookIndexList;
		GL_ToggleLayerPopup(true, strURL, 300, 200);
	}
	
	function AddVocaBook()
	{
		if(gSelectedWordbookIndexList == ""){
			alert("어휘집을 선택하세요.");
			return;
		}
		
		var strURL = "book_pop_list.asp?f_parent_index=" + gSelectedWordbookIndexList;
		GL_ToggleLayerPopup(true, strURL, 410, 570);
	}
	
	function VocaBookList()
	{
		fnChangeURL("contents_frame2", "book_list.asp");
	}
	
	function CrsBookList()
	{
		if(!CheckCrsAuthor()) return;
		
		fnChangeURL("contents_frame2", "/newedp/edp_lecturer/e4u_v2/crs/crs_book_list.asp");
	}
	
	function CheckCrsAuthor()
	{
		var bResult = false;
		<% if IS_CRS_ADMIN = true then %>
			bResult = true;
		<% end if %>
		
		if(!bResult){
			alert("사용권한이 없습니다. 관리자에게 문의 하세요.");
		}
		
		return bResult;
	}
	
	//어휘책에서 어휘집 추가시
	//팝업레이어에서 값을 전달하는 기능
	function AddBucketDone(bucket_list)
	{
		contents_frame2.AddBucketDone(bucket_list);
	}
	
	function RecordWholeStudent()
	{
		var strURL = "/newedp/edp_lecturer/e4u_v2/crs/crs_exam_result.asp";
		GL_ToggleLayerPopup(true, strURL, 800, 600);
	}
	
	function RecordEachClass()
	{
		onClickTitle(1);
		onClickTitle(1);
		alert("학급별로 게시된 성적표를 눌러 성적확인하세요");
	}

	function PopSmsShop()
	{
		var strURL = "/newedp/edp_lecturer/account/pop_shop_sms.asp";
		var goodsWin = window.open(strURL, "goodsWin", "width=500,height=650,scrollbars=yes,menubar=no,toolbar=no,status=no");
		goodsWin.focus();
	}

	function SendSMS(sms_contents)
	{
		var sms_url = "/newedp/edp_lecturer/account/pop_sms_form.asp?f_contents=" + sms_contents;
		var sms_win = window.open(sms_url, 'smsWin', 'width=450,height=400,scrollbars=yes,menubar=no,toolbar=no,status=no');
	}

	function GiveProgram()
	{
		var strURL = "student_study_info.asp?f_st_index=0";
		GL_ToggleLayerPopup(true, strURL, 800, 600);
	}
	
	function RunRemoteHelp()
	{
		var strURL = "/newedp/study/conf_help.asp";
		var helpWin = window.open(strURL, "helpWin", "width=600px,height=400px,scrollbars=yes,statusbars=no,toolbars=no");
		helpWin.focus();
	}
	
	function ChangeAuthorInfo()
	{
		var strURL = "/newedp/edp_lecturer/lecturer_mod_form.asp";
		var infoWin = window.open(strURL, "infoWin", "width=640,height=550,scrollbars=yes,menubar=no,toolbar=no,status=no");
		infoWin.focus();
	}
	
	function ResetDailyExam()
	{
		if(gSelectedStudentIndexList == ""){
			alert("학생을 선택하세요.");
			return;
		}
		
		var strURL = "/newedp/edp_lecturer/e4u_v2/student_daily_info_action.asp?f_st_index_list=" + gSelectedStudentIndexList;
		fnChangeURL("contents_frame0", strURL);
	}
	
	function SendAppUrlToStudent()
	{
		if(gSelectedStudentIndexList == ""){
			alert("앱 주소 보낼 학생을 선택하세요.\n\n학생의 이름을 클릭, [학생휴대폰App주기] 선택하시면 즉시 학생에게 휴대폰App이 전달됩니다");
			return;
		}
		
		var strURL = "/newedp/edp_lecturer/e4u_v2/send_student_app_url.asp?f_st_index=" + gSelectedStudentIndexList;
		fnChangeURL("contents_frame0", strURL);
	}
	
	function SendAppURL()
	{
		var strURL = "/newedp/edp_lecturer/e4u_v2/send_app_url.asp";
		fnChangeURL("contents_frame0", strURL);
	}
	
	function ShowUseMap()
	{
		var strURL = "use_map.asp";
		var useMapWin = window.open(strURL, "useMapWin", "width=850,height=750,scrollbars=yes,menubar=no,toolbar=no,status=no");
		useMapWin.focus();
		
		//GL_ToggleLayerPopup(true, strURL, 840, 600);
	}
	
	function ShowUserRule()
	{
		var strURL = "";
		if("<%=isFreeUser%>" == "Y"){
			strURL = "word_master_agreement.asp";
		}else{
			strURL = "word_master_agreement_v2.asp";
		}
		var UserRuleWin = window.open(strURL, "UserRuleWin", "width=850,height=750,scrollbars=yes,menubar=no,toolbar=no,status=no");
		UserRuleWin.focus();
		
		//GL_ToggleLayerPopup(true, strURL, 840, 600);
	}
	
	function ClearSelectedWordbook()
	{
		gSelectedWordbookIndexList = "";
	}
	
	function ShareMyContents()
	{
		var msg = "1. [어휘집] 좌측 메뉴 > 내 어휘집(창고) 눌러 들어갑니다.\n\n"; 
		msg += "2. 공유해 줄 폴더나 어휘집을 선택합니다.\n\n";
		msg += "3. 자료선택후 상단 [공유] 검정색 버튼 누릅니다.\n\n";
		msg += "4. 공유받을 사람을 검색한 후 선택을 누르면 내 자료가 공유됩니다."; 
		alert(msg);
	}
	
	function ChangeBackgroundImage(cur_pane)
	{
		var obj0 = document.getElementById("sidebar_0");
		var obj1 = document.getElementById("sidebar_1");
		var obj2 = document.getElementById("sidebar_2");
		
		var li0 = document.getElementById("0");
		var li1 = document.getElementById("1");
		var li2 = document.getElementById("2");
		
		var imgURL1 = "url(images/ucrs_left_bar.png)";
		var imgURL2 = "url(images/ucrs_right_bar.png)";
		
		if(cur_pane == 1){
			obj1.style.backgroundImage=imgURL1;
			obj0.style.backgroundImage=imgURL1;
			obj2.style.backgroundImage=imgURL2;	
			
			li0.style.top = "10px";
			li1.style.top = "0px";
			li2.style.top = "10px";
		}else if(cur_pane == 2){
			obj2.style.backgroundImage=imgURL1;
			obj0.style.backgroundImage=imgURL1;
			obj1.style.backgroundImage=imgURL1;
			
			li0.style.top = "20px";
			li1.style.top = "10px";
			li2.style.top = "0px";
		}else{
			obj0.style.backgroundImage=imgURL1;
			obj1.style.backgroundImage=imgURL2;
			obj2.style.backgroundImage=imgURL2;
			
			li0.style.top = "0px";
			li1.style.top = "10px";
			li2.style.top = "20px";
		}
	}
	
	function RunGroupAuthorList()
	{
		var strURL = "/newedp/edp_lecturer/e4u_v2/crs/group_author_list.asp";
		
		document.contents_frame0.location.href = strURL;
	}
	
	function Global21AddStudent()
	{
		var strURL = "/newedp/edp_lecturer/e4u_v2/crs/global21/join_form.asp";
		GL_ToggleLayerPopup(true, strURL, 600, 500);
	}
	
	function Global21CompanyList()
	{
		fnChangeURL('contents_frame0', '/newedp/edp_lecturer/e4u_v2/crs/global21/company_list.asp')
	}
//-->
</script>

<!--#include file="layer_head.asp"-->

<body margin=0px padding=0px onLoad="javascript:InitPage()">
	<div id="oBtnImgContact" style="width:150px;height:130p;cursor:hand;position:absolute;left:500px;bottom:80px;z-index:1100;">
		<img src="images/banner_ask.png" border=0>	
	</div>
	
	<div id="oPopupLayer" style="width:700px;height:680px;position:absolute;left:100px;top:100px;background-color:#DBDBDB;border:1px solid black;display:none;z-index:1200;">
		<div id="oPopupLayer_title" style="height:25px;background-color:#7A97DF;text-align:right;">
			<img src="/images/close_btn.gif" border=0 hspace=10 vspace=6 style="cursor:hand;" onclick="javascript:HideMakeWordbookLayer()">
		</div>
		<div id="oPopupLayer_contents" style="width:700px;height:655px;text-align:center;">
			<iframe style="width:100%; height:100%; left-margin:0; top-margin:0;" frameborder=0 scrolling="yes" id="popup_frame" name="popup_frame" src="">
			</iframe>
		</div>
	</div>
	<div id="oArrowRestudy" style="position:absolute;left:100px;top:100px;filter:alpha(opacity=80);display:none;z-index:1100;">
		<a href="javascript:OnClickArrow(0)"><img src="images/ucrs_arrow_student.png" border=0></a>
	</div>
	<div id="oArrowClass" style="position:absolute;left:100px;top:100px;filter:alpha(opacity=80);display:none;z-index:1100;">
		<a href="javascript:OnClickArrow(1)"><img src="images/ucrs_arrow_student.png" border=0></a>
	</div>
	<div id="oArrowWordbook" style="position:absolute;left:100px;top:100px;filter:alpha(opacity=80);display:none;z-index:1100;">
		<a href="javascript:OnClickArrow(2)"><img src="images/ucrs_arrow_book.png" border=0></a>
	</div>
	<div id="oArrowOnline" style="position:absolute;left:220px;top:350px;filter:alpha(opacity=80);display:none;z-index:1100;">
		<a href="javascript:OnClickArrow(3)"><img src="images/ucrs_arrow_book.png" border=0></a>
	</div>
	<div id="oArrowOffline" style="position:absolute;left:220px;top:500px;filter:alpha(opacity=80);display:none;z-index:1100;">
		<a href="javascript:OnClickArrow(4)"><img src="images/arrow_offline.gif" border=0></a>
	</div>
	<div id="oBackBtnLeft" style="position:absolute;left:100px;top:100px;filter:alpha(opacity=80);display:none;z-index:1100;">
		<a href="javascript:OnClickBack()" title="돌아가기"><img src="/images/back_ico.gif" border=0></a>
	</div>
	<div id="oBackBtnRight" style="position:absolute;left:100px;top:100px;filter:alpha(opacity=80);display:none;z-index:1100;">
		<a href="javascript:OnClickBack()" title="돌아가기"><img src="/images/back_ico.gif" border=0></a>
	</div>
    <ul id="container">
        <li class="current">
							<div id="wrap">
								<div id="sidebar_0" class="sidebar" style="float:left;background-color:#585240;cursor:hand;" onmouseover="javascript:this.style.backgroundColor='#F2D48E'" onmouseout="javascript:this.style.backgroundColor='#585240'" onClick="javascript:onClickTitle(0)">
									<img id="oBtnImg_0" src="images/ucrs_student.png" style="cursor:hand" align=center>
									<br><br>
									<div style="float: left;" id="my_menu_0" class="sdmenu">
							      <div>
							        <span>학생관리</span>
							     <% if f_init_page <> "5" then %>   
							        <a href="javascript:GiveProgram()">신규학생등록-로봇발송</a>
							        <a href="javascript:AddStudent()">신규학생등록-수동작성</a>
							     <% end if %>    
							        <a href="javascript:SendAppUrlToStudent()">학생휴대폰App주기</a>
							        <a href="javascript:ResetDailyExam()">등급시험 재시험</a>
							        <!--//	<a href="javascript:ViewStudentList()">전체학생목록</a>	//-->
							        <!--//	<a href="javascript:ForgetMain()">망각주기<br>섞어넣기설정</a>	//-->
							        <!--//	<a href="#">학생직접 어휘추가제어</a>	//-->
							      </div>
							      <div class="collapsed">
							        <span>성적표</span>
							        <a href="javascript:SendAppURL()">선생님휴대폰App받기</a>
							        <a href="javascript:RecordWholeStudent()">전체학생 성적표</a>
							        <a href="javascript:RecordEachClass()">학급별 성적표</a>
							        <a href="javascript:alert('학생의 이름을 누르면 개인별 성적표를 볼 수 있습니다.')">개인별 성적표</a>
							        
							        <% if IS_CRS_ADMIN = true then %>
									        <a href="javascript:fnChangeURL('contents_frame0', '/newedp/edp_lecturer/e4u_v2/crs/crs_result_list.asp');">CRS 성적표</a>
									    <% end if %> 
							      </div>
							      <div class="collapsed">
							        <span>경영(회계)관리</span>
							     <% if f_init_page <> "5" then %>   
							        <a href="javascript:AccountMain()">회계관리</a>
							     <% end if %>   
							        <a href="javascript:PopSmsShop()">문자구매</a>
							        <a href="javascript:SendSMS('그룹별로 문자를 수시로 발송할 수 있습니다. 발송멘트를 작성하세요.')">문자발송</a>
							     <% if f_init_page <> "5" then %>   
							        <a href="javascript:ParentPayForm()">학부모결재관리</a>
							     <% end if %>   
							        <a href="javascript:ChangeAuthorInfo()">저작자 정보변경</a>
							        <a href="javascript:RunRemoteHelp()">긴급!원격지원요청</a>
									<% if is_crs_group_admin then %>
										<a href="javascript:RunGroupAuthorList()">그룹 저작자 목록</a>
									<% end if %>   
							      </div>
							      
							     <% if IS_GLOBAL21_ADMIN = true then %>
							      <div class="collapsed">
							        <span>기업관리</span>
							        <a href="javascript:Global21AddStudent()">학생간편등록</a>
							        <a href="javascript:Global21CompanyList()">회원사 관리</a>
							      </div>
							     <% end if %>   
							    </div>
								</div>
								<div id="main">
									<iframe style="width:100%; height:100%; left-margin:0; top-margin:0;" frameborder=0 scrolling="no" id="contents_frame0" name="contents_frame0" src="">
									</iframe>
								</div>
							<div>
        </li>
        
        <li>
        	<div id="wrap">
						<div id="sidebar_1" class="sidebar" style="float:right;background-color:#827D70;cursor:hand;" onmouseover="javascript:this.style.backgroundColor='#F2D48E'" onmouseout="javascript:this.style.backgroundColor='#827D70'" onClick="javascript:onClickTitle(1)">
							<img id="oBtnImg_1" src="images/ucrs_class.png" style="cursor:hand" align=right>
							<br><br>
							<div style="float: left" id="my_menu_1" class="sdmenu">
					      
					   <% if IS_CRS_ADMIN = true then %>
					      <div>
					        <span>CRS 학급관리</span>
					        <a href="javascript:RunCrsClassMenu(0)">CRS 학급목록</a>
					        <a href="javascript:RunCrsClassMenu(1)">새학급 추가</a>
					        <a href="javascript:RunCrsClassMenu(2)">학급 삭제</a>
					        <a href="javascript:RunCrsClassMenu(3)">학급명 변경</a>
					        <a href="javascript:fnChangeURL('contents_frame1', '/newedp/edp_lecturer/e4u_v2/crs/crs_result_list.asp');">CRS 성적표</a>
					      </div>
					     <% end if %> 
					      <div class="collapsed">
					        <span>원격 강의</span>
					        <a href="javascript:RunRemoteConf(1)">원격강의 시작하기</a>
					        <a href="javascript:RunRemoteConf(2)">원격강의 구매하기</a>
					        <a href="javascript:RunRemoteConf(3)">원격강의란?</a>
					        <a href="javascript:RunRemoteHelp()">긴급!원격지원요청</a>
					      </div>
					    </div>
						</div>
						<div id="main">
							<iframe style="width:100%; height:100%; left-margin:0; top-margin:0;" frameborder=0 scrolling="no" id="contents_frame1" name="contents_frame1" src="">
							</iframe>
						</div>
					</div>
        </li>
        
        <!--#B0A480 //-->
        <li>
        	<div id="wrap">
	        	<div id="sidebar_2" class="sidebar" style="float:right;background-color:#ACA8A0;cursor:hand;" onmouseover="javascript:this.style.backgroundColor='#F2D48E'" onmouseout="javascript:this.style.backgroundColor='#ACA8A0'" onClick="javascript:onClickTitle(2)">
	        		<img id="oBtnImg_2" src="images/ucrs_book.png" style="cursor:hand" align=right>
	        		<br><br>
							<div style="float: left" id="my_menu_2" class="sdmenu">
						<% if IS_CRS_ADMIN = true then %>
					      <div>
					        <span>CRS 관리</span>
					        <a href="javascript:CrsBookList()">CRS 책</a>
					      </div> 
					   <% end if %>		
					      <div class="collapsed">
					        <span>긴급!원격지원요청</span>
					        <a href="javascript:RunRemoteHelp()">긴급!원격지원요청</a>
					      </div>
					   
					    </div>
					    
						</div>
						<div id="main">
							<iframe style="width:100%; height:100%; left-margin:0; top-margin:0;" frameborder=0 scrolling="no" id="contents_frame2" name="contents_frame2" src="<%=iframeURL2%>">
							</iframe>
						</div>
					</div>
        </li>
    </ul>
    </body>
</html>
 