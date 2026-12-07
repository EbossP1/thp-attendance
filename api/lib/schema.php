<?php
/* Table layout copied from the live Supabase database (read 7 Dec 2026).
   Each column: [type, default, notNull]
   Types: key (short text used in keys/filters), text, ts (timestamp with time zone),
          date, num, int, bool, json, serial (auto number), uuid.
   Defaults: a literal value, 'now()' or null.  Used for both the MySQL
   tables (setup.php) and for turning MySQL values back into the same JSON
   that Supabase returned, so the apps see no difference. */
return [
'announcements' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'title'=>['text'],'body'=>['text',''],'author'=>['text',''],'created_at'=>['ts','now()']]],
'asset_movements' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'asset_id'=>['key'],'asset_name'=>['text',''],'staff_id'=>['key'],'staff_name'=>['text',''],
  'action'=>['text'],'condition'=>['text',''],'note'=>['text',''],'handled_by'=>['text',''],'created_at'=>['ts','now()']]],
'assets' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'name'=>['text'],'category'=>['text','IT Equipment'],'serial_no'=>['text',''],'description'=>['text',''],
  'purchase_date'=>['date'],'value'=>['num',0],'condition'=>['text','Good'],'status'=>['key','Available'],'assigned_to'=>['key',''],
  'assigned_at'=>['ts'],'notes'=>['text',''],'updated_at'=>['ts','now()'],'make'=>['text',''],'model'=>['text',''],
  'supplier'=>['text',''],'invoice_no'=>['text',''],'funding_source'=>['text',''],'grant_id'=>['key',''],'warranty_end'=>['date'],
  'useful_life_yrs'=>['int',0],'location'=>['text',''],'last_verified'=>['date'],'disposal_date'=>['date'],
  'disposal_method'=>['text',''],'insured'=>['bool',false]]],
'attendance' => ['pk'=>['id'], 'cols'=>[
  'id'=>['serial',null,1],'date'=>['key',null,1],'staff_id'=>['key',null,1],'name'=>['text',null,1],'unit'=>['text',''],
  'clock_in'=>['key'],'clock_out'=>['key'],'hours'=>['key'],'status'=>['key','Active'],'created_at'=>['ts','now()'],
  'work_mode'=>['key','Office']]],
'attendance_corrections' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'staff_id'=>['key',null,1],'name'=>['text'],'unit'=>['text'],'work_date'=>['date',null,1],
  'kind'=>['key',null,1],'record_in'=>['ts'],'requested_in'=>['ts'],'requested_out'=>['ts'],'reason'=>['text'],
  'supervisor_id'=>['key'],'status'=>['key','Pending',1],'decided_by'=>['text'],'decided_at'=>['ts'],
  'decision_note'=>['text'],'created_at'=>['ts','now()',1]]],
'audit_log' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'actor_id'=>['key',''],'actor_name'=>['text',''],'action'=>['text'],'category'=>['key','General'],
  'target'=>['text',''],'detail'=>['text',''],'created_at'=>['ts','now()'],'verified'=>['bool',false]]],
'contract_drivers' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'name'=>['text',null,1],'phone'=>['text'],'license_no'=>['text'],'email'=>['text'],
  'status'=>['key','active'],'created_at'=>['ts','now()'],'password'=>['text']]],
'grants' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'name'=>['text'],'pc_local'=>['text',''],'start_date'=>['date'],'end_date'=>['date'],
  'months_active'=>['int'],'amount'=>['num',0],'currency'=>['key','USD'],'status'=>['key','Active'],'focal_person'=>['text',''],
  'notes'=>['text',''],'created_at'=>['ts','now()'],'updated_at'=>['ts','now()']]],
'holidays' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'name'=>['text',null,1],'date'=>['key',null,1],'type'=>['key','custom'],'recurring'=>['key','no'],
  'year'=>['key',''],'created_at'=>['ts','now()']]],
'hr_cases' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'staff_id'=>['key'],'case_type'=>['text'],'opened_date'=>['date'],'status'=>['key','Open'],
  'summary'=>['text',''],'outcome'=>['text',''],'closed_date'=>['date'],'created_at'=>['ts','now()'],'case_ref'=>['text',''],
  'severity'=>['key','Minor'],'raised_by'=>['text',''],'stage'=>['key','Reported'],'stages'=>['text','[]'],
  'documents'=>['text','[]'],'confidential'=>['bool',true],'appeal_lodged'=>['bool',false],'appeal_outcome'=>['text',''],
  'updated_at'=>['ts','now()']]],
'hr_staff_files' => ['pk'=>['staff_id'], 'cols'=>[
  'staff_id'=>['key',null,1],'dob'=>['date'],'phone'=>['text',''],'emergency_contact'=>['text',''],'next_of_kin'=>['text',''],
  'next_of_kin_phone'=>['text',''],'ssnit_number'=>['text',''],'bank_name'=>['text',''],'bank_account'=>['text',''],
  'qualifications'=>['text',''],'documents'=>['text','[]'],'notes'=>['text',''],'updated_at'=>['ts','now()'],
  'photo_url'=>['text',''],'residential_address'=>['text',''],'probation_end'=>['date'],'probation_status'=>['key','N/A'],
  'confirmed_date'=>['date']]],
'job_runs' => ['pk'=>['id'], 'cols'=>[
  'id'=>['serial',null,1],'run_at'=>['ts','now()'],'rows_affected'=>['int'],'error'=>['text']]],
'leave_requests' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'staff_id'=>['key',null,1],'name'=>['text',null,1],'unit'=>['text',''],'type'=>['key',null,1],
  'start_date'=>['key',null,1],'end_date'=>['key',null,1],'days'=>['int',0],'reason'=>['text',''],'sick_note'=>['text',''],
  'staff_email'=>['text',''],'supervisor_id'=>['key',''],'supervisor_status'=>['key','Pending'],'supervisor_note'=>['text',''],
  'final_approver_id'=>['key',''],'final_approver_status'=>['key','Waiting'],'final_approver_note'=>['text',''],
  'overall_status'=>['key','Pending'],'applied_at'=>['ts','now()'],'updated_at'=>['ts'],'comp_ref'=>['text',''],
  'handover_note'=>['text','']]],
'login_log' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'staff_id'=>['key',''],'name'=>['text',''],'outcome'=>['key','success'],'reason'=>['text',''],
  'created_at'=>['ts','now()']]],
'org_chart' => ['pk'=>['staff_id'], 'cols'=>[
  'staff_id'=>['key',null,1],'reports_to'=>['key',''],'title'=>['text',''],'sort_order'=>['int',100],'updated_at'=>['ts','now()']]],
'org_documents' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'name'=>['text'],'url'=>['text'],'category'=>['key','General'],'visibility'=>['key','staff'],
  'uploaded_by'=>['text',''],'created_at'=>['ts','now()'],'access_level'=>['key','download']]],
'payroll_runs' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'month'=>['key'],'data'=>['text','[]'],'processed_at'=>['ts','now()'],'status'=>['key','Draft'],
  'prepared_by'=>['text',''],'prepared_at'=>['ts'],'submitted_by'=>['text',''],'submitted_at'=>['ts'],'approved_by'=>['text',''],
  'approved_at'=>['ts'],'approver_note'=>['text',''],'totals'=>['text','{}']]],
'payroll_settings' => ['pk'=>['key'], 'cols'=>['key'=>['key',null,1],'value'=>['text']]],
'payroll_staff' => ['pk'=>['staff_id'], 'cols'=>[
  'staff_id'=>['key',null,1],'basic'=>['num',0],'allowances'=>['text','[]'],'tier3_pct'=>['num',0],'grade'=>['key','junior'],
  'notes'=>['text',''],'updated_at'=>['ts','now()'],'cost_allocation'=>['text','[]'],'designation'=>['text',''],
  'arrears'=>['num',0],'incentives'=>['num',0],'bonus'=>['num',0],'overtime'=>['num',0],'fuel_allowance'=>['num',0],
  'salary_advance'=>['num',0],'ug_credit'=>['num',0],'other_deductions'=>['num',0],'paye_override'=>['num'],
  'bank_name'=>['text',''],'bank_account'=>['text','']]],
'performance_appraisals' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'staff_id'=>['key'],'period'=>['text'],'review_type'=>['key','Annual'],'review_date'=>['date'],
  'job_title'=>['text',''],'department'=>['text',''],'location'=>['text',''],'start_company'=>['date'],'start_position'=>['date'],
  'line_manager'=>['key',''],'kpas'=>['text','[]'],'final_score'=>['num',0],'dev_plan'=>['text',''],'emp_comment'=>['text',''],
  'status'=>['key','Draft'],'ack_by_staff'=>['bool',false],'ack_date'=>['date'],'created_at'=>['ts','now()'],
  'updated_at'=>['ts','now()'],'self_overall'=>['int',0],'mgr_overall'=>['int',0],'self_score'=>['num',0],'mgr_score'=>['num',0],
  'self_submitted'=>['ts'],'mgr_submitted'=>['ts'],'mgr_comment'=>['text',''],'career_goals'=>['text',''],
  'strengths'=>['text',''],'dev_areas'=>['text',''],'training_needs'=>['text',''],'support_needed'=>['text',''],
  'next_period_obj'=>['text','']]],
'performance_reviews' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'staff_id'=>['key'],'period'=>['text'],'rating'=>['text',''],'goals'=>['text',''],'comments'=>['text',''],
  'reviewer'=>['text',''],'review_date'=>['date'],'created_at'=>['ts','now()']]],
'projects' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'name'=>['text',null,1],'code'=>['key'],'description'=>['text'],'status'=>['key','active'],
  'created_at'=>['ts','now()']]],
'recruitment_applicants' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'vacancy_id'=>['key'],'name'=>['text'],'email'=>['text',''],'phone'=>['text',''],'stage'=>['key','Applied'],
  'rating'=>['int',0],'cv_url'=>['text',''],'notes'=>['text',''],'applied_date'=>['date'],'updated_at'=>['ts','now()']]],
'recruitment_vacancies' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'position'=>['text'],'unit'=>['text',''],'employ_type'=>['key','Full-time'],'openings'=>['int',1],
  'status'=>['key','Open'],'hiring_manager'=>['text',''],'posted_date'=>['date'],'closing_date'=>['date'],
  'description'=>['text',''],'created_by'=>['text',''],'created_at'=>['ts','now()'],'requirements'=>['text','']]],
'sessions' => ['pk'=>['id'], 'cols'=>[
  'id'=>['serial',null,1],'staff_id'=>['key',null,1],'token'=>['key',null,1],'created_at'=>['ts','now()'],'expires_at'=>['ts',null,1]]],
'settings' => ['pk'=>['key'], 'cols'=>['key'=>['key',null,1],'value'=>['text',''],'updated_at'=>['ts','now()']]],
'staff' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'name'=>['text',null,1],'unit'=>['text',''],'role'=>['key','staff'],'password'=>['text'],
  'avatar_color'=>['key',''],'email'=>['text',''],'gender'=>['key','male'],'supervisor'=>['key',''],'phone'=>['text',''],
  'emergency_contact'=>['text',''],'created_at'=>['ts','now()'],'user_id'=>['uuid'],'auth_user_id'=>['uuid'],
  'contract_start'=>['date'],'contract_end'=>['date'],'employment_type'=>['key','Staff'],'date_joined'=>['date'],
  'position'=>['text',''],'active'=>['bool',true],'exit_date'=>['date'],'exit_reason'=>['text',''],'must_change_pw'=>['bool',false]]],
'staff_checklists' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'staff_id'=>['key'],'kind'=>['key','onboarding'],'status'=>['key','In Progress'],'items'=>['text','[]'],
  'start_date'=>['date'],'target_date'=>['date'],'completed_at'=>['ts'],'notes'=>['text',''],'created_by'=>['text',''],
  'created_at'=>['ts','now()'],'updated_at'=>['ts','now()']]],
'staff_credentials' => ['pk'=>['staff_id'], 'cols'=>[
  'staff_id'=>['key',null,1],'password'=>['text',null,1],'updated_at'=>['ts','now()',1]]],
'training_records' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'staff_id'=>['key'],'course'=>['text'],'provider'=>['text',''],'completed_date'=>['date'],
  'expiry_date'=>['date'],'certificate_url'=>['text',''],'notes'=>['text',''],'created_at'=>['ts','now()']]],
'trip_sessions' => ['pk'=>['id'], 'cols'=>[
  'id'=>['serial',null,1],'staff_id'=>['key',null,1],'token'=>['key',null,1],'expires_at'=>['ts',null,1],'created_at'=>['ts','now()']]],
'trips' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'staff_id'=>['key',null,1],'officer'=>['text',null,1],'unit'=>['text'],'project'=>['text'],'purpose'=>['text'],
  'stops'=>['json','[]'],'dep_date'=>['date',null,1],'ret_date'=>['date',null,1],'companions'=>['text',''],
  'status'=>['key','pending'],'driver'=>['text'],'driver_id'=>['key'],'vehicle'=>['text'],'vehicle_id'=>['key'],'color'=>['key'],
  'staff_email'=>['text'],'admin_note'=>['text',''],'submitted'=>['ts','now()'],'updated_at'=>['ts'],'supervisor_id'=>['key'],
  'supervisor_name'=>['text'],'supervisor_note'=>['text'],'supervisor_decided_at'=>['ts'],'trip_started_at'=>['ts'],
  'trip_ended_at'=>['ts'],'odo_start'=>['num'],'odo_end'=>['num'],'trip_type'=>['key','round'],'drop_time'=>['key'],
  'pickup_time'=>['key'],'self_drive'=>['bool',false]]],
'vehicles' => ['pk'=>['id'], 'cols'=>[
  'id'=>['key',null,1],'plate'=>['key',null,1],'make'=>['text'],'color'=>['key'],'status'=>['key','available'],
  'created_at'=>['ts','now()']]],
];
