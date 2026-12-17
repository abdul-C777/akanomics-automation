class Files:
    config = "ClientConfig.xlsx"
    master_data = "Weekly data tables master.xlsx"
    client_master_data = "AKAnomics Weekly Data Tables.xlsx" # noqa
    chart_data = "Weekly Data Charts.xlsx"


class Sheets:
    groups = 'Groups'
    group_files = "Group Files"
    csv_file_ranges = "CSV file ranges"
    email_login = 'Email Login'
    pdf_print_ranges = "PDF print ranges"
    amazon_s3_login = 'Amazon S3 Login'


class Groups:
    group_name = "Group Name"
    from_directory = '"From" Directory Path'
    to_directory = '"To" Directory (Date-dependent MMDDYYYY format)'  # noqa
    index = "Index"
    from_dir = '"From" Directory'
    full_dir_path = 'Full Directory Path'
    zip_status_col = "Zip CSV Files"
    files_for_s3 = 'FILES FOR TRANSFERING TO S3'  # noqa
    ticker_list = 'TICKERS'
    client_field = "Client Field"
    email_document_directory = "Email document directory"
    email_document = 'Email document'
    concatenated_email_list = 'Concatenated Email List'
    s3_bucket = 'S3 Bucket'
    sheet = "Sheet"
    sheet_name = "Sheet Name"
    range = "Range"
    print_range = "Print Range"
    file = 'File'
    outlook_email = "Outlook Email"
    sender_name = "Sender Name"
    s3_upload_files = "FILES FOR TRANSFERING TO S3"
    files_for_email = "FILES FOR ATTACHING TO EMAIL"


class AWSAuth:
    aws_access_key_id = 'aws_access_key_id'
    aws_access_key = 'aws_access_key'


DynamicSheets = ["Company", "Company History", "Company Segments", "Segment History",
                 "Company Geography", "Geography History", "Company Segment Industry",
                 "Hit Rate Analysis"]


class ErrorCode:
    dir_path_error = 101
    send_method_error = 102
    script_input_error = 103
    email_sent_failure_error = 104
    doc_error = 105
    bucket_error = 106
    bucket_name = 107
    file_error = 108
    delete_error = 109
    file_upload_error = 110
    dir_exists_error = 111
    copy_ticker = 112
    get_image = 113
    embed_image = 114
    html_content_error = 115
    separate_name_email = 116
    unknown_error = 502
