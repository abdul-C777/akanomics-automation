import os
import re
import shutil
import akanomics_constants as ac
from emailer import Emailer
from logger import logger


class EmailManager:

    def __init__(self, client_config_file, akanomics_data):  # noqa
        self.client_config = client_config_file
        self.aka_data = akanomics_data
        self.mail_sender_name = None  # NOTE: variable to hold the sender name

    @staticmethod
    def send_emails(email_lst, datafile_name, ticker_group, full_dir_path, send_method, docx_file_path,
                    outlook_email):
        try:
            emailer = Emailer(email_lst, datafile_name,
                              ticker_group, full_dir_path[0], send_method, docx_file_path)
            if not emailer.prepare_and_send_individual_email(
                    full_dir_path[0], docx_file_path, outlook_email,ticker_group):
                logger.error(
                    f"{ac.ErrorCode.email_sent_failure_error}: Sending email failed!")
                return False

            logger.info(
                f"Emails sent successfully for ticker group {ticker_group}")
            # delete media folder content
            media_folder_path_folder = os.path.join(os.getcwd(), "media")
            shutil.rmtree(media_folder_path_folder, ignore_errors=True)
        except Exception as e:
            logger.error(f"{e}")
            logger.error(
                f"{ac.ErrorCode.email_sent_failure_error}: "
                f"Error while sending email for ticker group___ {ticker_group}")
            return False
        return True

    def bulk_mail_sender(self):
        try:
            outlook_email = self.aka_data.df_to_email[ac.Groups.outlook_email].values[0]
            self.mail_sender_name = self.aka_data.df_to_email[ac.Groups.sender_name].values[0]

            df_ticker = self.aka_data.df_groups.loc[self.aka_data.df_groups[ac.Groups.index]
                                                    == ac.Groups.group_name].iloc[0].dropna().values[1:]
            column_name_tick_header = ac.Groups.group_name

            for ticker_group in df_ticker:
                ticker_group_mail_lst = \
                    self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[column_name_tick_header]
                                                          == ac.Groups.concatenated_email_list][
                        ticker_group].values
                full_dir_path = \
                    self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[column_name_tick_header]
                                                          == ac.Groups.from_directory][ticker_group].tolist()
                datafile_name = self.path_finder(full_dir_path)

                email_lst = self.separate_name_and_email(
                    ticker_group_mail_lst)
                send_method = \
                    self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[column_name_tick_header]
                                                          == ac.Groups.client_field][ticker_group].values[0]
                filtered_rows_1 = \
                    self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[column_name_tick_header]
                                                          == ac.Groups.email_document_directory][
                        ticker_group].values[0]
                filtered_rows_2 = \
                    self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[column_name_tick_header]
                                                          == ac.Groups.email_document][ticker_group].values[0]
                docx_file_path = f"{filtered_rows_1}\\{filtered_rows_2}"

                if not os.path.isfile(docx_file_path):
                    if not self.doc_file_created_for_clients(docx_file_path):
                        return False

                if not self.send_emails(email_lst, datafile_name, ticker_group,
                                        full_dir_path, send_method, docx_file_path, outlook_email):
                    return False
            return True
        except Exception as e:
            logger.error(f"{ac.ErrorCode.unknown_error}: Error occurred: {e}")
            return False

    @staticmethod
    def doc_file_created_for_clients(filename):
        try:
            listing_required = "no"
            while listing_required != "yes":
                listing_required = input(
                    f"Could not find {filename}. Please create it. Have you created this? (yes/no)[no]:") or "no"
            return True
        except Exception as e:
            logger.error(f"An error occurred: {e}")
            return False

    @staticmethod
    def path_finder(full_dir_path):
        datafile_path = []
        try:
            # Iterate through each directory path
            for dir_path in full_dir_path:
                # Get the list of files in the directory
                files = os.listdir(dir_path)
                # Append the list of files to the 'file_list'
                datafile_path.extend(files)
        except Exception as e:
            logger.error(
                f"{ac.ErrorCode.dir_path_error} : An error occurred: {e}")
        return datafile_path

    @staticmethod
    def separate_name_and_email(email_list):
        extracted_emails = []
        try:
            for email_group in email_list:
                email_addresses = email_group.split(";")
                for email_address in email_addresses:
                    email_address = email_address.strip()
                    match = re.match(r"^(.*) <(.*)>$", email_address)
                    if match:
                        name, email = match.groups()
                        email = email.strip()
                        extracted_emails.append(email)
                    else:
                        extracted_emails.append(email_address)
        except Exception as e:
            logger.error(
                f"{ac.ErrorCode.separate_name_email} : An error occurred: {e}")
        return extracted_emails
