import os
import pypandoc
import win32com.client as win32
from bs4 import BeautifulSoup
import akanomics_constants as ac
from logger import logger
from s3_manager import S3Manager

# variable to hold the sender name
mail_sender_name = None

class s3Manager_argument_fetcher:
    config_file = None
    akanomics_data = None

class Emailer:

    def __init__(self, email, attachment, ticker_group, full_dir_path, send_method, docx_file_path):

        self.header_html = None
        self.mail_sender_name = None
        self.email = email
        self.attachments = attachment
        self.footer_html = self.get_html_footer()
        self.ticker_group = ticker_group
        self.full_dir_path = full_dir_path
        self.send_method = send_method
        self.docx_file_path = docx_file_path

    def prepare_and_send_individual_email(self, full_dir_path, docx_file_path, outlook_email,ticker_group):

        try:
            outlook = win32.Dispatch('outlook.application')
            mail = outlook.CreateItem(0)
            mail.BodyFormat = 2
            mapi = outlook.GetNameSpace('MAPI')

            if self.send_method.lower() == "to":
                to_emails = "; ".join(self.email)
                mail.To = to_emails
            elif self.send_method.lower() == "bcc":
                bcc_emails = "; ".join(self.email)
                mail.BCC = bcc_emails
            else:
                logger.error(
                    f"{ac.ErrorCode.send_method_error}: Invalid send method specified")
                return False
            html = self.get_html_individual_mail_content(mail, docx_file_path)
            if not html:
                return False
            mail.HTMLBody = html

            mail._oleobj_.Invoke(*(64209, 0, 8, 0, mapi.Accounts.Item(outlook_email)))  # noqa

            s3Manager_argfetcher_instance = s3Manager_argument_fetcher

            s3_manager_instance = S3Manager(
                s3Manager_argfetcher_instance.config_file, s3Manager_argfetcher_instance.akanomics_data)
            mail_attach_filepath = s3_manager_instance.fetch_files_from_excel(
                ticker_group, ac.Groups.files_for_email, ac.Groups.s3_upload_files)

            for filepath in mail_attach_filepath[0]:
                mail.Attachments.Add(filepath)

            mail.Save()  # TODO: To be changed
            logger.info(f"Email sent successfully to {outlook_email}!")
            return True
        except Exception as e:
            logger.debug(f"{full_dir_path=}, {docx_file_path=}")
            logger.error(
                f"{ac.ErrorCode.email_sent_failure_error} : Error sending email to {outlook_email}: {e}")
            return False

    @staticmethod
    def get_html_mail_top():
        return """

  <div class=WordSection1>

  <p class=MsoNormal><span style='font-family:"Arial",sans-serif;color:#222222;
  background:white'>Hi,</span><span style='font-family:"Arial",sans-serif;
  color:#222222'><br style='mso-special-character:line-break;font-variant-ligatures: normal;
  font-variant-caps: normal;orphans: 2;text-align:start;widows: 2;-webkit-text-stroke-width: 0px;
  text-decoration-style: initial;text-decoration-color: initial;word-spacing:
  0px'>
  <![if !supportLineBreakNewLine]><br style='mso-special-character:line-break'>
  <![endif]><o:p></o:p></span></p>"""

    @staticmethod
    def get_html_header():
        html = """<html>
  <head>
  <meta http-equiv=Content-Type content="text/html; charset=windows-1252">
  </head>

  <body lang=EN-IN style='tab-interval:36.0pt'>"""
        return html

    @staticmethod
    def read_html_file(file_path):
        try:
            with open(file_path, 'r', encoding='utf-8') as file:
                html_content = file.read()
            return html_content
        except FileNotFoundError:
            logger.error(
                f"{ac.ErrorCode.file_error}: File not found: {file_path}")
            return None
        except Exception as e:
            logger.error(
                f"{ac.ErrorCode.doc_error} : An error occurred: {e}")
            return None

    @staticmethod
    def get_image_paths(directory):
        try:
            image_list = []
            image_extensions = ['.jpg', '.jpeg', '.png', '.gif', '.bmp']

            for root, _, files in os.walk(directory):
                for file in files:
                    _, ext = os.path.splitext(file)
                    if ext.lower() in image_extensions:
                        image_list.append(os.path.join(root, file))

            return image_list
        except Exception as e:
            logger.error(f"{ac.ErrorCode.get_image} : An error occurred: {e}")
            return

    @staticmethod
    def embed_images_in_email(mail, img_tags, image_list):
        try:
            count = 0
            for img_tag in img_tags:
                if img_tag.has_attr('src'):
                    if count < len(image_list):
                        attachment = mail.Attachments.Add(image_list[count])
                        image_code = f"img_load{count}"
                        attachment.PropertyAccessor.SetProperty(
                            "http://schemas.microsoft.com/mapi/proptag/0x3712001F", image_code)
                        image_tag = f'cid:{image_code}'
                        img_tag['src'] = image_tag
                        count += 1
            return True
        except Exception as e:
            logger.error(
                f"{ac.ErrorCode.embed_image} : An error occurred: {e}")
            return False

    def get_html_individual_mail_content(self, mail, docx_file_path):
        try:
            # Convert docx file to HTML
            html_contents = []
            current_directory = os.getcwd()
            html_file_path = os.path.join(
                current_directory, "_email_structure.html")
            logger.debug(f"{html_file_path=}")
            media_folder_path = os.path.join(current_directory, "media")
            logger.debug(f"{media_folder_path=}")
            pypandoc.convert_file(docx_file_path, 'html', outputfile=html_file_path, extra_args=[
                f'--extract-media={media_folder_path}'])

            # Read the HTML content from the converted file
            html_content = self.read_html_file(html_file_path)
            if html_content:
                html_contents.append(html_content)

            # Delete html file
            os.remove(html_file_path)

            # Find all <img> tags and retrieve image paths
            soup = BeautifulSoup(''.join(html_contents), 'html.parser')
            img_tags = soup.find_all('img')

            image_list = self.get_image_paths(media_folder_path)

            # Embed images in the email
            self.embed_images_in_email(mail, img_tags, image_list)

            # Construct the final HTML content
            self.header_html = self.get_html_header()

            html = f"{self.header_html}{self.get_html_mail_top()}{soup}{self.footer_html}"

            return html
        except Exception: # noqa
            logger.error(
                f"{ac.ErrorCode.html_content_error} : File {docx_file_path} could not be found!")
            # Handle the error here, such as taking appropriate action.
            return None

    @staticmethod
    def get_html_footer():
        return f"""<p class=MsoNormal><span style='font-family:"Arial",sans-serif;color:#222222'><br>
  <br style='font-variant-ligatures: normal;font-variant-caps: normal;orphans: 2;
  text-align:start;widows: 2;-webkit-text-stroke-width: 0px;text-decoration-style: initial;
  text-decoration-color: initial;word-spacing:0px'>
  <span style='background:white'><span style='font-variant-ligatures: normal;
  font-variant-caps: normal;orphans: 2;text-align:start;widows: 2;-webkit-text-stroke-width: 0px;
  text-decoration-style: initial;text-decoration-color: initial;float:none;
  word-spacing:0px'>Thanks,</span></span><br style='font-variant-ligatures: normal;
  font-variant-caps: normal;orphans: 2;text-align:start;widows: 2;-webkit-text-stroke-width: 0px;
  text-decoration-style: initial;text-decoration-color: initial;word-spacing:
  0px'>
  <span style='background:white'><span style='font-variant-ligatures: normal;
  font-variant-caps: normal;orphans: 2;text-align:start;widows: 2;-webkit-text-stroke-width: 0px;
  text-decoration-style: initial;text-decoration-color: initial;float:none;
  word-spacing:0px'>{mail_sender_name}
  <div w3-include-html="example222.html"></div></span><o:p></o:p></span></span></p>
  </span>
  </div>
  </body>
  </html>"""
