from logger import logger, set_to_debug
import pypandoc
import sys
import time
import argparse
from directory_manager import DirectoryManager
from file_manager import FileManager
from s3_manager import S3Manager
from data_manager import DataManager
from email_manager import EmailManager
from emailer import s3Manager_argument_fetcher
import akanomics_constants as ac
from version import version

try:
    from pypandoc.pandoc_download import download_pandoc
except:  # noqa
    pass


def main():
    parser = argparse.ArgumentParser(description='Akanomics Process Automation',  # noqa
                                     epilog='-* Developed by Travancore Analytics *-')  # noqa
    parser.add_argument('-v', '--version', help='Show application version',
                        action='store_true')
    parser.add_argument('-V', '--verbose', help='Turn on verbose mode',
                        action='store_true')
    parser.add_argument('-r', '--delete', help='Delete Client Specific files and folders from S3 and local',
                        action='store_true')
    parser.add_argument('-y', '--no_prompt', help='No Prompt for delete', action="store_true")
    update_group = parser.add_argument_group('Config Parameters')
    update_group.add_argument('-c', '--config_file', help='Configuration file', default=ac.Files.config, action="store")
    update_group.add_argument('-m', '--master_file', help='Master Data file', default=ac.Files.master_data,
                              action="store")
    update_group.add_argument('-g', '--chart_file', help='Weekly Chart file', default=ac.Files.chart_data,
                              action="store")

    individual_group = parser.add_argument_group('Execute Parameters')
    individual_group.add_argument('-d', '--create_dirs', help='Create directories', action="store_true")
    individual_group.add_argument('-f', '--create_files', help='Create weekly files', action="store_true")
    individual_group.add_argument('-x', '--xl2csv', help='Convert Excel to CSV', action="store_true")
    individual_group.add_argument('-z', '--csv2zip', help='Convert CSV to ZIP', action="store_true")
    individual_group.add_argument('-p', '--xl2pdf', help='Create PDF from excel', action="store_true")
    individual_group.add_argument('-e', '--send_emails', help='Send emails to clients', action="store_true")
    individual_group.add_argument('-s', '--s3_upload', help='Upload to S3', action="store_true")
    individual_group.add_argument('-a', '--all', help='Execute all sequences', action="store_true")

    args = parser.parse_args()
    try:
        pypandoc.get_pandoc_version()
    except OSError:
        download_pandoc()

    if args.verbose:
        set_to_debug()

    logger.debug("Verifying command line parameters")
    if args.version:
        print(f"version: {version}")
        return True

    #  set --all if no options are given
    if not (args.delete or args.create_dirs or args.create_files or args.xl2csv or args.csv2zip or
            args.xl2pdf or args.send_emails or args.s3_upload):
        args.all = True

    logger.debug(f"Selected options : {args}")

    if not args.config_file:
        args.config_file = ac.Files.config

    logger.info("Reading group configuration")
    akanomics_data = DataManager(args.config_file)  # noqa
    if not akanomics_data.read_client_config():
        return False

    s3Manager_argument_fetcher.config_file = args.config_file, 
    s3Manager_argument_fetcher.akanomics_data = akanomics_data
    directory_manager = DirectoryManager(args.config_file, akanomics_data)
    file_manager = FileManager(args.config_file, akanomics_data)
    s3_manager = S3Manager(args.config_file, akanomics_data)
    email_manager = EmailManager(args.config_file, akanomics_data)

    if args.delete:
        logger.info("Handling delete operation for files from local and S3")
        return s3_manager.delete_handler(args.no_prompt)

    if args.create_dirs or args.all:
        logger.info("Handling intermediate directory creation")
        if not directory_manager.handle_directories():
            return False

    if args.create_files or args.all:
        logger.info("Handling weekly files creation")
        if not file_manager.create_weekly_client_files(args.master_file, args.chart_file):
            return False

    if args.xl2csv or args.all:
        logger.info("Handling excel to csv conversion")
        if not file_manager.process_xl_to_csv():
            return False

    if args.csv2zip or args.all:
        logger.info("Handling csv fo zip conversion")
        if not file_manager.csv_to_zip():
            return False

    if args.xl2pdf or args.all:
        logger.info("Handling excel to pdf")
        if not file_manager.process_xl_to_pdf():
            return False

    if args.send_emails or args.all:
        logger.info("Handling sending mails to clients")
        if not email_manager.bulk_mail_sender():
            return False

    if args.s3_upload or args.all:
        logger.info("Handling s3 file upload")
        if not s3_manager.handle_s3():
            return False
    return True


if __name__ == "__main__":
    start_time = time.time()
    status = main()
    logger.debug(f"%s seconds for {sys.argv[0]}" % (time.time() - start_time))
    sys.exit(0 if status else 1)
