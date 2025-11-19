import win32com.client

class Outlook:
    """This is a class to deal with emails in Outlook.
    
    Usage:
    from outlook import Outlook
    
    mail = Outlook()
    mail.retrieve_inbox_express() # this will retrieve the last 200 emails or use retrieve_inbox() to get all.
    
    # after retrieving the inbox, there are multiple actions that can be performed.
    # example:
    mail.move_to_folder_if_subject('some subject', 'some outlook folder')
    
    'some outlook folder' would look something like this:
    Example 1:
    mail.Folders('your_email@outlook.com').Folders('Inbox')
    Example 2:
    mail.Folders('your_email@outlook.com').Folders('Inbox').Folders('some subfolder').Folders('yet another subfolder').Folders('you get the idea')
    """
    def __init__(self):
        self.outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace('MAPI')
        self.mode = 'express'
        self.num_emails = 200

    def retrieve_inbox(self):
        self.inbox = self.outlook.GetDefaultFolder(6)
        self.messages = self.inbox.Items
        self.list_messages = list(self.messages)

    # to do...copy over remaining code...
