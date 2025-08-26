try:
    import win32com.client
    
except ImportError:
    print('Error : pywin32 is not installed . Run \"pip install pywin32\" and try again')

print('===== welcome to system speak ====='.center(120).title())

def speech():
    speaker=win32com.client.Dispatch('SAPI.Spvoice')
    type=input("enter message : ")

    print(type)
    speaker.speak(type)
speech()
    

 
