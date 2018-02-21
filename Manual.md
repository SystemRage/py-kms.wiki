## Introduction
KMS activates Microsoft products on a local network, eliminating the need for individual computers to connect to Microsoft. To do this, KMS uses a client – server topology. KMS client locate KMS server by using DNS or a static 	configuration, then contact it by using Remote Procedure Call ( RPC ) and tries to activate against it.
KMS can activate both physical computers and virtual machines, but a network must meet or exceed the activation threshold ( minimum number of computers that KMS requires ). For activation, KMS clients on the network need to install a KMS client key ( General Volume License Key, GVLK ), so the product no longer asks Microsoft server but a user-defined server ( the KMS server ) which usually resides in a company’s intranet.
	
py-kms is a free open source KMS server emulator written in python, while Microsoft gives their KMS server only to corporations that signed a Select contract. Furthermore py-kms never refuses activation since is without 	restrictions, while the Microsoft KMS server only activates the products the customer has paid for.

py-kms supports KMS protocol versions 4, 5 and 6.
Although py-kms does neither require an activation key nor any payment, it is not meant to run illegal copies of Windows. Its purpose is to ensure that owners of legal copies can use their software without restrictions, e.g. if you buy a new computer or motherboard and your key will be refused activation from Microsoft servers due to 	hardware changes.

Activation with py-kms is achieved with the following steps:
1. Run py-kms on a computer in the network ( this is KMS server or local host ).
2. Install the product on client ( or said remote host, which is the computer sending data to local host ) and enter the GVLK.
3. Configure the client to use the KMS server.
	
Note that KMS activations are valid for 180 days, the activation validity interval, or 30 / 45 days with    	consumer-only products. To remain activated, KMS client computers must renew their activation by connecting to the KMS server at least once every 180 days.
For this to work, should be to guarantee that a KMS server is always reachable for the clients on the network.
To remember you can't activate Windows 8.1 ( and above ) on a KMS server hosted on the same machine ( the KMS server must be a different computer than the client ).

## About GVLK keys
The GVLK keys for products sold via volume license contracts ( renewal every 180 days ) are published on 	Microsoft’s Technet web site.

        Windows:  http://technet.microsoft.com/en-us/library/jj612867.aspx
        Office 2010: http://technet.microsoft.com/en-us/library/ee624355(v=office.14).aspx#section2_3
        Office 2013: http://technet.microsoft.com/en-us/library/dn385360.aspx

There are also not official keys for consumer-only versions of Windows that require activation renewal every                     45 days ( Windows 8.1 ) or 30 days ( Windows 8 ).
A more complete and well defined list is available here "" and here "".

## SLMGR and OSPP commands
The software License Manager ( slmgr.vbs ) is a Visual Basic script used to configure and retrieve Volume 	Activation information. The script can be run locally or remotely on the target computer, using the Windows-based script host ( wscript.exe ) or the command-based script host ( cscript.exe ), and administrators can specify which script engine to use. If no script engine is specified, SLMGR runs using the default script engine ( note: it's recommended the cscript.exe script engine that resides in the system32 directory ).
The Software Licensing Service must be restarted for any changes to take effect. To restart it, can be used the Microsoft Management Console ( MMC ) Services or running the following command:

        net stop sppsvc && net start sppsvc

The SLMGR requires at least one parameter. If the script is run without any parameters, it displays Help 	information. The general syntax of slmgr.vbs is as follows ( using the cscript.exe as the script engine ):

        cscript slmgr.vbs /parameter
        cscript slmgr.vbs [ComputerName] [User] [Password] [Option]

where command line options are:

        [ComputerName]  Name of a remote computer ( default is local computer ).
        [User]          Account with the required privilege on the remote computer.
        [Password]      Password for the account with required privileges on the remote compute.
        [Option]        Options are shown in the following table.

This table lists SLMGR more relevant command-line options, and a description of each. Most of the parameters   configure the KMS host.

| Global options | Description |
|----------------|-------------|
| /ipk < ProductKey > | Attempts to install a 5×5 product key for Windows or other application identified by the ProductKey. If the key is valid, this is installed. If a key is already installed, it's silently replaced. |










