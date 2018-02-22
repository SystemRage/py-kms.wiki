## Understanding Key Management Service
KMS activates Microsoft products on a local network, eliminating the need for individual computers to connect to Microsoft. To do this, KMS uses a client – server topology. KMS client locate KMS server by using DNS or a static configuration, then contact it by using Remote Procedure Call ( RPC ) and tries to activate against it.
KMS can activate both physical computers and virtual machines, but a network must meet or exceed the activation threshold ( minimum number of computers that KMS requires ). For activation, KMS clients on the network need to install a KMS client key ( General Volume License Key, GVLK ), so the product no longer asks Microsoft server but a user-defined server ( the KMS server ) which usually resides in a company’s intranet.
	
_py-kms_ is a free open source KMS server emulator written in python, while Microsoft gives their KMS server only to corporations that signed a Select contract. Furthermore _py-kms_ never refuses activation since is without 	restrictions, while the Microsoft KMS server only activates the products the customer has paid for.

_py-kms_ supports KMS protocol versions 4, 5 and 6.
Although _py-kms_ does neither require an activation key nor any payment, it is not meant to run illegal copies of Windows. Its purpose is to ensure that owners of legal copies can use their software without restrictions, 
e.g. if you buy a new computer or motherboard and your key will be refused activation from Microsoft servers due to hardware changes.

Activation with _py-kms_ is achieved with the following steps:
1. Run _py-kms_ on a computer in the network ( this is KMS server or local host ).
2. Install the product on client ( or said remote host, which is the computer sending data to local host ) and enter the GVLK.
3. Configure the client to use the KMS server.
	
Note that KMS activations are valid for 180 days, the activation validity interval, or 30 / 45 days with    	consumer-only products. To remain activated, KMS client computers must renew their activation by connecting to the KMS server at least once every 180 days.
For this to work, should be to guarantee that a KMS server is always reachable for the clients on the network.
To remember you can't activate Windows 8.1 ( and above ) on a KMS server hosted on the same machine ( the KMS server must be a different computer than the client ).

## About GVLK keys
The GVLK keys for products sold via volume license contracts ( renewal every 180 days ) are published on 	Microsoft’s Technet web site.
```
Windows:     http://technet.microsoft.com/en-us/library/jj612867.aspx
Office 2010: http://technet.microsoft.com/en-us/library/ee624355(v=office.14).aspx#section2_3
Office 2013: http://technet.microsoft.com/en-us/library/dn385360.aspx
```
There are also not official keys for consumer-only versions of Windows that require 
activation renewal every 45 days ( Windows 8.1 ) or 30 days ( Windows 8 ).
More complete and well defined lists are available [here](https://github.com/SystemRage/py-kms/wiki/Windows-GVLK-Keys) and [here](https://github.com/SystemRage/py-kms/wiki/Office-GVLK-Keys)

## SLMGR and OSPP commands
The software License Manager ( _slmgr.vbs_ ) is a Visual Basic script used to configure and retrieve Volume 	Activation information. The script can be run locally or remotely on the target computer, using the Windows-based script host ( _wscript.exe_ ) or the command-based script host ( _cscript.exe_ ), and administrators can specify which script engine to use. If no script engine is specified, SLMGR runs using the default script engine ( note: it's recommended the cscript.exe script engine that resides in the system32 directory ).
The Software Licensing Service must be restarted for any changes to take effect. To restart it, can be used the Microsoft Management Console ( MMC ) Services or running the following command:

```net stop sppsvc && net start sppsvc```

The _SLMGR_ requires at least one parameter. If the script is run without any parameters, it displays Help 	information. The general syntax of _slmgr.vbs_ is as follows ( using the _cscript.exe_ as the script engine ):

```
cscript slmgr.vbs /parameter
cscript slmgr.vbs [ComputerName] [User] [Password] [Option]
```
where command line options are:
```
[ComputerName]  Name of a remote computer ( default is local computer ).
[User]          Account with the required privilege on the remote computer.
[Password]      Password for the account with required privileges on the remote compute.
[Option]        Options are shown in the table below.
```

Following tables lists _SLMGR_ more relevant options and a brief description of each. Most of the parameters configure the KMS host.

| Global options | Description |
|----------------|-------------|
| /ipk <_ProductKey_> | Attempts to install a 5×5 _ProductKey_ for Windows or <br /> other application identified by the _ProductKey_. If the key is valid, this is installed. <br /> If a key is already installed, it's silently replaced.|
| /ato [_ActivationID_] | Prompts Windows to attempt online activation, for retail and volume systems with KMS host key. <br /> Specifying the _ActivationID_ parameter isolates the effects <br /> of the option to the edition associated with that value.|
| /dli [_ActivationID_ ; _All_] | Display license information. <br /> Specifying the _ActivationID_ parameter displays the license <br /> information for the specified edition associated <br /> with that _ActivationID_. Specifying _All_ will display all applicable installed <br /> products’ license information. <br /> Useful for retrieve the current KMS activation count from the KMS host.|
| /dlv [_ActivationID_ ; _All_] | Display detailed license information. |
| /xpr [_ActivationID_] | Display the activation expiration date for the current license state. |

| Advanced options | Description |
|------------------|-------------|
| /cpky	| Some servicing operations require the product key to be <br /> available in the registry during Out-of-Box Experience <br /> ( OOBE ) operations. So this option removes the <br /> product key from the registry to prevent from being stolen by malicious code.|
| /ilc <_licensefile_> | Installs the _licensefile_ specified by the required parameter. |
| /rilc | Reinstalls all licenses stored in _%SystemRoot%\system32\oem_ <br /> and _%SystemRoot%\System32\spp\tokens_. |
| /rearm | Resets the activation timers. |
| /rearm-app <_ApplicationID_> | Resets the licensing status of the specified application. |
| /rearm-sku <_ApplicationID_> | Resets the licensing status of the specified _SKU_.|
| /upk [_ActivationID_] |Uninstalls the product key of the current Windows edition. <br /> After a restart, the system will be in an unlicensed state <br /> unless a new product key is installed.|
| /dti [_ActivationID_] | Displays installation ID for offline activation <br /> of the KMS host for Windows ( default ) or the application that is <br /> identified when its _ActivationID_ is provided.|
| /atp [_ConfirmationID_][_ActivationID_] | Activate product with user-provided _ConfirmationID_. |
	
		







