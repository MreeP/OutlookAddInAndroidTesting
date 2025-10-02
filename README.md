# Outline
1. [Modify `manifest.xml file` so that it supports mobile devices](#manifestxml) 
2. [When it becomes available on mobile, set up the lab](#lab-setup)
3. [Adjust the script to the new requirements](#script-adjustments)

## Manifest.xml

In order to use addin on mobile, you should:

Add `<MobileFormFactor>` next to existing `<DesktopFormFactor>` — [see this article with details about updating the manifest.xml](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/add-mobile-support?tabs=xmlmanifest)

Make sure to use `<VersionOverrides xmlns="http://schemas.microsoft.com/office/mailappversionoverrides/1.1" xsi:type="VersionOverridesV1_1">` because `VersionOverridesV1_0` does not support `<MobileFormFactor>`

Add icons in required sizes (25×25, 32×32, 48×48) and scale variants (1, 2, 3)

```xml
<Icon>
    <bt:Image size="25" resid="Icon.25x25" scale="1" />
    <bt:Image size="25" resid="Icon.25x25" scale="2" />
    <bt:Image size="25" resid="Icon.25x25" scale="3" />

    <bt:Image size="32" resid="Icon.32x32" scale="1" />
    <bt:Image size="32" resid="Icon.32x32" scale="2" />
    <bt:Image size="32" resid="Icon.32x32" scale="3" />

    <bt:Image size="48" resid="Icon.48x48" scale="1" />
    <bt:Image size="48" resid="Icon.48x48" scale="2" />
    <bt:Image size="48" resid="Icon.48x48" scale="3" />
</Icon>
```

Change the `<Requirements>` so that it works on your mobile device. In my case

```xml
<Requirements>
    <bt:Sets DefaultMinVersion="1.4">
        <bt:Set Name="Mailbox" MinVersion="1.4" />
    </bt:Sets>
</Requirements>
```

[see supported Mailbox versions](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/outlook/outlook-api-requirement-sets?view=common-js-preview&tabs=xmlmanifest#outlook-client-support)

> [!TIP]
> You may still be able to use the APIs from higher version if your script runs on newer version of Outlook. [see docs for more details](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/outlook/outlook-api-requirement-sets?view=common-js-preview&tabs=xmlmanifest#use-apis-from-later-requirement-sets)


## Lab setup

I've chosen to set up my lab using AVD because I wanted to quickly root the device and didn't have physical android to spare 😅

Inside the `Android studio` I've created new empty project and went straight to the Device Manager. I went with the `Small Phone` and `API 31 "S"; Android 12.0` 

> [!CAUTION]
> Use `Google APIs` version instead of `Google Play Store` if you want to root it and modify the `/etc/hosts`

<img width="682" height="364" alt="Untitled" src="https://github.com/user-attachments/assets/a1d5fb4d-fd80-46dd-abbf-1912f58cfc6a" />

Then root the AVD using [https://gitlab.com/newbit/rootAVD](https://gitlab.com/newbit/rootAVD) and one of many available online tutorials

Prepare your `hosts` file and push it into the currently running device:

```
mreep@mbp addin-mobile-test % adb root
restarting adbd as root
mreep@mbp addin-mobile-test % adb remount
remount succeeded
mreep@mbp addin-mobile-test % adb push hosts /etc/hosts
hosts: 1 file pushed, 0 skipped. 0.1 MB/s (121 bytes in 0.001s)
```

In my case I want Outlook to get task pane and script from my development environment (192.168.0.120) instead of production (prod.mycompany.com) so it looks something like that

```
127.0.0.1 localhost
192.168.0.120 prod.mycompany.com
```

That way, I can immediately preview changes I make on the android device

```mermaid
graph TB;
    A(["📱 Outlook for android"])-.->|🔭 default|B(["⚙️ Production taskpane
1.2.3.4 ip from dns"]);
    A-->|📄 hosts|C(["🖥️ Development taskpane
192.168.0.120"])
```

Since I don't have Play Store on the device, I download Outlook this way

```mermaid
graph LR;
    A(["🤖 https://f-droid.org"])-->B(["🏪 aurora store"])-->C(["📬 outlook"]);
```

## Script adjustments

If you use any `Office.context.mailbox.*` methods or `Office.` enums it's best to [look them up here](https://learn.microsoft.com/en-us/javascript/api/outlook?view=outlook-js-preview) and if possible add comment with minimum version required (makes it easier to use in the future)

Some methods are unavailable even though the version is greater than the minimal required one. On the other hand, there are also some methods you can use despite the fact that they require higher mailbox version.  You can [look up the exceptions here](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/outlook-mobile-apis)
