---
layout: home

hero:
  name: "Teams App"
  text: "Show an abap2UI5 app as a tab in Microsoft Teams."
  image:
    src: /logo.svg
    alt: abap2UI5 addons
  actions:
    - theme: brand
      text: Get started
      link: /guide
    - theme: alt
      text: GitHub
      link: https://github.com/abap2UI5-addons/embed-teams
    - theme: alt
      text: All addons
      link: https://abap2ui5-addons.github.io/

features:
  - title: "Any abap2UI5 app as a personal app in Teams, started by the manifest's --app option"
  - title: "A configurable tab for channels and chats - the app is picked when the tab is added"
  - title: "The UI5 theme follows the Teams theme: default, dark and high contrast, live"
  - title: "The app gets the Teams context as startup parameters: host, theme, locale, tab, user hint"
  - title: "npm run manifest writes the Teams app package for your host, client and app"
  - title: "Upload in the Teams admin center or sideload it for a test"
---

## What it does

A Microsoft Teams app that opens an abap2UI5 app as a tab: the real abap2UI5 UI5 frontend, served by your SAP system through a host page in the BSP Z2UI5_TM. The page initializes TeamsJS, maps the Teams theme to a UI5 theme and starts the ABAP class named by the tab. The repository holds the host page, a tab configuration page, a demo app, the app package generator and the tests. It is a proof of concept: CI tests it against a stand-in for TeamsJS, nobody has run it in a real Teams tenant yet.

## Requirements

- abap2UI5 1.145.0 or later (the embed control loads the frontend with ?z2ui5-bundle)
- NetWeaver 7.02 - 7.40: the downported branch 702
- UI5 1.71 or later on the system; the Horizon themes need UI5 1.102+, else --themes with the Quartz ones
- HTTPS with a certificate the users' devices trust, reachable from where they run Teams
- A logon that works inside the Teams iframe - see Authentication in the guide
- Node.js 22 for npm run manifest

## Installation

With [abapGit](https://abapgit.org), from [the repository](https://github.com/abap2UI5-addons/embed-teams):

- Pull with abapGit into a package of its own (for example $Z2UI5_TM) on the system that runs abap2UI5; it brings Z2UI5_CL_TM_DEMO, the BSP Z2UI5_TM and the ICF nodes /sap/bc/ui5_ui5/sap/z2ui5_tm and /sap/bc/bsp/sap/z2ui5_tm
- In SICF check that /sap/bc/ui5_ui5/sap/z2ui5_tm is active with the same logon settings as /sap/bc/z2ui5
- Try it in a browser first: https://&lt;sap-host&gt;/sap/bc/ui5_ui5/sap/z2ui5_tm/index.html?app=Z2UI5_CL_TM_DEMO
- Write the app package with npm run manifest -- --host https://my.sap.example --client 100 and upload appPackage.zip in the Teams admin center
- Set the frame-ancestors header on the system so that Teams may frame the page

The [Guide](/guide) has every step.
