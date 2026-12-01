sap.ui.define([
    "sap/fe/test/JourneyRunner",
	"hrmsconfig/test/integration/pages/ZC_TBHRMS_CONFIGList.gen",
	"hrmsconfig/test/integration/pages/ZC_TBHRMS_CONFIGObjectPage.gen"
], function (JourneyRunner, ZC_TBHRMS_CONFIGListGenerated, ZC_TBHRMS_CONFIGObjectPageGenerated) {
    'use strict';

    const runner = new JourneyRunner({
        launchUrl: sap.ui.require.toUrl('hrmsconfig') + '/test/flp.html#app-preview',
        pages: {
			onTheZC_TBHRMS_CONFIGListGenerated: ZC_TBHRMS_CONFIGListGenerated,
			onTheZC_TBHRMS_CONFIGObjectPageGenerated: ZC_TBHRMS_CONFIGObjectPageGenerated
        },
        async: true
    });

    return runner;
});

