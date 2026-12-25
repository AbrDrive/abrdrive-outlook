// Identity's redirect target: hands the code and state to the task pane, which checks them.
Office.onReady(() => Office.context.ui.messageParent(location.search));
