@{
    Severity     = @('Error', 'Warning')
    ExcludeRules = @(
        # The tools are interactive menus: colored text on the console is their interface.
        'PSAvoidUsingWriteHost'
        # They have a dry run mode instead of -WhatIf.
        'PSUseShouldProcessForStateChangingFunctions'
        'PSUseSingularNouns'
    )
}
