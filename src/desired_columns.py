# Columns that are typically most relevant to insider trading analysis.
DESIRED_COLUMNS = [
    # Who reported and their relationship to the issuer
"reportingOwner.name",
    "reportingOwner.relationship.isDirector",
"reportingOwner.relationship.isOfficer",
    "reportingOwner.relationship.officerTitle",
    "reportingOwner.relationship.isTenPercentOwner",

    # What security and when
    "securityTitle",
"transactionDate",
"transactionCoding.code",
    "transactionCoding.transactionFormType",

    # How many shares and at what price
"transactionAmounts.shares",
"transactionAmounts.pricePerShare",
    "transactionAmounts.transactionValue",

    # Holdings after the transaction
"postTransactionAmounts.sharesOwnedFollowingTransaction",

    # Ownership nature
    "ownershipNature.directOrIndirectOwnership",

    # Free-form context
    "footnotes.text",
]