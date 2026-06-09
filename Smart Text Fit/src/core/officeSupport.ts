export interface SupportStatus {
  supported: boolean
  reason?: string
}

export function checkPowerPointSupport(): SupportStatus {
  if (Office.context.host !== Office.HostType.PowerPoint) {
    return {
      supported: false,
      reason: "This add-in must be opened in Microsoft PowerPoint.",
    }
  }

  const supportsApi = Office.context.requirements.isSetSupported(
    "PowerPointApi",
    "1.5"
  )

  if (!supportsApi) {
    return {
      supported: false,
      reason:
        "This version of PowerPoint does not support PowerPointApi 1.5.",
    }
  }

  return { supported: true }
}