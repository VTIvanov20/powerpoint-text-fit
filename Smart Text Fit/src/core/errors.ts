export function describeError(error: unknown): string {

    if (error instanceof OfficeExtension.Error) {
        const debugInfo = error.debugInfo
        ? ` ${JSON.stringify(error.debugInfo)}`
        : ""

        return `${error.code}: ${error.message}${debugInfo}`
    }

    if (error instanceof Error) {
        return error.message
    }

    return String(error)
}