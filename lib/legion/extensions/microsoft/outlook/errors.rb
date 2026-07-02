# frozen_string_literal: true

module Legion
  module Extensions
    module Microsoft
      module Outlook
        # Raised for all non-success Microsoft Graph responses.
        #
        # Carries the upstream HTTP status and (redacted-safe) body so the
        # runner/client layer can map failures to the correct outcome —
        # e.g. an unauthenticated call surfaces as a 503 readiness gate,
        # a real Graph 4xx/5xx surfaces as an error, never `success: true`.
        class GraphError < StandardError
          attr_reader :status, :body

          def initialize(message, status = nil, body = nil)
            @status = status
            @body   = body
            super(status ? "#{message} (HTTP #{status})" : message)
          end
        end

        # Raised by the readiness gate when the configured qualifier has no
        # usable token. Mapped to HTTP 503 (Service Unavailable) — NOT 404 —
        # so callers can distinguish "not signed in yet" from "no such route".
        class NotAuthenticated < GraphError
          def initialize(qualifier)
            @qualifier = qualifier
            super("Outlook not authenticated for qualifier '#{qualifier}'", 503)
          end

          attr_reader :qualifier
        end
      end
    end
  end
end
