# frozen_string_literal: true

require 'faraday'

module Legion
  module Extensions
    module Outlook
      module Helpers
        # Qualifier-aware connection helpers shared by every runner.
        #
        # The single choke point for:
        #   - building an authenticated Faraday connection (graph_connection)
        #   - resolving the Entra token for the configured qualifier (entra_token)
        #   - translating a mailbox argument to its Graph path segment (mailbox_path)
        #
        # The :application qualifier raises NotImplementedError here; it will be
        # filled in by the app-only issue.  All runner code must call mailbox_path —
        # never branch on qualifier inline.
        module Client
          include GraphClient

          # Build a Faraday connection pre-loaded with the bearer token and
          # throttle/retry middleware.
          def graph_connection
            token = entra_token
            Faraday.new do |f|
              f.headers['Authorization'] = "Bearer #{token}"
              f.headers['Accept']        = 'application/json'
              f.use Middleware::RetryAfter
              f.use Middleware::ThrottleCircuit
              f.adapter Faraday.default_adapter
            end
          end

          # Resolve an Entra access token for the qualifier configured at
          # outlook.auth.qualifier (default :delegated).
          #
          # The qualifier is NEVER hardcoded here — callers switch token type by
          # changing the setting.
          def entra_token
            qualifier = Legion::Settings[:outlook][:auth][:qualifier]
            Legion::Extensions::IdentityEntra::Helpers::TokenManager.load_token(qualifier)
          end

          # Translate a mailbox identifier to the correct Graph path prefix.
          #
          # Under :delegated auth the token already scopes to "me", so all
          # mailbox arguments collapse to 'me'.
          #
          # The :application branch is added in the app-only issue; the slot is
          # here so every runner uses this one method rather than its own guard.
          def mailbox_path(mailbox = nil)
            qualifier = Legion::Settings[:outlook][:auth][:qualifier]

            case qualifier
            when :delegated
              # Under delegated auth the token represents the signed-in user.
              # Ignore any explicit mailbox arg — 'me' is always correct.
              'me'
            else
              raise NotImplementedError,
                    "mailbox_path does not yet support qualifier '#{qualifier}'; " \
                    'the :application branch is delivered in the app-only issue.'
            end
          end
        end
      end
    end
  end
end
