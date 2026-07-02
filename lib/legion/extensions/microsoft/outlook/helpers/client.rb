# frozen_string_literal: true

require 'faraday'
require 'legion/extensions/microsoft/outlook/helpers/graph_client'
require 'legion/extensions/microsoft/outlook/faraday/retry_after'
require 'legion/extensions/microsoft/outlook/faraday/throttle_circuit'

module Legion
  module Extensions
    module Microsoft
      module Outlook
        module Helpers
          # Qualifier-aware connection helpers shared by every runner.
          #
          # The single choke point for:
          #   - building an authenticated Faraday connection (graph_connection)
          #   - resolving the Entra token for the configured qualifier (entra_token)
          #   - translating a mailbox argument to its Graph path segment (mailbox_path)
          #
          # All runner code MUST call mailbox_path — never branch on qualifier
          # inline. The app-only guard lives here and here only, so every read
          # and send runner inherits it for free (issue #7).
          module Client
            include GraphClient
            include Legion::Extensions::Helpers::Lex if Legion::Extensions.const_defined?(:Helpers, false) &&
                                                        Legion::Extensions::Helpers.const_defined?(:Lex, false)

            # Build a Faraday connection pre-loaded with the bearer token and
            # throttle/retry middleware.
            #
            # The 503-not-404 readiness gate (issue #6) lives here in the single
            # connection choke point: if the resolved qualifier has no usable
            # token, raise NotAuthenticated (HTTP 503) BEFORE any request is
            # built, so every read and send runner inherits the gate for free
            # and an unauthenticated call never surfaces as a 404.
            def graph_connection
              require_authenticated!
              token = entra_token
              ::Faraday.new do |f|
                f.headers['Authorization'] = "Bearer #{token}"
                f.headers['Accept']        = 'application/json'
                f.use Outlook::Faraday::RetryAfter
                f.use Outlook::Faraday::ThrottleCircuit
                f.adapter ::Faraday.default_adapter
              end
            end

            # Resolve an Entra access token for the qualifier configured at
            # outlook.auth.qualifier (default :delegated).
            #
            # The qualifier is NEVER hardcoded here — callers switch token type
            # by changing the setting, so an :application install loads the
            # app-only token and a :delegated install loads the user token.
            def entra_token
              Legion::Extensions::Identity::Entra::Helpers::TokenManager.load_token(auth_qualifier)
            end

            # Resolved qualifier for the current call — read at call-time (never
            # cached) so changing the setting at runtime switches token/mailbox.
            def auth_qualifier
              settings.dig(:auth, :qualifier) || :delegated
            end

            # True when the resolved qualifier has a usable token. The qualifier
            # is passed explicitly (not relying on TokenManager's :delegated
            # default) so an :application install checks the app-only token.
            def outlook_authenticated?
              Legion::Extensions::Identity::Entra::Helpers::TokenManager.authenticated?(auth_qualifier)
            end

            # Readiness gate: raise a 503-mapped error when unauthenticated.
            def require_authenticated!
              return if outlook_authenticated?

              raise NotAuthenticated, auth_qualifier
            end

            # Translate a mailbox identifier to the correct Graph path prefix.
            #
            # :delegated — the token already scopes to the signed-in user, so
            #   every mailbox argument collapses to 'me' (an explicit arg is
            #   ignored: the delegated token cannot address another mailbox).
            #
            # :application — the app token is not tied to a user, so Graph
            #   REJECTS the literal 'me'. mailbox_path hard-raises on nil, blank,
            #   or 'me' (a correctness guard, not merely a safety one) and returns
            #   "users/{upn}" for an explicit UPN. A bare 'users' with no UPN is
            #   also rejected.
            def mailbox_path(mailbox = nil)
              case auth_qualifier
              when :delegated
                'me'
              when :application
                app_only_mailbox_path(mailbox)
              else
                raise GraphError.new(
                  "mailbox_path does not support qualifier '#{auth_qualifier}'", 500
                )
              end
            end

            private

            def app_only_mailbox_path(mailbox)
              normalized = mailbox.to_s.strip
              if normalized.empty? || normalized.casecmp('me').zero?
                raise ArgumentError,
                      'app-only (:application) auth requires an explicit mailbox UPN; ' \
                      "'me'/nil/blank is invalid because the app token is not bound to a user"
              end
              raise ArgumentError, "app-only mailbox must be a UPN, not a bare 'users'" if normalized.casecmp('users').zero?

              "users/#{normalized}"
            end
          end
        end
      end
    end
  end
end
