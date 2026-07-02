# frozen_string_literal: true

require 'legion/extensions/microsoft/outlook/helpers/client'

module Legion
  module Extensions
    module Microsoft
      module Outlook
        module Runners
          # Auth / readiness surface (issue #6).
          #
          # Authentication state comes from Entra's TokenManager ONLY — never
          # from a legacy connect-status store.
          module Auth
            extend Legion::Extensions::Definitions
            include Legion::Extensions::Microsoft::Outlook::Helpers::Client
            include Legion::Extensions::Helpers::Lex if Legion::Extensions.const_defined?(:Helpers, false) &&
                                                        Legion::Extensions::Helpers.const_defined?(:Lex, false)

            def self.trigger_words
              %w[auth status authenticated login]
            end

            definition :status,
                       desc:         'Report Outlook auth state for the resolved qualifier',
                       mcp_prefix:   'outlook.auth.status',
                       mcp_category: 'outlook_auth',
                       mcp_tier:     :standard,
                       idempotent:   true,
                       inputs:       { properties: {}, required: [] }

            # Returns { authenticated:, qualifier: } sourced from
            # TokenManager.authenticated?(resolved_qualifier). The qualifier is
            # resolved from outlook.auth.qualifier (default :delegated) and passed
            # EXPLICITLY, so an :application install reports the app-only token
            # state, not the delegated one.
            def status(**)
              qualifier = auth_qualifier
              { result: { authenticated: outlook_authenticated?, qualifier: qualifier } }
            end
          end
        end
      end
    end
  end
end
